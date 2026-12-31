import ast
import hashlib
import json
import sys
import types

import pytest

from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step4.modular_bundle import (
    _adapter_source, _canonical_hash, _compact_family_source, _family_source, _function_optimization,
    _model_source, _write_programs,
)
from excel_to_act.steps.step4.modular_compiler import compile_mapped_families


def test_reuse_axes_follow_real_compiler_owners_and_reject_cross_case_conflicts(monkeypatch):
    monkeypatch.setitem(sys.modules, "modular_runtime", runtime)

    def compile_owner(owner):
        plan = {
            "variables": {owner: {"role": "derived", "shape": [2], "axes": [{"name": "row"}],
                                  "source_extents": [{"ref": "Main!A1:A2", "role": "formula_output",
                                      "coordinate_mapping": {"kind": "row_ordinal", "axes": [
                                          {"axis": "row", "dimension": 0, "source_coordinate": "row",
                                           "origin": 1, "index_origin": 0}]}}]}},
            "source_mappings": [{"variable_id": owner, "source_family_id": "rows",
                                 "equation_family_id": "eq", "source_members": ["Main!A1", "Main!A2"]}],
            "equation_families": {"eq": {"function_name": "compute_cost"}},
        }
        trace = {"cells": [{"address": f"Main!A{i}", "formula": f"=Factor+{i}",
                            "role": "calculated_formula"} for i in (1, 2)]}
        return compile_mapped_families(plan, trace, lambda *_: "runtime.lookup_name(values, 'factor')")

    compiled = compile_owner("model.cost")
    axes = {"model.cost": "PT", "compute_cost": "S", "different": "PT"}
    plan = {"reuse_shared_formulas": True, "reuse_axes": axes}
    options = _function_optimization(plan, compiled, compiled)
    assert options["reuse_axes"]["compute_cost"] == "PT" and axes["compute_cost"] == "S"
    functions = compiled["functions"]
    assert set(functions) == {"compute_cost", "compute_cost_variant_2"}
    namespace = {}
    exec(_compact_family_source(functions, options)[0], namespace)
    for bindings in (namespace["FAMILY_FUNCTIONS"],
                     runtime.checked_families(_family_source(functions).encode(), options["reuse_axes"])):
        values = {"factor": 10, "__names__": {"factor": {"kind": "variable", "variable_id": "factor"}},
                  "__reuse__": ({}, {})}
        for _ in range(2):
            assert sorted(f(values, [], i) for i, f in enumerate(bindings.values())) == [11, 12]
        assert values["__reuse__"][1] == {"PT": 2}
        values["__criteria_epoch__"] = "1904-01-01T00:00:00"
        assert sorted(f(values, [], i) for i, f in enumerate(bindings.values())) == [11, 12]
        assert values["__reuse__"][1] == {"PT": 2}
    for cases in ((compiled, compile_owner("different"), compiled), (compile_owner("unclassified"),)):
        assert "compute_cost" not in _function_optimization(plan, *cases)["reuse_axes"]
    assert _function_optimization({"reuse_axes": {}}, compiled) == {"reuse_axes": {}}


def test_compact_families_parameterize_only_indices_and_preserve_branch_evidence(monkeypatch):
    monkeypatch.setitem(sys.modules, "modular_runtime", runtime)
    functions = {}
    for name, delta, index, amount, site in (
        ("cost", 1, 2, 42, "a"), ("cost_variant_2", 2, 0, 42, "a"),
        ("cost_variant_3", 1, 2, 43, "a"), ("cost_variant_4", 1, 2, 42, "b"),
    ):
        functions[name] = (
            f"def {name}(values, refs, i0, i1):\n"
            "    return runtime.reference_value(runtime.excel_if("
            f"lambda: runtime.logical_reference(values[refs[0]], ((i0 - {delta}), (i1 + {delta})), ()), "
            f"lambda: runtime.adapter_metadata(values, 'source.verified_empty', ({index},)), "
            f"lambda: runtime.literal({amount}), hits=values.get('__branches__'), site={site!r}))\n"
        )
    text = "(i0 - 12) runtime.adapter_metadata(values, 'source.verified_empty', (0,))"
    functions["literal"] = f"def literal(values, refs):\n    return runtime.reference_value(runtime.literal({text!r}))\n"
    original, generated = {}, {}
    exec(_family_source(functions), original)
    source, count = _compact_family_source(functions, {"reuse_shared_formulas": True})
    assert count == 4
    exec(source, generated)
    for namespace in (original, generated):
        formulas = namespace["FAMILY_FUNCTIONS"]
        assert formulas["literal"]({}, []) == text
        values = {"table": [[0, 0, 1], [0, 1, 0]], "__adapter_metadata__": {"source.verified_empty": [3, 5, 7]},
                  "__branches__": {}, "__reuse__": ({}, {})}
        assert formulas["cost"](values, ["table"], 2, 0) == 7
        assert formulas["cost_variant_2"](values, ["table"], 2, 0) == 3
        values["table"][1][1] = False
        del values["__adapter_metadata__"]
        assert formulas["cost"](values, ["table"], 2, 0) == 42
        assert formulas["cost_variant_3"](values, ["table"], 2, 0) == 43
        assert formulas["cost_variant_4"](values, ["table"], 2, 0) == 42
        assert values["__branches__"] == {"a": 3, "b": 2}
        assert values["__reuse__"][1] == {}


def test_compact_scalar_reader_distinguishes_bindings_and_reuses_across_modules(monkeypatch):
    monkeypatch.setitem(sys.modules, "modular_runtime", runtime)
    functions = {
        name: (f"def {name}(values, refs, i0):\n"
               f"    return runtime.reference_value(runtime.logical_reference(values[refs[0]], ((i0 - {delta}),), ()))\n")
        for name, delta in (("amount", 1), ("amount_variant_2", 2))
    }
    plan = {"reuse_shared_formulas": True, "reuse_axes": {"amount": "PT"}}
    source, count = _compact_family_source(functions, plan)
    assert count == 1
    values = {"x": [1, 2], "__reuse__": ({}, {})}
    for _ in range(2):
        namespace = {}
        exec(source, namespace)
        formulas = namespace["FAMILY_FUNCTIONS"]
        assert formulas["amount"](values, ["x"], 2) == 2
        assert formulas["amount_variant_2"](values, ["x"], 2) == 1
    assert values["__reuse__"][1] == {"PT": 2}


def test_formula_cache_tracks_nonadjacent_typed_inputs_and_can_fall_back():
    def exercise(capacity):
        seen = []
        counts = {}

        def premium(values, refs, *indices):
            seen.append(values["rate"])
            values["__branches__"]["premium"] = 2 if values["rate"] else 1
            return values["rate"]

        function = runtime._share_formula(premium, lambda values, refs: (values["rate"],), "PT")
        cache = runtime.FormulaReuse(capacity)
        for rate in (2, 3, 2, True, 1, True, 3):
            values = {"rate": rate, "__reuse__": (cache, counts), "__branches__": {}}
            result = function(values, [])
            assert type(result) is type(rate) and result == rate
            assert values["__branches__"] == {"premium": 2}
        assert cache.peak_bytes <= capacity
        return seen, counts

    assert exercise(8192) == ([2, 3, True, 1], {"PT": 3})
    assert exercise(0) == ([2, 3, 2, True, 1, True, 3], {})


@pytest.mark.parametrize("compact", [False, True])
def test_compiled_round_and_checked_index_reuse_only_actual_inputs(monkeypatch, compact):
    from decimal import Inexact, localcontext

    from excel_to_act.steps.step4.modular_compiler import compile_formula_function

    monkeypatch.setitem(sys.modules, "modular_runtime", runtime)

    def compile_source(name, formula):
        def ref(reference, *_):
            return f"runtime.logical_reference(values[refs[{reference.min_row - 1}]], (), ())"

        def worksheet(*_, **__):
            return "runtime.mapped_worksheet_reference(values, 'main!1:2', (2, 2), 'lookup')"

        return compile_formula_function(name, formula, "Main", "Main!D1", ref, None,
                                        resolve_worksheet_reference=worksheet).replace("(values):", "(values, refs):")

    functions = {"premium": compile_source("premium", "=ROUND(A1,2)"),
                 "lookup": compile_source("lookup", "=IF(A3=0,0,INDEX(B1:C2,A2,A4))")}
    axes = {"premium": "PT", "lookup": "PT"}
    if compact:
        namespace = {}
        exec(_compact_family_source(functions, {"reuse_shared_formulas": True, "reuse_axes": axes})[0], namespace)
        computed = namespace["FAMILY_FUNCTIONS"]
    else:
        computed = runtime.checked_families(_family_source(functions).encode(), axes, bounded=True)

    cache, hits = runtime.FormulaReuse(32768), {}
    source = dict.fromkeys(("main!B1", "main!B2", "main!C1", "main!C2"), 7)
    bindings = {f"{row}:{col}": ("literal", f"main!{letter}{row}", ()) for row in (1, 2)
                for col, letter in ((2, "B"), (3, "C"))}
    values = {"__reuse__": (cache, hits), "__operator_counts__": cache,
              "__worksheet_bindings__": {"main": {"cells": bindings}},
              "__source_values__": source, "__index_reuse__": (cache, "v1", source, {}, {}, set()),
              "input3": 1, "input4": 1}
    refs = ["input1", "input2", "input3", "input4"]
    for amount, row, expected in ((1.125, 1, 1.13), (2.125, 1, 2.13), (3.125, 2, 3.13)) * 2:
        values.update(input1=amount, input2=row)
        assert computed["premium"](values, refs) == expected
        assert computed["lookup"](values, refs) == 7
    assert cache.rounds == 3 and hits == {"PT": 3}
    assert (cache.index_reads, cache.interval_updates, cache.lookup_reuses) == (2, 2, 4)

    values.update(input2=99, input3=0)
    assert computed["lookup"](values, refs) == 0 and cache.index_reads == 2
    values["input3"] = 1
    assert computed["lookup"](values, refs).code == "#REF!" and cache.index_reads == 2
    values.update(input2=1, input4=2)
    assert computed["lookup"](values, refs) == 7 and cache.index_reads == 3
    for rate in (8, 9):
        overrides = {"main!C1": rate}
        values.update(__source_values__={**source, **overrides},
                      __index_reuse__=(cache, "v1", source, {}, overrides, set()))
        assert computed["lookup"](values, refs) == rate
    values.update(__source_values__=source, __index_reuse__=(cache, "v1", source, {}, {}, set()))
    assert computed["lookup"](values, refs) == 7 and cache.index_reads == 5
    refreshed = {**source, "main!C1": 11}
    values.update(__source_values__=refreshed, __index_reuse__=(cache, "v2", refreshed, {}, {}, set()))
    assert computed["lookup"](values, refs) == 11 and cache.index_reads == 6

    values["input1"] = 1.125
    with localcontext() as context:
        context.prec = 2
        context.clear_flags()
        rounded = computed["premium"](values, refs)
        assert context.flags[Inexact]
        context.clear_flags()
        actual_calls = cache.rounds
        assert computed["premium"](values, refs) == rounded
        assert context.flags[Inexact] and cache.rounds == actual_calls
        context.traps[Inexact] = True
        with pytest.raises(Inexact):
            computed["premium"](values, refs)


def test_named_index_counts_selected_cells_without_reusing_them(monkeypatch):
    from excel_to_act.steps.step4.modular_compiler import compile_formula_function

    generated = compile_formula_function(
        "rate", "=INDEX(RateTable,A1,2)", "Main", "Main!D1",
        lambda *_: "runtime.logical_reference(values['row'], (), ())",
        lambda *_: "runtime.lookup_name(values, 'ratetable')",
    )
    env = {"runtime": runtime}
    exec(generated, env)
    calls = []
    original = runtime.ColumnOverlayTable.cell

    def checked_cell(table, column, row):
        calls.append((column, row))
        return original(table, column, row)

    monkeypatch.setattr(runtime.ColumnOverlayTable, "cell", checked_cell)
    cache = runtime.FormulaReuse(0)
    values = {
        "__names__": {"ratetable": {"kind": "table", "row_count": 2, "column_count": 2, "columns": {
            "1": [{"address": "main!A2"}, {"address": "main!A3"}],
            "2": [{"address": "main!B2"}, {"address": "main!B3"}],
        }}},
        "__source_values__": {"main!A2": 1, "main!A3": 2, "main!B2": 1.125, "main!B3": 2.125},
        "__operator_counts__": cache,
    }
    runtime.prepare_lookup_cache(values, [])
    for row, rate in ((1, 1.125), (2, 2.125)) * 2:
        values["row"] = row
        assert env["rate"](values) == rate
    values["row"] = 3
    assert env["rate"](values).code == "#REF!"
    assert calls == [(2, 0), (2, 1)] * 2
    assert (cache.index_reads, cache.lookup_reuses, cache.interval_updates) == (4, 0, 0)


@pytest.mark.parametrize(("compact", "share"), [(False, False), (True, False), (False, True), (True, True)])
def test_code_emission_flags_are_independent_and_preserve_checked_variant_imports(tmp_path, compact, share):
    from excel_to_act.steps.conversion_workflow import hash_file
    from excel_to_act.steps.step5.workflow import _verify_python

    functions = {name: f"def {name}(values, refs, i0):\n    return runtime.reference_value((i0 - {shift}))\n"
                 for name, shift in (("term", 1), ("term_variant_2", 2))}
    pricing = "def run_pricing(values, functions):\n    return values\n"
    plan = {"compact_formula_families": compact, "share_identical_modules": share}
    aliases, stats = _write_programs(tmp_path, [("", functions, pricing), ("_v0001", functions, pricing)], plan)
    assert stats["formula_bindings"] == 4
    assert stats["formula_implementations"] == (1 if compact else 2) * (1 if share else 2)
    assert stats["generated_python_bytes"] == sum(path.stat().st_size for path in tmp_path.iterdir())
    assert bool(aliases) == share
    if not compact:
        assert (tmp_path / "formula_families.py").read_text(encoding="utf-8") == _family_source(functions)
    if not compact and not share:
        assert stats["original_python_bytes"] == stats["generated_python_bytes"]
    for filename, source in {
        "model.py": _model_source([], "", "", optimization=plan, module_aliases=aliases),
        "modular_runtime.py": "", "input_adapter.py": "", "source_values.json": "{}",
        "variant_v0001.json": "{}",
        "input_layout.json": json.dumps({"variable_contract": {"verified_cases": [{"variant_id": "v0001"}]}}),
    }.items():
        (tmp_path / filename).write_text(source, encoding="utf-8")
    manifest = {"schema_version": "step4.modular_model.v1", "formula_cache_inputs": False,
                "files": {path.name: hash_file(path) for path in tmp_path.iterdir()}}
    assert _verify_python(tmp_path, manifest) == []


def test_named_key_indexes_are_local_and_leave_driver_written_keys_and_returns_live():
    key_slots = [{"variable_id": "raw.keys", "indices": [index]} for index in range(3)]
    names = {
        "labels": {"kind": "vector", "items": key_slots},
        "dynamic": {"kind": "vector", "items": [{"variable_id": "answer", "indices": []}]},
        "table": {"kind": "table", "row_count": 3, "column_count": 2,
                  "columns": {"1": key_slots, "2": [
                      {"variable_id": "answer", "indices": []},
                      {"missing_address": "Sheet!B2"}, {"missing_address": "Sheet!B3"},
                  ]}},
    }
    values = {"__names__": names, "raw.keys": ["AGE", "age", "term"], "answer": 1}
    runtime.prepare_lookup_cache(values, [{"variable_id": "answer"}])
    labels = runtime.lookup_name(values, "LABELS")
    assert runtime.match(lambda: "age", lambda: labels, lambda: 0) == 1
    assert runtime.lookup_name(values, "labels") is labels
    assert runtime.lookup_name(values, "dynamic") == [1]
    table = runtime.lookup_name(values, "table")
    assert table.index_keys
    assert runtime.vlookup(lambda: "age", lambda: table, lambda: 2, lambda: False) == 1
    values["answer"] = 2
    assert runtime.lookup_name(values, "dynamic") == [2]
    assert runtime.vlookup(lambda: "age", lambda: table, lambda: 2, lambda: False) == 2

    changed = {"__names__": names, "raw.keys": ["term", "AGE", "age"], "answer": 3}
    runtime.prepare_lookup_cache(changed, [{"variable_id": "answer"}])
    assert runtime.match(lambda: "age", lambda: runtime.lookup_name(changed, "labels"), lambda: 0) == 2


@pytest.mark.parametrize("captured", [False, True])
def test_exact_named_lookup_skips_keys_outside_the_captured_prefix(captured):
    unavailable = ({"variable_id": "later", "indices": []} if captured else {"missing_address": "Sheet!A2"})
    values = {"__names__": {"table": {"kind": "table", "row_count": 2, "column_count": 2, "columns": {
        "1": [{"variable_id": "first", "indices": []}, unavailable],
        "2": [{"variable_id": "returned", "indices": []}, {"missing_address": "Sheet!B2"}],
    }}}, "first": "s", "returned": 4, "later": runtime.MissingSourceValue("Sheet!A2")}
    runtime.prepare_lookup_cache(values, [])
    table = runtime.lookup_name(values, "table")
    assert runtime.vlookup(lambda: "s", lambda: table, lambda: 2, lambda: False) == 4
    with pytest.raises(runtime.CalculationBlocked, match="Sheet!A2"):
        runtime.vlookup(lambda: "missing", lambda: table, lambda: 2, lambda: False)


def test_formula_reuse_requires_all_typed_scalar_reads_and_preserves_lazy_branches():
    bodies = {
        "first": "runtime.logical_reference(values[refs[0]], ((i0 - 1),), ())",
        "second": "runtime.logical_reference(values[refs[0]], ((i0 - 2),), ())",
        "text": "runtime.literal('(i0 - 2)')",
        "name": "runtime.lookup_name(values, runtime.lookup_name(values, 'selector'))",
        "source": "runtime.source_literal(values, 'main!C1')",
        "address": "runtime.lookup_name(values, 'factor')",
        "lazy": ("runtime.excel_if(lambda: runtime.logical_reference(values[refs[0]], (0,), ()), "
                 "lambda: runtime.literal(7), lambda: runtime.logical_reference(values[refs[1]], (0,), ()), "
                 "hits=values.get('__branches__'), site='lazy')"),
    }
    definitions = "\n\n".join(f"def {name}(values, refs, i0):\n    return runtime.reference_value({body})\n"
                              for name, body in bodies.items())
    mapping = "\n".join(f"    {name!r}: {name}," for name in bodies)
    source = f"import modular_runtime as runtime\n\n{definitions}\n\nFAMILY_FUNCTIONS = {{\n{mapping}\n}}\n"
    functions = runtime.checked_families(source.encode(), dict.fromkeys(bodies, "fixed"))
    counts = {}
    values = {"__branches__": {}, "__reuse__": ({}, counts), "x": [3, 1],
              "__source_values__": {"main!C1": 1}, "selector": "factor", "factor": 1, "other": 1,
              "__names__": {name: {"kind": "variable", "variable_id": name}
                            for name in ("selector", "factor", "other")}}
    assert functions["second"](values, ["x"], 2) == 3
    assert functions["text"](values, [], 2) == "(i0 - 2)"
    for item in (1, True, 1.0, 0.0, -0.0):
        values["x"][1] = item
        assert repr(functions["first"](values, ["x"], 2)) == repr(item)
    assert functions["address"](values, [], 0) == 1
    values["__names__"]["factor"]["variable_id"] = "other"
    assert functions["address"](values, [], 0) == 1
    for item in (1, 2):
        values["other"] = values["__source_values__"]["main!C1"] = item
        assert functions["name"](values, [], 0) == item
        assert functions["source"](values, [], 0) == item
        assert functions["lazy"](values, ["x", "absent"], 0) == 7
    assert counts == {}
    values["x"][0] = 0
    with pytest.raises(KeyError, match="absent"):
        functions["lazy"](values, ["x", "absent"], 0)
    assert functions["first"](values, ["x"], 2) == 0
    assert counts == {"fixed": 1}
    for plan, expected in (({"reuse_axes": {}}, {}), ({}, {"exact": 1})):
        template = _model_source([], "", "", optimization={**plan, "reuse_shared_formulas": True})
        settings = next(line for line in template.splitlines() if line.startswith("OPTIMIZATION = "))
        axes = ast.literal_eval(settings.split(" = ", 1)[1])["reuse_axes"]
        functions = runtime.checked_families(source.encode(), axes)
        values["__reuse__"] = ({}, {})
        for _ in range(2):
            functions["first"](values, ["x"], 2)
        assert values["__reuse__"][1] == expected


def test_generated_batch_reuses_verified_assets_and_code_without_sharing_case_results(tmp_path, monkeypatch):
    adapter = types.ModuleType("input_adapter")
    adapter.__file__ = str(tmp_path / "input_adapter.py")
    monkeypatch.setitem(sys.modules, "modular_runtime", runtime)
    monkeypatch.setitem(sys.modules, "input_adapter", adapter)
    exec(_adapter_source(), adapter.__dict__)

    source = "a" * 64
    formula_cells = [{"address": "main!B1", "variable_id": "answer", "indices": []}]
    contract = {
        "source_sha256": source, "interface_sha256": "i" * 64,
        "fixed_trace_source_values": {}, "support_domain": {"external_policy": {}},
        "external_specs": {}, "outputs": {"properties": {}}, "output_provenance": {},
        "mutable": {"Choice": {"variable_id": "choice", "shape": [], "axes": [],
                              "value_type": "integer", "allow_blank": False, "required": False,
                              "default_policy": {"status": "saved"},
                              "allowed_range": {"status": "enum", "values": [1, 2]},
                              "bindings": [{"address": "main!A1", "indices": []}]}},
        "verified_cases": [],
    }
    layout = {"source_sha256": source, "variable_contract": contract, "branch_catalog": {},
              "target_bindings": {"Answer": "answer"}, "named_bindings": {},
              "scenario_guard": {"source_values": {}, "scenario_ids": []},
              "raw_bindings": [{"address": "main!A1", "variable_id": "choice", "indices": []}],
              "metadata_seed_bindings": [], "variable_shapes": {"answer": [], "choice": []},
              "formula_cells": formula_cells}
    price = ("import modular_runtime as runtime\n"
             "def run_pricing(values, _):\n"
             "    values['answer'] = values['choice'] + runtime.source_literal(values, 'main!C1')\n"
             "    values['__branches__']['case'] = values['choice']\n"
             "    return values\n")
    assets = {"source_values.json": json.dumps({"main!A1": 1}),
              "pricing.py": price, "formula_families.py": "FAMILY_FUNCTIONS = {}"}
    for choice, source_literal in ((1, 10), (2, 20)):
        variant = f"v{choice:04d}"
        metadata = {"source_sha256": source, "driver_sha256": "d" * 64, "trace_sha256": str(choice) * 64,
                    "named_bindings": {}, "source_literals": {"main!C1": source_literal},
                    "extra_variable_shapes": {}, "formula_cells": formula_cells}
        contract["verified_cases"].append({
            "input_sha256": _canonical_hash({"Choice": {"axes": [], "values": choice}}),
            "dependency_sha256": _canonical_hash({}), "variant_id": variant,
            "variant_metadata_sha256": _canonical_hash(metadata), "driver_sha256": metadata["driver_sha256"],
            "trace_sha256": metadata["trace_sha256"],
        })
        assets[f"variant_{variant}.json"] = json.dumps(metadata)
        assets[f"formula_families_{variant}.py"] = assets["formula_families.py"]
        assets[f"pricing_{variant}.py"] = price
    contract_hash = _canonical_hash(contract)
    assets["input_layout.json"] = json.dumps(layout)
    assets["model.py"] = _model_source([], _canonical_hash({}), _canonical_hash([]), contract_hash, {
        "reuse_batch_assets": True, "deduplicate_modules": True, "index_stable_lookups": True,
    })
    for filename, payload in assets.items():
        (tmp_path / filename).write_bytes(payload.encode())
    (tmp_path / "model_manifest.json").write_text(json.dumps({
        "source_sha256": source, "variable_input_contract_sha256": contract_hash,
        "files": {name: hashlib.sha256(payload.encode()).hexdigest() for name, payload in assets.items()},
    }), encoding="utf-8")
    entry = {"__file__": str(tmp_path / "model.py"), "__name__": "model"}
    exec(assets["model.py"], entry)
    requests = [{"case_id": "changed", "inputs": {"Choice": {"axes": [], "values": 2}}, "external_data": {}},
                {"case_id": "default", "inputs": {}, "external_data": {}},
                {"case_id": "repeated", "inputs": {}, "external_data": {}}]
    asset_checks = []
    original = entry["_variable_assets"]

    def checked_assets(*args):
        asset_checks.append(True)
        return original(*args)

    entry["_variable_assets"] = checked_assets
    result = entry["run_batch"](requests)
    assert asset_checks == [True]
    assert entry["_checked_code"].cache_info().misses == 2
    assert [row["case_id"] for row in result] == [request["case_id"] for request in requests]
    assert [row["cells"]["main!B1"] for row in result] == [22, 11, 11]
    assert [row["branch_hits"]["case"] for row in result] == [2, 1, 1]
    assert result[1]["calculated_variables"] == result[2]["calculated_variables"]
    result[1]["calculated_variables"]["answer"]["shape"].append(1)
    assert result[2]["calculated_variables"]["answer"]["shape"] == []
    with pytest.raises(runtime.CalculationBlocked, match="duplicate batch case ID"):
        entry["run_batch"]([requests[0], requests[0]])
    with pytest.raises(runtime.CalculationBlocked, match="approved values"):
        entry["run_batch"]([requests[0], {**requests[1], "inputs": {"Choice": {"axes": [], "values": 0}}}])
    (tmp_path / "pricing_v0002.py").write_text("changed", encoding="utf-8")
    with pytest.raises(runtime.CalculationBlocked, match="bundle asset changed: pricing_v0002.py"):
        entry["run_batch"](requests)
