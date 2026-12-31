"""Exercise the generated package with a real Windows-compatible spawn entry point."""

from copy import deepcopy
import json
import os
from pathlib import Path
import subprocess
import sys


def _check_standalone():
    sys.path.insert(0, str(Path.cwd()))
    import model
    import modular_runtime as runtime

    if model.OPTIMIZATION["compact_formula_families"]:
        def unexpected_parse(*args):
            raise AssertionError("a compact formula module must run without parsing its functions")
        runtime.checked_families = unexpected_parse

    def blocked(requests, message, **kwargs):
        try:
            model.run_batch(requests, **kwargs)
        except runtime.CalculationBlocked as exc:
            assert message in str(exc), exc
        else:
            raise AssertionError(message)

    requests = json.loads(Path("requests.json").read_bytes())
    failing = requests.pop()
    requests.append({**requests[0], "case_id": "saved", "inputs": {}})
    original = deepcopy(requests)
    expected = [dict(case_id=row["case_id"], **model.run_model(row["inputs"], row["external_data"]))
                for row in requests]
    assert [row["targets"]["Answer"] for row in expected] == [10, 10, -10, -10, -20, 10]
    assert [row["branch_hits"]["sign"] for row in expected] == [1, 1, 2, 2, 2, 1]
    for workers in (1, 2):
        stats = {}
        rows = model.run_batch(requests, workers=workers, stats=stats)
        assert rows == expected and requests == original
        assert stats["formula_reuses"] == 2 and stats["formula_reuses_by_axes"] == {"T": 2}
        assert stats["request_reuses"] == 1
        assert stats["workers_used"] == len(stats["worker_pids"]) > 0
        assert (os.getpid() in stats["worker_pids"]) == (workers == 1)
        rows[0]["calculated_variables"]["answer"]["shape"].append(2)
        rows[0]["branch_hits"]["sign"] = 3
        assert rows[-1] == expected[-1]
        assert model.run_batch(requests[::-1], workers=workers) == expected[::-1]
        bounded = {}
        assert model.run_batch(requests[::-1], workers=workers, cache_bytes=32768, stats=bounded) == expected[::-1]
        assert bounded["formula_reuses_by_axes"] == {"T": 2 if workers == 1 else 1}
        assert 0 < bounded["formula_cache_peak_bytes"] <= 32768
        assert model.run_batch(requests, workers=workers, cache_bytes=0) == expected
        compact = model.run_batch(requests, workers=workers, include_cells=False)
        assert compact == [{k: v for k, v in row.items() if k not in {"cells", "calculated_variables"}}
                           for row in expected]
        blocked([*requests, failing], "failed driver", workers=workers)
        assert model.run_batch(requests, workers=workers, stats=stats) == expected
        assert stats["formula_reuses"] == 2
        if workers == 1 and model.OPTIMIZATION["compact_formula_families"]:
            cache = model._checked_families.cache_info()
            assert cache.misses == 1 and cache.hits == 6
            assert model.run_batch(requests[:1], stats=stats) == expected[:1]
            assert stats["formula_reuses"] == 0 and stats["request_reuses"] == 0
        for field, value, error in (("values", [6], "no verified formula"),
                                    ("axes", [{"keys": [2]}], "axes or key"),
                                    ("input_sha256", "other", "bound to another request")):
            altered = deepcopy(requests)
            altered[-1]["external_data"]["rates"][field] = value
            blocked(altered, error, workers=workers)
    for workers in (0, True, -1, 2.0):
        blocked([], "positive integer", workers=workers)
    blocked([requests[0], requests[0]], "duplicate batch", workers=2)
    for filename in ("formula_families.py", "formula_families_v0001.py", "pricing.py"):
        path = Path(filename)
        original = path.read_bytes()
        path.write_text("# modified", encoding="utf-8")
        blocked(requests, "bundle asset changed", workers=1)
        blocked(requests, "bundle asset changed", workers=2)
        path.write_bytes(original)


def _check_directional():
    sys.path.insert(0, str(Path.cwd()))
    import model
    import modular_runtime as runtime

    first, second, third, fourth, fifth, failing = json.loads(Path("requests.json").read_bytes())
    requests = [first, fourth, third, fifth, second, {**first, "case_id": "different-id"}]
    expected = [dict(case_id=row["case_id"], **model.run_model(row["inputs"], row["external_data"]))
                for row in requests]
    assert [r["cells"]["main!B2"] for r in expected] == [1, 1, 2, 2, 2, 1]
    assert [r["cells"]["main!B3"] for r in expected] == [10, 10, 10, 20, 10, 10]
    assert [r["cells"]["main!B5"] for r in expected] == [7] * len(requests)
    assert [r["branch_hits"]["premium"] for r in expected] == [1, 1, 2, 2, 2, 1]
    assert [r["branch_hits"]["scenario"] for r in expected] == [1, 2, 2, 2, 1, 1]

    for workers, pt, st in ((1, 2, 3), (2, 2, 1)):
        stats = {}
        options = {"workers": workers, "cache_bytes": 32768, "stats": stats}
        assert model.run_batch(requests, **options) == expected
        assert stats["formula_reuses_by_axes"] == {"PT": pt, "ST": st}
        assert stats["request_reuses"] == 1 and 0 < stats["formula_cache_peak_bytes"] <= 32768
        assert (stats["rounds"], stats["index_reads"], stats["lookup_reuses"], stats["interval_updates"]) == (3, 2, 3, 2)
        assert model.run_batch(requests[:1], **options) == expected[:1]
        assert stats["formula_reuses_by_axes"] == {}
        for invalid in ([*requests, failing], [*requests, first]):
            try:
                model.run_batch(invalid, **options)
            except runtime.CalculationBlocked:
                pass
            else:
                raise AssertionError("invalid request was accepted")
            assert model.run_batch(requests, **options) == expected
        assert model.run_batch(requests, **{**options, "cache_bytes": 0}) == expected
        assert stats["formula_reuses_by_axes"] == {} and stats["formula_cache_peak_bytes"] == 0
        assert (stats["rounds"], stats["index_reads"], stats["lookup_reuses"], stats["interval_updates"]) == (5, 5, 0, 0)


def test_directional_cache_in_verified_generated_workers(tmp_path):
    requests = _write_standalone(tmp_path, True, directional=True)
    (tmp_path / "requests.json").write_text(json.dumps(requests), encoding="utf-8")
    subprocess.run([sys.executable, "-B", "-E", "-s", "-S", str(Path(__file__).resolve()), "directional"],
                   cwd=tmp_path, check=True, timeout=60)


def test_spawned_batches_revalidate_inputs_and_keep_branch_evidence(tmp_path):
    _exercise_spawn(tmp_path, False)


def test_compact_spawned_batches_keep_per_request_branches_and_validate_shared_files(tmp_path):
    _exercise_spawn(tmp_path, True)


def _exercise_spawn(tmp_path, compact):
    requests = _write_standalone(tmp_path, compact)
    (tmp_path / "requests.json").write_text(json.dumps(requests), encoding="utf-8")
    subprocess.run([sys.executable, "-B", "-E", "-s", "-S", str(Path(__file__).resolve())],
                   cwd=tmp_path, check=True, timeout=60)


def _write_standalone(tmp_path, compact, *, directional=False):
    from excel_to_act.steps.conversion_workflow import hash_file
    from excel_to_act.steps.step4.modular_bundle import (
        _adapter_source, _canonical_hash, _model_source, _runtime_source, _write_programs,
    )

    source = "a" * 64
    policy = {"source_sha256": source, "version": "v1"}
    axes = [{"keys": [1]}]
    raw = [{"variable_id": name, "address": f"main!A{i}", "indices": []}
           for i, name in enumerate(("choice", "base", "other"), 1)]
    outputs = ["answer"] + (["rate_row", "premium", "scenario", "quoted_rate"] if directional else [])
    cells = [{"address": f"main!B{i}", "variable_id": name, "indices": []}
             for i, name in enumerate(outputs, 1)]
    contract = {
        "source_sha256": source, "interface_sha256": "i" * 64, "fixed_trace_source_values": {},
        "support_domain": {"external_policy": {"rates": policy}},
        "external_specs": {"rates": {"shape": [1], "axes": axes, "value_type": "number",
                                     "allowed_range": {"status": "unbounded"}}},
        "outputs": {"properties": {}}, "output_provenance": {},
        "mutable": {"Choice": {"variable_id": "choice", "shape": [], "axes": [], "value_type": "integer",
                               "required": False, "default_policy": {"status": "saved"},
                               "allowed_range": {"status": "enum", "values": [1, 2, 3]}, "bindings": raw[:1]}},
        "verified_cases": [],
    }
    layout = {"source_sha256": source, "variable_contract": contract, "branch_catalog": {},
              "target_bindings": {"Answer": "answer"}, "named_bindings": {}, "formula_cells": cells,
              "scenario_guard": {"source_values": {}, "scenario_ids": []}, "raw_bindings": raw,
              "external_bindings": [{"variable_id": "rates", "indices": [[0]]}],
              "metadata_seed_bindings": [], "variable_shapes": {
                  **dict.fromkeys(outputs, []), "choice": [], "base": [], "other": [], "rates": [1]}}
    functions = {"answer": """def answer(values, refs):
    return runtime.reference_value(runtime.excel_if(lambda: runtime.logical_reference(values[refs[0]], (0,), ()), lambda: runtime.lookup_name(values, 'factor'), lambda: runtime.unary('-', lambda: runtime.lookup_name(values, 'factor')), hits=values.get('__branches__'), site='sign'))
"""}
    driver = """import modular_runtime as runtime
def run_pricing(values, functions):
    values['answer'] = functions['answer'](values, ['rates'])
    return values
"""
    if directional:
        functions.pop("answer")
        functions["premium"] = """def premium(values, refs):
    return runtime.reference_value(runtime.excel_round(lambda: runtime.excel_if(lambda: runtime.binary('=', lambda: runtime.logical_reference(values[refs[0]], (), ()), lambda: 1), lambda: runtime.lookup_name(values, 'factor'), lambda: runtime.lookup_name(values, 'factor'), hits=values.get('__branches__'), site='premium'), lambda: 2, metrics=values.get('__operator_counts__')))
"""
        functions["scenario"] = """def scenario(values, refs):
    return runtime.reference_value(runtime.excel_if(lambda: runtime.logical_reference(values[refs[0]], (0,), ()), lambda: runtime.literal(1), lambda: runtime.literal(2), hits=values.get('__branches__'), site='scenario'))
"""
        driver = """import modular_runtime as runtime
def run_pricing(values, functions):
    values['rate_row'] = min(values['choice'], 2)
    values['quoted_rate'] = runtime.formula_result(runtime.index(
        lambda: runtime.mapped_worksheet_reference(values, 'main!1:4', (2, 1), 'quoted_rate'),
        lambda: values['rate_row']))
    values['premium'] = functions['premium'](values, ['rate_row'])
    values['scenario'] = functions['scenario'](values, ['rates'])
    values['answer'] = values['premium'] * values['scenario']
    return values
"""
    source_values = {"main!A1": 1, "main!A2": 10, "main!A3": 20}
    if directional:
        source_values.update({"main!D1": 7, "main!D2": 7})
    files = {"source_values.json": json.dumps(source_values),
             "input_adapter.py": _adapter_source(), "modular_runtime.py": _runtime_source()}
    modules = [("", functions, driver)]
    requests = []
    for i, (choice, rate) in enumerate(((1, 9), (2, 9), (2, 0), (1, 0), (3, 0), (3, 1)), 1):
        variant = f"v{i:04d}"
        inputs = {"Choice": {"axes": [], "values": choice}}
        data = {"rates": {**policy, "axes": axes, "values": [rate], "input_sha256": _canonical_hash(inputs)}}
        requests.append({"case_id": variant, "inputs": inputs, "external_data": data})
        metadata = {"source_sha256": source, "driver_sha256": "d" * 64, "trace_sha256": str(i) * 64,
                    "named_bindings": {"factor": {"kind": "variable", "variable_id": "other" if choice == 3 else "base"}},
                    "source_literals": {}, "extra_variable_shapes": {}, "formula_cells": cells}
        if directional:
            metadata["worksheet_bindings"] = {"main": {"cells": {
                "1:4": ("literal", "main!D1", ()), "2:4": ("literal", "main!D2", ()),
            }}}
        contract["verified_cases"].append({
            "input_sha256": _canonical_hash(inputs), "dependency_sha256": _canonical_hash(data),
            "variant_id": variant, "variant_metadata_sha256": _canonical_hash(metadata),
            "driver_sha256": metadata["driver_sha256"], "trace_sha256": metadata["trace_sha256"],
        })
        files[f"variant_{variant}.json"] = json.dumps(metadata)
        modules.append(("_" + variant, functions, driver if i < 6 else driver.replace(
            "return values", "raise runtime.CalculationBlocked('failed driver')")))
    files["input_layout.json"] = json.dumps(layout)
    optimization = {
        "reuse_batch_assets": True, "deduplicate_modules": True, "index_stable_lookups": True,
        "reuse_shared_formulas": True, "reuse_identical_requests": True, "reuse_axes": {"answer": "T"},
        "compact_formula_families": compact, "share_identical_modules": compact,
    }
    if directional:
        optimization["reuse_axes"] = {"premium": "PT", "scenario": "ST"}
        optimization["reuse_groups"] = {f"v{i:04d}": {"premium": "P", "scenario": "S"} for i in range(1, 7)}
    aliases, stats = _write_programs(tmp_path, modules, optimization)
    assert stats["unique_formula_modules"] == (1 if compact else 7)
    assert stats["unique_pricing_modules"] == (2 if compact else 7)
    files["model.py"] = _model_source([], _canonical_hash({}), _canonical_hash([]), _canonical_hash(contract),
                                     optimization, aliases)
    for filename, payload in files.items():
        (tmp_path / filename).write_bytes(payload.encode())
    (tmp_path / "model_manifest.json").write_text(json.dumps({
        "source_sha256": source, "variable_input_contract_sha256": _canonical_hash(contract),
        "files": {path.name: hash_file(path) for path in tmp_path.iterdir()},
    }), encoding="utf-8")
    return requests


if __name__ == "__main__":
    _check_directional() if sys.argv[1:] == ["directional"] else _check_standalone()
