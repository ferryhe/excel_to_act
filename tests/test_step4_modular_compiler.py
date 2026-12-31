from __future__ import annotations

from datetime import date, datetime
from hashlib import sha256
import json
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

from excel_to_act.schemas.step3_ontology import Formula
from excel_to_act.steps.step3.calculation import CalculationBlocked, FormulaEvaluator, _parse_reference
from excel_to_act.steps.step3.operators import formula_program, lower_program
from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step4.execution_plan import optimize_families
from excel_to_act.steps.step4.modular_bundle import _named_bindings, _raw_literal
from excel_to_act.steps.step4.modular_compiler import (
    SourceCell,
    _build_execution_schedule,
    build_source_cell_index,
    compile_formula_function,
    compile_mapped_families,
    lower_mapped_reference,
    render_grouped_driver,
    render_trace_driver,
    validate_family_coverage,
)


def _reference(address: str) -> str:
    if address == "Main!A1":
        return "runtime.logical_reference(values['policy.issue_age'], (), ())"
    if address == "Main!B1":
        return "runtime.logical_reference(values['policy.year_keys'], (0,), ())"
    if address == "Main!B1:B2":
        return "runtime.logical_reference(values['policy.year_keys'], (0,), (2,))"
    if address == "Main!C1":
        return "runtime.logical_reference(values['policy.premium'], (), ())"
    raise AssertionError(f"unexpected source reference {address}")


def _name(name: str) -> str:
    raise CalculationBlocked(f"unmapped name: {name}")


def _compile(formula: str | tuple, *, resolver=_reference, names=_name, indices=()) -> str:
    return compile_formula_function(
        "source_equation", formula, "Main", "Main!D1",
        lambda ref, sheet, owner: resolver(ref.address),
        lambda name, sheet, owner: names(name),
        index_parameters=indices,
    )


def _execute(source: str, values: dict[str, object]) -> object:
    namespace = {"runtime": runtime}
    exec(compile(source, "formula_families.py", "exec"), namespace)
    return namespace["source_equation"](values)


def test_direct_family_function_uses_logical_values_and_python_literals() -> None:
    source = _compile("=IF(A1>0,SUM(B1:B2)*2,IFERROR(C1/0,0))")

    assert "Main!" not in source
    assert "A1" not in source
    assert "env.get" not in source
    assert _execute(source, {"policy.issue_age": 1, "policy.year_keys": [2, 3],
                             "policy.premium": 9}) == 10
    assert _execute(source, {"policy.issue_age": 0, "policy.year_keys": [2, 3],
                             "policy.premium": 9}) == 0


def test_offset_output_preserves_multi_cell_reference_values() -> None:
    source = _compile("=OFFSET(B1:B2,0,0)")
    assert _execute(source, {"policy.year_keys": [2, 3]}) == [2, 3]


def test_false_and_blank_operands_emit_valid_python_and_if_is_lazy() -> None:
    source = compile_formula_function(
        "source_equation", "=IF(FALSE,1/0,\"\")", "Main", "Main!D1",
        lambda ref, sheet, owner: "None",
        lambda name, sheet, owner: "None",
    )

    assert "False" in source and "None" not in source
    assert _execute(source, {}) == ""

    ifna = _compile("=_xlfn.IFNA(1,2)")
    assert _execute(ifna, {}) == 1


def test_logical_indirect_preserves_named_cell_reference() -> None:
    indirect = ("call", "INDIRECT", [("literal", "NamedRate")])
    comparison = ("binary", ">", ("reference", _parse_reference("Main!A1", "")), ("literal", 2))
    source = _compile(("call", "OR", [indirect, comparison]))
    values = {"policy.issue_age": 2, "rate": "TRUE",
              "__names__": {"namedrate": {"kind": "variable", "variable_id": "rate"}}}
    assert _execute(source, values) is False


def test_logical_if_preserves_the_selected_reference_and_keeps_other_arm_lazy() -> None:
    condition = ("binary", ">", ("reference", _parse_reference("Main!A1", "")), ("literal", 0))
    selection = ("call", "IF", [condition, ("name", "NamedFlag"), ("literal", "TRUE")])
    source = _compile(("call", "OR", [selection, ("literal", False)]), names=lambda _: "values['flag']")
    assert _execute(source, {"policy.issue_age": 1, "flag": "TRUE"}) is False
    assert _execute(source, {"policy.issue_age": 0}) is True


@pytest.mark.parametrize("value", [date(2024, 2, 7), datetime(2024, 2, 7)])
def test_logical_date_reference_matches_source_evaluator(tmp_path, value) -> None:
    formula = "=IFERROR(OR(A1),2)"
    book = Workbook()
    book.active.title = "Main"
    book.active.append([value, formula])
    path = tmp_path / "dates.xlsx"
    book.save(path)
    evaluator = FormulaEvaluator(path)
    try:
        assert evaluator.evaluate_cell("Main", 1, 2) is True
    finally:
        evaluator.close()
    assert _execute(_compile(formula), {"policy.issue_age": _raw_literal(value, "d")}) is True


@pytest.mark.parametrize("handler", ["IFERROR", "IFNA"])
def test_compiled_error_handler_checks_single_cell_offset(handler) -> None:
    cell = ("reference", _parse_reference("Main!B1", ""))
    offset = ("call", "OFFSET", [cell, ("literal", 0), ("literal", 0)])
    handled = ("call", handler, [offset, ("literal", 2)], "site")
    source = _compile(("call", "SUM", [handled]))
    for first, result, mask in [(3, 3, 1), (runtime.ExcelError("#N/A"), 2, 2)]:
        hits = {}
        assert _execute(source, {"policy.year_keys": [first, 7], "__branches__": hits}) == result
        assert hits == {"site": mask}
    assert _execute(_compile(handled), {"policy.year_keys": [3, 7]}) == 3


def test_dynamic_reference_is_lazy_but_active_unmapped_name_blocks() -> None:
    source = compile_formula_function(
        "source_equation", '=IF(FALSE,INDIRECT("Missing"),7)', "Main", "Main!D1",
        lambda ref, sheet, owner: "None",
        lambda name, sheet, owner: "None",
    )
    assert _execute(source, {}) == 7

    active = compile_formula_function(
        "source_equation", '=IFERROR(INDIRECT("Missing"),3)', "Main", "Main!D1",
        lambda ref, sheet, owner: "None",
        lambda name, sheet, owner: "None",
    )
    with pytest.raises(runtime.CalculationBlocked, match="not mapped"):
        _execute(active, {})


def test_formula_result_scalarizes_cell_references_and_preserves_range_values() -> None:
    scalar = _compile("=IF(TRUE,A1,0)")
    assert _execute(scalar, {"policy.issue_age": 10}) == 10

    vector = _compile("=IF(TRUE,B1:B2,0)")
    assert _execute(vector, {"policy.year_keys": [10, 20]}) == [10, 20]


def test_compiled_ifna_checks_the_error_in_a_scalar_reference() -> None:
    source = _compile("=_xlfn.IFNA(A1,4)")
    assert _execute(source, {"policy.issue_age": {"excel_error": "#N/A"}}) == 4
    assert _execute(source, {"policy.issue_age": {"excel_error": "#DIV/0!"}}) == runtime.ExcelError("#DIV/0!")


def test_transpose_coerces_only_blank_referenced_cells_to_zero() -> None:
    source_values = [None, "nonblank", 4.5, {"excel_error": "#N/A"}]
    source_range = runtime.logical_reference(source_values, (0,), (4,), source_shape=(1, 4))

    result = runtime.transpose(lambda: source_range)

    assert result[:3] == [[0], ["nonblank"], [4.5]]
    assert isinstance(result[3][0], runtime.ExcelError)
    assert result[3][0].code == "#N/A"
    assert source_values[0] is None

    table_view = runtime.table_view([[None, "nonblank"], [4.5, {"excel_error": "#N/A"}]])
    table_result = runtime.transpose(lambda: table_view)
    assert table_result == [[0, 4.5], ["nonblank", runtime.ExcelError("#N/A")]]
    assert table_view.rows[0][0] is None
    assert runtime.transpose(lambda: [None, "nonblank"]) == [[None, "nonblank"]]


def test_column_overlay_vlookup_forces_only_key_and_selected_return_column() -> None:
    forced: list[str] = []
    table = runtime.ColumnOverlayTable(
        row_count=3, column_count=4,
        columns={
            1: [1, 2, 3],
            2: lambda: [None, 0.4, 0.5],
            4: lambda: (forced.append("inactive") or [10, 20, 30]),
        },
    )

    assert runtime.vlookup(lambda: 2, lambda: table, lambda: 2, lambda: False) == 0.4
    assert runtime.vlookup(lambda: 1, lambda: table, lambda: 2, lambda: False) == 0
    assert forced == []
    with pytest.raises(runtime.CalculationBlocked, match="column 3 is unavailable"):
        runtime.vlookup(lambda: 2, lambda: table, lambda: 3, lambda: False)
    assert forced == []
    assert runtime.vlookup(lambda: 9, lambda: table, lambda: 3, lambda: False).code == "#N/A"
    assert forced == []
    with pytest.raises(runtime.CalculationBlocked, match="column 3 is unavailable"):
        runtime.excel_iferror(
            lambda: runtime.vlookup(lambda: 2, lambda: table, lambda: 3, lambda: False),
            lambda: 99,
        )
    assert isinstance(runtime.vlookup(lambda: 0, lambda: table, lambda: 2), runtime.ExcelError)

    mixed_header = runtime.ColumnOverlayTable(
        row_count=3, column_count=2, columns={1: ["ppp", 1, 2], 2: [10, 20, 30]})
    assert runtime.vlookup(lambda: 0, lambda: mixed_header, lambda: 2).code == "#N/A"


def test_column_overlay_vlookup_reads_only_the_selected_return_row() -> None:
    values = {
        "__source_values__": {
            "amr_table!a7": 1,
            "amr_table!a8": 2,
        },
        "test.array_wrapper": [runtime.LogicalReference([10, 20], (1,), ())],
        "__names__": {
            "amr_table": {
                "kind": "table",
                "row_count": 2,
                "column_count": 2,
                "columns": {
                    "1": [
                        {"address": "amr_table!a7"},
                        {"address": "amr_table!a8"},
                    ],
                    "2": [
                        {"missing_address": "amr_table!b6"},
                        {"variable_id": "test.array_wrapper", "indices": [0]},
                    ],
                },
            },
        },
    }
    table = runtime.lookup_name(values, "AMR_Table")

    # B6 is absent from the approved inputs, but key 2 selects B7 and must not
    # force that unrelated header cell.
    assert runtime.vlookup(lambda: 2, lambda: table, lambda: 2, lambda: False) == 20
    values["test.array_wrapper"][0] = 42
    assert runtime.vlookup(lambda: 2, lambda: table, lambda: 2, lambda: False) == 42

    # If the lookup actually selects the absent cell, preserve the explicit
    # source-missing blocker instead of substituting a header or blank.
    with pytest.raises(runtime.CalculationBlocked, match="amr_table!b6"):
        runtime.vlookup(lambda: 1, lambda: table, lambda: 2, lambda: False)


def test_match_and_vlookup_propagate_excel_errors_from_mode_arguments() -> None:
    missing = runtime.ExcelError("#N/A")
    table = runtime.TableView(((1, 10), (2, 20)))

    assert runtime.match(lambda: 1, lambda: [1, 2], lambda: missing).code == "#N/A"
    assert runtime.vlookup(lambda: 1, lambda: table, lambda: missing).code == "#N/A"
    assert runtime.vlookup(lambda: 1, lambda: table, lambda: 2, lambda: missing).code == "#N/A"


def test_unsupported_external_reference_is_deferred_to_the_selected_branch() -> None:
    external = "'[External.xlsx]Sheet1'!A1"
    inactive = _compile(f"=IF(FALSE,{external},7)")
    assert _execute(inactive, {}) == 7

    active = _compile(f"=IF(TRUE,{external},7)")
    with pytest.raises(runtime.CalculationBlocked, match="not mapped"):
        _execute(active, {})

    wrapped = _compile(f"=IFERROR({external},3)")
    with pytest.raises(runtime.CalculationBlocked, match="not mapped"):
        _execute(wrapped, {})


def test_unbound_formula_name_is_deferred_to_the_selected_branch() -> None:
    inactive = _compile("=IF(FALSE,AnnuityPaymentFix,7)")
    assert _execute(inactive, {}) == 7

    active = _compile("=IF(TRUE,AnnuityPaymentFix,7)")
    with pytest.raises(runtime.CalculationBlocked, match="not mapped"):
        _execute(active, {})

    wrapped = _compile("=IFERROR(AnnuityPaymentFix,3)")
    with pytest.raises(runtime.CalculationBlocked, match="not mapped"):
        _execute(wrapped, {})


def test_offset_range_uses_logical_vector_and_active_unsupported_function_blocks() -> None:
    source = compile_formula_function(
        "source_equation", "=SUM(A1:OFFSET(A1,2,0))", "Main", "Main!D1",
        lambda ref, sheet, owner: "runtime.logical_reference(values['policy.year_keys'], (0,), ())",
        lambda name, sheet, owner: "None",
    )
    namespace = {"runtime": runtime}
    exec(compile(source, "formula_families.py", "exec"), namespace)
    assert namespace["source_equation"]({"policy.year_keys": [10, 20, 30, 40]}) == 60

    with pytest.raises(CalculationBlocked, match="not supported"):
        compile_formula_function(
            "source_equation", "=INDIRECT(A1)&NOW()", "Main", "Main!D1",
            lambda ref, sheet, owner: "None",
            lambda name, sheet, owner: "None",
        )


def test_formula_compiler_rejects_unmapped_and_bad_names() -> None:
    with pytest.raises(CalculationBlocked, match="not supported"):
        _compile("=NOW()")
    with pytest.raises(ValueError, match="function name"):
        compile_formula_function(
            "bad-name", "=1", "Main", "Main!D1",
            lambda ref, sheet, owner: "None", lambda name, sheet, owner: "None")


def _seed_overlap_plan(formula_owner: str, *, owner_depends_on_seed: bool) -> dict[str, object]:
    seed = {
        "variable_id": "input.seed", "role": "raw", "kind": "scalar", "shape": [],
        "axes": [], "dependencies": [], "source_extents": [{
            "ref": "Main!A1", "role": "raw_seed",
            "coordinate_mapping": {"kind": "scalar", "axes": []},
        }],
    }
    series = {
        "variable_id": "model.series", "role": "derived", "kind": "projection_series",
        "shape": [2], "axes": [{"name": "step"}],
        "dependencies": ([{"variable_id": "input.seed"}, {"variable_id": "model.series", "lag": 1}]
                         if owner_depends_on_seed else []),
        "initial_condition": {"seed_ref": "Main!A1", "logical_index": 0},
        "source_extents": [{
            "ref": "Main!A2", "role": "formula_output",
            "coordinate_mapping": {"kind": "projection_series", "axes": [
                {"axis": "step", "dimension": 0, "source_coordinate": "row",
                 "origin": 1, "index_origin": 0}], "fixed_axes": []},
        }],
    }
    if formula_owner == "model.series":
        output = series
        formula_address = "Main!A2"
    else:
        output = {
            "variable_id": formula_owner, "role": "derived", "kind": "scalar", "shape": [],
            "axes": [], "dependencies": [], "source_extents": [{
                "ref": "Main!B1", "role": "formula_output",
                "coordinate_mapping": {"kind": "scalar", "axes": []},
            }],
        }
        formula_address = "Main!B1"
    return {
        "variables": [seed, series] if output is series else [seed, series, output],
        "equation_families": [{"family_id": "eq.seed_test", "function_name": "calculate_seed_test"}],
        "source_mappings": [{"source_family_id": "seed-test", "equation_family_id": "eq.seed_test",
                             "variable_id": formula_owner, "source_members": [formula_address]}],
        "array_mappings": [],
    }


@pytest.mark.parametrize(
    ("formula_owner", "owner_depends_on_seed"),
    [("model.series", True), ("loading.amount", False)],
)
def test_declared_initial_condition_owns_overlapping_raw_seed_reference(
    formula_owner: str, owner_depends_on_seed: bool,
) -> None:
    plan = _seed_overlap_plan(formula_owner, owner_depends_on_seed=owner_depends_on_seed)
    formula_address = "Main!A2" if formula_owner == "model.series" else "Main!B1"
    seed_cells = build_source_cell_index(plan)[("main", 1, 1)]
    assert {(cell.variable_id, cell.role) for cell in seed_cells} == {
        ("input.seed", "raw_seed"), ("model.series", "initial_condition")}
    trace = {
        "cells": [{"address": formula_address, "formula": "=A1+1", "role": "calculated_formula"}],
        "edges": [{"consumer": formula_address, "prerequisite": "Main!A1",
                   "relationship": "cell_reference"}],
        "names": [],
    }

    compiled = compile_mapped_families(
        plan, trace, lambda name, sheet, owner: (_ for _ in ()).throw(CalculationBlocked(f"unmapped {name}")))

    assert compiled["source_family_bindings"]["seed-test"] == ["model.series"]
    assert "runtime.unsupported_reference" not in compiled["functions"]["calculate_seed_test"]


def test_sparse_formula_extent_does_not_shadow_raw_source_gap() -> None:
    row_axis = [{"axis": "row", "dimension": 0, "source_coordinate": "row",
                 "origin": 1, "index_origin": 0}]
    plan = {
        "variables": [
            {"variable_id": "raw.bridge", "role": "raw", "shape": [3], "axes": [{"name": "row"}],
             "dependencies": [], "source_extents": [{"ref": "Main!A1:A3", "role": "raw_source_bridge",
                 "coordinate_mapping": {"kind": "row_ordinal", "axes": row_axis}}]},
            {"variable_id": "derived.sparse", "role": "derived", "shape": [3],
             "axes": [{"name": "row"}], "dependencies": [], "source_extents": [{
                 "ref": "Main!A1:A3", "role": "formula_output",
                 "coordinate_mapping": {"kind": "row_ordinal", "axes": row_axis}}]},
            {"variable_id": "model.result", "role": "derived", "shape": [], "axes": [],
             "dependencies": [{"variable_id": "derived.sparse"}, {"variable_id": "raw.bridge"}],
             "source_extents": [{"ref": "Main!B1", "role": "formula_output",
                 "coordinate_mapping": {"kind": "scalar", "axes": []}}]},
        ],
        "equation_families": [
            {"family_id": "eq.sparse", "function_name": "calculate_sparse"},
            {"family_id": "eq.result", "function_name": "calculate_result"},
        ],
        "source_mappings": [
            {"source_family_id": "sparse-family", "equation_family_id": "eq.sparse",
             "variable_id": "derived.sparse", "source_members": ["Main!A1", "Main!A3"]},
            {"source_family_id": "result-family", "equation_family_id": "eq.result",
             "variable_id": "model.result", "source_members": ["Main!B1"]},
        ],
        "array_mappings": [],
    }
    trace = {
        "cells": [
            {"address": "Main!A1", "formula": "=10", "role": "calculated_formula"},
            {"address": "Main!A3", "formula": "=30", "role": "calculated_formula"},
            {"address": "Main!B1", "formula": "=A2+1", "role": "calculated_formula"},
        ],
        "edges": [{"consumer": "Main!B1", "prerequisite": "Main!A2",
                   "relationship": "cell_reference"}],
        "names": [],
    }

    source_index = build_source_cell_index(plan)
    assert [(cell.variable_id, cell.role) for cell in source_index[("main", 2, 1)]] == [
        ("raw.bridge", "raw_source_bridge")]
    compiled = compile_mapped_families(plan, trace,
                                       lambda name, sheet, owner: (_ for _ in ()).throw(CalculationBlocked(name)))

    assert compiled["source_family_bindings"]["result-family"] == ["raw.bridge"]


def _unsupported_preflight_plan(formula: str, origin="Main!B1") -> tuple[dict[str, object], dict[str, object]]:
    plan = {
        "variables": [{"variable_id": "model.output", "role": "derived", "shape": [],
                       "axes": [], "dependencies": [], "source_extents": [{
                           "ref": origin, "role": "formula_output",
                           "coordinate_mapping": {"kind": "scalar", "axes": []},
                       }]}],
        "equation_families": [{"family_id": "eq.preflight", "function_name": "calculate_preflight"}],
        "source_mappings": [{"source_family_id": "preflight", "equation_family_id": "eq.preflight",
                             "variable_id": "model.output", "source_members": [origin]}],
        "array_mappings": [],
    }
    trace = {"cells": [{"address": origin, "formula": formula,
                        "role": "calculated_formula"}], "edges": [], "names": []}
    return plan, trace


def _offset_input(variable_id, ref, dimensions):
    reference = _parse_reference(ref, "Main")
    axes = [{"axis": axis, "dimension": index, "source_coordinate": axis, "index_origin": 0,
             "origin": reference.min_row if axis == "row" else reference.min_col}
            for index, axis in enumerate(dimensions)]
    shape = [reference.max_row - reference.min_row + 1 if axis == "row"
             else reference.max_col - reference.min_col + 1 for axis in dimensions]
    return {"variable_id": variable_id, "role": "raw", "shape": shape,
            "axes": [{"name": axis} for axis in dimensions], "source_extents": [{
                "ref": ref, "role": "raw_input",
                "coordinate_mapping": {"kind": "row_ordinal" if dimensions else "scalar", "axes": axes},
            }]}


def test_exact_vlookup_maps_and_schedules_a_single_cell_table():
    formula = '=VLOOKUP("s",E3:E3,1,FALSE)'
    plan, trace = _unsupported_preflight_plan(formula)
    plan["execution_plan"] = {"passes": [{"pass_id": "answer", "source_family_ids": ["preflight"]}]}
    plan["variables"][0]["equation_segments"] = [{"segment_id": "answer", "source_family_ids": ["preflight"],
                                                  "execution": "scalar"}]
    plan["variables"].append(_offset_input("raw.key", "Main!E3", ()))
    trace["edges"] = [{"consumer": "Main!B1", "prerequisite": "Main!E3", "relationship": "lookup_table"}]
    trace["lookups"] = [{"formula_cell": "Main!B1", "function": "VLOOKUP", "table_range": "Main!E3",
                         "lookup_column": 1, "return_column": 1, "matched_row": 3}]

    compiled = compile_mapped_families(plan, trace, lambda *_: pytest.fail("unexpected named reference"))
    assert _run_offset_family(compiled, {"raw.key": "S"}) == "S"
    assert _run_offset_family(compiled, {"raw.key": "ſ"}).code == "#N/A"


def _run_mapped_offset(formula, values, variables, literals=(), *, compact=False):
    plan, trace = _unsupported_preflight_plan(formula)
    plan["variables"].extend(variables)
    plan["adapter_source_literals"] = list(literals)
    programs = None
    if "__branches__" in values:
        origin = "Main!B1"
        program = Formula(family_id="preflight", origin=origin, fill=origin, expression=formula,
                          program=formula_program(formula, origin, projection=False)).program
        programs = {"main!B1": lower_program(program, 1, iter(("outer:if", "inner:iferror")))}
    compiled = compile_mapped_families(plan, trace, lambda *_: "None", programs)
    return _run_offset_family(compiled, values, compact=compact)


def _run_offset_family(compiled, values, *, compact=False):
    values = {**values, "__worksheet_bindings__": compiled["worksheet_bindings"]}
    source = compiled["functions"]["calculate_preflight"]
    refs = compiled["source_family_bindings"]["preflight"]
    if compact:
        function, _reader = runtime._bind_family(source.partition("(")[2])
    else:
        namespace = {"runtime": runtime}
        exec(source, namespace)
        function = namespace["calculate_preflight"]
    return function(values, refs)


@pytest.mark.parametrize("budget", [0, 8000])
def test_mapped_index_counts_consumed_ranges_and_keeps_scalar_reuse(monkeypatch, budget):
    source = {"main!D1": 5, "main!E1": 6, "main!D2": 6, "main!E2": 7}
    calls = []
    original = runtime.source_literal

    def read(values, address):
        calls.append(address)
        return original(values, address)

    monkeypatch.setattr(runtime, "source_literal", read)
    selector = _offset_input("selector", "Main!A1", ())
    for formula, expected, addresses, hits in (
        ("=SUM(INDEX(D1:E2,A1,0))", 11, ["main!D1", "main!E1"] * 2, 0),
        ("=SUM(INDEX(INDEX(D1:E2,0,0),A1,0))", 11, ["main!D1", "main!E1"] * 2, 0),
        ("=INDEX(D1:E2,A1,2)", 6, ["main!E1"] * (1 if budget else 2), int(bool(budget))),
    ):
        calls.clear()
        cache = runtime.FormulaReuse(budget)
        values = {"selector": 1, "__source_values__": source, "__operator_counts__": cache,
                  "__index_reuse__": (cache, "bound-source", source, {}, {}, set())}
        assert [_run_mapped_offset(formula, values, [selector], source) for _ in range(2)] == [expected, expected]
        assert calls == addresses and cache.index_reads == len(addresses)
        assert cache.lookup_reuses == cache.interval_updates == hits


def test_mapped_index_bulk_column_counts_only_values_consumed():
    reads = []

    class Rates(list):
        def __getitem__(self, key):
            reads.append(key)
            return super().__getitem__(key)

    cache = runtime.FormulaReuse(8000)
    rates = Rates([8, 9, 10])
    values = {"rate": rates, "__index_reuse__": (cache, "bound-source", {}, {}, {}, set()),
              "__operator_counts__": cache}
    variable = _offset_input("rate", "Main!D1:D3", ("row",))
    formula = "=SUM(INDEX(D1:D3,0))"

    assert _run_mapped_offset(formula, values, [variable]) == 27
    assert reads == [slice(0, 3)] and cache.index_reads == 3
    assert cache.lookup_reuses == cache.interval_updates == 0

    for formula, expected in (("=ROWS(INDEX(D1:D3,0))", 3), ("=IF(FALSE,SUM(INDEX(D1:D3,0)),18)", 18)):
        reads.clear()
        assert _run_mapped_offset(formula, values, [variable]) == expected
        assert not reads and cache.index_reads == 3

    pending_slot = 7
    rates[1:] = [runtime.PendingFormula(pending_slot), runtime.MissingSourceValue("main!D3")]
    reads.clear()
    with pytest.raises(runtime.FormulaRequired) as active:
        _run_mapped_offset("=SUM(INDEX(D1:D3,0))", values, [variable])
    assert active.value.args == (pending_slot,) and reads == [slice(0, 3)]
    assert cache.index_reads == 5


@pytest.mark.parametrize("budget", [0, 8192])
def test_derived_index_preserves_selected_addresses_and_reads(monkeypatch, budget):
    source = {"main!D1": 11, "main!D2": 22, "main!D3": 33}
    original = runtime.source_literal
    reads = []

    def read(values, address):
        reads.append(address)
        return original(values, address)

    monkeypatch.setattr(runtime, "source_literal", read)
    variables = [_offset_input("selector", "Main!A1", ())]
    for formula, expected, expected_reads, counters in (
        ("=INDEX(OFFSET(D1,A1-2,0,2,1),2)", [22, 33, 22], ["main!D2", "main!D3"], (2, 1, 2)),
        ("=INDEX(D1:OFFSET(D1,A1-1,0),A1)", [22, 33, 22], ["main!D2", "main!D3"], (2, 1, 2)),
        ("=SUM(INDEX(OFFSET(D1,A1-2,0,2,1),0))", [33, 55, 33],
         ["main!D1", "main!D2", "main!D2", "main!D3", "main!D1", "main!D2"], (6, 0, 0)),
    ):
        reads.clear()
        cache = runtime.FormulaReuse(budget)
        values = {"__operator_counts__": cache, "__source_values__": source,
                  "__index_reuse__": (cache, "v1", source, {}, {}, set())}
        actual = [_run_mapped_offset(formula, {**values, "selector": row}, variables, source) for row in (2, 3, 2)]
        assert actual == expected
        if not budget and len(expected_reads) == 2:
            expected_reads = [*expected_reads, "main!D2"]
            counters = (3, 0, 0)
        assert reads == expected_reads
        assert (cache.index_reads, cache.lookup_reuses, cache.interval_updates) == counters

    scalar = "=INDEX(OFFSET(D1,A1-2,0,2,1),2)"
    reads.clear()
    cache = runtime.FormulaReuse(budget)
    base = {"selector": 2, "__operator_counts__": cache}
    frozen = {**base, "__source_values__": source, "__index_reuse__": (cache, "v1", source, {}, {}, set())}
    assert _run_mapped_offset(scalar, frozen, variables, source) == 22
    changed = {**source, "main!D2": 27}
    override = {**base, "__source_values__": changed,
                "__index_reuse__": (cache, "v1", source, {}, {"main!D2": 27}, set())}
    assert _run_mapped_offset(scalar, override, variables, source) == 27
    assert _run_mapped_offset(scalar, frozen, variables, source) == 22
    new_version = {**base, "__source_values__": changed,
                   "__index_reuse__": (cache, "v2", changed, {}, {}, set())}
    assert _run_mapped_offset(scalar, new_version, variables, source) == 27
    assert reads == ["main!D2"] * (3 if budget else 4)
    assert cache.index_reads == len(reads) and cache.lookup_reuses == int(bool(budget))
    assert cache.interval_updates == (2 if budget else 0)
    reads.clear()
    with pytest.raises(runtime.CalculationBlocked, match=r"row 4, column 4"):
        _run_mapped_offset(scalar, {**frozen, "selector": 4}, variables, source)
    assert reads == []


def test_formal_header_index_counts_eager_reads_in_original_order(monkeypatch):
    source = {"main!D1": 11, "main!E1": 22, "main!F1": 33}
    original = runtime._binding_item
    reads = []

    def read(values, item, **kwargs):
        reads.append(item["address"])
        return original(values, item, **kwargs)

    monkeypatch.setattr(runtime, "_binding_item", read)

    def run(formula, table_kind, values):
        plan, trace = _unsupported_preflight_plan(formula)
        plan["variables"].append(_offset_input("selector", "Main!A1", ()))
        plan["reference_resolution"] = {"named_references": [
            {"name": "Rates", "source_ref": "Main!D1:F1", "table_binding": {"kind": table_kind}},
        ]}
        names = _named_bindings(plan, build_source_cell_index(plan), set(source))
        compiled = compile_mapped_families(plan, trace,
                                           lambda name, *_: f"runtime.lookup_name(values, {name.casefold()!r})",
                                           named_bindings=names)
        return _run_offset_family(compiled, {**values, "__names__": names})

    for table_kind, addresses in (("header_vector", list(source)), ("lookup_table", ["main!E1"])):
        reads.clear()
        cache = runtime.FormulaReuse(8000)
        values = {"selector": 2, "__source_values__": source, "__operator_counts__": cache}
        assert [run("=INDEX(Rates,1,A1)", table_kind, values) for _ in range(2)] == [22, 22]
        assert reads == addresses * 2 and cache.index_reads == len(reads)
        assert cache.lookup_reuses == 0

    reads.clear()
    cache = runtime.FormulaReuse(8000)
    values = {"selector": 0, "__source_values__": {}, "__operator_counts__": cache}
    assert run("=IF(A1=0,9,INDEX(Rates,1,A1))", "header_vector", values) == 9
    assert reads == [] and cache.index_reads == 0
    with pytest.raises(runtime.CalculationBlocked, match="main!D1"):
        run("=INDEX(Rates,1,A1)", "header_vector", {**values, "selector": 2})
    assert reads == ["main!D1"] and cache.index_reads == 1
    assert run("=SUM(Rates)", "header_vector", {**values, "__source_values__": source}) == 66
    assert cache.index_reads == 1


@pytest.mark.parametrize(("formula", "expected"), [
    ("=SUM(OFFSET(A1,-1,0,1,1))", "#REF!"),
    ("=IFERROR(SUM(OFFSET(A1,-1,0,1,1)),99)", 99),
    ("=SUM(OFFSET(A1,0,0,1,0))", "#REF!"),
    ("=SUM(OFFSET(A1,0,0,0,1))", "#REF!"),
    ("=SUM(OFFSET(A3,-2,0,1,1))", 10),
    ("=SUM(OFFSET(A3,-1,0,1,1))", 20),
    ("=SUM(OFFSET(A1,0,0,2,1))", 30),
    ("=SUM(A1:OFFSET(A1,-1,0))", "#REF!"),
    ("=SUM(A1:OFFSET(A1,1,0))", 30),
    ("=SUM(A3:OFFSET(A3,-2,0))", 60),
    ("=SUM(OFFSET(A1,0,-1,1,1))", "#REF!"),
    ("=SUM(OFFSET(A1,1048575,0,2,1))", "#REF!"),
    ("=SUM(OFFSET(A1,0,16383,1,2))", "#REF!"),
    ("=SUM(OFFSET(A1,#N/A,0,1,1))", "#N/A"),
    ("=IFNA(SUM(OFFSET(A1,#N/A,0,1,1)),77)", 77),
])
def test_offset_source_direct_and_mapped_parity(tmp_path, formula, expected):
    workbook = Workbook()
    workbook.active.title = "Main"
    for value in (10, 20, 30):
        workbook.active.append([value])
    workbook.active["B1"] = formula
    path = tmp_path / "offset.xlsx"
    workbook.save(path)
    evaluator = FormulaEvaluator(path)
    try:
        source = evaluator.evaluate_cell("Main", 1, 2)
    finally:
        evaluator.close()
    assert getattr(source, "code", source) == expected

    def resolve(address):
        row = _parse_reference(address, "Main").min_row
        return f"runtime.logical_reference(values['raw'], ({row - 1},), ())"

    values = {"raw": [10, 20, 30]}
    direct = _execute(_compile(formula, resolver=resolve), values)
    assert getattr(direct, "code", direct) == expected

    variables = [_offset_input("raw", "Main!A1:A3", ("row",))]
    for compact in (False, True):
        mapped = _run_mapped_offset(formula, values, variables, compact=compact)
        assert getattr(mapped, "code", mapped) == expected


@pytest.mark.parametrize("group", ["A", "B"])
def test_native_offset_fixture(group):
    directory = Path(__file__).parent / "fixtures" / "excel_parity"
    path = directory / f"{group}.xlsx"
    native = json.loads(path.with_suffix(".json").read_text(encoding="utf-8"))
    assert sha256(path.read_bytes()).hexdigest() == native["source_sha256"] == native["source_copy_sha256"]
    assert native["sheet"] == "Main" and native["calculation_state"] == 0
    assert native["automation_security"] == 3 and native["enable_events"] is False and native["open_update_links"] == 0
    inputs = [item["value2"] for item in native["inputs"]]
    assert inputs == ([True, "2", 3] if group == "A" else [10, 20, 30])
    assert [item["value2_type"] for item in native["inputs"]] == (
        ["Boolean", "String", "Double"] if group == "A" else ["Double"] * 3)
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        assert [workbook["Main"][f"A{row}"].value for row in range(1, 4)] == inputs
        assert len(native["rows"]) == (14 if group == "A" else 6)
        for item in native["rows"]:
            assert workbook["Main"][item["address"]].value == item["formula"]
    finally:
        workbook.close()
    evaluator = FormulaEvaluator(path)
    try:
        variables = [_offset_input("raw", "Main!A1:A3", ("row",))]
        offset_rows = [item for item in native["rows"] if "OFFSET" in item["formula"]]
        assert len(offset_rows) == (2 if group == "A" else 6)
        for item in offset_rows:
            expected = "#REF!" if item["excel_error_code"] == 2023 else item["value2"]
            source = evaluator.evaluate_cell("Main", int(item["address"][1:]), 4)
            generated = _run_mapped_offset(item["formula"], {"raw": inputs}, variables)
            assert getattr(source, "code", source) == getattr(generated, "code", generated) == expected
    finally:
        evaluator.close()


_NATIVE_AGGREGATE_BOOK = Path(__file__).parent / "fixtures" / "excel_parity" / "A.xlsx"
_NATIVE_AGGREGATE_ROWS = [
    item for item in json.loads(_NATIVE_AGGREGATE_BOOK.with_suffix(".json").read_text(encoding="utf-8"))["rows"]
    if "OFFSET" not in item["formula"]
]


@pytest.mark.parametrize("row", _NATIVE_AGGREGATE_ROWS, ids=lambda row: row["address"])
def test_native_aggregate_fixture(row):
    evaluator = FormulaEvaluator(_NATIVE_AGGREGATE_BOOK)
    try:
        source = evaluator.evaluate_cell("Main", int(row["address"][1:]), 4)
    finally:
        evaluator.close()
    variable = _offset_input("raw", "Main!A1:A3", ("row",))
    outcomes = [source] + [
        _run_mapped_offset(row["formula"], {"raw": [True, "2", 3]}, [variable], compact=compact)
        for compact in (False, True)
    ]
    assert len(_NATIVE_AGGREGATE_ROWS) == 12
    for value in outcomes:
        if row["value2_type"] == "Error":
            assert row["excel_error_code"] == 2007 and value.code == "#DIV/0!"
        else:
            assert row["value2_type"] == "Double" and type(value) in (int, float)
            assert value == row["value2"]


@pytest.fixture(scope="module")
def aggregate_controls(tmp_path_factory):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    for row in [(True, "4", 5, 7, 9), ("2", False), (3, 8), (None,), ("x",),
                ("#N/A",), ("#N/A",), ("#N/A",), (1, 10), (2, 20), (3, 30), ("NamedBool",)]:
        sheet.append(row)
    sheet["A7"].data_type = "s"
    for name, coordinates in {"NamedBool": "A1", "NamedText": "B1", "NamedRows": "A1:A3",
                              "NamedHeader": "C1:E1"}.items():
        book.defined_names.add(DefinedName(name, attr_text=f"Main!{coordinates}"))
    path = tmp_path_factory.mktemp("aggregate-controls") / "controls.xlsx"
    book.save(path)
    live = FormulaEvaluator(path)
    try:
        yield live
    finally:
        live.close()


@pytest.mark.parametrize(("formula", "expected"), [
    ('=SUM(TRUE,"x",3)', "#VALUE!"),
    ('=MIN(TRUE,"x",3)', "#VALUE!"),
    ('=SUM(" 2 ","50%","1,000",3)', 1005.5),
    ('=SUM(A6,"x")', "#VALUE!"),
    ('=SUM("#N/A",3)', "#VALUE!"),
    ('=SUM(4&"",3)', 7),
    ("=SUM(A2*1,3)", 5),
    ("=MIN(A2*1,3)", 2),
    ("=MAX(A2*1,1)", 2),
    ("=MIN(+A2,3)", 2),
    ("=SUM(+A2,3)", 5),
    ("=SUM(+A1,3)", 4),
    ('=SUM(+"2",3)', 5),
    ("=SUM(+TRUE,3)", 4),
    ("=SUM(+A5,3)", "#VALUE!"),
    ('=SUM("50%"*1,3)', 3.5),
    ("=SUM(A4,A5,A7,3)", 3),
    ("=SUM(A7:A8,3)", "#N/A"),
    ("=MAX(B1:B3)", 8),
    ("=SUM(NamedBool,NamedText,NamedRows,3)", 6),
    ("=SUM(OFFSET(A1,0,0),OFFSET(A2,0,0),3)", 3),
    ('=SUM(INDIRECT("A1"),INDIRECT("NamedBool"),3)', 3),
    ("=SUM(INDIRECT(A12),3)", 3),
    ("=SUM(INDIRECT(A6),3)", "#N/A"),
    ("=SUM(IF(TRUE,A1,1/0),3)", 3),
    ('=SUM(IF(TRUE,"2",1/0),3)', 5),
    ("=SUM(IFERROR(A1:A1,1/0),3)", 4),
    ("=SUM(IFERROR(1/0,A2),3)", 5),
    ("=SUM(_xlfn.IFNA(A8,A1),3)", 4),
    ("=SUM(_xlfn.IFNA(A2,1/0),3)", 5),
    ("=SUM(IFERROR(A1:A3,1/0),3)", 6),
    ("=MIN(TRANSPOSE(A1:A3),3)", 3),
    ("=SUM(TRANSPOSE(+A1),3)", 4),
    ("=SUM(TRANSPOSE(+A2),3)", 5),
    ('=_xlfn.IFNA(SUM("x"*A6,3),77)', "#VALUE!"),
    ('=_xlfn.IFNA(SUM(A6*"x",3),77)', 77),
    ('=_xlfn.IFNA(SUMPRODUCT("x"*A6,3),77)', "#VALUE!"),
    ('=_xlfn.IFNA(SUMPRODUCT(A6*"x",3),77)', 77),
    ("=SUM(IFERROR(TRANSPOSE(A6:A6),99),3)", 102),
    ("=SUM(_xlfn.IFNA(TRANSPOSE(A6:A6),A2),3)", 5),
    ("=SUM(IFERROR(TRANSPOSE(A1:A1),A6),3)", 4),
    ("=SUM(_xlfn.IFNA(TRANSPOSE(A2:A2),A6),3)", 5),
    ("=SUMPRODUCT(A1:A3,A1:C1)", "#VALUE!"),
    ("=SUMPRODUCT(A1:C1,A1:C1)", 25),
    ("=SUMPRODUCT(A3:A5,A3:A5)", 9),
    ("=SUMPRODUCT(A7:A8,A7:A8)", "#N/A"),
    ("=SUMPRODUCT(A6:A8,A1:C1)", "#N/A"),
    ("=SUMPRODUCT(A6:A8,1/0)", "#DIV/0!"),
    ("=SUMPRODUCT(TRANSPOSE(A1:A3),A1:C1)", 15),
    ("=SUMPRODUCT(NamedHeader,C1:E1)", 155),
    ("=SUMPRODUCT(NamedHeader,NamedRows)", "#VALUE!"),
    ("=SUMPRODUCT(NamedHeader,TRANSPOSE(NamedRows))", 27),
    ("=SUMPRODUCT(TRANSPOSE(NamedHeader),NamedRows)", 27),
    ("=SUMPRODUCT(IF(TRUE,A1:A3,B1:B3),A1:A3)", 9),
    ("=SUMPRODUCT(IFERROR(A1:A3,0),A1:A3)", 9),
    ("=SUMPRODUCT(_xlfn.IFNA(TRANSPOSE(A6:A6),99),3)", 297),
    ("=SUMPRODUCT(TRANSPOSE(+A1),3)", 0),
    ("=SUMPRODUCT(TRANSPOSE(+A2),3)", 0),
    ('=SUMPRODUCT(TRANSPOSE("50%"*1),3)', 1.5),
    ('=SUMPRODUCT(TRUE,"2",3)', 0),
    ("=SUMPRODUCT(+A2,3)", 0),
    ('=SUMPRODUCT(+"2",3)', 0),
    ("=SUMPRODUCT(+TRUE,3)", 0),
    ("=SUMPRODUCT(+A3,3)", 9),
    ("=SUMPRODUCT(+A5,3)", 0),
    ('=SUMPRODUCT(+"50%",3)', 0),
    ("=SUMPRODUCT(+OFFSET(A2,0,0),3)", 0),
    ("=SUMPRODUCT(-A2,3)", -6),
    ("=SUMPRODUCT(A2%,3)", 0.06),
    ('=SUMPRODUCT(-"50%",3)', -1.5),
    ("=SUMPRODUCT((+A2)*1,3)", 6),
    ("=SUMPRODUCT(+(A2*1),3)", 6),
    ('=SUMPRODUCT("50%"*1,3)', 1.5),
    ("=SUMPRODUCT(A2*1,3)", 6),
    ("=SUMPRODUCT(A6:A6*1,3)", "#N/A"),
    ("=PV(-1,0,-1000)", "#NUM!"),
    ("=PV(-1,-2,0)", "#DIV/0!"),
    ("=PV(-1,0.5,-1000)", "#DIV/0!"),
    ("=PV(0,360,-1000)", 360000),
    ("=PV(0.004,360,-1000)", pytest.approx(190597.67588816573)),
    ("=PV(#N/A,360,-1000)", "#N/A"),
    ("=_xlfn.IFNA(PV(-1,360,-1000),77)", "#DIV/0!"),
    ('=_xlfn.IFNA(PV(-1,"x",A6),77)', "#VALUE!"),
    ('=PV(-1,A6,"x")', "#N/A"),
    ('=PV(-1,"360",-1000)', "#DIV/0!"),
    ('=PV(" -1 ",360,"-1000")', "#DIV/0!"),
    ('=PV(-1,"",-1000)', "#VALUE!"),
    ("=PV(-1,A4,-1000)", "#NUM!"),
    ('=PV(-1,"50%",-1000)', "#DIV/0!"),
    ('=PV(0.004,"360",-1000)', pytest.approx(190597.67588816573)),
    ("=PV(-1,360,A7)", "#VALUE!"),
    ("=PV(-1,360,A6)", "#N/A"),
])
def test_aggregate_controls_with_mixed_mapped_origins(aggregate_controls, formula, expected):
    plan, trace = _unsupported_preflight_plan(formula, "Main!F1")
    plan["variables"].extend([
        _offset_input("raw_col", "Main!A3:A12", ("row",)),
        _offset_input("other_col", "Main!B1:B3", ("row",)),
        _offset_input("raw_row", "Main!C1:E1", ("column",)),
    ])
    plan["adapter_source_literals"] = ["main!A1"]
    plan["adapter_metadata_cells"] = [{"address": "Main!A2", "group_id": "source", "indices": [0], "axes": [None]}]
    values = {
        "raw_col": [3, None, "x", {"excel_error": "#N/A"}, "#N/A", {"excel_error": "#N/A"}, 1, 2, 3, "NamedBool"],
        "other_col": ["4", False, 8], "raw_row": [5, 7, 9],
        "__source_values__": {"main!A1": True}, "__adapter_metadata__": {"source": ["2"]},
        "__names__": {
            "namedbool": {"kind": "source_literal", "address": "main!A1"},
            "namedtext": {"kind": "coordinate", "variable_id": "other_col", "indices": [0]},
            "namedrows": {"kind": "table", "row_count": 3, "column_count": 1, "columns": {"1": [
                {"address": "main!A1"}, {"adapter_metadata_group": "source", "indices": [0]},
                {"variable_id": "raw_col", "indices": [0]},
            ]}},
            "namedheader": {"kind": "vector", "items": [
                {"variable_id": "raw_row", "indices": [i]} for i in range(3)
            ]},
        },
    }
    compiled = compile_mapped_families(plan, trace, lambda name, *_: f"runtime.lookup_name(values, {name.lower()!r})")
    source = aggregate_controls.evaluate_formula(formula, "Main", "Main!F1")
    for value in [source] + [_run_offset_family(compiled, values, compact=compact) for compact in (False, True)]:
        if isinstance(expected, str):
            assert value.code == expected
        else:
            assert type(value) in (int, float) and value == expected


@pytest.mark.parametrize(("active", "unselected"), [
    ('=IFERROR(SUM("x",A8),99)', '=IFERROR(SUM("x",IF(FALSE,A8,3)),99)'),
    ('=IFERROR(PV(-1,"x",A8),99)', '=IFERROR(PV(-1,"x",IF(FALSE,A8,3)),99)'),
])
def test_aggregate_reads_active_source_before_publishing_excel_error(tmp_path, active, unselected):
    workbook = Workbook()
    workbook.active.title = "Main"
    workbook.active["A8"] = "=NA()"
    path = tmp_path / "blocked.xlsx"
    workbook.save(path)
    evaluator = FormulaEvaluator(path)
    try:
        with pytest.raises(CalculationBlocked, match=r"unsupported active function NA at Main!A8"):
            evaluator.evaluate_formula(active, "Main", "Main!F1")
        assert evaluator.evaluate_formula(unselected, "Main", "Main!F1") == 99
    finally:
        evaluator.close()
    for compact in (False, True):
        with pytest.raises(runtime.CalculationBlocked, match="main!A8"):
            _run_mapped_offset(active, {}, [], ["main!A8"], compact=compact)
        assert _run_mapped_offset(unselected, {}, [], ["main!A8"], compact=compact) == 99


@pytest.mark.parametrize(("axes", "right"), [
    (("row", "column"), [["4", 5], [False, None]]),
    (("column", "row"), [["4", False], [5, None]]),
])
def test_sumproduct_preserves_worksheet_cell_order_with_swapped_mapped_axes(axes, right):
    plan, trace = _unsupported_preflight_plan("=SUMPRODUCT(A9:B10,B1:C2)", "Main!F1")
    plan["variables"].extend([_offset_input("left", "Main!A9:B10", ("row", "column")),
                              _offset_input("right", "Main!B1:C2", axes)])
    compiled = compile_mapped_families(plan, trace, lambda *_: "None")
    values = {"left": [[1, 10], [2, 20]], "right": right}
    for compact in (False, True):
        assert _run_offset_family(compiled, values, compact=compact) == 50
    assert ("runtime.table_view" in compiled["functions"]["calculate_preflight"]) == (axes[0] == "column")


@pytest.mark.parametrize(("formula", "expected"), [
    ("=SUM(A1:B2)", "#DIV/0!"),
    ("=MIN(A1:B2)", "#DIV/0!"),
    ("=MAX(A1:B2)", "#DIV/0!"),
    ('=_xlfn.IFNA(SUM(INDIRECT("A1:B2")),99)', "#DIV/0!"),
    ('=_xlfn.IFNA(MIN(INDIRECT("A1:B2")),99)', "#DIV/0!"),
    ('=_xlfn.IFNA(MAX(INDIRECT("A1:B2")),99)', "#DIV/0!"),
    ('=SUM(IF(TRUE,INDIRECT("A1:B2"),A8))', "#DIV/0!"),
    ("=SUM(TRANSPOSE(A1:B2))", "#N/A"),
    ("=_xlfn.IFNA(SUM(TRANSPOSE(A1:B2)),99)", 99),
])
def test_aggregate_first_error_uses_worksheet_order(tmp_path, formula, expected):
    workbook = Workbook()
    workbook.active.title = "Main"
    workbook.active.append([10, "#DIV/0!"])
    workbook.active.append(["#N/A", 4])
    workbook.active["A8"] = "=NA()"
    path = tmp_path / "range-errors.xlsx"
    workbook.save(path)
    evaluator = FormulaEvaluator(path)
    try:
        source = evaluator.evaluate_formula(formula, "Main", "Main!F1")
    finally:
        evaluator.close()
    assert (source.code if isinstance(expected, str) else source) == expected

    worksheet = [[10, {"excel_error": "#DIV/0!"}], [{"excel_error": "#N/A"}, 4]]
    for axes, grid in ((("row", "column"), worksheet), (("column", "row"), list(zip(*worksheet)))):
        plan, trace = _unsupported_preflight_plan(formula, "Main!F1")
        plan["variables"].append(_offset_input("grid", "Main!A1:B2", axes))
        compiled = compile_mapped_families(plan, trace, lambda *_: "None")
        for compact in (False, True):
            result = _run_offset_family(compiled, {"grid": grid}, compact=compact)
            assert (result.code if isinstance(expected, str) else result) == expected
        assert ("runtime.table_view" in compiled["functions"]["calculate_preflight"]) == (axes[0] == "column")


def test_aggregate_compact_reuse_preserves_types_and_branch_hits():
    formula = '=SUM(IF(A1,NamedFlag,TRUE),"2",NamedQty*1)'
    origin = "Main!F1"
    plan, trace = _unsupported_preflight_plan(formula, origin)
    plan["variables"].append(_offset_input("gate", "Main!A1", ()))
    program = Formula(family_id="preflight", origin=origin, fill=origin, expression=formula,
                      program=formula_program(formula, origin, projection=False)).program
    compiled = compile_mapped_families(
        plan, trace, lambda name, *_: f"runtime.lookup_name(values, {name.lower()!r})",
        {"main!F1": lower_program(program, 1, iter(("aggregate:if",)))},
    )
    name = "calculate_preflight"
    source = (f"import modular_runtime as runtime\n\n{compiled['functions'][name]}\n\n"
              f"FAMILY_FUNCTIONS = {{\n    {name!r}: {name},\n}}\n")
    calculate = runtime.checked_families(source.encode(), {name: "tested"})[name]
    refs = compiled["source_family_bindings"]["preflight"]
    counts = {}
    values = {"gate": True, "flag": True, "qty": "2", "__reuse__": ({}, counts), "__branches__": {},
              "__names__": {f"named{name}": {"kind": "variable", "variable_id": name}
                            for name in ("flag", "qty")}}
    for _ in range(2):
        assert calculate(values, refs) == 4
        assert values["__branches__"] == {"aggregate:if": 1}
        values["__branches__"].clear()
    assert counts == {"tested": 1}
    values["flag"] = 4
    assert calculate(values, refs) == 8
    values["qty"] = 3
    assert calculate(values, refs) == 9
    values["gate"] = False
    del values["flag"]
    values["__branches__"].clear()
    assert calculate(values, refs) == 6 and values["__branches__"] == {"aggregate:if": 2}
    values["gate"] = True
    with pytest.raises(runtime.CalculationBlocked, match="no logical variable"):
        calculate(values, refs)


def test_optimized_indirect_label_keeps_aggregate_reference_origin():
    source = _compile('=SUM(INDIRECT(A1&"Flag"),3)',
                      resolver=lambda _: "runtime.adapter_metadata(values, 'labels', (0,))")
    names = {"namedflag": {"kind": "variable", "variable_id": "flag"}}
    functions = {"equation": source}
    report = optimize_families(functions, {"named_bindings": names, "variable_shapes": {"flag": []},
                               "calls": [], "raw_bindings": [],
                               "variable_contract": {"mutable": {}, "external_specs": {}}},
                               {"groups": {"labels": {"values": ["Named"]}}})
    values = {"flag": True, "__names__": names, "__adapter_metadata__": {"labels": ["Named"]}}
    assert report["bound_labels"] == 1
    assert _execute(source, values) == _execute(functions["equation"], values) == 3


@pytest.mark.parametrize(("formula", "expected"), [
    ("=SUMPRODUCT(A1:A3*1)", 6),
    ("=SUMPRODUCT(A3:A5*1)", "#VALUE!"),
    ("=SUMPRODUCT((A9:A11>1)*(B9:B11))", 50),
])
def test_source_and_generated_sumproduct_array_arithmetic(aggregate_controls, formula, expected):
    result = aggregate_controls.evaluate_formula(formula, "Main", "Main!F1")
    assert getattr(result, "code", result) == expected
    plan, trace = _unsupported_preflight_plan(formula, "Main!F1")
    plan["variables"].extend([_offset_input("a", "Main!A1:A11", ("row",)),
                              _offset_input("b", "Main!B9:B11", ("row",))])
    compiled = compile_mapped_families(plan, trace, lambda *_: "None")
    values = {"a": [True, "2", 3, None, "x", None, None, None, 1, 2, 3], "b": [10, 20, 30]}
    for compact in (False, True):
        generated = _run_offset_family(compiled, values, compact=compact)
        assert getattr(generated, "code", generated) == expected


@pytest.mark.parametrize(("distance", "address"), [(3, "main!A4"), (20, "main!A21")])
def test_offset_distinguishes_proven_blanks_from_an_unmapped_coordinate(distance, address):
    formula = f"=IFERROR(SUM(OFFSET(A1,{distance},0,1,1)),99)"
    variables = [_offset_input("raw", "Main!A1:A3", ("row",))]
    values = {"raw": [10, 20, 30], "__source_values__": {address: None}}
    assert _run_mapped_offset(formula, values, variables, (address,)) == 0
    with pytest.raises(runtime.CalculationBlocked, match="worksheet coordinate is missing"):
        _run_mapped_offset(formula, values, variables)


def test_offset_crosses_logical_bindings_and_keeps_unselected_branch_lazy():
    formula = "=IF(C1,IFERROR(SUM(OFFSET(B10,-1,0,1,1)),99),44)"
    variables = [_offset_input("selector", "Main!C1", ()), _offset_input("raw", "Main!B10:B12", ("row",))]
    values = {"selector": 0, "raw": [60, 70, 80], "__branches__": {}}
    assert _run_mapped_offset(formula, values, variables) == 44
    assert list(values["__branches__"].values()) == [2]
    values["selector"] = 1
    values["__branches__"].clear()
    with pytest.raises(runtime.CalculationBlocked, match="row 9, column 2"):
        _run_mapped_offset(formula, values, variables)
    assert list(values["__branches__"].values()) == [1]
    values["__branches__"].clear()
    variables.append(_offset_input("neighbor", "Main!B9", ()))
    assert _run_mapped_offset(formula, {**values, "neighbor": 55}, variables) == 55
    assert list(values["__branches__"].values()) == [1, 1]


@pytest.mark.parametrize(("region", "axes", "values", "formula", "expected"), [
    ("F1:H1", ("column",), [1, 2, 3], "=SUM(OFFSET(F1,0,1,1,2))", 5),
    ("F1:H2", ("row", "column"), [[1, 2, 3], [4, 5, 6]], "=SUM(OFFSET(F1,0,1,2,2))", 16),
    ("F1:H2", ("row", "column"), [[1, 2, 3], [4, 5, 6]], "=SUM(OFFSET(F1:H2,0,0,2,0))", "#REF!"),
    ("F1:H2", ("row", "column"), [[1, 2, 3], [4, 5, 6]], "=SUM(OFFSET(F1:H2,0,0,0,2))", "#REF!"),
    ("A1", (), 10, "=SUM(OFFSET(A1,0,0,1,1))", 10),
])
def test_offset_uses_worksheet_axes_instead_of_logical_shape(region, axes, values, formula, expected):
    result = _run_mapped_offset(formula, {"raw": values}, [_offset_input("raw", f"Main!{region}", axes)])
    assert getattr(result, "code", result) == expected


@pytest.mark.parametrize(("offset", "height", "expected"), [(1199, 1, 1200), (0, 1200, 720600)])
@pytest.mark.parametrize("axis", ["row", "column"])
def test_offset_keeps_long_contiguous_mappings_compact(offset, height, expected, axis):
    vertical = axis == "row"
    start = "A1" if vertical else "A3"
    end = "A1200" if vertical else f"{get_column_letter(1200)}3"
    blank = "A1202" if vertical else f"{get_column_letter(1202)}3"
    args = (offset, 0, height, 1) if vertical else (0, offset, 1, height)
    plan, trace = _unsupported_preflight_plan(f"=SUM(OFFSET({start},{','.join(map(str, args))}))")
    plan["variables"].append(_offset_input("raw", f"Main!{start}:{end}", (axis,)))
    plan["adapter_source_literals"] = [f"main!{blank}"]
    compiled = compile_mapped_families(plan, trace, lambda *_: "None")
    bindings = compiled["worksheet_bindings"]["main"]
    assert bindings["columns" if vertical else "rows"] == {"1" if vertical else "3": [[1, 1200, "raw", (0,), 0]]}
    assert bindings["cells"]["1202:1" if vertical else "3:1202"] == ("literal", f"main!{blank}", ())
    values = {"raw": list(range(1, 1201))}
    assert _run_offset_family(compiled, values) == expected
    values["raw"][-1] = runtime.MissingSourceValue(f"main!{end}")
    with pytest.raises(runtime.CalculationBlocked, match=end):
        _run_offset_family(compiled, values)


@pytest.mark.parametrize("anchors_kind", ["relative", "relative_next", "exception", "fixed"])
@pytest.mark.parametrize("axis", ["row", "column"])
def test_offset_family_keeps_one_grouped_driver_loop(anchors_kind, axis):
    horizontal = axis == "column"
    members = [f"Main!{get_column_letter(index)}2" if horizontal else f"Main!B{index}"
               for index in range(1, 13)]
    inputs = _offset_input("raw", "Main!A1:M1" if horizontal else "Main!A1:A13", (axis,))
    output = _offset_input("projection", "Main!A2:L2" if horizontal else "Main!B1:B12", (axis,))
    coords = output["source_extents"][0]["coordinate_mapping"]
    output["source_extents"][0]["role"] = "formula_output"
    output.update(role="derived", dependencies=[{"variable_id": "raw"}], equation_segments=[{
        "source_family_ids": ["projection-family"], "execution": "vectorized",
        "index_axis": axis, "index_start": 0, "index_stop_exclusive": len(members),
    }])
    plan = {
        "variables": [inputs, output],
        "equation_families": [{"family_id": "eq.projection", "function_name": "calculate_projection"}],
        "source_mappings": [{"source_family_id": "projection-family", "equation_family_id": "eq.projection",
                             "variable_id": "projection", "source_members": members, "index_mapping": coords}],
        "execution_plan": {"passes": [{"pass_id": "projection", "source_family_ids": ["projection-family"]}]},
    }
    anchors = [1 if anchors_kind == "fixed" or (anchors_kind == "exception" and row == 7) else row
               for row in range(1, len(members) + 1)]
    refs = [f"{get_column_letter(index)}1" if horizontal else f"A{index}" for index in anchors]
    if anchors_kind == "fixed":
        refs = ["$A$1"] * len(members)
    offset = int(anchors_kind == "relative_next")
    rows, columns = (0, offset) if horizontal else (offset, 0)
    trace = {"cells": [{"address": owner, "role": "calculated_formula",
                        "formula": f"=SUM(OFFSET({ref},{rows},{columns},1,1))"}
                       for owner, ref in zip(members, refs)]}
    compiled = compile_mapped_families(plan, trace, lambda *_: "None")
    driver = render_trace_driver(plan, compiled, trace)
    scope = {"runtime": runtime}
    exec(driver, scope)
    for body in compiled["functions"].values():
        exec(body, scope)
    functions = {name: scope[name] for name in compiled["functions"]}
    values = {"raw": list(range(1, len(members) + 2)), "projection": [None] * len(members),
              "__worksheet_bindings__": compiled["worksheet_bindings"]}
    scope["run_pricing"](values, functions)
    assert values["projection"] == [row + offset for row in anchors]
    exceptions = int(anchors_kind == "exception")
    assert len(compiled["member_function_exceptions"]) == exceptions
    assert driver.count(f"for _{axis} in range(") == 1
    assert driver.count(f"if _{axis}") + driver.count(f"<= _{axis} <") <= 2 * exceptions


@pytest.mark.parametrize(("formula", "expected"), [
    ("=SUM(OFFSET(A1:A2,0,0,1,-1))", 10),
    ("=SUM(OFFSET(A1:A2,0,0,1,0))", "#REF!"),
    ("=SUM(OFFSET(OFFSET(A1,0,0),0,0,1,-1))", 10),
    ("=SUM(OFFSET(OFFSET(A1,0,0),0,0,1,0))", "#REF!"),
])
def test_offset_preserves_vector_rank_for_legacy_negative_width(formula, expected):
    plan, trace = _unsupported_preflight_plan(formula)
    plan["variables"].append(_offset_input("raw", "Main!A1:A2", ("row",)))
    values = {"raw": [10, 20], "__adapter_metadata__": {"factors": [10, 20]}}
    if "A1:A2" in formula:
        plan["variables"].pop()
        plan["adapter_metadata_cells"] = [
            {"address": f"Main!A{row}", "group_id": "factors", "indices": [row - 1], "axes": ["row"]}
            for row in (1, 2)
        ]
    compiled = compile_mapped_families(plan, trace, lambda *_: "None")
    result = _run_offset_family(compiled, values)
    assert getattr(result, "code", result) == expected


@pytest.mark.parametrize(("formula", "expected"), [
    ("=SUM(OFFSET(A1,-1,0,1,1))", "#REF!"),
    ("=IFERROR(SUM(OFFSET(A1,-1,0,1,1)),99)", 99),
    ("=SUM(A1:OFFSET(A1,-1,0))", "#REF!"),
])
def test_direct_offset_checks_worksheet_bounds_before_reading_a_source_literal(formula, expected):
    def resolve(_):
        return "runtime.source_literal(values, 'main!A1')"

    values = {"__source_values__": {}}
    result = _execute(_compile(formula, resolver=resolve), values)
    assert getattr(result, "code", result) == expected
    with pytest.raises(runtime.CalculationBlocked, match="main!A1"):
        _execute(_compile("=IFERROR(SUM(OFFSET(A1,0,0,1,1)),99)", resolver=resolve), values)


def test_offset_does_not_hide_missing_slots_as_excel_errors():
    def reference():
        return runtime.logical_reference([runtime.MissingSourceValue("main!B9"), 20], (1,), ())

    with pytest.raises(runtime.CalculationBlocked, match="B9"):
        runtime.excel_iferror(lambda: runtime.excel_sum(lambda: runtime.offset(reference, lambda: -1, lambda: 0)),
                              lambda: 99)
    with pytest.raises(runtime.FormulaRequired) as required:
        runtime.offset(lambda: runtime.logical_reference([runtime.PendingFormula(7)], (0,), ()),
                       lambda: 0, lambda: 0)
    assert required.value.args == (7,)
    with pytest.raises(runtime.FormulaRequired) as required_parameter:
        runtime.offset(reference, lambda: runtime.PendingFormula(8), lambda: 0)
    assert required_parameter.value.args == (8,)
    data = [10, 20, 30]
    with pytest.raises(runtime.CalculationBlocked, match="unverified negative"):
        runtime.range_between(lambda: runtime.logical_reference(data, (0,), ()),
                              lambda: runtime.logical_reference(data, (-1,), ()))


def test_offset_range_in_a_single_payment_case_keeps_the_scalar_anchor() -> None:
    plan, trace = _unsupported_preflight_plan("=SUM(A1:OFFSET(A1,Term-1,0))")
    plan["variables"].append({"variable_id": "loading", "role": "derived", "shape": [],
        "axes": [], "dependencies": [], "source_extents": [{"ref": "Main!A1", "role": "formula_output",
            "coordinate_mapping": {"kind": "scalar", "axes": []}}]})
    plan["equation_families"].append({"family_id": "eq.loading", "function_name": "compute_loading"})
    plan["source_mappings"].append({"source_family_id": "loading", "equation_family_id": "eq.loading",
        "variable_id": "loading", "source_members": ["Main!A1"]})
    trace["cells"].append({"address": "Main!A1", "formula": "=0.18", "role": "calculated_formula"})
    compilation = compile_mapped_families(plan, trace, lambda *_: "values['term']")
    namespace = {"runtime": runtime}
    exec(compile(compilation["functions"]["calculate_preflight"], "formula_families.py", "exec"), namespace)
    refs = compilation["source_family_bindings"]["preflight"]
    values = {"loading": 0.18, "__worksheet_bindings__": compilation["worksheet_bindings"]}
    assert namespace["calculate_preflight"]({**values, "term": 1}, refs) == 0.18
    with pytest.raises(runtime.CalculationBlocked, match="row 2, column 1"):
        namespace["calculate_preflight"]({**values, "term": 2}, refs)


def test_row_offset_shortcut_uses_source_bindings_for_legal_negative_offsets():
    formula = "=SUM(B10:OFFSET(B10,-1,0))"
    plan, trace = _unsupported_preflight_plan(formula)
    anchor = _offset_input("anchor", "Main!B10", ())
    anchor["source_extents"][0]["role"] = "formula_output"
    plan["variables"].extend([anchor, _offset_input("neighbor", "Main!B9", ())])
    plan["equation_families"].append({"family_id": "eq.anchor", "function_name": "calculate_anchor"})
    plan["source_mappings"].append({"source_family_id": "anchor", "equation_family_id": "eq.anchor",
                                   "variable_id": "anchor", "source_members": ["Main!B10"]})
    trace["cells"].append({"address": "Main!B10", "formula": "=60", "role": "calculated_formula"})
    compiled = compile_mapped_families(plan, trace, lambda *_: "None")
    assert "runtime.range_to_row_offset" in compiled["functions"]["calculate_preflight"]
    assert _run_offset_family(compiled, {"anchor": 60, "neighbor": 55}) == 115


def _compile_nested_row_offset_shortcut(formula, *, dynamic=False):
    plan, trace = _unsupported_preflight_plan(formula)
    seed = _offset_input("seed", "Main!A1", ())
    series = _offset_input("model.series", "Main!A2:A3", ("row",))
    series["role"] = "derived"
    series["source_extents"][0]["role"] = "formula_output"
    plan["variables"].extend([seed, series])
    if dynamic:
        plan["variables"].append(_offset_input("selector", "Main!C1", ()))
    plan["equation_families"].append({"family_id": "eq.series", "function_name": "calculate_series"})
    members = ["Main!A2", "Main!A3"]
    plan["source_mappings"].append({"source_family_id": "series", "equation_family_id": "eq.series",
                                   "variable_id": "model.series", "source_members": members})
    trace["cells"].extend({"address": address, "role": "calculated_formula", "formula": f"={value}"}
                          for address, value in zip(members, (20, 30)))
    compiled = compile_mapped_families(plan, trace, lambda *_: "None")
    assert "runtime.range_to_row_offset" in compiled["functions"]["calculate_preflight"]
    return compiled


@pytest.mark.parametrize(("formula", "expected"), [
    ("=SUM(OFFSET(A1:OFFSET(A1,1,0),-1,0,1,1))", "#REF!"),
    ("=IFERROR(SUM(OFFSET(A1:OFFSET(A1,1,0),-1,0,1,1)),99)", 99),
    ("=SUM(OFFSET(A1:OFFSET(A1,1,0),1,0,1,1))", 20),
    ("=SUM(OFFSET(A1:OFFSET(A1,1,0),1,0))", 50),
    ("=SUM(OFFSET(A1:OFFSET(A1,1,0),0,0,1,-1))", 10),
    ("=SUM(OFFSET(A1:OFFSET($A$1,1,0),0,0,1,-1))", 10),
])
@pytest.mark.parametrize("compact", [False, True])
def test_nested_row_offset_shortcut_retains_worksheet_boundaries(formula, expected, compact):
    compiled = _compile_nested_row_offset_shortcut(formula)
    paths = (
        _run_offset_family(compiled, {"seed": 10, "model.series": [20, 30]}, compact=compact),
        _run_mapped_offset(formula, {"raw": [10, 20, 30]},
                           [_offset_input("raw", "Main!A1:A3", ("row",))], compact=compact),
    )
    assert [getattr(result, "code", result) for result in paths] == [expected, expected]


def test_nested_row_offset_shortcut_requires_only_selected_bindings():
    single = _compile_nested_row_offset_shortcut("=IFERROR(SUM(OFFSET(A1:OFFSET(A1,1,0),1,0,1,1)),99)")
    pair = _compile_nested_row_offset_shortcut("=IFERROR(SUM(OFFSET(A1:OFFSET(A1,1,0),1,0)),99)")
    for compact in (False, True):
        values = {"seed": 10, "model.series": [runtime.PendingFormula(7), 30]}
        with pytest.raises(runtime.FormulaRequired) as required:
            _run_offset_family(single, values, compact=compact)
        assert required.value.args == (7,)
        values["model.series"] = [20, runtime.PendingFormula(8)]
        assert _run_offset_family(single, values, compact=compact) == 20
        with pytest.raises(runtime.FormulaRequired) as required:
            _run_offset_family(pair, values, compact=compact)
        assert required.value.args == (8,)
        values["model.series"] = [20, runtime.MissingSourceValue("main!A3")]
        with pytest.raises(runtime.CalculationBlocked, match="main!A3"):
            _run_offset_family(pair, values, compact=compact)


@pytest.mark.parametrize("layout", ["ordinary", "shortcut", "nested"])
@pytest.mark.parametrize("compact", [False, True])
@pytest.mark.parametrize("selector", ["1", "C1"])
@pytest.mark.parametrize("cell", ["pending", "missing"])
@pytest.mark.parametrize(("distance", "handle_error", "expected"), [
    (-1, False, "#REF!"), (-1, True, 99), (0, True, 10), (1, True, None),
])
def test_offset_reference_reads_only_the_final_selection(layout, compact, selector, cell, distance,
                                                        handle_error, expected):
    endpoint = f"OFFSET(A1,{selector},0)"
    base = endpoint if layout == "nested" else f"A1:{endpoint}"
    row = distance - 1 if layout == "nested" else distance
    total = f"SUM(OFFSET({base},{row},0,1,1))"
    formula = f"=IFERROR({total},99)" if handle_error else f"={total}"
    a2 = runtime.PendingFormula(7) if cell == "pending" else runtime.MissingSourceValue("main!A2")

    def evaluate():
        if layout == "shortcut":
            compiled = _compile_nested_row_offset_shortcut(formula, dynamic=selector == "C1")
            return _run_offset_family(compiled, {"seed": 10, "model.series": [a2, 30], "selector": 1},
                                      compact=compact)
        variables = [_offset_input("raw", "Main!A1:A3", ("row",)), _offset_input("selector", "Main!C1", ())]
        return _run_mapped_offset(formula, {"raw": [10, a2, 30], "selector": 1}, variables, compact=compact)

    if expected is not None:
        result = evaluate()
        assert getattr(result, "code", result) == expected
    elif cell == "pending":
        with pytest.raises(runtime.FormulaRequired) as required:
            evaluate()
        assert required.value.args == (7,)
    else:
        with pytest.raises(runtime.CalculationBlocked, match="main!A2"):
            evaluate()


def test_row_offset_without_worksheet_anchor_keeps_its_logical_reference():
    data = [10, 20, 30]
    reference = runtime.range_to_row_offset(lambda: data, lambda: 1)
    assert reference == runtime.logical_reference(data, (0,), (2,), (2, 1))


@pytest.mark.parametrize("raw_seed", [False, True])
def test_offset_range_joins_seed_to_the_mapped_column(raw_seed: bool) -> None:
    plan, trace = _unsupported_preflight_plan("=SUM(A1:OFFSET(A1,PremPayPeriod-1,0))")
    if raw_seed:
        plan["variables"].append({"variable_id": "seed", "role": "raw", "shape": [],
            "axes": [], "source_extents": [{"ref": "Main!A1", "role": "raw_input",
                "coordinate_mapping": {"kind": "scalar", "axes": []}}]})
    else:
        plan["adapter_metadata_cells"] = [
            {"address": "Main!A1", "group_id": "seeds", "indices": [1], "axes": [None]}]
    plan["variables"].append({"variable_id": "model.series", "role": "derived", "shape": [2],
        "axes": [{"name": "year"}], "dependencies": [], "source_extents": [
            {"ref": "Main!A2:A3", "role": "formula_output",
             "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "year", "dimension": 0,
                 "source_coordinate": "row", "origin": 2, "index_origin": 0}]}}]})
    plan["equation_families"].append({"family_id": "eq.series", "function_name": "calculate_series"})
    members = ["Main!A2", "Main!A3"]
    plan["source_mappings"].append({"source_family_id": "series", "equation_family_id": "eq.series",
        "variable_id": "model.series", "source_members": members})
    trace["cells"].extend({"address": address, "formula": "=1", "role": "calculated_formula"}
                          for address in members)

    def resolve_name(*_: str) -> str:
        return "values['term']"

    programs = {}
    for cell in trace["cells"]:
        address, expression = cell["address"], cell["formula"]
        sheet, coordinate = address.split("!")
        program = Formula(family_id="test", origin=address, fill=address, expression=expression,
                          program=formula_program(expression, address, projection=False)).program
        programs[f"{sheet.casefold()}!{coordinate}"] = lower_program(
            program, _parse_reference(address, "").min_row)
    compilation = compile_mapped_families(plan, trace, resolve_name, programs)
    source = compilation["functions"]["calculate_preflight"]
    assert "runtime.range_to_row_offset" in source
    namespace = {"runtime": runtime}
    exec(compile(source, "formula_families.py", "exec"), namespace)
    refs = compilation["source_family_bindings"]["preflight"]
    values = {"__adapter_metadata__": {"seeds": [100, 1, 200]}, "seed": 1, "model.series": [2, 4],
              "__worksheet_bindings__": compilation["worksheet_bindings"]}
    for term, expected in ((1, 1), (2, 3), (3, 7), (0, runtime.ExcelError("#REF!"))):
        assert namespace["calculate_preflight"]({**values, "term": term}, refs) == expected
    with pytest.raises(runtime.CalculationBlocked, match="row 4, column 1"):
        namespace["calculate_preflight"]({**values, "term": 4}, refs)

    members.pop(0)
    assert "runtime.range_to_row_offset" not in compile_mapped_families(
        plan, trace, resolve_name, programs)["functions"]["calculate_preflight"]


def test_compiler_preflight_blocks_unsupported_active_reference_and_name() -> None:
    plan, trace = _unsupported_preflight_plan("=A1+1")
    trace["edges"] = [{"consumer": "Main!B1", "prerequisite": "Main!A1",
                       "relationship": "cell_reference"}]
    with pytest.raises(CalculationBlocked, match="active source trace has unsupported emitted reference/name"):
        compile_mapped_families(plan, trace,
                                lambda name, sheet, owner: (_ for _ in ()).throw(CalculationBlocked(name)))

    plan, trace = _unsupported_preflight_plan("=Mystery+1")
    trace["names"] = [{"name": "Mystery", "destination": "Main!A1"}]
    with pytest.raises(CalculationBlocked, match="active source trace has unsupported emitted reference/name"):
        compile_mapped_families(plan, trace,
                                lambda name, sheet, owner: (_ for _ in ()).throw(CalculationBlocked(name)))


def test_compiler_preflight_keeps_unselected_unsupported_reference_lazy() -> None:
    plan, trace = _unsupported_preflight_plan("=IF(FALSE,'[External.xlsx]Sheet1'!A1,7)")
    compiled = compile_mapped_families(
        plan, trace, lambda name, sheet, owner: (_ for _ in ()).throw(CalculationBlocked(name)))

    assert compiled["deferred_unsupported_references"] == [{
        "source_family_id": "preflight", "formula_cell": "main!B1",
        "reference": "'[External.xlsx]Sheet1'!A1",
    }]


def _coverage_inputs(*, array: bool = False):
    source_sha = "a" * 64
    profile = {"source_sha256": source_sha, "families": [
        {"family_id": "source-1", "member_count": 1 if array else 2,
         "source_members": ["Main!A1"] if array else ["Main!A1", "Main!A2"]},
    ]}
    ordinary = [{"address": "Main!A1", "formula": "=1", "role": "calculated_formula"}]
    followers = []
    array_mappings = []
    if array:
        formula = "=TRANSPOSE(Main!B1:B2)"
        ordinary[0]["formula"] = formula
        followers = [{"address": "Main!B1", "formula": formula,
                      "role": "calculated_array_formula", "array_ref": "A1:B2"}]
        array_mappings = [{"array_family_id": "array-1", "instances": [{
            "anchor": "Main!A1", "anchor_source_family_id": "source-1", "array_ref": "A1:B2",
            "source_formula": formula, "source_members": ["Main!B1"], "member_count": 1,
            "shape": [2, 2],
        }]}]
    else:
        ordinary.append({"address": "Main!A2", "formula": "=1", "role": "calculated_formula"})
    mapped_members = ["Main!A1"] if array else ["Main!A1", "Main!A2"]
    mapped_count = len(mapped_members)
    follower_count = len(followers)
    plan = {
        "source": {"source_sha256": source_sha},
        "source_mappings": [{"source_family_id": "source-1", "source_members": mapped_members,
                             "member_count": mapped_count, "variable_id": "values",
                             "equation_family_id": "eq-1"}],
        "variables": [{"variable_id": "values"}],
        "equation_families": [{"family_id": "eq-1"}],
        "array_mappings": array_mappings,
        "coverage": {"ordinary_formula_members_mapped": mapped_count,
                     "array_formula_followers_mapped": follower_count,
                     "active_formula_members_mapped": mapped_count + follower_count,
                     "source_family_count": 1, "semantic_family_count": 1,
                     "array_instance_count": 1 if array else 0},
    }
    trace = {"source_sha256": source_sha, "cells": ordinary + followers}
    return plan, profile, trace


def test_source_map_coverage_requires_exact_profile_and_trace_members() -> None:
    plan, profile, trace = _coverage_inputs()
    assert validate_family_coverage(plan, profile, trace) == {
        "ordinary_formula_count": 2, "array_follower_count": 0,
        "active_formula_member_count": 2, "source_family_count": 1,
        "semantic_family_count": 1, "array_instance_count": 0,
    }

    plan["source_mappings"][0]["source_members"].pop()
    plan["source_mappings"][0]["member_count"] = 1
    with pytest.raises(CalculationBlocked, match="differs from its profile"):
        validate_family_coverage(plan, profile, trace)


def test_array_follower_demand_may_be_a_checked_subset_of_array_shape() -> None:
    plan, profile, trace = _coverage_inputs(array=True)
    assert validate_family_coverage(plan, profile, trace)["active_formula_member_count"] == 2

    trace["cells"].append({"address": "Main!B2", "formula": "=TRANSPOSE(Main!B1:B2)",
                           "role": "calculated_array_formula", "array_ref": "A1:B2"})
    with pytest.raises(CalculationBlocked, match="array-follower coverage differ"):
        validate_family_coverage(plan, profile, trace)


def test_source_coordinates_lower_to_named_vector_indices() -> None:
    plan = {"variables": [
        {"variable_id": "raw.rate", "shape": [3], "dependencies": [], "source_extents": [
            {"ref": "Main!A1:A3", "role": "literal_input", "coordinate_mapping": {
                "kind": "row_ordinal", "axes": [{"axis": "year", "dimension": 0,
                    "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
        {"variable_id": "model.rate", "shape": [3], "dependencies": [
            {"variable_id": "raw.rate"}, {"variable_id": "model.rate", "lag": 1}],
         "source_extents": [{"ref": "Main!B1:B3", "role": "formula_output", "coordinate_mapping": {
             "kind": "row_ordinal", "axes": [{"axis": "year", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
    ]}
    source_index = build_source_cell_index(plan)
    compiled = compile_formula_function(
        "source_equation", "=A2+10", "Main", "Main!B2",
        lambda reference, sheet, owner: lower_mapped_reference(
            reference, owner_variable_id="model.rate", owner_indices=(1,), owner_axes=("year",),
            semantic_plan=plan, source_index=source_index),
        lambda name, sheet, owner: (_ for _ in ()).throw(CalculationBlocked("unmapped name")),
        index_parameters=("i0",),
    )

    namespace = {"runtime": runtime}
    exec(compile(compiled, "formula_families.py", "exec"), namespace)
    assert namespace["source_equation"]({"raw.rate": [1, 2, 3]}, 1) == 12
    assert "Main!" not in compiled and "A2" not in compiled


def test_approved_adapter_metadata_reference_lowers_to_grouped_logical_slot() -> None:
    plan = {
        "adapter_metadata_groups": {"premium.labels": {"addresses": ["Premium!AL7"]}},
        "adapter_metadata_cells": [{"address": "Premium!AL7", "group_id": "premium.labels",
                                    "indices": [0], "axes": [None]}],
        "variables": [{"variable_id": "premium.rate", "shape": [1], "axes": [{"name": "year"}],
                       "dependencies": []}],
    }
    reference = _parse_reference("Premium!AL7", "Premium")
    assert reference is not None
    source_index = build_source_cell_index(plan)
    expression = lower_mapped_reference(
        reference, owner_variable_id="premium.rate", owner_indices=(0,), owner_axes=("year",),
        semantic_plan=plan, source_index=source_index,
    )

    assert expression == "runtime.adapter_metadata(values, 'premium.labels', (0,))"
    assert "Premium!AL7" not in expression
    assert runtime.adapter_metadata({"__adapter_metadata__": {"premium.labels": ["MultipleCIInc"]}},
                                    "premium.labels", (0,)) == "MultipleCIInc"
    transpose = _compile("=TRANSPOSE(Premium!AL7)", resolver=lambda _: expression)
    for value, expected in ((None, 0), ("", ""), ({"excel_error": "#N/A"}, runtime.ExcelError("#N/A"))):
        result = _execute(transpose, {"__adapter_metadata__": {"premium.labels": [value]}})
        assert result == ([[expected]] if not isinstance(expected, runtime.ExcelError) else expected)


def test_vlookup_reads_a_subtable_of_flat_adapter_metadata() -> None:
    addresses = ["Main!A1", "Main!B2", "Main!C2", "Main!B3", "Main!C3", "Main!A4"]
    plan = {
        "variables": [{"variable_id": "model.answer", "shape": [], "axes": [], "dependencies": []}],
        "adapter_metadata_groups": {"factors": {"addresses": addresses}},
        "adapter_metadata_cells": [
            {"address": address, "group_id": "factors", "indices": [index], "axes": [None]}
            for index, address in enumerate(addresses)],
    }
    reference = _parse_reference("Main!B2:C3", "Main")
    assert reference is not None
    expression = lower_mapped_reference(
        reference, owner_variable_id="model.answer", owner_indices=(), owner_axes=(),
        semantic_plan=plan, source_index=build_source_cell_index(plan),
    )
    source = _compile("=VLOOKUP(Key,B2:C3,2,FALSE)", resolver=lambda _: expression,
                      names=lambda _: "values['key']")
    missing = runtime.MissingSourceValue("Main!C3")
    for result in (0.75, None, {"excel_error": "#DIV/0!"}):
        groups = {"factors": [missing, "first", result, "second", missing, missing]}
        values = {"__adapter_metadata__": groups, "key": "FIRST"}
        actual = _execute(source, values)
        if isinstance(result, dict):
            assert actual.code == "#DIV/0!"
        else:
            assert actual == (0 if result is None else result)
        assert _execute(source, {**values, "key": "absent"}).code == "#N/A"


def test_translated_formula_rows_share_metadata_axis_reference_body() -> None:
    plan = {"variables": [{"variable_id": "premium.rate", "shape": [2],
                           "axes": [{"name": "projection_year"}], "dependencies": []}],
            "adapter_metadata_groups": {
                "axis.premium_year": {"addresses": ["Premium!B10", "Premium!B11"]}},
            "adapter_metadata_cells": [
                {"address": "Premium!B10", "group_id": "axis.premium_year",
                 "indices": [0], "axes": ["projection_year"]},
                {"address": "Premium!B11", "group_id": "axis.premium_year",
                 "indices": [1], "axes": ["projection_year"]},
            ]}
    source_index = build_source_cell_index(plan)
    expressions = []
    for address, index in (("Premium!B10", 0), ("Premium!B11", 1)):
        reference = _parse_reference(address, "Premium")
        assert reference is not None
        expressions.append(lower_mapped_reference(
            reference, owner_variable_id="premium.rate", owner_indices=(index,),
            owner_axes=("projection_year",), semantic_plan=plan, source_index=source_index))
    assert expressions[0] == expressions[1] == (
        "runtime.adapter_metadata(values, 'axis.premium_year', (i0,))")
    assert "Premium!B10" not in expressions[0] and "Premium!B11" not in expressions[0]


def _transpose_program(formula: str, inputs: list[dict[str, object]], output_shape: list[int], function_name: str):
    axes = [{"name": "array_row"}, {"name": "component"}]
    output_extent = {
        "ref": "Main!A1", "role": "formula_output",
        "coordinate_mapping": {"kind": "array_anchor", "fixed_axes": [
            {"dimension": 0, "index": 0, "axis": "array_row"},
            {"dimension": 1, "index": 0, "axis": "component"},
        ]},
    }
    variables = [*inputs, {
        "variable_id": "output.array", "shape": output_shape, "axes": axes,
        "dependencies": [{"variable_id": item["variable_id"]} for item in inputs],
        "equation_segments": [{"segment_id": "transpose_array", "source_family_ids": ["array-anchor"],
            "equation_family_ids": ["transpose"], "index_axis": "array_row", "index_start": 0,
            "index_stop_exclusive": output_shape[0], "execution": "vectorized", "recurrence_group": None,
            "snapshot_before_update": False}],
        "source_extents": [output_extent],
    }]
    array_ref = f"A1:{get_column_letter(output_shape[1])}{output_shape[0]}"
    follower_addresses = [f"Main!{get_column_letter(column)}{row}"
                          for row in range(1, output_shape[0] + 1)
                          for column in range(1, output_shape[1] + 1)
                          if (row, column) != (1, 1)]
    plan = {
        "source": {"source_sha256": "a" * 64},
        "variables": variables,
        "equation_families": {function_name: {"family_id": function_name,
                                                "function_name": function_name}},
        "source_mappings": [{"source_family_id": "array-anchor", "equation_family_id": function_name,
                             "variable_id": "output.array", "source_members": ["Main!A1"],
                             "member_count": 1}],
        "array_mappings": [{"array_family_id": "transpose-array", "instances": [{
            "anchor": "Main!A1", "anchor_source_family_id": "array-anchor", "array_ref": array_ref,
            "variable_id": "output.array", "source_formula": formula, "source_members": follower_addresses,
            "member_count": len(follower_addresses), "shape": output_shape,
        }]}],
        "execution_plan": {"passes": [{"pass_id": "transpose", "source_family_ids": ["array-anchor"]}]},
        "coverage": {"ordinary_formula_members_mapped": 1,
                     "array_formula_followers_mapped": len(follower_addresses),
                     "active_formula_members_mapped": 1 + len(follower_addresses),
                     "source_family_count": 1, "semantic_family_count": 1, "array_instance_count": 1},
    }
    trace = {"source_sha256": "a" * 64, "cells": [
        {"address": "Main!A1", "formula": formula, "role": "calculated_formula"},
        *[{"address": address, "formula": formula, "role": "calculated_array_formula",
           "array_ref": array_ref} for address in follower_addresses],
    ]}
    profile = {"source_sha256": "a" * 64, "families": [{"family_id": "array-anchor",
               "member_count": 1, "source_members": ["Main!A1"]}]}
    coverage = validate_family_coverage(plan, profile, trace)
    compiled = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")
    driver = render_grouped_driver(plan, compiled)
    return plan, trace, compiled, driver, coverage


def _compile_array_transpose(formula: str, inputs: list[dict[str, object]],
                             output_shape: list[int],
                             function_name: str = "transpose_array") -> tuple[dict[str, object],
                                                                               dict[str, object],
                                                                               str, dict[str, int]]:
    _, _, compiled, driver, coverage = _transpose_program(formula, inputs, output_shape, function_name)
    namespace = {"runtime": runtime}
    exec(compile(compiled["functions"][function_name], "formula_families.py", "exec"), namespace)
    exec(compile(driver, "pricing.py", "exec"), namespace)
    return namespace, compiled, driver, coverage


def test_transpose_mixed_raw_and_computed_columns_uses_table_view_and_preserves_array_offsets() -> None:
    inputs = [
        {"variable_id": "input.raw_f", "shape": [24], "axes": [{"name": "component"}],
         "dependencies": [], "source_extents": [{"ref": "Main!F1:F24", "role": "literal_input",
             "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "component", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
        # This fixture supplies the already-computed logical vector directly;
        # production formula_output extents are restricted to mapped members.
        {"variable_id": "derived.g", "shape": [24], "axes": [{"name": "component"}],
         "dependencies": [], "source_extents": [{"ref": "Main!G1:G24", "role": "logical_input",
             "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "component", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
    ]
    namespace, compiled, driver, coverage = _compile_array_transpose(
        "=TRANSPOSE(F1:G24)", inputs, [2, 24], function_name="transpose_ci_headers")
    raw_f = [100 + index for index in range(24)]
    raw_f[1] = None
    values = {"input.raw_f": raw_f,
              "derived.g": [1000 + index for index in range(24)], "output.array": None}
    result = namespace["run_pricing"](values, namespace)["output.array"]

    assert len(result) == 2 and all(len(row) == 24 for row in result)
    assert result[0][0] == 100  # Anchor (0, 0).
    assert result[0][1] == 0  # A blank TableView reference is zero in TRANSPOSE.
    assert values["input.raw_f"][1] is None  # Coercion does not rewrite source inputs.
    assert result[0][23] == 123  # First-row follower at offset (0, 23).
    assert result[1][0] == 1000  # Second-row follower at offset (1, 0).
    assert result[1][23] == 1023  # Final follower at offset (1, 23).
    assert "runtime.table_view" in compiled["functions"]["transpose_ci_headers"]
    assert "Main!" not in driver
    assert coverage["array_follower_count"] == 47
    assert coverage["active_formula_member_count"] == 48


def _vertical_transpose_input():
    return [{"variable_id": "derived.j", "shape": [24], "axes": [{"name": "component"}],
        "dependencies": [], "source_extents": [{"ref": "Main!J1:J24", "role": "logical_input",
            "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "component", "dimension": 0,
                "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]}]


def test_transpose_computed_vertical_vector_preserves_one_by_24_shape() -> None:
    namespace, compiled, driver, coverage = _compile_array_transpose("=TRANSPOSE(J1:J24)", _vertical_transpose_input(), [1, 24])
    source = [10 * (index + 1) for index in range(24)]
    values = {"derived.j": source, "output.array": None}
    result = namespace["run_pricing"](values, namespace)["output.array"]

    assert len(result) == 1 and len(result[0]) == 24
    assert result[0][0] == 10
    assert result[0][23] == 240
    assert "source_shape=(24, 1)" in compiled["functions"]["transpose_array"]
    assert coverage["array_follower_count"] == 23
    assert coverage["active_formula_member_count"] == 24


def test_transpose_preserves_excel_errors_and_blocks_unresolved_lazy_tables() -> None:
    error = runtime.ExcelError("#N/A")
    assert runtime.transpose(lambda: error) is error

    table = runtime.ColumnOverlayTable(row_count=2, column_count=2, columns={1: [1, 2]})
    with pytest.raises(runtime.CalculationBlocked, match="unresolved lazy table overlay"):
        runtime.transpose(lambda: table)


def test_unmapped_axis_label_extent_is_not_treated_as_a_value_coordinate() -> None:
    plan = {"variables": [{"variable_id": "state.grid", "shape": [4, 2], "dependencies": [],
        "source_extents": [{"ref": "Main!A1:B1", "role": "state_label_axis", "coordinate_mapping": {
            "kind": "column_ordinal", "axes": [{"axis": "state", "dimension": 1,
                "source_coordinate": "column", "origin": "A", "index_origin": 0}]}}]}]}
    assert build_source_cell_index(plan) == {}


def test_copied_source_family_compiles_once_to_a_direct_indexed_function() -> None:
    plan = {"variables": [
        {"variable_id": "raw.rate", "shape": [3], "dependencies": [], "source_extents": [
            {"ref": "Main!A1:A3", "role": "literal_input", "coordinate_mapping": {
                "kind": "row_ordinal", "axes": [{"axis": "year", "dimension": 0,
                    "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
        {"variable_id": "model.rate", "shape": [3], "dependencies": [{"variable_id": "raw.rate"}],
         "axes": [{"name": "year"}], "source_extents": [{"ref": "Main!B1:B3", "role": "formula_output",
            "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "year", "dimension": 0,
                "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
    ], "equation_families": [{"family_id": "eq.rate", "function_name": "rate_step"}],
        "source_mappings": [{"source_family_id": "source.rate", "equation_family_id": "eq.rate",
            "variable_id": "model.rate", "source_members": ["Main!B2", "Main!B3"]}]}
    trace = {"cells": [
        {"address": "Main!B2", "formula": "=A2+10", "role": "calculated_formula"},
        {"address": "Main!B3", "formula": "=A3+10", "role": "calculated_formula"},
    ]}

    result = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")

    assert result["function_count"] == 1
    assert result["compiled_member_count"] == 2
    assert result["source_family_to_function"] == {"source.rate": "rate_step"}
    assert "Main!" not in result["functions"]["rate_step"]
    namespace = {"runtime": runtime}
    exec(compile(result["functions"]["rate_step"], "formula_families.py", "exec"), namespace)
    assert namespace["rate_step"]({"raw.rate": [1, 2, 3]}, ["raw.rate"], 2) == 13


@pytest.mark.parametrize(
    ("formulas", "metadata", "expected_expression", "expected_value"),
    [
        (["=A1+10", "=A2+10", "=A3+10"], False, "i0", 15),
        (["=A$1+10", "=A$1+10", "=A$1+10"], False, "(0,)", 13),
        (["=A1+$A$1", "=A2+$A$1", "=A3+$A$1"], True, "(i0 + 3)", 8),
    ],
)
def test_family_alignment_uses_translated_source_indices_but_keeps_fixed_rows(
    formulas: list[str], metadata: bool, expected_expression: str, expected_value: int,
) -> None:
    plan = {"variables": [
        {"variable_id": "raw.other", "shape": [3], "dependencies": [], "source_extents": [
            {"ref": "Main!A1:A3", "role": "literal_input", "coordinate_mapping": {
                "kind": "row_ordinal", "axes": [{"axis": "source_row", "dimension": 0,
                    "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
        {"variable_id": "model.age", "shape": [3], "dependencies": [{"variable_id": "raw.other"}],
         "axes": [{"name": "attained_age"}], "source_extents": [
            {"ref": "Main!B1:B3", "role": "formula_output", "coordinate_mapping": {
                "kind": "row_ordinal", "axes": [{"axis": "attained_age", "dimension": 0,
                    "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
    ], "equation_families": [{"family_id": "eq.age", "function_name": "age_step"}],
        "source_mappings": [{"source_family_id": "source.age", "equation_family_id": "eq.age",
            "variable_id": "model.age", "source_members": ["Main!B1", "Main!B2", "Main!B3"]}]}
    if metadata:
        plan["variables"].pop(0)
        plan["adapter_metadata_cells"] = [
            {"address": f"Main!A{row}", "group_id": "seeds", "indices": [index], "axes": ["source_row"]}
            for row, index in enumerate((1, 4, 5), 1)]
    trace = {"cells": [{"address": f"Main!B{row}", "formula": formula, "role": "calculated_formula"}
                       for row, formula in enumerate(formulas, 1)]}

    result = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")
    source = result["functions"]["age_step"]
    namespace = {"runtime": runtime}
    for function_source in result["functions"].values():
        exec(compile(function_source, "formula_families.py", "exec"), namespace)
    values = {"raw.other": [3, 4, 5], "__adapter_metadata__": {"seeds": [100, 3, 100, 100, 4, 5]}}
    refs = result["source_family_bindings"]["source.age"]
    assert namespace["age_step"](values, refs, 2) == expected_value
    assert expected_expression in source
    if metadata:
        assert namespace["age_step"](values, refs, 1) == 7
        exception, = result["member_function_exceptions"]
        assert exception["address"] == "Main!B1"
        assert namespace[exception["function_name"]](values, exception["binding_variables"], 0) == 6


def test_grouped_driver_runs_a_named_projection_loop_without_source_addresses() -> None:
    plan = {
        "variables": {
            "input.rate": {"variable_id": "input.rate", "shape": [3], "role": "raw",
                "axes": [{"name": "year"}], "dependencies": [], "equation_segments": [],
                "source_extents": [{"ref": "Main!A1:A3", "role": "literal_input",
                    "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "year",
                        "dimension": 0, "source_coordinate": "row", "origin": 1,
                        "index_origin": 0}]}}]},
            "model.premium": {"variable_id": "model.premium", "shape": [3], "role": "derived",
                "axes": [{"name": "year"}], "dependencies": [{"variable_id": "input.rate", "lag": 0}],
                "equation_segments": [{"segment_id": "years", "source_family_ids": ["source.premium"],
                    "equation_family_ids": ["eq.premium"], "execution": "vectorized",
                    "index_axis": "year", "index_start": 0, "index_stop_exclusive": 3,
                    "recurrence_group": None, "snapshot_before_update": False}],
                "source_extents": [{"ref": "Main!B1:B3", "role": "formula_output",
                    "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "year",
                        "dimension": 0, "source_coordinate": "row", "origin": 1,
                        "index_origin": 0}]}}]},
        },
        "equation_families": {"eq.premium": {"family_id": "eq.premium", "function_name": "premium_step"}},
        "source_mappings": [{"source_family_id": "source.premium", "equation_family_id": "eq.premium",
            "variable_id": "model.premium", "source_members": ["Main!B1", "Main!B2", "Main!B3"]}],
        "execution_plan": {"passes": [{"pass_id": "premium_projection",
            "source_family_ids": ["source.premium"]}]},
    }
    trace = {"cells": [
        {"address": "Main!B1", "formula": "=A1+10", "role": "calculated_formula"},
        {"address": "Main!B2", "formula": "=A2+10", "role": "calculated_formula"},
        {"address": "Main!B3", "formula": "=A3+10", "role": "calculated_formula"},
    ]}
    compilation = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")
    driver = render_grouped_driver(plan, compilation)
    assert "for _year in range(0, 3):" in driver
    assert "Main!" not in driver and "A1" not in driver and "B1" not in driver

    namespace = {"runtime": runtime}
    for source in compilation["functions"].values():
        exec(compile(source, "formula_families.py", "exec"), namespace)
    exec(compile(driver, "pricing.py", "exec"), namespace)
    values = {"input.rate": [1, 2, 3], "model.premium": [None, None, None]}
    family_functions = {name: namespace[name] for name in compilation["functions"]}
    namespace["run_pricing"](values, family_functions)
    assert values["model.premium"] == [11, 12, 13]


@pytest.mark.parametrize("dimension", [0, 1])
def test_range_read_schedules_every_same_year_formula_member_before_aggregate(dimension) -> None:
    from excel_to_act.steps.step4.execution_plan import formal_execution_constraints
    from excel_to_act.steps.step4.modular_bundle import _formula_cell_bindings

    component_members = [f"Main!{column}{row}" for row in (1, 2) for column in ("B", "C", "D")]
    total_members = ["Main!E1", "Main!E2"]
    plan = {
        "variables": {
            "input.base": {"variable_id": "input.base", "shape": [2], "role": "raw",
                "axes": [{"name": "year"}], "dependencies": [], "equation_segments": [],
                "source_extents": [{"ref": "Main!A1:A2", "role": "raw_input",
                    "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "year",
                        "dimension": 0, "source_coordinate": "row", "origin": 1,
                        "index_origin": 0}]}}]},
            "model.components": {"variable_id": "model.components", "shape": [2, 3], "role": "derived",
                "axes": [{"name": "year"}, {"name": "component"}],
                "dependencies": [{"variable_id": "input.base"}],
                "equation_segments": [{"segment_id": "component-values",
                    "source_family_ids": ["source.components"], "equation_family_ids": ["eq.components"],
                    "execution": "vectorized", "index_axis": "year", "index_start": 0,
                    "index_stop_exclusive": 2, "recurrence_group": None,
                    "snapshot_before_update": False}],
                "source_extents": [{"ref": "Main!B1:D2", "role": "formula_output",
                    "coordinate_mapping": {"kind": "row_column_ordinal", "axes": [
                        {"axis": "year", "dimension": 0, "source_coordinate": "row", "origin": 1,
                         "index_origin": 0},
                        {"axis": "component", "dimension": 1, "source_coordinate": "column", "origin": "B",
                         "index_origin": 0}]}}]},
            "model.total": {"variable_id": "model.total", "shape": [2], "role": "derived",
                "axes": [{"name": "year"}], "dependencies": [{"variable_id": "model.components"}],
                "equation_segments": [{"segment_id": "annual-total", "source_family_ids": ["source.total"],
                    "equation_family_ids": ["eq.total"], "execution": "vectorized", "index_axis": "year",
                    "index_start": 0, "index_stop_exclusive": 2, "recurrence_group": None,
                    "snapshot_before_update": False}],
                "source_extents": [{"ref": "Main!E1:E2", "role": "formula_output",
                    "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "year",
                        "dimension": 0, "source_coordinate": "row", "origin": 1,
                        "index_origin": 0}]}}]},
        },
        "equation_families": {
            "eq.components": {"family_id": "eq.components", "function_name": "component_step"},
            "eq.total": {"family_id": "eq.total", "function_name": "total_step"},
        },
        "source_mappings": [
            {"source_family_id": "source.total", "equation_family_id": "eq.total",
             "variable_id": "model.total", "source_members": total_members,
             "index_mapping": {"axes": [{"axis": "year", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}},
            {"source_family_id": "source.components", "equation_family_id": "eq.components",
             "variable_id": "model.components", "source_members": component_members[::-1],
             "index_mapping": {"axes": [{"axis": "year", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}},
        ],
        "execution_plan": {"passes": [{"pass_id": "annual", "order": 0,
            # Put the aggregate first so only traced range prerequisites can order it safely.
            "source_family_ids": ["source.total", "source.components"]}]},
    }
    if dimension == 1:
        components = plan["variables"]["model.components"]
        components["shape"].reverse()
        components["axes"].reverse()
        component_axes = components["source_extents"][0]["coordinate_mapping"]["axes"]
        for axis in component_axes:
            axis["dimension"] = 1 - axis["dimension"]
        total = plan["variables"]["model.total"]
        total.update(shape=[1, 2], axes=[{"name": "section"}, {"name": "year"}])
        total_coordinates = total["source_extents"][0]["coordinate_mapping"]
        total_coordinates["axes"][0]["dimension"] = 1
        total_coordinates["fixed_axes"] = [{"axis": "section", "dimension": 0, "index": 0}]
        for mapping in plan["source_mappings"]:
            mapping["index_mapping"]["axes"][0]["dimension"] = 1
    trace = {"cells": [
        *[{"address": address, "formula": f"=A{address.split('!')[1][1:]}+1",
           "role": "calculated_formula"} for address in component_members],
        {"address": "Main!E1", "formula": "=SUM(B1:D1)", "role": "calculated_formula"},
        {"address": "Main!E2", "formula": "=SUM(B2:D2)", "role": "calculated_formula"},
    ], "edges": [
        {"consumer": "Main!E1", "prerequisite": "Main!B1:D1", "relationship": "range_read"},
        {"consumer": "Main!E2", "prerequisite": "Main!B2:D2", "relationship": "range_read"},
    ]}

    compilation = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")
    driver = render_grouped_driver(plan, compilation)
    assert set(compilation["execution_schedule"]["same_index_dependencies"]["source.total"]) == {
        "source.components"}
    assert driver.index("family_functions['component_step']") < driver.index("family_functions['total_step']")

    namespace = {"runtime": runtime}
    for source in compilation["functions"].values():
        exec(compile(source, "formula_families.py", "exec"), namespace)
    exec(compile(driver, "pricing.py", "exec"), namespace)
    values = {"input.base": [1, 2], "model.components": [[None] * 3 for _ in range(2)],
              "model.total": [None, None]}
    if dimension == 1:
        values.update({"model.components": [[None] * 2 for _ in range(3)], "model.total": [[None, None]]})
    observed = []

    def track(name):
        def calculate(values, bindings, *indices):
            observed.append((name, indices))
            return namespace[name](values, bindings, *indices)

        return calculate

    family_functions = {name: track(name) for name in compilation["functions"]}
    namespace["run_pricing"](values, family_functions)
    assert values["model.components"] == ([[2, 3]] * 3 if dimension else [[2, 2, 2], [3, 3, 3]])
    assert values["model.total"] == ([[6, 9]] if dimension else [6, 9])

    cells = _formula_cell_bindings(plan, trace, build_source_cell_index(plan))
    constraints = formal_execution_constraints({"kind": "approved_saved_scenario"}, {}, {}, compilation, cells, {})
    assert constraints["schedule"]["ordered_members"] == [f"main!{col}{row}" for row in (1, 2) for col in "BCDE"]
    assert constraints["schedule"]["loop_steps"][0]["loop_dimension"] == dimension
    calls = {cell["address"]: (compilation["source_family_to_function"][cell["family"]], tuple(cell["indices"]))
             for group in constraints["groups"].values() for cell in group["members"]}
    assert observed == [calls[address] for address in constraints["schedule"]["ordered_members"]]
    members = constraints["groups"]["model.components"]["members"]
    assert members[-1]["address"] == "main!D2"
    assert members[-1]["indices"] == ([2, 1] if dimension else [1, 2])


def test_lookup_table_schedules_only_key_and_selected_return_columns() -> None:
    def vector_variable(variable_id: str, family_id: str, address: str) -> dict[str, object]:
        return {
            "variable_id": variable_id, "shape": [2], "role": "derived",
            "axes": [{"name": "row"}], "dependencies": [],
            "equation_segments": [{"segment_id": family_id, "source_family_ids": [family_id],
                "equation_family_ids": [f"eq.{family_id}"], "execution": "vectorized",
                "index_axis": "row", "index_start": 0, "index_stop_exclusive": 2,
                "recurrence_group": None, "snapshot_before_update": False}],
            "source_extents": [{"ref": address, "role": "formula_output",
                "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "row",
                    "dimension": 0, "source_coordinate": "row", "origin": 1,
                    "index_origin": 0}]}}],
        }

    plan = {
        "variables": {
            "model.key": vector_variable("model.key", "source.key", "Main!A1:A2"),
            "model.return": vector_variable("model.return", "source.return", "Main!B1:B2"),
            "model.unselected": vector_variable(
                "model.unselected", "source.unselected", "Main!C1:C2"),
            "model.lookup": {
                "variable_id": "model.lookup", "shape": [], "role": "derived", "axes": [],
                "dependencies": [], "equation_segments": [{"segment_id": "lookup",
                    "source_family_ids": ["source.lookup"], "equation_family_ids": ["eq.lookup"],
                    "execution": "scalar", "index_start": 0, "index_stop_exclusive": 1,
                    "recurrence_group": None, "snapshot_before_update": False}],
                "source_extents": [{"ref": "Main!D1", "role": "formula_output",
                    "coordinate_mapping": {"kind": "scalar", "axes": []}}],
            },
        },
        "source_mappings": [
            {"source_family_id": "source.key", "variable_id": "model.key",
             "source_members": ["Main!A1", "Main!A2"],
             "index_mapping": {"axes": [{"axis": "row", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}},
            {"source_family_id": "source.return", "variable_id": "model.return",
             "source_members": ["Main!B1", "Main!B2"],
             "index_mapping": {"axes": [{"axis": "row", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}},
            {"source_family_id": "source.unselected", "variable_id": "model.unselected",
             "source_members": ["Main!C1", "Main!C2"],
             "index_mapping": {"axes": [{"axis": "row", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}},
            {"source_family_id": "source.lookup", "variable_id": "model.lookup",
             "source_members": ["Main!D1"], "index_mapping": {"axes": []}},
        ],
        "execution_plan": {"passes": [
            {"pass_id": "table_inputs", "order": 0,
             "source_family_ids": ["source.key", "source.return"]},
            {"pass_id": "lookup", "order": 1, "source_family_ids": ["source.lookup"]},
            {"pass_id": "unselected_table_column", "order": 2,
             "source_family_ids": ["source.unselected"]},
        ]},
    }
    trace = {
        "edges": [{"consumer": "Main!D1", "prerequisite": "Main!A1:C2",
                   "relationship": "lookup_table"}],
        "lookups": [{"formula_cell": "Main!D1", "function": "VLOOKUP",
                     "table_range": "Main!A1:C2", "lookup_column": 1,
                     "return_column": 2, "matched_row": 1}],
    }

    schedule = _build_execution_schedule(plan, trace, build_source_cell_index(plan))

    assert schedule["cross_pass_edge_count"] == 4
    assert schedule["family_pass"]["source.lookup"] == "lookup"
    with pytest.raises(CalculationBlocked, match="lacks a matching VLOOKUP footprint"):
        _build_execution_schedule(
            plan, {"edges": trace["edges"], "lookups": []}, build_source_cell_index(plan))


def _different_named_row_axes(*, future: bool = False, cross_sheet: bool = False) -> tuple[dict, dict]:
    right_sheet = "Other" if cross_sheet else "Calc"
    right = f"{right_sheet}!H2"
    left_formula = f"={right_sheet}!H2+2" if cross_sheet else "=H2+2"
    first_formula = "=H2+2" if future else "=1"
    right_formula = "=Calc!G1+1" if cross_sheet else "=G1+1"

    def variable(variable_id: str, family_id: str, axis: str, extent: str,
                 origin: int, length: int, dependencies: list[str]) -> dict:
        return {"variable_id": variable_id, "role": "derived", "shape": [length],
                "axes": [{"name": axis}],
                "dependencies": [{"variable_id": item} for item in dependencies],
                "equation_segments": [{"segment_id": family_id, "source_family_ids": [family_id],
                    "equation_family_ids": [f"eq.{family_id}"], "execution": "vectorized",
                    "index_axis": axis, "index_start": 0, "index_stop_exclusive": length,
                    "recurrence_group": None, "snapshot_before_update": False}],
                "source_extents": [{"ref": extent, "role": "formula_output",
                    "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": axis,
                        "dimension": 0, "source_coordinate": "row", "origin": origin,
                        "index_origin": 0}]}}]}

    plan = {
        "variables": {
            "model.left": variable("model.left", "family.left", "left_row", "Calc!G1:G2", 1, 2,
                                   ["model.right"]),
            "model.right": variable("model.right", "family.right", "right_row", right, 2, 1,
                                    ["model.left"]),
        },
        "equation_families": {
            family_id: {"family_id": family_id, "function_name": name}
            for family_id, name in (("eq.family.left", "left_step"),
                                    ("eq.family.right", "right_step"))
        },
        "source_mappings": [
            {"source_family_id": family_id, "equation_family_id": f"eq.{family_id}",
             "variable_id": variable_id, "source_members": members,
             "index_mapping": {"axes": [{"axis": axis, "dimension": 0,
                 "source_coordinate": "row", "origin": origin, "index_origin": 0}]}}
            for family_id, variable_id, members, axis, origin in (
                ("family.left", "model.left", ["Calc!G1", "Calc!G2"], "left_row", 1),
                ("family.right", "model.right", [right], "right_row", 2))
        ],
        "execution_plan": {"passes": [{"pass_id": "calculation", "order": 0,
            "source_family_ids": ["family.left", "family.right"]}]},
    }
    trace = {"cells": [
        {"address": "Calc!G1", "formula": first_formula, "role": "calculated_formula"},
        {"address": "Calc!G2", "formula": left_formula, "role": "calculated_formula"},
        {"address": right, "formula": right_formula, "role": "calculated_formula"},
    ], "edges": [
        {"consumer": "Calc!G2", "prerequisite": right, "relationship": "cell_reference"},
        {"consumer": right, "prerequisite": "Calc!G1", "relationship": "cell_reference"},
        *([{"consumer": "Calc!G1", "prerequisite": right,
            "relationship": "cell_reference"}] if future else []),
    ]}
    return plan, trace


def test_distinct_row_axis_names_execute_in_physical_source_row_order() -> None:
    plan, trace = _different_named_row_axes()
    compilation = compile_mapped_families(plan, trace, lambda *_: "None")
    driver = render_grouped_driver(plan, compilation)
    schedule = compilation["execution_schedule"]
    assert schedule["same_index_dependencies"]["family.left"] == ["family.right"]
    assert schedule["lagged_edge_count"] == 1
    assert driver.count("for _source_row in range(") == 1

    namespace = {"runtime": runtime}
    for source in compilation["functions"].values():
        exec(compile(source, "formula_families.py", "exec"), namespace)
    exec(compile(driver, "pricing.py", "exec"), namespace)
    values = {"model.left": [None, None], "model.right": [None]}
    family_functions = {name: namespace[name] for name in compilation["functions"]}
    namespace["run_pricing"](values, family_functions)
    assert values == {"model.left": [1, 4], "model.right": [2]}


def test_distinct_row_axis_names_reject_future_source_row() -> None:
    plan, trace = _different_named_row_axes(future=True)
    with pytest.raises(CalculationBlocked, match="future-row formula prerequisite"):
        compile_mapped_families(plan, trace, lambda *_: "None")


def test_distinct_row_axis_names_do_not_merge_across_sheets() -> None:
    plan, trace = _different_named_row_axes(cross_sheet=True)
    compilation = compile_mapped_families(plan, trace, lambda *_: "None")
    with pytest.raises(CalculationBlocked, match="same-pass execution-cluster cycle"):
        render_grouped_driver(plan, compilation)


@pytest.mark.parametrize(("first_dependency", "second_dependency"), [
    (None, "G1"),
    (None, "J1"),
    ("J1", "G1"),
], ids=["scalar-bridge", "reverse-lag", "cell-cycle"])
def test_same_sheet_scalar_can_run_between_source_row_loops(
    first_dependency: str | None, second_dependency: str,
) -> None:
    plan = {"variables": {}, "equation_families": {}, "source_mappings": [],
            "execution_plan": {"passes": [{"pass_id": "calculation",
                "source_family_ids": ["after", "scalar", "before"]}]}}
    row_axes = [{"axis": "year", "dimension": 0, "source_coordinate": "row",
                 "origin": 1, "index_origin": 0}]
    for family_id, members in (("before", ["G1", "G2"]), ("scalar", ["H1"]), ("after", ["J1", "J2"])):
        scalar = family_id == "scalar"
        axes = [] if scalar else row_axes
        variable_id = f"model.{family_id}"
        plan["variables"][variable_id] = {
            "variable_id": variable_id, "role": "derived", "shape": [] if scalar else [2],
            "axes": [] if scalar else [{"name": "year"}], "dependencies": [],
            "equation_segments": [{"segment_id": family_id, "source_family_ids": [family_id],
                "equation_family_ids": [f"eq.{family_id}"],
                "execution": "scalar" if scalar else "vectorized",
                "index_axis": None if scalar else "year", "index_start": 0,
                "index_stop_exclusive": len(members)}],
            "source_extents": [{"ref": f"Calc!{':'.join(members)}", "role": "formula_output",
                "coordinate_mapping": {"kind": "scalar" if scalar else "row_ordinal", "axes": axes}}],
        }
        plan["source_mappings"].append({"source_family_id": family_id,
            "equation_family_id": f"eq.{family_id}", "variable_id": variable_id,
            "source_members": [f"Calc!{cell}" for cell in members], "index_mapping": {"axes": axes}})
        plan["equation_families"][f"eq.{family_id}"] = {
            "family_id": f"eq.{family_id}", "function_name": f"calculate_{family_id}"}

    trace = {"cells": [
        {"address": f"Calc!{cell}", "formula": formula, "role": "calculated_formula"}
        for cell, formula in (("G1", f"={first_dependency}" if first_dependency else "=1"),
                              ("G2", f"={second_dependency}+1"), ("H1", "=G1+2"),
                              ("J1", "=H1+4"), ("J2", "=G1+J1"))
    ], "edges": [
        {"consumer": f"Calc!{consumer}", "prerequisite": f"Calc!{prerequisite}",
         "relationship": "cell_reference"}
        for consumer, prerequisite in (("G1", first_dependency), ("G2", second_dependency), ("H1", "G1"),
                                       ("J1", "H1"), ("J2", "G1"), ("J2", "J1"))
        if prerequisite is not None
    ]}
    compilation = compile_mapped_families(plan, trace, lambda *_: "None")
    if first_dependency or second_dependency != "G1":
        with pytest.raises(CalculationBlocked, match="same-pass execution-cluster cycle"):
            render_grouped_driver(plan, compilation)
        return

    driver = render_grouped_driver(plan, compilation)
    before, scalar, after = compilation["emitted_schedule"]["calculation"]
    assert [before["families"], scalar["families"], after["families"]] == [["before"], ["scalar"], ["after"]]
    assert before["loop_cluster_id"] != after["loop_cluster_id"]
    assert driver.count("for _year in range(") == 2

    namespace = {"runtime": runtime}
    for source in compilation["functions"].values():
        exec(compile(source, "formula_families.py", "exec"), namespace)
    exec(compile(driver, "pricing.py", "exec"), namespace)
    values = {"model.before": [None, None], "model.scalar": None, "model.after": [None, None]}
    functions = {name: namespace[name] for name in compilation["functions"]}
    namespace["run_pricing"](values, functions)
    assert values == {"model.before": [1, 2], "model.scalar": 3, "model.after": [7, 8]}


def test_distinct_row_axis_names_do_not_merge_external_family() -> None:
    plan, trace = _different_named_row_axes()
    plan["variables"]["model.right"]["role"] = "external"
    schedule = _build_execution_schedule(plan, trace, build_source_cell_index(plan))
    assert schedule["physical_row_clusters"] == {}
    assert schedule["family_dependencies"]["family.left"] == ["family.right"]
    assert schedule["family_dependencies"]["family.right"] == ["family.left"]


@pytest.mark.parametrize("relationship", ["range_read", "cell_reference"])
def test_distinct_row_axis_names_need_direct_cell_proof(relationship: str) -> None:
    plan, trace = _different_named_row_axes()
    trace["edges"][1] = {"consumer": "Calc!H2", "prerequisite": "Calc!G1:G1",
                         "relationship": relationship}
    with pytest.raises(CalculationBlocked, match="non-cell dependency"):
        compile_mapped_families(plan, trace, lambda *_: "None")


def test_grouped_recurrence_buffers_each_state_step_before_commit() -> None:
    def variable(variable_id: str, output_range: str, seed_ref: str, family_id: str,
                 dependency: str) -> dict[str, object]:
        return {
            "variable_id": variable_id, "shape": [3], "role": "derived",
            "axes": [{"name": "step"}], "dependencies": [{"variable_id": dependency, "lag": 1}],
            "initial_condition": {"seed_ref": seed_ref, "logical_index": 0},
            "equation_segments": [{"segment_id": family_id, "source_family_ids": [family_id],
                "equation_family_ids": [f"eq.{family_id}"], "execution": "ascending_recurrence",
                "index_axis": "step", "index_start": 1, "index_stop_exclusive": 3,
                "recurrence_group": "coupled", "snapshot_before_update": True}],
            "source_extents": [{"ref": output_range, "role": "formula_output",
                "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "step",
                    "dimension": 0, "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}],
        }

    plan = {
        "variables": {
            "model.left": variable("model.left", "Main!C2:C3", "Main!C1", "source.left", "model.right"),
            "model.right": variable("model.right", "Main!D2:D3", "Main!D1", "source.right", "model.left"),
        },
        "equation_families": {
            "eq.source.left": {"family_id": "eq.source.left", "function_name": "left_step"},
            "eq.source.right": {"family_id": "eq.source.right", "function_name": "right_step"},
        },
        "source_mappings": [
            {"source_family_id": "source.left", "equation_family_id": "eq.source.left",
             "variable_id": "model.left", "source_members": ["Main!C2", "Main!C3"]},
            {"source_family_id": "source.right", "equation_family_id": "eq.source.right",
             "variable_id": "model.right", "source_members": ["Main!D2", "Main!D3"]},
        ],
        "execution_plan": {"passes": [{"pass_id": "state_projection",
            "source_family_ids": ["source.left", "source.right"]}]},
    }
    trace = {"cells": [
        {"address": "Main!C2", "formula": "=D1+1", "role": "calculated_formula"},
        {"address": "Main!C3", "formula": "=D2+1", "role": "calculated_formula"},
        {"address": "Main!D2", "formula": "=C1+2", "role": "calculated_formula"},
        {"address": "Main!D3", "formula": "=C2+3", "role": "calculated_formula"},
    ]}
    compilation = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")
    driver = render_grouped_driver(plan, compilation)
    assert driver.count("for _step in range(1, 3):") == 1
    assert "_pending.append" in driver
    assert driver.index("_pending.append") < driver.index("for _variable_id, _indices, _value in _pending:")

    namespace = {"runtime": runtime}
    for source in compilation["functions"].values():
        exec(compile(source, "formula_families.py", "exec"), namespace)
    exec(compile(driver, "pricing.py", "exec"), namespace)
    values = {"model.left": [1, None, None], "model.right": [2, None, None]}
    family_functions = {name: namespace[name] for name in compilation["functions"]}
    namespace["run_pricing"](values, family_functions)
    assert values["model.left"] == [1, 3, 4]
    assert values["model.right"] == [2, 3, 6]


def test_grouped_driver_interleaves_prior_state_and_current_year_dependencies() -> None:
    def annual(variable_id: str, column: str, family_id: str, *, recurrence: bool) -> dict[str, object]:
        start = 1 if recurrence else 0
        return {
            "variable_id": variable_id, "role": "derived", "shape": [4 if recurrence else 3],
            "axes": [{"name": "policy_year"}], "dependencies": [],
            "initial_condition": ({"seed_ref": f"Main!{column}1", "logical_index": 0}
                                  if recurrence else None),
            "equation_segments": [{"segment_id": family_id, "source_family_ids": [family_id],
                "equation_family_ids": [f"eq.{family_id}"], "execution":
                    "ascending_recurrence" if recurrence else "vectorized",
                "index_axis": "policy_year", "index_start": start,
                "index_stop_exclusive": 4 if recurrence else 3,
                "recurrence_group": "premium_states" if recurrence else None,
                "snapshot_before_update": recurrence}],
            "source_extents": [{"ref": f"Main!{column}{2 if recurrence else 1}:"
                                          f"{column}{4 if recurrence else 3}",
                "role": "formula_output", "coordinate_mapping": {"kind": "row_ordinal",
                    "axes": [{"axis": "policy_year", "dimension": 0,
                        "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}],
        }

    h_id, k_id = "premium.state_h", "premium.state_k"
    h_family, k_family = "source.h", "source.k"
    h_members = ["Main!A2", "Main!A3", "Main!A4"]
    k_members = ["Main!B1", "Main!B2", "Main!B3"]
    plan = {
        "variables": {
            h_id: annual(h_id, "A", h_family, recurrence=True),
            k_id: annual(k_id, "B", k_family, recurrence=False),
        },
        "equation_families": {
            "eq.source.h": {"family_id": "eq.source.h", "function_name": "advance_h"},
            "eq.source.k": {"family_id": "eq.source.k", "function_name": "calculate_k"},
        },
        "source_mappings": [
            {"source_family_id": h_family, "equation_family_id": "eq.source.h",
             "variable_id": h_id, "source_members": h_members,
             "index_mapping": {"axes": [{"axis": "policy_year", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}},
            {"source_family_id": k_family, "equation_family_id": "eq.source.k",
             "variable_id": k_id, "source_members": k_members,
             "index_mapping": {"axes": [{"axis": "policy_year", "dimension": 0,
                 "source_coordinate": "row", "origin": 1, "index_origin": 0}]}},
        ],
        "execution_plan": {"passes": [{"pass_id": "premium_projection", "order": 0,
            "source_family_ids": [h_family, k_family]}]},
    }
    trace = {"cells": [
        *[{"address": address, "formula": f"=B{row - 1}+1", "role": "calculated_formula"}
          for row, address in zip(range(2, 5), h_members)],
        *[{"address": address, "formula": f"=A{row}+10", "role": "calculated_formula"}
          for row, address in zip(range(1, 4), k_members)],
    ], "edges": [
        *[{"consumer": f"Main!A{row}", "prerequisite": f"Main!B{row - 1}",
           "relationship": "cell_reference"} for row in range(2, 5)],
        *[{"consumer": f"Main!B{row}", "prerequisite": f"Main!A{row}",
           "relationship": "cell_reference"} for row in range(2, 4)],
    ]}

    compilation = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")
    driver = render_grouped_driver(plan, compilation)
    assert "for _policy_year in range(0, 4):" in driver
    assert driver.index("_pending.append") < driver.index("for _variable_id, _indices, _value in _pending:")

    namespace = {"runtime": runtime}
    for source in compilation["functions"].values():
        exec(compile(source, "formula_families.py", "exec"), namespace)
    exec(compile(driver, "pricing.py", "exec"), namespace)
    values = {h_id: [1, None, None, None], k_id: [None, None, None]}
    functions = {name: namespace[name] for name in compilation["functions"]}
    namespace["run_pricing"](values, functions)

    assert values[h_id] == [1, 12, 23, 34]
    assert values[k_id] == [11, 22, 33]
    assert compilation["emitted_schedule"]["premium_projection"][0]["family_order"] == [h_family, k_family]


def test_106_year_projection_uses_one_named_axis_loop_and_family_function() -> None:
    years = 106
    members = [f"Main!B{row}" for row in range(1, years + 1)]
    trace = {"cells": [{"address": address, "formula": f"=A{index + 1}+10",
                        "role": "calculated_formula"}
                       for index, address in enumerate(members)]}
    plan = {
        "variables": {
            "input.premium_rate": {"variable_id": "input.premium_rate", "role": "raw",
                "kind": "projection_series", "shape": [years], "axes": [{"name": "policy_year"}],
                "dependencies": [], "equation_segments": [],
                "source_extents": [{"ref": f"Main!A1:A{years}", "role": "raw_input",
                    "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "policy_year",
                        "dimension": 0, "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
            "premium.gross_projection": {"variable_id": "premium.gross_projection", "role": "derived",
                "kind": "projection_series", "shape": [years], "axes": [{"name": "policy_year"}],
                "dependencies": [{"variable_id": "input.premium_rate", "lag": 0}],
                "equation_segments": [{"segment_id": "annual_projection", "source_family_ids": ["source.premium"],
                    "equation_family_ids": ["eq.premium"], "execution": "vectorized",
                    "index_axis": "policy_year", "index_start": 0, "index_stop_exclusive": years,
                    "recurrence_group": None, "snapshot_before_update": False}],
                "source_extents": [{"ref": f"Main!B1:B{years}", "role": "formula_output",
                    "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "policy_year",
                        "dimension": 0, "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}]},
        },
        "equation_families": {"eq.premium": {"family_id": "eq.premium", "function_name": "premium_projection_step"}},
        "source_mappings": [{"source_family_id": "source.premium", "equation_family_id": "eq.premium",
            "variable_id": "premium.gross_projection", "source_members": members}],
        "execution_plan": {"passes": [{"pass_id": "annual_projection", "source_family_ids": ["source.premium"]}]},
    }

    compilation = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")
    driver = render_grouped_driver(plan, compilation)

    assert compilation["compiled_member_count"] == years
    assert compilation["function_count"] == 1
    assert "for _policy_year in range(0, 106):" in driver
    assert driver.count("family_functions[") == 1
    assert "Main!" not in driver and "B1" not in driver

    namespace = {"runtime": runtime}
    for source in compilation["functions"].values():
        exec(compile(source, "formula_families.py", "exec"), namespace)
    exec(compile(driver, "pricing.py", "exec"), namespace)
    values = {"input.premium_rate": list(range(years)), "premium.gross_projection": [None] * years}
    family_functions = {name: namespace[name] for name in compilation["functions"]}
    namespace["run_pricing"](values, family_functions)
    assert values["premium.gross_projection"] == [rate + 10 for rate in range(years)]


def _markov_recurrence_fixture(steps):
    stop = steps + 1

    def state(variable_id: str, col: str, family_id: str, equation_id: str,
              dependency_id: str, seed: int, increment: int) -> dict[str, object]:
        return {
            "variable_id": variable_id, "role": "derived", "kind": "matrix", "shape": [stop],
            "axes": [{"name": "markov_step"}],
            "dependencies": [{"variable_id": dependency_id, "lag": 1}],
            "initial_condition": {"seed_ref": f"Main!{col}1", "logical_index": 0,
                                  "source_note": f"literal test seed {seed}"},
            "equation_segments": [{"segment_id": family_id, "source_family_ids": [family_id],
                "equation_family_ids": [equation_id], "execution": "ascending_recurrence",
                "index_axis": "markov_step", "index_start": 1, "index_stop_exclusive": stop,
                "recurrence_group": "two_state", "snapshot_before_update": True}],
            "source_extents": [{"ref": f"Main!{col}2:{col}{stop}", "role": "formula_output",
                "coordinate_mapping": {"kind": "row_ordinal", "axes": [{"axis": "markov_step",
                    "dimension": 0, "source_coordinate": "row", "origin": 1, "index_origin": 0}]}}],
        }

    left_id, right_id = "markov.state_left", "markov.state_right"
    left_family, right_family = "source.left", "source.right"
    left_members = [f"Main!C{row}" for row in range(2, stop + 1)]
    right_members = [f"Main!D{row}" for row in range(2, stop + 1)]
    trace = {"cells": [
        *[{"address": address, "formula": f"=D{row - 1}+1", "role": "calculated_formula"}
          for row, address in zip(range(2, stop + 1), left_members)],
        *[{"address": address, "formula": f"=C{row - 1}+2", "role": "calculated_formula"}
          for row, address in zip(range(2, stop + 1), right_members)],
    ]}
    plan = {
        "variables": {
            left_id: state(left_id, "C", left_family, "eq.left", right_id, 1, 1),
            right_id: state(right_id, "D", right_family, "eq.right", left_id, 2, 2),
        },
        "equation_families": {
            "eq.left": {"family_id": "eq.left", "function_name": "left_update"},
            "eq.right": {"family_id": "eq.right", "function_name": "right_update"},
        },
        "source_mappings": [
            {"source_family_id": left_family, "equation_family_id": "eq.left",
             "variable_id": left_id, "source_members": left_members},
            {"source_family_id": right_family, "equation_family_id": "eq.right",
             "variable_id": right_id, "source_members": right_members},
        ],
        "execution_plan": {"passes": [{"pass_id": "markov_recurrence",
            "source_family_ids": [left_family, right_family]}]},
    }

    return plan, trace


def test_104_step_markov_projection_uses_snapshot_recurrence_loop() -> None:
    steps = 104
    left_id, right_id = "markov.state_left", "markov.state_right"
    plan, trace = _markov_recurrence_fixture(steps)
    compilation = compile_mapped_families(plan, trace, lambda name, sheet, owner: "None")
    driver = render_grouped_driver(plan, compilation)

    assert compilation["compiled_member_count"] == 2 * steps
    assert compilation["function_count"] == 2
    assert driver.count("for _markov_step in range(1, 105):") == 1
    assert "_pending.append" in driver
    assert driver.index("_pending.append") < driver.index("for _variable_id, _indices, _value in _pending:")
    assert "Main!" not in driver

    namespace = {"runtime": runtime}
    for source in compilation["functions"].values():
        exec(compile(source, "formula_families.py", "exec"), namespace)
    exec(compile(driver, "pricing.py", "exec"), namespace)
    values = {left_id: [1] + [None] * steps, right_id: [2] + [None] * steps}
    family_functions = {name: namespace[name] for name in compilation["functions"]}
    namespace["run_pricing"](values, family_functions)

    expected_left, expected_right = [1], [2]
    for _ in range(steps):
        next_left, next_right = expected_right[-1] + 1, expected_left[-1] + 2
        expected_left.append(next_left)
        expected_right.append(next_right)
    assert values[left_id] == expected_left
    assert values[right_id] == expected_right


def test_external_formula_extent_is_indexed_as_an_input_not_an_emitted_family() -> None:
    plan = {"variables": {
        "external.ci_rate": {
            "variable_id": "external.ci_rate", "role": "external", "shape": [3],
            "axes": [{"name": "attained_age"}], "source_extents": [{
                "ref": "Rates!W5:W7", "role": "formula_output",
                "coordinate_mapping": {"kind": "row_ordinal", "axes": [{
                    "axis": "attained_age", "dimension": 0, "source_coordinate": "row",
                    "origin": 5, "index_origin": 0}]},
            }],
        }
    }, "source_mappings": [], "array_mappings": []}

    index = build_source_cell_index(plan)

    assert index[("rates", 5, 23)] == [
        SourceCell("external.ci_rate", (0,), ("attained_age",), "external_boundary_input")]
    assert index[("rates", 7, 23)][0].indices == (2,)


def test_shared_groups_carry_operand_bindings_before_python_rendering(monkeypatch):
    from copy import deepcopy

    from excel_parity_support import build_plan
    from excel_to_act.steps.step3.calculation import ExcelError
    from excel_to_act.steps.step4 import modular_compiler as compiler

    formulas = ["=IF(A1, A1+Rate, #DIV/0!)", "=IF(A2, A2+Rate, #DIV/0!)",
                "=IF($A3, $A3+Rate, #DIV/0!)", "=IF(A4, A4+Rate, #DIV/0!)"]
    trace = {"source_sha256": "fixture", "cells": [
        {"address": f"Main!B{row}", "formula": formula, "role": "calculated_formula"}
        for row, formula in enumerate(formulas, 1)
    ]}
    plan, _ = build_plan(trace, {"one": "Main!A1", "two": "Main!A2", "three": "Main!A3",
                                 "vector": "Main!A4:A5", "rate": "Main!D1"},
                         {"out": "Main!B1:B4"})
    names = {"rate": {"kind": "variable", "variable_id": "rate", "indices": []}}
    bound = compiler.bind_mapped_families(plan, trace, named_bindings=names)
    first, second, mixed, vector = bound["formula_members"].values()
    assert first["group"] == second["group"]
    assert len({first["group"], mixed["group"], vector["group"]}) == 3
    assert first["raw_slots"] == ("one",) and second["raw_slots"] == ("two",)
    assert first["named_bindings"] == names
    assert first["value_type"] is None and first["shape"] == ()
    rows, = vector["reference_bindings"].values()
    assert [(cell.variable_id, cell.indices) for cell in rows[0]] == [("vector", (0,))]
    assert first["formula"][2][2] == ("literal", ExcelError("#DIV/0!"))

    renamed = deepcopy(plan)
    renamed["equation_families"][0]["function_name"] = "changed_format"
    render = compiler.compile_formula_function

    def new_format(*args, **kwargs):
        return render(*args, **kwargs).replace("return ", "return  ")

    monkeypatch.setattr(compiler, "compile_formula_function", new_format)
    compiled = compiler.compile_mapped_families(
        renamed, trace, lambda *_: "values['rate']", named_bindings=names)
    assert "return  " in compiled["functions"]["changed_format"]
    assert compiled["group_signatures"] == bound["group_signatures"]
    assert compiler.grouped_execution(renamed, compiled) == compiler.grouped_execution(plan, bound)


def test_legacy_row_anchors_keep_coincident_references_in_distinct_groups():
    from excel_parity_support import build_plan
    from excel_to_act.schemas.step3_ontology import Formula
    from excel_to_act.steps.step3.operators import formula_program, lower_program
    from excel_to_act.steps.step4.modular_compiler import bind_mapped_families

    trace = {"source_sha256": "fixture", "cells": [
        {"address": "Main!B1", "role": "calculated_formula", "formula": "=A1+1"},
        {"address": "Main!B2", "role": "calculated_formula", "formula": "=A$1+1"},
    ]}
    plan, _ = build_plan(trace, {"source": "Main!A1"}, {"out": "Main!B1:B2"})
    programs = {}
    for row, member in enumerate(trace["cells"], 1):
        address, expression = member["address"], member["formula"]
        program = formula_program(expression, address, projection=False)
        del program["args"][0]["column_relative"]
        rule = Formula(family_id="out", origin=address, fill=address, expression=expression, program=program)
        programs[f"main!B{row}"] = lower_program(rule.program, row, keep_anchors=True)
    bound = bind_mapped_families(plan, trace, programs)
    assert {member["group"] for member in bound["formula_members"].values()} == {0, 1}


@pytest.mark.parametrize("columns", [1, 2])
def test_cumulative_sum_reuses_contiguous_reference_bindings(monkeypatch, columns):
    from excel_parity_support import build_plan
    from excel_to_act.steps.step4 import modular_compiler as compiler

    input_end, output = ("A", "B") if columns == 1 else ("B", "C")
    trace = {"source_sha256": "fixture", "cells": [
        {"address": f"Main!{output}{row}", "formula": f"=SUM($A$1:{input_end}{row})", "role": "calculated_formula"}
        for row in range(1, 9)
    ]}
    plan, _ = build_plan(trace, {"source": f"Main!A1:{input_end}8"}, {"out": f"Main!{output}1:{output}8"})
    original = compiler._resolved_source_cells

    def forbid_expansion(reference, *args, **kwargs):
        assert reference.single, "A contiguous reference should not build a per-cell matrix"
        return original(reference, *args, **kwargs)

    monkeypatch.setattr(compiler, "_resolved_source_cells", forbid_expansion)
    compiled = compiler.compile_mapped_families(plan, trace, lambda *_: "None")
    scope = {"runtime": runtime}
    for body in compiled["functions"].values():
        exec(body, scope)
    exec(compiler.render_grouped_driver(plan, compiled), scope)
    inputs = list(range(1, 9)) if columns == 1 else [[row, row] for row in range(1, 9)]
    values = {"source": inputs, "out": [None] * 8}
    scope["run_pricing"](values, {name: scope[name] for name in compiled["functions"]})
    assert values["out"] == [columns * total for total in (1, 3, 6, 10, 15, 21, 28, 36)]


def test_compact_vector_proof_checks_the_interior_binding():
    from copy import deepcopy

    from excel_parity_support import build_plan
    from excel_to_act.steps.step4.modular_compiler import bind_mapped_families

    trace = {"source_sha256": "fixture", "cells": [
        {"address": "Main!B1", "formula": "=SUM(A1:A3)", "role": "calculated_formula"}
    ]}
    plan, _ = build_plan(trace, {"source": "Main!A1:A3"}, {"out": "Main!B1"})
    bound = bind_mapped_families(plan, trace)
    source, = bound["formula_members"]["main!B1"]["reference_bindings"].values()
    assert [row[0].indices for row in source.rows(bound["source_index"])] == [(0,), (1,), (2,)]

    split, _ = build_plan(trace, {"source": "Main!A1:A3", "middle": "Main!A2"}, {"out": "Main!B1"})
    extents = split["variables"][0]["source_extents"]
    extents.append(deepcopy(extents[0]))
    extents[0]["ref"], extents[1]["ref"] = "Main!A1", "Main!A3"
    bound = bind_mapped_families(split, trace)
    rows, = bound["formula_members"]["main!B1"]["reference_bindings"].values()
    assert [row[0].variable_id for row in rows] == ["source", "middle", "source"]
    assert [row[0].indices for row in rows] == [(0,), (), (2,)]
    compiled = compile_mapped_families(split, trace, lambda *_: "None")
    scope = {"runtime": runtime}
    exec(compiled["functions"]["calculate_out"], scope)
    refs = compiled["source_family_bindings"]["out"]
    assert scope["calculate_out"]({"source": [1, None, 3], "middle": 10}, refs) == 14
