"""Check execution plans against alternate paths, variable inputs and lazy errors."""

import pytest

from excel_to_act.steps.step3.calculation import CellRange
from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step4.execution_plan import execution_plan, optimize_families
from excel_to_act.steps.step5.branches import branch_coverage


def test_contradictory_guards_require_all_readers_and_do_not_waive_coverage():
    def condition(text):
        return ("binary", "=", ("name", "Payment"), ("literal", text))

    one = ("literal", 1)
    calls = [("s!A1", "amount"), ("s!B1", "output"), ("s!C1", "other")]
    names = {"annual": {"kind": "variable", "variable_id": "amount"}}
    programs = {
        "s!A1": ("call", "IF", [condition("Annually"), one, one], "amount:1:if"),
        "s!B1": ("call", "IF", [condition("annually"), one, ("name", "Annual")], "output:1:if"),
        "s!C1": one,
    }
    targets = {"Result": "output"}
    order, conflicts = execution_plan(programs, calls, names, targets)
    assert order == [1]
    assert conflicts["amount:1:if/true"]["readers"] == ["output"]
    catalog = {"guard_conflicts": conflicts, "exclusions": {}, "sites": {
        "amount:1:if": {"arms": ["true", "false"]}, "error": {"arms": ["normal", "fallback"]},
        "other": {"arms": ["true", "false"]}}}
    report = branch_coverage(catalog, [("case", {"amount:1:if": 2, "error": 1, "other": 1})])
    assert report["status"] == "blocked" and report["covered"] == 3
    assert report["reachability"]["outcomes_without_conflicts"] == 5
    assert report["reachability"]["unknown"] == ["other/false"]
    assert report["reachability"]["unobserved_error_handlers"] == ["error/fallback"]
    with pytest.raises(ValueError, match="contradicts"):
        branch_coverage(catalog, [("hit", {"amount:1:if": 1})])
    assert execution_plan(programs, calls, names, {**targets, "Amount": "amount"})[1] == {}
    for alternative in [("reference", CellRange("S", 1, 1, 1, 1)),
                        ("call", "INDIRECT", [("name", "Field")]),
                        ("name", "Table")]:
        names["table"] = {"kind": "table", "columns": {"1": [{"variable_id": "amount"}]}}
        programs["s!C1"] = alternative
        assert execution_plan(programs, calls, names, targets)[1] == {}


def test_postorder_keeps_fallback_and_dynamic_table_columns_lazy():
    calls = [("s!A1", "first"), ("s!A2", "second"), ("s!B1", "result"), ("s!C1", "fallback")]
    area = ("reference", CellRange("S", 1, 1, 2, 1))
    fallback = ("reference", CellRange("S", 1, 3, 1, 3))
    programs = {k: ("literal", 0) for k, _ in calls}
    programs["s!B1"] = ("call", "IFERROR", [("call", "SUM", [area]), fallback], "site")
    assert execution_plan(programs, calls, {}, {"Out": "result"})[0] == [0, 1, 2]
    programs["s!B1"] = ("call", "VLOOKUP", [("literal", 0), area, ("literal", 1)])
    assert execution_plan(programs, calls, {}, {"Out": "result"})[0] == [2]
    programs["s!B1"] = ("call", "OFFSET", [area, ("literal", 1), ("literal", 0)])
    assert execution_plan(programs, calls, {}, {"Out": "result"})[0] == [2]


def test_conditional_sum_demands_only_matching_result_slots():
    selector = "active"
    keys = ["active", "other"]
    values = [10, runtime.PendingFormula(3)]

    def result(position):
        return runtime.literal(values[position])

    arguments = [
        lambda: runtime.CriteriaRange((2, 1), result),
        lambda: runtime.CriteriaRange((2, 1), keys.__getitem__),
        lambda: selector,
    ]
    assert runtime.conditional_aggregate("SUMIFS", *arguments) == 10
    selector = "other"
    with pytest.raises(runtime.FormulaRequired) as pending:
        runtime.conditional_aggregate("SUMIFS", *arguments)
    assert pending.value.args == (3,)
    values[1] = runtime.ExcelError("#N/A")
    assert runtime.conditional_aggregate("SUMIFS", *arguments) == runtime.ExcelError("#N/A")
    selector = "active"
    assert runtime.conditional_aggregate("SUMIFS", *arguments) == 10


def test_invariants_do_not_cross_requests_or_skip_pending_values():
    layout = {
        "calls": [], "variable_shapes": {"amount": [], "fixed": []},
        "named_bindings": {k: {"kind": "variable", "variable_id": k} for k in ("amount", "fixed")},
        "variable_contract": {"mutable": {"Amount": {"bindings": [{"address": "s!A1"}]}},
                              "external_specs": {}},
        "raw_bindings": [{"variable_id": "amount", "address": "s!A1"},
                         {"variable_id": "fixed", "address": "s!A2"}],
    }
    functions = {"f": """def f(values, refs, i0):
    return runtime.binary('+', lambda: runtime.logical_reference(values[refs[0]], (i0,), ()),
        lambda: runtime.binary('*', lambda: runtime.lookup_name(values, 'amount'),
        lambda: runtime.lookup_name(values, 'fixed')))
""", "g": """def g(values, refs):
    return runtime.binary('+', lambda: runtime.lookup_name(values, 'fixed'), lambda: runtime.literal(1))
"""}
    stats = optimize_families(functions, layout, {})
    assert stats["shared_expressions"] == stats["request_expressions"] == 1
    ns = {"runtime": runtime}
    exec("\n".join(functions.values()), ns)
    shared = {}
    for amount in (3, 8, 3):
        values = {"__shared__": shared, "__invariants__": {}, "amount": amount, "fixed": 2,
                  "__names__": layout["named_bindings"], "rates": [1, 2]}
        assert [ns["f"](values, ["rates"], i) for i in (0, 1)] == [2*amount+1, 2*amount+2]
        assert ns["g"](values, []) == 3
    assert len(shared) == 1
    cache = {}
    assert runtime.once(cache, 0, lambda: runtime.PendingFormula(1)).slot == 1
    assert runtime.once(cache, 0, lambda: 7) == 7
    assert runtime.once(cache, 0, lambda: 1/0) == 7
