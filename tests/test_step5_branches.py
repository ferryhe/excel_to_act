import pytest

from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step5.branches import branch_coverage


def test_design_exceptions_do_not_inflate_the_measured_coverage():
    catalog = {"sites": {"rate": {"arms": ["true", "false"]}}, "exclusions": {}}
    hits = [("saved", {"rate": 1})]
    result = branch_coverage(catalog, hits)
    assert result["gaps"] == ["rate/false"] and result["status"] == "blocked"
    catalog["exclusions"] = {"rate/false": "Fixed selector in this product."}
    result = branch_coverage(catalog, hits)
    assert result["status"] == "pass" and result["covered"] == 1 and result["both"] == 0
    with pytest.raises(ValueError, match="stale"):
        branch_coverage(catalog, hits + [("second", {"rate": 3})])
    for invalid in (None, {"rate": True}, {"rate": 4}, {"unknown": 2}):
        with pytest.raises(ValueError):
            branch_coverage(catalog, [("saved", invalid)])


def test_branch_masks_are_local_lazy_and_include_fallback_outcomes():
    hits = {}
    for flag in [True, False]:
        runtime.excel_if(lambda: flag, lambda: 1, lambda: 0, hits=hits, site="choice")
    assert runtime.excel_iferror(lambda: runtime.ExcelError("#REF!"), lambda: 9, hits=hits, site="err") == 9
    assert runtime.excel_ifna(lambda: 7, lambda: 1/0, hits=hits, site="na") == 7
    assert hits == {"choice": 3, "err": 2, "na": 1}


def test_annuity_lookup_does_not_demand_an_unselected_return_value():
    matrix = [["40Male", runtime.PendingFormula(1)], ["50Female", 0.75]]
    ref = runtime.logical_reference(matrix, (0, 0), (2, 2))
    assert runtime.vlookup(lambda: "50female", lambda: ref, lambda: 2, lambda: False) == 0.75
    assert runtime.binary("=", lambda: "Starting Age", lambda: "Starting age") is True
    assert runtime.pv(lambda: 0, lambda: 12, lambda: 100) == -1200
    assert runtime.pv(lambda: 0.01, lambda: 12, lambda: 100) == pytest.approx(-1125.507747348464)
