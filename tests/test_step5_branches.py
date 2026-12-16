import json

import pytest

from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step5.branches import branch_coverage, verified_exception_tests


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


def test_exception_probe_is_formally_verified_outside_coverage(tmp_path):
    catalog = {"sites": {"err": {"arms": ["value", "fallback"], "origin": "Premium!BY11"}},
               "exclusions": {}, "exception_tests": {"err/fallback": "Only reachable on an injected Excel error."}}
    probe = {"source_sha256": "a" * 64, "forced_cell": "Premium!BQ11", "forced_value": {"excel_error": "#N/A"},
             "cell": "Premium!BY11", "original_formula": "=IFERROR(BQ11,\"\")",
             "control": {"Premium!BQ11": 0.0, "Premium!BY11": 0.0},
             "excel": "", "python": "", "match": True, "included_in_coverage": False}
    path = tmp_path / "fault.json"
    path.write_text(json.dumps(probe), encoding="utf-8")

    result = verified_exception_tests(catalog, [path])
    assert result == {"status": "pass", "included_in_coverage": False, "verified_arms": ["err/fallback"],
                      "probes": [{"path": str(path), "cell": "Premium!BY11", "forced_cell": "Premium!BQ11",
                                  "source_sha256": "a" * 64}]}
    assert verified_exception_tests({"sites": {}, "exceptions": {}}, [])["status"] == "not_applicable"
    verified = branch_coverage(catalog, [("saved", {"err": 1})], verified_exceptions=result["verified_arms"])
    assert verified["status"] == "pass" and verified["gaps"] == []
    assert verified["covered"] == 1 and verified["exception_verified"] == ["err/fallback"]

    with pytest.raises(ValueError, match="missing for"):
        verified_exception_tests(catalog, [])
    for invalid in ({"included_in_coverage": True}, {"match": False}, {"excel": "", "python": "0"}):
        data = dict(probe, **invalid)
        path.write_text(json.dumps(data), encoding="utf-8")
        with pytest.raises(ValueError):
            verified_exception_tests({"sites": {}, "exclusions": {}}, [path])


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
