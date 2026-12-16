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


@pytest.fixture
def fault_case(tmp_path):
    from excel_to_act.steps.conversion_workflow import hash_file

    site = "cost:1:iferror"
    arm = site + "/fallback"
    spec = dict(case_id="saved", reason="Injected error", forced_cell="Premium!BQ11",
                forced_value={"excel_error": "#N/A"}, expected="")
    catalog = {"sites": {site: {"arms": ["normal", "fallback"], "origin": "Premium!BY11",
                                "formula": '=IFERROR(BQ11,"")'}},
               "exclusions": {}, "exception_tests": {arm: spec}}
    control = {"Premium!BQ11": 0.0, "Premium!BY11": 0.0}
    result = tmp_path / "result.json"
    result.write_text(json.dumps({"cells": control, "branch_hits": {site: 1}}), encoding="utf-8")
    context = dict(source_sha256="a"*64, bundle_manifest_sha256="b"*64,
                   records=[{"case_id": "saved", "model_result": {"path": str(result), "sha256": hash_file(result)}}])
    probe = dict(arm=arm, source_sha256=context["source_sha256"], bundle_manifest_sha256=context["bundle_manifest_sha256"],
                 case_id="saved", forced_cell="Premium!BQ11", forced_value={"excel_error": "#N/A"},
                 cell="Premium!BY11", original_formula='=IFERROR(BQ11,"")', control=control,
                 excel="", python="", match=True, included_in_coverage=False, branch_hits={site: 2})
    path = tmp_path / "fault.json"
    path.write_text(json.dumps(probe), encoding="utf-8")
    return catalog, context, path, probe


def test_exception_probe_is_formally_verified_outside_coverage(fault_case):
    from excel_to_act.steps.conversion_workflow import hash_file

    catalog, context, path, probe = fault_case
    result = verified_exception_tests(catalog, [path], **context)
    assert result["verified_arms"] == [probe["arm"]]
    assert result["probes"][0]["sha256"] == hash_file(path)
    hits = [("saved", {"cost:1:iferror": 1})]
    assert branch_coverage(catalog, hits)["status"] == "blocked"
    verified = branch_coverage(catalog, hits, verified_exceptions=result["verified_arms"])
    assert verified["status"] == "pass" and verified["gaps"] == []
    assert verified["covered"] == 1 and verified["outcomes"] == 2
    with pytest.raises(ValueError, match="missing for"):
        verified_exception_tests(catalog, [], **context)
    with pytest.raises(ValueError, match="duplicate"):
        verified_exception_tests(catalog, [path, path], **context)
    with pytest.raises(ValueError, match="undeclared"):
        verified_exception_tests({**catalog, "exception_tests": {}}, [path], **context)
    with pytest.raises(ValueError, match="fallback"):
        branch_coverage({**catalog, "exclusions": {probe["arm"]: "skip"}}, hits)
    with pytest.raises(ValueError, match="stale"):
        branch_coverage(catalog, [("saved", {"cost:1:iferror": 3})], verified_exceptions=result["verified_arms"])


@pytest.mark.parametrize("change", [
    {"source_sha256": "d"*64}, {"bundle_manifest_sha256": "e"*64}, {"case_id": "other"},
    {"forced_cell": "Premium!BR11"}, {"cell": "Premium!BY12"}, {"arm": "cost:1:iferror/normal"},
    {"forced_value": 0}, {"forced_value": {"excel_error": "#VALUE!"}}, {"original_formula": "=1"},
    {"included_in_coverage": True}, {"match": False}, {"match": 1}, {"excel": "", "python": "0"},
    {"excel": 0, "python": 0}, {"control": {}}, {"control": {"Premium!BQ11": 2, "Premium!BY11": 0}},
    {"branch_hits": {}}, {"branch_hits": {"cost:1:iferror": 1}},
])
def test_unrelated_or_incomplete_probe_fails(fault_case, change):
    catalog, context, path, probe = fault_case
    path.write_text(json.dumps({**probe, **change}), encoding="utf-8")
    with pytest.raises(ValueError):
        verified_exception_tests(catalog, [path], **context)


@pytest.mark.parametrize("address", ["Premium!$BQ$11", "'Premium'!BQ11"])
def test_exception_control_resolves_declared_address_spelling(fault_case, address):
    from excel_to_act.steps.conversion_workflow import hash_file

    catalog, context, path, probe = fault_case
    spec = catalog["exception_tests"][probe["arm"]]
    spec["forced_cell"] = probe["forced_cell"] = address
    model = context["records"][0]["model_result"]
    result = path.with_name("result.json")
    result.write_text(json.dumps({"raw_inputs": {"premium!BQ11": 2}, "cells": {"premium!BY11": 2},
                                  "branch_hits": {"cost:1:iferror": 1}}), encoding="utf-8")
    model["sha256"] = hash_file(result)
    probe["control"] = {address: 2, "Premium!BY11": 2}
    path.write_text(json.dumps(probe), encoding="utf-8")
    assert verified_exception_tests(catalog, [path], **context)["verified_arms"] == [probe["arm"]]

    for control in ({"Premium!BQ11": 2, "Premium!BY11": 2},
                    {address: probe["forced_value"], "Premium!BY11": 2}):
        path.write_text(json.dumps({**probe, "control": control}), encoding="utf-8")
        with pytest.raises(ValueError, match="control differs"):
            verified_exception_tests(catalog, [path], **context)


@pytest.mark.parametrize(("evaluate", "decisive"), [(runtime.excel_and, False), (runtime.excel_or, True)])
def test_logical_operators_read_every_argument_in_a_normal_case(evaluate, decisive):
    hits = {}
    assert evaluate(lambda: decisive, lambda: runtime.excel_if(
        lambda: True, lambda: True, lambda: False, hits=hits, site="condition")) is decisive
    assert hits == {"condition": 1}


def test_logical_tables_ignore_reference_text_and_report_first_error_in_row_order():
    table = runtime.ColumnOverlayTable(row_count=2, column_count=2, columns={
        1: ["TRUE", runtime.ExcelError("#REF!")], 2: [runtime.ExcelError("#N/A"), False],
    })
    assert runtime.excel_or(lambda: table) == runtime.ExcelError("#N/A")
    assert runtime.excel_or(lambda: runtime.logical_reference_operand("TRUE")) == runtime.ExcelError("#VALUE!")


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
