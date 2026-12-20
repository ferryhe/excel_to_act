import json
from unittest.mock import Mock

import pytest

from excel_to_act.steps.step5.scenario_excel import _capture_open_book, compare_scenario


def test_scenarios_replace_rates_before_each_calculation_and_capture_typed_cells(tmp_path):
    excel = Mock(Calculation=-4135, CalculationState=0, AutomationSecurity=3, EnableEvents=False)
    raw_input = Mock(HasFormula=False)
    rate_vector = Mock(HasFormula=False)
    captured_range = Mock(Value2=((None, -2146826246, "#N/A"),))
    target = Mock()
    main = Mock()
    main.Range.side_effect = {
        "A1:A1": raw_input, "D1:F1": captured_range, "C1:C1": target,
    }.__getitem__
    rates = Mock()
    rates.Range.side_effect = {"A1:A2": rate_vector}.__getitem__
    book = Mock()
    book.Worksheets.Item.side_effect = {"Main": main, "Rates": rates}.__getitem__

    scenarios = [
        {"case_id": name, "inputs": {"Main!A1": raw},
         "rates": {"Rates!A1": first, "Rates!A2": second},
         "targets": {"GP": "Main!C1"}}
        for name, raw, first, second in [
            ("single", 0, 0.00001267605296480565, 0.25),
            ("combined", 7, 0.5, 0.75),
        ]
    ]
    pending = iter(scenarios)

    def calculate():
        case = next(pending)
        assert raw_input.Value2 == case["inputs"]["Main!A1"]
        assert rate_vector.Value2 == tuple((rate,) for rate in case["rates"].values())
        target.Value2 = sum(case["rates"].values()) + raw_input.Value2

    excel.CalculateFullRebuild.side_effect = calculate
    _capture_open_book(excel, book, scenarios, ["Main!D1:F1"], tmp_path, "source-hash")

    assert excel.CalculateFullRebuild.call_count == 2
    for case in scenarios:
        record = json.loads((tmp_path / f"{case['case_id']}.json").read_text(encoding="utf-8"))
        assert record["inputs"] == case["inputs"]
        assert record["rates"] == case["rates"]
        assert record["targets"] == {"GP": sum(case["rates"].values()) + case["inputs"]["Main!A1"]}
        assert record["cells"] == {"Main!D1": None, "Main!E1": {"excel_error": "#N/A"},
                                   "Main!F1": "#N/A"}
        assert record["macros_executed"] is False
        assert record["engine_settings"] == {"xlm_preflight": "clear", "automation_security": 3,
                                              "events_enabled": False}
        assert record["calculation_state"] == 0
        assert record["source_sha256"] == "source-hash"


def test_scenario_rejects_cached_formula_as_a_raw_input(tmp_path):
    excel = Mock(Calculation=-4135)
    book = Mock()
    book.Worksheets.Item.return_value.Range.return_value = Mock(HasFormula=True, Value2=7)
    scenarios = [{"case_id": "invalid", "inputs": {"Main!A1": 5}, "rates": {}, "targets": {}}]

    with pytest.raises(ValueError, match="Expected a literal Excel input at Main!A1"):
        _capture_open_book(excel, book, scenarios, [], tmp_path, "source-hash")

    excel.CalculateFullRebuild.assert_not_called()
    assert not list(tmp_path.iterdir())


@pytest.fixture
def comparison_records():
    request = {"case_id": "changed", "inputs": {"Main!A1": 0}, "rates": {"Rates!A1": 0.125},
               "targets": {"GP": "Premium!J1"}}
    native = {"case_id": "changed", "source_sha256": "source-hash", "macros_executed": False,
              "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
              "calculation_state": 0, "inputs": {"MAIN!A1": 0.0}, "rates": {"rates!A1": 0.125},
              "targets": {"GP": 100.0}, "cells": {"Premium!J1": 100.0, "Main!B3": 0.0}}
    model = {"case_id": "changed", "inputs": {"main!A1": 0}, "rates": {"Rates!A1": 0.125},
             "targets": {"GP": 100}, "cells": {"premium!J1": 100, "main!B3": 5e-13}}
    return request, native, model, ["Premium!J1", "Main!B3"]


def test_compare_scenario_counts_targets_once_and_uses_absolute_and_relative_tolerance(
    comparison_records,
):
    result = compare_scenario(*comparison_records, source_sha256="source-hash")
    assert result == {"status": "pass", "exact": 1, "within_tolerance": 1,
                      "mismatches": [], "max_abs": 5e-13}
    model = comparison_records[2]
    model["cells"]["premium!J1"] = model["targets"]["GP"] = 100 + 2e-11
    result = compare_scenario(*comparison_records, source_sha256="source-hash")
    assert result["status"] == "pass"
    assert result["within_tolerance"] == 2
    assert result["max_abs"] == model["targets"]["GP"] - 100


def test_compare_scenario_rejects_literal_drift_target_drift_and_matching_errors(
    comparison_records,
):
    _, native, model, _ = comparison_records
    native["rates"]["rates!A1"] += 1e-15
    model["inputs"]["main!A1"] = "0"
    model["targets"]["GP"] += 1e-11
    native["cells"]["Main!B3"] = model["cells"]["main!B3"] = {"excel_error": "#N/A"}

    result = compare_scenario(*comparison_records, source_sha256="source-hash")
    assert result["status"] == "fail"
    assert [item["kind"] for item in result["mismatches"]] == ["inputs", "rates", "target", "cell"]
    assert (result["exact"], result["within_tolerance"]) == (1, 0)


@pytest.mark.parametrize(("record", "field", "value", "message"), [
    (1, "source_sha256", "different", "source SHA-256"),
    (2, "case_id", "different", "Scenario IDs"),
    (1, "calculation_state", 1, "completed native rebuild"),
    (1, "macros_executed", True, "macros disabled"),
    (1, "engine_settings", {}, "macros disabled"),
    (1, "targets", {}, "target names"),
    (2, "rates", {}, "rates addresses"),
    (2, "cells", {"premium!J1": 100}, "missing active cell Main!B3"),
])
def test_compare_scenario_requires_matching_complete_records(
    comparison_records, record, field, value, message,
):
    comparison_records[record][field] = value
    with pytest.raises(ValueError, match=message):
        compare_scenario(*comparison_records, source_sha256="source-hash")


@pytest.mark.parametrize(("active", "message"), [
    ([], "At least one active formula"),
    (["Premium!J1", "premium!J1"], "Duplicate scenario address"),
    (["Main!B3"], "target GP is missing"),
    (["Premium!j1", "Main!B3"], "missing active cell Premium!j1"),
])
def test_compare_scenario_validates_active_addresses(comparison_records, active, message):
    request, native, model, _ = comparison_records
    with pytest.raises(ValueError, match=message):
        compare_scenario(request, native, model, active, source_sha256="source-hash")


def test_compare_scenario_requires_at_least_one_target(comparison_records):
    for record in comparison_records[:3]:
        record["targets"] = {}
    with pytest.raises(ValueError, match="At least one scenario target"):
        compare_scenario(*comparison_records, source_sha256="source-hash")
