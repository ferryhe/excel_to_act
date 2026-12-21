from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
import pytest

from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.views import studio_inputs as inputs


def test_trace_starts_at_selected_output_and_keeps_low_frequency_named_inputs(tmp_path):
    book = Workbook()
    sheet = book.active
    for n in range(1, 71):
        sheet[f"A{n}"] = n
        book.defined_names.add(DefinedName(f"Field_{n}", attr_text=f"Sheet!A{n}"))
    sheet["B1"] = "=SUM(A1:A69)"
    sheet["C1"], sheet["D1"] = "Units", 3
    sheet["B2"] = "=B1*D1"
    sheet["B3"] = "=A70*5"
    sheet["B4"] = "=AVERAGE(A1:A2)"
    path = tmp_path / "model.xlsx"
    book.save(path)
    book.close()
    evidence = inputs._trace(path, ["Sheet!B2"])
    assert {x["name"] for x in evidence["fields"] if x["name"]} == {f"Field_{n}" for n in range(1, 70)}
    assert evidence["namedCount"] == 69 and evidence["candidateCount"] == 70
    assert any(x["address"] == "Sheet!D1" and "Units" in x["labels"] for x in evidence["fields"])
    assert [x["name"] for x in inputs._trace(path, ["Sheet!B3"])["fields"]] == ["Field_70"]
    assert {x["name"] for x in inputs._trace(path, ["Sheet!B4"])["fields"]} == {"Field_1", "Field_2"}


def test_only_valid_sensitive_model_points_are_recommended(tmp_path, monkeypatch):
    source = tmp_path / "test.xlsx"
    source.write_bytes(b"test")
    digest = wf.hash_file(source)
    fields = [{"address": key, "role": role, "base": 1, "options": [2]}
              for key, role in [("x", "model_point"), ("y", "conditional"), ("z", "model_point"),
                                ("unchanged", "model_point"), ("error", "model_point")]]
    drift = False

    def capture(path, cases, ranges, *, output, check_validation):
        assert check_validation and cases[0]["inputs"] == cases[-1]["inputs"]
        for case in cases:
            changed = [a for a, v in case["inputs"].items() if v != 1]
            assert len(changed) == int(case["case_id"].startswith("probe"))
            total = 5 if not changed or changed == ["unchanged"] else 6
            if drift and case["case_id"] == "restore":
                total = 7
            data = {**case, "targets": {"out": {"excel_error": "#N/A"} if changed == ["error"] else total},
                    "macros_executed": False, "calculation_state": 0, "source_sha256": digest, "validation": {"z": changed != ["z"]},
                    "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False}}
            (output / (case["case_id"] + ".json")).write_bytes(wf.json_bytes(data))

    monkeypatch.setattr(inputs, "capture_scenarios", capture)
    targets = {"out": "Sheet!B1"}
    baseline = inputs._verify(source, digest, targets, fields, print, tmp_path / "first")
    assert baseline == {"out": 5}
    assert [i["address"] for i in fields if i["recommended"]] == ["x"]
    assert not fields[2]["tests"][0]["valid"] and not fields[4]["tests"][0]["valid"]
    drift = True
    with pytest.raises(ValueError, match="基线"):
        inputs._verify(source, digest, targets, fields, print, tmp_path / "drift")
