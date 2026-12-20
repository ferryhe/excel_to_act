import json
import shutil
import subprocess
import sys
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, PropertyMock
from zipfile import ZipFile

import pytest
from openpyxl import Workbook

from excel_to_act.steps.step3 import calculation
from excel_to_act.steps.native_policy import require_xlm_free_workbook
from excel_to_act.steps.step5.scenario_excel import capture_scenarios


@pytest.mark.parametrize(("metadata", "fragment", "reason"), [
    ("[Content_Types].xml", b'<Override PartName="/xl/sheets/marker.xml" '
     b'ContentType="application/vnd.ms-excel.intlmacrosheet+xml"/>', "macro sheets"),
    ("xl/_rels/workbook.xml.rels", b'<Relationship Id="rId99" Target="sheets/marker.xml" '
     b'Type="http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet"/>', "macro sheets"),
    ("[Content_Types].xml", None, "content types|Cannot verify"),
])
def test_native_workbook_preflight_rejects_xlm_and_unreadable_metadata(tmp_path, metadata, fragment, reason):
    source = tmp_path / "valid.xlsx"
    Workbook().save(source)
    require_xlm_free_workbook(source)
    unsafe = tmp_path / "unverified.xlsx"
    with ZipFile(source) as workbook, ZipFile(unsafe, "w") as modified:
        for entry in workbook.namelist():
            data = workbook.read(entry)
            if entry == metadata:
                index = data.rfind(b"</")
                data = data[:index] + fragment + data[index:] if fragment else b"<corrupt"
            modified.writestr(entry, data)
    with pytest.raises(ValueError, match=reason):
        require_xlm_free_workbook(unsafe)

    powershell = shutil.which("powershell.exe") or shutil.which("pwsh")
    if powershell:
        script = calculation.files("excel_to_act.steps.step5").joinpath("native_excel_oracle.ps1")
        request = tmp_path / "request.json"
        request.write_text(json.dumps({"copy_path": str(unsafe)}), encoding="utf-8")
        result = tmp_path / "oracle.json"
        def quoted(path):
            return "'" + str(path).replace("'", "''") + "'"

        command = ("function New-Object { throw 'Excel launch reached' }; "
                   f"& {quoted(script)} -RequestPath {quoted(request)} -OutputPath {quoted(result)}")
        completed = subprocess.run([powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                                    "-Command", command],
                                   text=True, capture_output=True, check=False, timeout=20)
        assert completed.returncode != 0
        assert "Excel launch reached" not in completed.stderr
        if fragment:
            assert "macro sheets" in completed.stderr, completed.stderr
        assert not result.exists()


@pytest.mark.parametrize("payload", [
    {"macros_executed": False},
    {"engine_settings": {"xlm_preflight": "clear", "automation_security": 1, "events_enabled": False}},
    {"engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": True}},
    {"engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
     "macros_executed": True},
])
def test_native_oracle_does_not_rewrite_unverified_macro_policy(tmp_path, monkeypatch, payload):
    source_dir = tmp_path / "source"
    source_dir.mkdir()
    source = source_dir / "workbook.xlsx"
    Workbook().save(source)
    out = tmp_path / "oracle"

    def fake_run(args, **_kwargs):
        result = Path(args[args.index("-OutputPath") + 1])
        result.write_text(json.dumps(payload), encoding="utf-8")
        return SimpleNamespace(returncode=0)

    monkeypatch.setattr(calculation, "os", SimpleNamespace(name="nt"))
    monkeypatch.setattr(calculation.shutil, "which", lambda _name: "powershell.exe")
    monkeypatch.setattr(calculation.subprocess, "run", fake_run)
    result = calculation.capture_excel_oracle(source, out, targets=[], ranges=["Sheet!A1"])
    assert result["status"] == "blocked"
    assert "did not confirm the required macro policy" in result["reason"]
    assert not (out / "excel_oracle.json").exists()


def test_scenario_capture_requires_excel_security_readback_before_open(tmp_path, monkeypatch):
    source = tmp_path / "valid.xlsx"
    Workbook().save(source)
    excel = Mock()
    type(excel).AutomationSecurity = PropertyMock(return_value=1)
    monkeypatch.setitem(sys.modules, "pythoncom", Mock())
    monkeypatch.setitem(sys.modules, "win32com.client", SimpleNamespace(DispatchEx=Mock(return_value=excel)))
    with pytest.raises(RuntimeError, match="did not confirm disabled automation macros"):
        capture_scenarios(source, [{"case_id": "saved", "inputs": {}, "rates": {}, "targets": {}}], [],
                          output=tmp_path / "results")
    excel.Workbooks.Open.assert_not_called()
