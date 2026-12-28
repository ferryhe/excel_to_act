"""Offline checks for the synthetic comparison and its publication boundary."""

from copy import deepcopy
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

with pytest.MonkeyPatch.context() as imports:
    imports.syspath_prepend(str(Path(__file__).resolve().parents[1]))
    from tools.research.issue93.benchmark import ratios
    from tools.research.issue93.fixture import (
        CASES, TARGETS, check_workbook, create_workbook, make_workload,
    )
    from tools.research.issue93.reconcile import compare, expected_rows, result_row


def test_changed_inputs_cannot_pass_with_baseline_results():
    native = expected_rows()
    stale = deepcopy(native)
    stale[1]["targets"] = deepcopy(stale[0]["targets"])
    comparison = compare(stale, native)
    assert comparison["cases"]["fail"] == 1
    assert comparison["first_mismatch"]["case_id"] == "insured_amount_only"
    assert comparison["first_mismatch"]["target"] == "period_one_claim"
    assert comparison["max_absolute"] > 0


@pytest.mark.parametrize(("edit", "reason"), [
    (lambda r: r[0]["targets"].pop(), "target_ids"),
    (lambda r: r[0]["targets"].reverse(), "target_ids"),
    (lambda r: r.reverse(), "case_ids"),
    (lambda r: r[0]["targets"][0].__setitem__(1, None), "missing"),
    (lambda r: r[0]["targets"][4].__setitem__(1, 0), "type"),
    (lambda r: r[2]["targets"][5].__setitem__(1, "#DIV/0!"), "type"),
    (lambda r: r[2]["targets"][5].__setitem__(1, {"excel_error": "#N/A"}), "value"),
])
def test_comparison_rejects_structural_and_typed_errors(edit, reason):
    native = expected_rows()
    actual = deepcopy(native)
    edit(actual)
    comparison = compare(actual, native)
    assert comparison["cases"]["fail"] > 0
    assert comparison["first_mismatch"]["reason"] == reason


def test_fixture_refuses_wrong_formula_cache(tmp_path):
    plain = tmp_path / "plain.xlsx"
    stale = tmp_path / "stale.xlsx"
    create_workbook(plain)
    rebuilt = tmp_path / "rebuilt.xlsx"
    create_workbook(rebuilt)
    assert plain.read_bytes() == rebuilt.read_bytes()
    check_workbook(plain)
    with ZipFile(plain) as source, ZipFile(stale, "w") as output:
        for item in source.infolist():
            data = source.read(item)
            if item.filename == "xl/worksheets/sheet1.xml":
                sheet = ET.fromstring(data)
                title = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
                formula_cell = next(cell for cell in sheet.iter(f"{title}c") if cell.get("r") == "D2")
                assert formula_cell.find(f"{title}f") is not None
                result = formula_cell.find(f"{title}v")
                if result is None:
                    result = ET.SubElement(formula_cell, f"{title}v")
                result.text = "999"
                data = ET.tostring(sheet)
            output.writestr(item, data)
    with pytest.raises(ValueError, match="formula cache"):
        check_workbook(stale)


def test_frozen_workload_keeps_order_default_and_branch_coverage(tmp_path):
    path = tmp_path / "synthetic.xlsx"
    create_workbook(path)
    workload = make_workload(path)
    assert [row["case_id"] for row in workload["cases"]] == list(CASES)
    assert [target["id"] for target in workload["targets"]] == list(TARGETS)
    reach = workload["dependency_evidence"]["claim_rate"]
    assert reach["candidate_input_cells"] == ["Model!B3", "Model!B4", "Model!B5"]
    assert reach["selected_editable_cells"] == ["Model!B3"]
    assert expected_rows()[0]["targets"] == expected_rows()[-1]["targets"]
    assert result_row("example", {"claim_rate": 2})["targets"] == [["claim_rate", 2]]


def test_speedup_requires_complete_identical_eligible_work():
    sample = {"caller_seconds": 2.0, "measurement_boundary": "boundary", "workload_sha256": "work",
              "comparison": compare(expected_rows(), expected_rows()), "fallback": False,
              "execution_scope": "full", "python": "3.11.9"}
    project = [sample] * 3
    engine = [{**sample, "caller_seconds": 4.0}] * 3
    assert ratios({"project": project, "pycel": engine})["pycel"] == 2.0
    for changes in ({"fallback": True}, {"workload_sha256": "other"},
                    {"measurement_boundary": "other"}, {"execution_scope": None},
                    {"comparison": compare([], expected_rows())}):
        bad = [*engine[:-1], {**engine[-1], **changes}]
        assert "pycel" not in ratios({"project": project, "pycel": bad})
    assert "pycel" not in ratios({"project": project, "pycel": engine[:-1]})
    assert ratios({name: [{**row, "execution_scope": None} for row in rows]
                   for name, rows in {"project": project, "pycel": engine}.items()}) == {}


def test_working_directories_cannot_be_inside_checkout(tmp_path):
    from tools.research.issue92.catalog import CatalogError, catalog_root

    (tmp_path / ".git").write_text("gitdir: fixture")
    with pytest.raises(CatalogError, match="outside Git worktrees"):
        catalog_root(str(tmp_path / "run"))



def test_project_adapter_runs_default_generated_bundle_without_external_engines(tmp_path):
    import os
    import subprocess
    import sys

    from tools.research.issue92.catalog import read_json
    from tools.research.issue93.fixture import WORKBOOK, write_json

    root = Path(__file__).resolve().parents[1]
    workbook = tmp_path / WORKBOOK
    create_workbook(workbook)
    write_json(tmp_path / "workload.json", make_workload(workbook))
    output = tmp_path / "child"
    output.mkdir()
    result = subprocess.run([sys.executable, "-B", "-m", "tools.research.issue93.engines", "project",
                             str(tmp_path), str(output)], cwd=root,
                            env=os.environ | {"PYTHONPATH": str(root / "src")},
                            capture_output=True, text=True, check=False, timeout=30)
    assert result.returncode == 0, result.stderr
    sample = read_json(output / "sample.json")
    assert sample["status"] == "complete", sample.get("reason")
    assert compare(sample["rows"], expected_rows())["cases"]["pass"] == len(CASES)
    assert (output / "project-build" / "generated" / "bundle" / "model.py").is_file()


def test_workbook_cache_cannot_be_a_native_reference(tmp_path):
    from tools.research.issue93.fixture import digest
    from tools.research.issue93.reconcile import verify_receipt

    workbook = tmp_path / "synthetic.xlsx"
    create_workbook(workbook)
    workload = make_workload(workbook)
    receipt = {"schema": 1, "workload_sha256": digest(workload),
               "provenance": {"origin": "xlsx_saved_formula_cache",
                              "copy_sha256": workload["workbook_sha256"]}}
    with pytest.raises(ValueError, match="provenance"):
        verify_receipt(receipt, workload)


def test_public_projection_requires_current_scope_and_keeps_a_field_allowlist(tmp_path):
    from tools.research.issue92 import catalog
    from tools.research.issue93.benchmark import publish, summarize
    from tools.research.issue93.fixture import PUBLIC_SCOPE, SOURCE

    workbook = tmp_path / "synthetic.xlsx"
    create_workbook(workbook)
    checksum = catalog.sha256(workbook)
    ledger = tmp_path / "catalog"
    row = {
        "kind": "workbook", "source": SOURCE, "revision": checksum,
        "sha256": checksum, "file": str(workbook),
        "private": {"location": "secret-sentinel"}, "review": {
            "kind": "workbook", "source": SOURCE, "revision": checksum, "sha256": checksum,
            "scope": "other_scope", "decisions": {"aggregates": "approved"}, "evidence": [SOURCE],
        },
        "publication": dict.fromkeys(catalog.PUBLICATION, "Synthetic"),
    }
    row["publication"]["source_url"] = SOURCE
    sample = {"status": "complete", "conversion_status": "pass", "version": "0.1.0",
              "comparison": compare(expected_rows(), expected_rows()), "caller_seconds": 1,
              "startup_seconds": 1, "process_end_to_end_seconds": 1,
              "timing": {"first_result_seconds": 1, "changed_input_seconds": [1],
                         "workbook_load_or_compile_seconds": 1},
              "memory": {"peak_bytes": 1}, "per_case_timing": [], "private": "secret-sentinel"}
    summary = summarize("project", [sample])
    summary["private"] = sample["private"]
    catalog.import_rows(ledger, [row])
    with pytest.raises(ValueError, match="aggregate approval"):
        publish(ledger, workbook, [summary], {}, tmp_path)
    row["review"]["scope"] = PUBLIC_SCOPE
    catalog.import_rows(ledger, [row])
    publish(ledger, workbook, [summary], {}, tmp_path)
    public = (tmp_path / "public-comparison.json").read_text(encoding="utf-8")
    assert "secret-sentinel" not in public
    assert str(tmp_path) not in public
    assert "aggregate" in public
    workbook.write_bytes(b"replaced")
    with pytest.raises(ValueError, match="aggregate approval"):
        publish(ledger, workbook, [summary], {}, tmp_path)



def test_cache_read_must_match_types_before_it_is_a_pure_timing():
    from tools.research.issue93.benchmark import reconcile_sample

    native = expected_rows()
    cache = deepcopy(native[-1])
    cache["targets"][4][1] = 0  # Equal to False in Python, but a different Excel type.
    sample = {"status": "complete", "rows": native, "cache_probe": cache,
              "timing": {"pure_cache_read_seconds": 0.01}}
    reconcile_sample(sample, native)
    assert sample["cache_evidence"]["matches_restored_native_case"] is False
    assert "pure_cache_read_seconds" not in sample["timing"]




def test_optional_engine_import_does_not_require_pydantic():
    import subprocess
    import sys

    root = Path(__file__).resolve().parents[1]
    code = (
        "import sys; sys.path[:0] = sys.argv[1:]; sys.modules['pydantic'] = None; "
        "import tools.research.issue93.engines"
    )
    result = subprocess.run([sys.executable, "-I", "-B", "-c", code, str(root), str(root / "src")],
                            capture_output=True, text=True, check=False, timeout=30)
    assert result.returncode == 0, result.stderr


def test_explicit_skip_reason_survives_summary_table_and_public_projection(tmp_path, monkeypatch):
    from tools.research.issue92 import catalog
    from tools.research.issue93 import engines
    from tools.research.issue93.benchmark import comparison_table, publish, reconcile_sample, summarize
    from tools.research.issue93.fixture import PUBLIC_SCOPE, SOURCE, WORKBOOK, write_json

    workbook = tmp_path / WORKBOOK
    create_workbook(workbook)
    write_json(tmp_path / "workload.json", make_workload(workbook))
    monkeypatch.setattr(engines, "version_for", lambda _: None)
    engines.child("pycel", tmp_path, tmp_path)
    missing = catalog.read_json(tmp_path / "sample.json")
    assert missing["status"] == "skipped"
    omitted = {"engine": "formualizer", "status": "skipped", "conversion_status": "skipped",
               "skip_cause": "engine_not_requested",
               "reason": "External engines require the explicit --engine-python option"}
    missing["reason"] += r" C:\private-sentinel\pycel"
    summaries = []
    for row in (omitted, missing):
        reconcile_sample(row, expected_rows())
        summaries.append(summarize(row["engine"], [row]))

    omitted_reason = "External engines require the explicit --engine-python option"
    missing_reason = "Required pycel==1.0b30 is unavailable"
    assert [item["reasons"] for item in summaries] == [[omitted_reason], [missing_reason]]
    private_table = comparison_table(summaries, {})
    assert omitted_reason in private_table and missing_reason in private_table

    checksum = catalog.sha256(workbook)
    identity = {"kind": "workbook", "source": SOURCE, "revision": checksum, "sha256": checksum}
    publication = dict.fromkeys(catalog.PUBLICATION, "Synthetic") | {"source_url": SOURCE}
    review = identity | {"scope": PUBLIC_SCOPE, "decisions": {"aggregates": "approved"}, "evidence": [SOURCE]}
    ledger = tmp_path / "catalog"
    catalog.import_rows(ledger, [identity | {"file": str(workbook), "review": review, "publication": publication}])
    publish(ledger, workbook, summaries, {}, tmp_path)
    public = catalog.read_json(tmp_path / "public-comparison.json")
    assert [item["reasons"] for item in public["engines"]] == [[omitted_reason], [missing_reason]]
    public_table = (tmp_path / "public-comparison.md").read_text(encoding="utf-8")
    assert omitted_reason in public_table and missing_reason in public_table
    assert "private-sentinel" not in str(public) + public_table
