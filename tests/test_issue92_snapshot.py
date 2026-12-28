import csv
import hashlib
import json
import shutil
import subprocess
import sys

import pytest

from test_issue92_catalog import ROOT, cli, ingest, output, review


def write_csv(path, rows):
    with path.open("w", encoding="utf-8", newline="") as file:
        writer = csv.DictWriter(file, rows[0].keys())
        writer.writeheader()
        writer.writerows(rows)


@pytest.fixture
def first_snapshot(tmp_path):
    snapshot = tmp_path / "input"
    rights = snapshot / "research" / "rights"
    rights.mkdir(parents=True)
    blobs = snapshot / "blobs"
    blobs.mkdir()
    scan, sheet, screened = [], [], []
    for i, (repo, content, archive, status, formulas) in enumerate(
        [
            ("org/one", b"form", False, "通过", "1"),
            ("org/two", b"form", False, "未测", "1"),
            ("org/one", b"static", False, "未测", "0"),
            ("org/two", b"failed", False, "失败", "2"),
            ("org/two", b"archived", True, "通过", "1"),
        ]
    ):
        blob = str(i) * 40
        path = f"source-{i}.xlsx"
        url = f"https://example.com/{i}"
        digest = hashlib.sha256(content).hexdigest()
        (blobs / blob).write_bytes(content)
        scan.append(
            {
                "repo": repo,
                "commit": "a" * 40,
                "path": path,
                "url": url,
                "sha": blob,
                "sha256": digest,
                "ext": ".xlsx",
                "notes": "",
                "archive": archive,
            }
        )
        sheet.append(
            {
                "仓库": repo,
                "仓库内路径": path,
                "文件SHA256": digest,
                "Step1源扫描": status,
                "原始公式单元格数": formulas,
                "备注": "",
            }
        )
        if i in (0, 2, 3):
            screened.append(
                {
                    "仓库": repo,
                    "工作簿": path,
                    "SHA256": digest,
                    "工作簿处理": "优先核准合成夹具" if i == 0 else "授权不明",
                    "生成器或输入依据": "https://example.com/generate.py" if i == 0 else "",
                    "上游来源": url,
                }
            )
    (snapshot / "scan.json").write_text(json.dumps(scan), encoding="utf-8")
    write_csv(snapshot / "Excel-samples-20261226.csv", sheet)
    write_csv(
        rights / "repositories.csv",
        [
            {"仓库": repo, "固定版本": "a" * 40}
            for repo in ("org/one", "org/two", "org/no-workbooks")
        ],
    )
    write_csv(rights / "workbooks.csv", screened)
    return snapshot


def import_snapshot(snapshot, root):
    command = [
        sys.executable,
        "-m",
        "tools.research.issue92.snapshot",
        str(snapshot),
        "--catalog",
        str(root),
    ]
    return output(subprocess.run(command, cwd=ROOT, capture_output=True, text=True, check=False))


def test_snapshot_reconciles_duplicates_failed_reads_and_screening(tmp_path, first_snapshot):
    root = tmp_path / "catalog"
    assert import_snapshot(first_snapshot, root) == {
        "projects": 3,
        "projects_with_screened_workbooks": 2,
        "raw_sources": 5,
        "raw_samples": 4,
        "duplicates": 1,
        "screened_sources": 4,
        "screening_eligible_sources": 4,
        "screened_samples": 3,
        "formula": 1,
        "no_formula": 1,
        "failed": 1,
        "outside_screening": 1,
        "generator_candidates": 1,
        "outside_screening_by_reason": {"archive": 1},
        "unavailable_local_sources": 0,
    }
    audit = json.loads((root / "snapshot-audit.json").read_text(encoding="utf-8"))
    assert audit["generator_candidates"][0]["status"] == "pending"
    assert audit["failed_sources"][0]["path"] == "source-3.xlsx"
    assert len(audit["duplicates"][0]["sources"]) == 2
    rows = output(cli(root, "query"))
    assert len(rows) == 5
    assert all(item["status"] == "ok" for item in output(cli(root, "verify")))
    assert output(cli(root, "export"))["sources"] == []

    review(rows[1], local="approved")
    assert ingest(root, rows[1]).returncode == 0
    assert import_snapshot(first_snapshot, root)["unavailable_local_sources"] == 0
    assert len(output(cli(root, "query", "--use", "local"))) == 1


def test_snapshot_fills_missing_local_file_and_preserves_review(tmp_path, first_snapshot):
    root = tmp_path / "catalog"
    blob = first_snapshot / "blobs" / ("0" * 40)
    content = blob.read_bytes()
    blob.unlink()
    assert import_snapshot(first_snapshot, root)["unavailable_local_sources"] == 1
    assert {item["status"] for item in output(cli(root, "verify"), 1)} == {"ok", "unverified"}
    row = next(row for row in output(cli(root, "query")) if row["source"].endswith("source-0.xlsx"))
    review(row, local="approved", aggregates="approved")
    assert ingest(root, row).returncode == 0
    assert not output(cli(root, "export"))["sources"]
    blob.write_bytes(content)
    assert import_snapshot(first_snapshot, root)["unavailable_local_sources"] == 0
    assert {item["status"] for item in output(cli(root, "verify"))} == {"ok"}
    current = output(cli(root, "query", "--use", "local"))[0]
    assert current["review"] == row["review"]
    assert output(cli(root, "export"))["sources"][0]["publication"] == row["publication"]


@pytest.mark.parametrize("change", ["revision", "content"])
def test_snapshot_changes_require_new_review(tmp_path, first_snapshot, change):
    root = tmp_path / "catalog"
    import_snapshot(first_snapshot, root)
    row = next(row for row in output(cli(root, "query")) if row["source"].endswith("source-2.xlsx"))
    review(row, local="approved", aggregates="approved")
    assert ingest(root, row).returncode == 0
    assert len(output(cli(root, "export"))["sources"]) == 1
    second = tmp_path / "second"
    shutil.copytree(first_snapshot, second)
    scan_path = second / "scan.json"
    scan = json.loads(scan_path.read_text(encoding="utf-8"))
    if change == "revision":
        for origin in scan:
            if origin["repo"] == "org/one":
                origin["commit"] = "b" * 40
        pins_path = second / "research" / "rights" / "repositories.csv"
        with pins_path.open(encoding="utf-8", newline="") as file:
            pins = list(csv.DictReader(file))
        pins[0]["固定版本"] = "b" * 40
        write_csv(pins_path, pins)
    else:
        content = b"updated workbook"
        digest = hashlib.sha256(content).hexdigest()
        scan[2]["sha256"] = digest
        (second / "blobs" / ("2" * 40)).write_bytes(content)
        for path, filename, hash_key in (
            (second / "Excel-samples-20261226.csv", "仓库内路径", "文件SHA256"),
            (second / "research/rights/workbooks.csv", "工作簿", "SHA256"),
        ):
            with path.open(encoding="utf-8", newline="") as file:
                records = list(csv.DictReader(file))
            next(record for record in records if record[filename] == "source-2.xlsx")[hash_key] = (
                digest
            )
            write_csv(path, records)
    scan_path.write_text(json.dumps(scan), encoding="utf-8")

    import_snapshot(second, root)
    assert not output(cli(root, "query", "--use", "local"))
    assert not output(cli(root, "export"))["sources"]
    current = next(
        row for row in output(cli(root, "query")) if row["source"].endswith("source-2.xlsx")
    )
    assert (current["revision"], current["sha256"]) == (scan[2]["commit"], scan[2]["sha256"])
    assert not {"review", "publication"} & current.keys()
