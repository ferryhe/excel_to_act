import hashlib
from io import BytesIO
import json
import os
from pathlib import Path
import sqlite3
import subprocess
import sys
import tarfile
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook
import pytest


ROOT = Path(__file__).resolve().parents[1]
MODULE = "tools.research.issue92.catalog"
PRIVATE_MARKER = "PRIVATE_CATALOG_" + "SAMPLE_92_MARKER"
XML_WORKBOOK_SUFFIXES = (".xlsx", ".xlsm", ".xltx", ".xltm")


def cli(root, *args):
    return subprocess.run(
        [sys.executable, "-m", MODULE, "--catalog", str(root), *map(str, args)],
        cwd=ROOT,
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )


def output(run, code=0):
    assert run.returncode == code, run.stderr
    return json.loads(run.stdout)


def record(root, name, *, kind="workbook", content=b"synthetic workbook", index=0):
    path = root / name
    path.write_bytes(content)
    return {
        "kind": kind,
        "source": f"https://example.com/source/{index}",
        "revision": "a" * 40,
        "file": name,
        "sha256": hashlib.sha256(content).hexdigest(),
    }


def review(row, **decisions):
    row["review"] = {
        **{field: row[field] for field in ("kind", "source", "revision", "sha256")},
        "evidence": ["https://example.com/rights"],
        "scope": "This original example only",
        "decisions": decisions,
    }
    row["publication"] = {
        "title": "Synthetic sample",
        "source_url": "https://example.com/cleared",
        "license": "CC0-1.0",
        "attribution": "Project test authors",
        "notice": "No notice required",
        "modifications": "No modifications",
    }


def ingest(root, *rows):
    manifest = root / "input.json"
    manifest.write_text(json.dumps(rows), encoding="utf-8")
    return cli(root, "import", manifest)


def test_independent_permissions_and_sources(tmp_path):
    unknown, local, aggregates, distribute = [
        record(tmp_path, f"sample-{i}.xlsx", index=i) for i in range(4)
    ]
    code = record(tmp_path, "reference.py", kind="reference_code", index=0)
    external = record(tmp_path, "input.csv", kind="external_data")
    derivative = record(tmp_path, "model.json", kind="derivative")
    review(local, local="approved", aggregates="denied")
    review(aggregates, aggregates="approved")
    review(distribute, redistribution="approved")
    review(code, local="approved")
    assert output(
        ingest(tmp_path, unknown, local, aggregates, distribute, code, external, derivative)
    ) == {"sources": 7, "samples": 4}
    rows = output(cli(tmp_path, "query", "--kind", "workbook"))
    assert len(rows) == 4
    assert {row["sample_id"] for row in rows} == {f"workbook:{unknown['sha256']}"}
    assert rows[0]["permissions"] == dict.fromkeys(
        ("local", "aggregates", "redistribution"), "pending"
    )
    assert rows[1]["permissions"]["aggregates"] == "denied"
    assert [
        row["source"]
        for row in output(cli(tmp_path, "query", "--kind", "workbook", "--use", "local"))
    ] == [local["source"]]
    assert [row["source"] for row in output(cli(tmp_path, "query", "--use", "aggregates"))] == [
        aggregates["source"]
    ]
    export = output(cli(tmp_path, "export"))
    assert export["schema_version"] == 1
    assert [row["permissions"] for row in export["sources"]] == [
        ["aggregates"],
        ["redistribution"],
    ]
    assert export["sources"][1]["publication"] == distribute["publication"]
    assert len(output(cli(tmp_path, "verify"))) == 7


def test_actual_bytes_and_bound_review(tmp_path):
    row = record(tmp_path, "sample.xlsx")
    review(row, local="approved", aggregates="approved")
    assert ingest(tmp_path, row).returncode == 0
    assert len(output(cli(tmp_path, "export"))["sources"]) == 1
    path = tmp_path / row["file"]
    path.write_bytes(b"changed")
    assert output(cli(tmp_path, "verify"), 1)[0]["status"] == "changed"
    assert output(cli(tmp_path, "query"))[0]["permissions"]["local"] == "pending"
    assert not output(cli(tmp_path, "query", "--use", "local"))
    assert not output(cli(tmp_path, "export"))["sources"]
    assert ingest(tmp_path, row).returncode == 2
    row["sha256"] = hashlib.sha256(b"changed").hexdigest()
    assert ingest(tmp_path, row).returncode == 0
    assert not output(cli(tmp_path, "export"))["sources"]
    review(row, aggregates="approved")
    assert ingest(tmp_path, row).returncode == 0
    row["revision"] = "b" * 40
    assert ingest(tmp_path, row).returncode == 0
    assert not output(cli(tmp_path, "export"))["sources"]
    row["revision"] = "a" * 40
    row["source"] += "/mirror"
    assert ingest(tmp_path, row).returncode == 0
    assert not output(cli(tmp_path, "export"))["sources"]
    row.pop("file")
    review(row, local="approved", redistribution="approved")
    assert ingest(tmp_path, row).returncode == 0
    assert {item["status"] for item in output(cli(tmp_path, "verify"), 1)} == {"ok", "unverified"}
    assert not output(cli(tmp_path, "query", "--use", "local"))
    assert not output(cli(tmp_path, "export"))["sources"]


def test_movable_revisions_are_rejected(tmp_path):
    row = record(tmp_path, "sample.xlsx")
    row["source"] = "https://github.com/example/workbooks/blob/HEAD/sample.xlsx"
    row["revision"] = "main"
    review(row, local="approved", aggregates="approved")
    assert ingest(tmp_path, row).returncode == 2


def test_legacy_movable_revisions_cannot_grant_permission(tmp_path):
    row = record(tmp_path, "sample.xlsx")
    row["source"] = "https://github.com/example/workbooks/blob/HEAD/sample.xlsx"
    review(row, local="approved", aggregates="approved")
    assert ingest(tmp_path, row).returncode == 0
    entry = output(cli(tmp_path, "query"))[0]
    entry["revision"] = entry["review"]["revision"] = "main"
    with sqlite3.connect(tmp_path / "catalog.sqlite3") as db:
        db.execute("UPDATE sources SET entry = ?", (json.dumps(entry),))
    assert not output(cli(tmp_path, "query", "--use", "local"))
    assert not output(cli(tmp_path, "export"))["sources"]


def test_external_data_can_use_a_content_digest_as_revision(tmp_path):
    row = record(tmp_path, "input.csv", kind="external_data")
    row["revision"] = row["sha256"]
    review(row, local="approved", aggregates="approved")
    assert ingest(tmp_path, row).returncode == 0
    assert len(output(cli(tmp_path, "query", "--use", "local"))) == 1
    assert len(output(cli(tmp_path, "export"))["sources"]) == 1


def test_public_and_ci_boundaries(tmp_path):
    marker = PRIVATE_MARKER
    row = record(tmp_path, f"{marker}.xlsx", content=marker.encode())
    row["source"] += f"/{marker}"
    row["private"] = dict.fromkeys(
        ("cells", "converted_model", "reference_output", "raw_bundle"), marker
    )
    review(row, aggregates="approved", redistribution="approved")
    row["review"]["scope"] = marker
    row["review"]["evidence"] = [f"https://example.com/{marker}"]
    row["publication"]["raw"] = marker
    checks = [ingest(tmp_path, row), cli(tmp_path, "verify"), cli(tmp_path, "export")]
    assert len(output(checks[-1])["sources"]) == 1
    assert set(output(checks[-1])["sources"][0]["publication"]) == {
        "title",
        "source_url",
        "license",
        "attribution",
        "notice",
        "modifications",
    }
    malformed = tmp_path / f"{marker}.json"
    malformed.write_text(marker, encoding="utf-8")
    checks.extend((cli(tmp_path, "import", malformed), cli(tmp_path, marker)))
    row["publication"].pop("notice")
    checks.append(ingest(tmp_path, row))
    row["file"] = f"missing-{marker}.xlsx"
    checks.append(ingest(tmp_path, row))
    assert [run.returncode for run in checks] == [0, 0, 0, 2, 2, 2, 2]
    if any(marker in run.stdout or marker in run.stderr for run in checks):
        pytest.fail("Restricted catalog data reached public output or an error.", pytrace=False)

    distribution = os.environ.get("EXCEL_CATALOG_CI_ARTIFACTS")
    if distribution:
        paths = list(Path(distribution).iterdir())
        assert {path.suffix for path in paths} >= {".whl", ".zip", ".gz"}
        for path in paths:
            if any(
                marker.encode() in data for data in artifact_content(path.name, path.read_bytes())
            ):
                pytest.fail("Restricted catalog data reached the CI distribution.", pytrace=False)


def artifact_content(name, data):
    yield name.encode()
    yield data
    if name.endswith((".whl", ".zip")) or name.lower().endswith(XML_WORKBOOK_SUFFIXES):
        with ZipFile(BytesIO(data)) as archive:
            for member in archive.namelist():
                yield from artifact_content(member, archive.read(member))
    if name.endswith(".tar.gz"):
        with tarfile.open(fileobj=BytesIO(data), mode="r:gz") as archive:
            for member in archive:
                if member.isfile():
                    with archive.extractfile(member) as file:
                        yield from artifact_content(member.name, file.read())
                else:
                    yield member.name.encode()


@pytest.mark.parametrize(
    ("suffix", "workbook_suffix"),
    [
        (".whl", ".xlsx"),
        (".zip", ".xlsx"),
        (".tar.gz", ".xlsx"),
        (".whl", ".xlsm"),
        (".tar.gz", ".xlsm"),
    ],
)
def test_distribution_finds_compressed_workbook_marker(suffix, workbook_suffix):
    marker = PRIVATE_MARKER.encode()
    workbook = Workbook()
    workbook.active["A1"] = PRIVATE_MARKER
    book = BytesIO()
    workbook.save(book)
    assert marker not in book.getvalue()
    with ZipFile(book) as packed_book:
        assert marker in packed_book.read("xl/worksheets/sheet1.xml")

    member_name = f"package/sample{workbook_suffix}"
    artifact = BytesIO()
    if suffix == ".tar.gz":
        member = tarfile.TarInfo(member_name)
        member.size = len(book.getvalue())
        book.seek(0)
        with tarfile.open(fileobj=artifact, mode="w:gz") as package:
            package.addfile(member, book)
    else:
        with ZipFile(artifact, mode="w") as package:
            package.writestr(member_name, book.getvalue())
    assert any(marker in data for data in artifact_content(f"example{suffix}", artifact.getvalue()))


def test_sdist_finds_marker_in_nested_research_zip():
    marker = PRIVATE_MARKER.encode()
    research = BytesIO()
    with ZipFile(research, "w", compression=ZIP_DEFLATED) as bundle:
        bundle.writestr("rows.csv", b"column\n" + marker + b"\n")
    assert marker not in research.getvalue()
    with ZipFile(research) as bundle:
        assert marker in bundle.read("rows.csv")

    member = tarfile.TarInfo("package/research.zip")
    member.size = len(research.getvalue())
    research.seek(0)
    artifact = BytesIO()
    with tarfile.open(fileobj=artifact, mode="w:gz") as package:
        package.addfile(member, research)
    assert any(marker in data for data in artifact_content("example.tar.gz", artifact.getvalue()))
