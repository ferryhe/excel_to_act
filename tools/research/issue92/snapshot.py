"""Reconcile and register the December 2026 workbook screening snapshot locally."""

from collections import defaultdict
import csv
import os
from pathlib import Path
import re
import sqlite3
import sys
from tempfile import NamedTemporaryFile
from urllib.parse import quote

from .catalog import (
    CatalogError,
    Parser,
    catalog_root,
    import_rows,
    json_text,
    read_json,
    sample_id,
)


def read_csv(path):
    with path.open(encoding="utf-8-sig", newline="") as file:
        return list(csv.DictReader(file))


def screening_exclusion(row):
    if row.get("archive"):
        return "archive"
    if row["ext"] not in (".xls", ".xlsx", ".xlsm"):
        return "format"
    if row["notes"] == "Excel lock":
        return "excel_lock"
    return None


def reconcile(snapshot):
    scan = read_json(snapshot / "scan.json")
    sheet_rows = read_csv(snapshot / "Excel-samples-20261226.csv")
    projects = read_csv(snapshot / "research/rights/repositories.csv")
    rights = read_csv(snapshot / "research/rights/workbooks.csv")
    pins = {row["仓库"]: row["固定版本"] for row in projects}
    csv_sources = {(row["仓库"], row["仓库内路径"], row["文件SHA256"]): row for row in sheet_rows}
    scan_sources = {(row["repo"], row["path"], row["sha256"]): row for row in scan}
    rights_sources = {(row["仓库"], row["工作簿"], row["SHA256"]): row for row in rights}
    if (
        len(csv_sources) != len(sheet_rows)
        or len(scan_sources) != len(scan)
        or set(csv_sources) != set(scan_sources)
        or len(pins) != len(projects)
    ):
        raise CatalogError("The scan, CSV sources and pinned project list do not reconcile.")
    screened_keys = {key for key, row in scan_sources.items() if screening_exclusion(row) is None}
    screened = {key[2] for key in screened_keys}
    if (
        len({key[2] for key in rights_sources}) != len(rights)
        or not rights_sources.keys() <= screened_keys
        or {key[2] for key in rights_sources} != screened
    ):
        raise CatalogError("The screening rights list does not match the eligible scans.")

    manifest = []
    origins = defaultdict(list)
    outside_by_reason = defaultdict(set)
    failed_sources, excluded_sources, candidates = [], [], []
    with_formulas, failed = set(), set()
    unavailable = 0
    for key, scan_row in scan_sources.items():
        repo, path, digest = key
        csv_row = csv_sources[key]
        revision, blob = scan_row["commit"], scan_row["sha"]
        if revision != pins[repo] or not re.fullmatch(r"[0-9a-f]{40}", blob):
            raise CatalogError("A scan has an invalid blob or inconsistent project revision.")
        origin = {
            "project": repo,
            "path": path,
            "revision": revision,
            "upstream": scan_row["url"],
            "sample_id": sample_id("workbook", digest),
        }
        origins[digest].append(origin)
        reason = screening_exclusion(scan_row)
        if reason is not None:
            excluded_sources.append({**origin, "reason": reason})
            if digest not in screened:
                outside_by_reason[reason].add(digest)
        if csv_row["Step1源扫描"] == "失败":
            failed_sources.append({**origin, "note": csv_row["备注"]})
            if key in screened_keys:
                failed.add(digest)
        if key in screened_keys and int(csv_row["原始公式单元格数"] or "0") > 0:
            with_formulas.add(digest)
        screening = rights_sources.get(key)
        if screening and screening["工作簿处理"] == "优先核准合成夹具":
            if not screening["生成器或输入依据"].strip():
                raise CatalogError("A candidate is missing its generator or input reference.")
            candidates.append(
                {**origin, "generator": screening["生成器或输入依据"], "status": "pending"}
            )
        local = snapshot / "blobs" / blob
        entry = {
            "kind": "workbook",
            "source": f"https://github.com/{repo}/blob/HEAD/{quote(path)}",
            "revision": revision,
            "sha256": digest,
            "private": {
                "pinned_upstream": origin["upstream"],
                "screening_exclusion": reason,
                "scan_note": scan_row["notes"],
                "step1_status": csv_row["Step1源扫描"],
                "raw_formula_count": csv_row["原始公式单元格数"],
                "screening": screening,
            },
        }
        if local.is_file():
            entry["file"] = str(local)
        else:
            unavailable += 1
        manifest.append(entry)

    outside = origins.keys() - screened
    counts = {
        "projects": len(projects),
        "projects_with_screened_workbooks": len({k[0] for k in screened_keys}),
        "raw_sources": len(scan),
        "raw_samples": len(origins),
        "duplicates": len(scan) - len(origins),
        "screened_sources": sum(len(origins[digest]) for digest in screened),
        "screening_eligible_sources": len(screened_keys),
        "screened_samples": len(screened),
        "formula": len(with_formulas - failed),
        "no_formula": len(screened - with_formulas - failed),
        "failed": len(failed),
        "outside_screening": len(outside),
        "generator_candidates": len(candidates),
        "unavailable_local_sources": unavailable,
        "outside_screening_by_reason": {
            reason: len(digests) for reason, digests in outside_by_reason.items()
        },
    }
    return manifest, {
        "counts": counts,
        "projects": projects,
        "failed_sources": failed_sources,
        "exclusions": excluded_sources,
        "generator_candidates": candidates,
        "duplicates": [{"sources": group} for group in origins.values() if len(group) > 1],
    }


def main() -> int:
    parser = Parser(description=__doc__)
    parser.add_argument("snapshot", type=Path)
    parser.add_argument("--catalog", default=os.environ.get("EXCEL_SAMPLE_CATALOG"))
    args = parser.parse_args()
    try:
        root = catalog_root(args.catalog)
        rows, audit = reconcile(args.snapshot.resolve())
        import_rows(root, rows, preserve_review=True)
        with NamedTemporaryFile(dir=root, delete=False) as temporary:
            name = Path(temporary.name)
        try:
            name.write_text(json_text(audit) + "\n", encoding="utf-8")
            name.replace(root / "snapshot-audit.json")
        finally:
            name.unlink(missing_ok=True)
        print(json_text(audit["counts"]))
        return 0
    except CatalogError as error:
        print(error, file=sys.stderr)
    except (OSError, RuntimeError, sqlite3.Error, ValueError, TypeError, AttributeError, KeyError):
        print("Unable to reconcile or register the private snapshot.", file=sys.stderr)
    return 2


if __name__ == "__main__":
    sys.exit(main())
