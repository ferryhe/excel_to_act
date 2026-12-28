"""Maintain a private Excel sample catalog and export cleared metadata."""

from __future__ import annotations

import argparse
from contextlib import closing
import hashlib
import json
import os
from pathlib import Path
import re
import sqlite3
import sys
from urllib.parse import urlsplit


KINDS = ("reference_code", "workbook", "external_data", "derivative")
USES = ("local", "aggregates", "redistribution")
BINDING = ("kind", "source", "revision", "sha256")
PUBLICATION = ("title", "source_url", "license", "attribution", "notice", "modifications")


class CatalogError(ValueError):
    pass


class Parser(argparse.ArgumentParser):
    def error(self, message):
        self.exit(2, "Invalid arguments. See --help.\n")


def catalog_root(value: str | None) -> Path:
    if not value:
        raise CatalogError("Set --catalog or EXCEL_SAMPLE_CATALOG to an external directory.")
    root = Path(value).resolve()
    if any((path / ".git").exists() for path in (root, *root.parents)):
        raise CatalogError("The catalog directory must be outside Git worktrees.")
    return root


def json_text(value) -> str:
    return json.dumps(value, ensure_ascii=True, allow_nan=False)


def read_json(path: Path):
    with path.open(encoding="utf-8-sig") as file:
        return json.load(file)


def sample_id(kind: str, digest: str) -> str:
    return f"{kind}:{digest}"


def sha256(path: Path) -> str:
    if not path.is_file():
        raise OSError
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def nonempty(value) -> bool:
    return isinstance(value, str) and bool(value.strip())


def is_digest(value) -> bool:
    return isinstance(value, str) and re.fullmatch(r"[0-9a-f]{64}", value) is not None


def is_fixed_revision(value) -> bool:
    return isinstance(value, str) and re.fullmatch(r"[0-9a-f]{40}|[0-9a-f]{64}", value) is not None


def web_link(value) -> bool:
    if not nonempty(value):
        return False
    url = urlsplit(value)
    return url.scheme in ("http", "https") and bool(url.hostname)


def prepare(root: Path, row: dict, hashes: dict[Path, str]) -> dict:
    if not isinstance(row, dict) or row.get("kind") not in KINDS or not nonempty(row.get("source")):
        raise CatalogError("Each entry needs a supported kind and source.")
    if not is_fixed_revision(row.get("revision")):
        raise CatalogError("A revision must be a full Git object ID or a SHA-256 content digest.")
    digest = row.get("sha256")
    if digest is not None and not is_digest(digest):
        raise CatalogError("A declared SHA-256 must contain 64 lowercase hex digits.")
    file = row.get("file")
    if file is not None:
        if not nonempty(file):
            raise CatalogError("A local file reference must be a nonempty path.")
        path = (root / file).resolve()
        if path not in hashes:
            hashes[path] = sha256(path)
        if digest is not None and digest != hashes[path]:
            raise CatalogError("A local file does not match its declared SHA-256.")
        digest = hashes[path]
    if digest is None:
        raise CatalogError("A local file or a declared SHA-256 is required.")

    review = row.get("review", {})
    if not isinstance(review, dict):
        raise CatalogError("A review must be an object.")
    decisions = review.get("decisions", {})
    if not isinstance(decisions, dict) or any(
        key not in USES or value not in ("approved", "denied", "pending")
        for key, value in decisions.items()
    ):
        raise CatalogError("A review contains an invalid permission decision.")
    if any(value != "pending" for value in decisions.values()):
        evidence = review.get("evidence")
        if (
            not all(nonempty(review.get(key)) for key in BINDING)
            or not is_fixed_revision(review["revision"])
            or not is_digest(review["sha256"])
            or not nonempty(review.get("scope"))
            or not isinstance(evidence, list)
            or not evidence
            or not all(map(web_link, evidence))
        ):
            raise CatalogError(
                "A permission decision needs its review binding, scope and evidence links."
            )
    publication = row.get("publication", {})
    if not isinstance(publication, dict):
        raise CatalogError("Publication metadata must be an object.")
    if any(decisions.get(use) == "approved" for use in USES[1:]) and (
        not all(nonempty(publication.get(key)) for key in PUBLICATION)
        or not web_link(publication.get("source_url"))
    ):
        raise CatalogError("Public approval needs complete publication and license metadata.")

    return {**row, "sha256": digest, "sample_id": sample_id(row["kind"], digest)}


def import_rows(root: Path, incoming: list, *, preserve_review: bool = False) -> dict:
    if not isinstance(incoming, list):
        raise CatalogError("The manifest must be an array of sample entries.")
    hashes: dict[Path, str] = {}
    rows = [prepare(root, row, hashes) for row in incoming]
    keys = {(row["kind"], row["source"]) for row in rows}
    if len(keys) != len(rows):
        raise CatalogError("A manifest must contain each kind and source only once.")
    root.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(root / "catalog.sqlite3")) as db, db:
        db.execute("BEGIN IMMEDIATE")
        db.execute("""CREATE TABLE IF NOT EXISTS sources (
            kind TEXT, source TEXT, entry TEXT NOT NULL, PRIMARY KEY (kind, source)
        )""")
        if preserve_review:
            for row in rows:
                stored = db.execute(
                    "SELECT entry FROM sources WHERE kind = ? AND source = ?",
                    (row["kind"], row["source"]),
                ).fetchone()
                if stored is None:
                    continue
                previous = json.loads(stored[0])
                if any(row[key] != previous[key] for key in BINDING):
                    continue
                for key in ("review", "file"):
                    if key in previous:
                        row.setdefault(key, previous[key])
                if "publication" in previous:
                    row.setdefault(
                        "publication",
                        {
                            key: previous["publication"][key]
                            for key in PUBLICATION
                            if key in previous["publication"]
                        },
                    )
        db.executemany(
            "INSERT INTO sources VALUES (?, ?, ?) ON CONFLICT (kind, source) DO UPDATE SET entry = excluded.entry",
            [(row["kind"], row["source"], json_text(row)) for row in rows],
        )
    return {"sources": len(rows), "samples": len({row["sample_id"] for row in rows})}


def load_rows(root: Path, kind: str | None = None) -> list[dict]:
    uri = (root / "catalog.sqlite3").as_uri() + "?mode=ro"
    with closing(sqlite3.connect(uri, uri=True)) as db:
        if kind is None:
            rows = db.execute("SELECT entry FROM sources ORDER BY kind, source")
        else:
            rows = db.execute("SELECT entry FROM sources WHERE kind = ? ORDER BY source", (kind,))
        return [json.loads(entry) for (entry,) in rows]


def review_decisions(row: dict) -> dict:
    review = row.get("review", {})
    if is_fixed_revision(row.get("revision")) and all(
        row[key] == review.get(key) for key in BINDING
    ):
        return review.get("decisions", {})
    return {}


def file_status(root: Path, row: dict, hashes: dict[Path, str | None]) -> str:
    if row.get("file") is None:
        return "unverified"
    try:
        path = (root / row["file"]).resolve()
        if path not in hashes:
            try:
                hashes[path] = sha256(path)
            except OSError:
                hashes[path] = None
        digest = hashes[path]
    except (OSError, RuntimeError, ValueError):
        return "unreadable"
    if digest is None:
        return "unreadable"
    return "ok" if digest == row["sha256"] else "changed"


def export(root: Path, rows: list[dict]) -> dict:
    public = []
    hashes: dict[Path, str | None] = {}
    for row in rows:
        decisions = review_decisions(row)
        uses = [use for use in USES[1:] if decisions.get(use) == "approved"]
        if uses and file_status(root, row, hashes) == "ok":
            public.append(
                {
                    "sample_id": row["sample_id"],
                    "kind": row["kind"],
                    "permissions": uses,
                    "publication": {key: row["publication"][key] for key in PUBLICATION},
                }
            )
    return {"schema_version": 1, "sources": public}


def query_rows(
    root: Path, rows: list[dict], selected_id: str | None, use: str | None
) -> list[dict]:
    result = []
    hashes: dict[Path, str | None] = {}
    for row in rows:
        if selected_id is not None and row["sample_id"] != selected_id:
            continue
        decisions = review_decisions(row)
        if use is not None and decisions.get(use) != "approved":
            continue
        if (
            any(value != "pending" for value in decisions.values())
            and file_status(root, row, hashes) != "ok"
        ):
            decisions = {}
        if use is None or decisions.get(use) == "approved":
            result.append(
                {**row, "permissions": {key: decisions.get(key, "pending") for key in USES}}
            )
    return result


def main() -> int:
    parser = Parser(description=__doc__)
    parser.add_argument("--catalog", default=os.environ.get("EXCEL_SAMPLE_CATALOG"))
    commands = parser.add_subparsers(dest="command", required=True)
    importer = commands.add_parser("import", help="Register an external JSON manifest")
    importer.add_argument("manifest", type=Path)
    commands.add_parser("verify", help="Check current local bytes against recorded SHA-256")
    query = commands.add_parser("query", help="Inspect private source records")
    query.add_argument("--kind", choices=KINDS)
    query.add_argument("--sample-id")
    query.add_argument("--use", choices=USES, help="Require current bytes and review for this use")
    commands.add_parser("export", help="Print allowlisted public metadata")
    args = parser.parse_args()

    try:
        root = catalog_root(args.catalog)
        hashes: dict[Path, str | None] = {}
        status = 0
        if args.command == "import":
            result = import_rows(root, read_json(args.manifest))
        elif args.command == "query":
            result = query_rows(root, load_rows(root, args.kind), args.sample_id, args.use)
        elif args.command == "verify":
            result = [
                {"sample_id": row["sample_id"], "status": file_status(root, row, hashes)}
                for row in load_rows(root)
            ]
            status = int(any(item["status"] != "ok" for item in result))
        else:
            result = export(root, load_rows(root))
        print(json_text(result))
        return status
    except CatalogError as error:
        print(error, file=sys.stderr)
    except (OSError, RuntimeError, sqlite3.Error, ValueError, TypeError, KeyError):
        print("Unable to read or update the catalog or sample input.", file=sys.stderr)
    return 2


if __name__ == "__main__":
    sys.exit(main())
