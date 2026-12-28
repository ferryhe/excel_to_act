import contextlib
import hashlib
import io
import json
import math
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
try:
    from tools.research.issue95 import build
finally:
    sys.path.pop(0)


class PagesBuildTests(unittest.TestCase):
    def test_scope_and_exact_values(self):
        files = build.site_files(build.ROOT)
        data = json.loads(files[f"datasets/{build.RELEASE}/benchmarks.json"])
        claims, lifelib = data["groups"]
        project, formualizer, formulas, pycel = claims["rows"]
        for key in ("caller", "case_rate"):
            with self.subTest(metric=key):
                self.assertEqual(
                    [row["metrics"][key]["status"] for row in (project, formualizer, formulas, pycel)],
                    ["comparable", "observed", "comparable", "observed"],
                )
        for row in claims["rows"]:
            for key in ("cold", "change", "warm_rate"):
                self.assertEqual(row["metrics"][key], {"status": "unmeasured"})
            self.assertEqual(row["metrics"]["vram_warm"], {"status": "na"})
            self.assertEqual(row["metrics"]["end_to_end"]["status"], "observed")
            self.assertEqual(row["metrics"]["ram_process"]["status"], "observed")
            self.assertEqual(row["accuracy"], {"pass": 5, "total": 5, "fail": 0, "timeout": 0,
                                              "unsupported": 0, "skipped": 0,
                                              "formula_pass": 6, "formula_total": 6})
        self.assertAlmostEqual(project["metrics"]["caller"]["median"], 10.016749729402363)
        self.assertAlmostEqual(formulas["metrics"]["caller"]["speedup"], 1 / 0.7073451860968717)
        self.assertEqual(project["metrics"]["case_rate"]["median"], 499.24159770171485)
        self.assertEqual(formulas["metrics"]["case_rate"]["median"], 706.2765398154554)
        self.assertEqual(formulas["metrics"]["case_rate"]["min"], 646.253637781151)
        self.assertEqual(formulas["metrics"]["case_rate"]["max"], 868.8248377935168)
        self.assertEqual(len(lifelib["rows"]), 6)
        self.assertTrue(all(row["metrics"]["warm_rate"]["status"] == "comparable" for row in lifelib["rows"]))
        self.assertEqual(lifelib["baseline"], "上游 modelx")
        cuda = lifelib["rows"][-1]
        self.assertAlmostEqual(cuda["metrics"]["warm_rate"]["median"], 127492477.94380131)
        self.assertAlmostEqual(cuda["metrics"]["warm"]["speedup"], 1.9662781 / .0058827)
        self.assertEqual(cuda["metrics"]["change"]["samples"], 1)
        self.assertEqual(cuda["metrics"]["change"]["median"], 5.9561)
        self.assertEqual(cuda["accuracy"]["snapshot"]["values"], 7_500_000)
        self.assertEqual(cuda["accuracy"]["upstream"]["values"], 8_250_000)
        self.assertEqual(cuda["metrics"]["vram_warm"]["status"], "observed")
        self.assertEqual(lifelib["rows"][0]["metrics"]["vram_warm"], {"status": "na"})
        self.assertEqual(build.site_files(build.ROOT), files)

    def test_public_fixtures_and_shared_denominator(self):
        files = build.site_files(build.ROOT)
        prefix = f"datasets/{build.SYNTHETIC_RELEASE}/"
        group, *others = json.loads(files[prefix + "benchmarks.json"])["groups"]
        old = json.loads(files[f"datasets/{build.RELEASE}/benchmarks.json"])
        self.assertEqual(old["groups"], others)
        raw = json.loads(files[prefix + "samples24-measurements.json"])
        sources = json.loads(files[prefix + "catalog-export.json"])["sources"][17:]
        self.assertEqual(len(sources), 24)
        self.assertEqual(len({s["sample_id"] for s in sources}), 24)
        for row in sources:
            meta = row["publication"]
            repo = meta["source_url"].split("/")[4]
            folder = build.ROOT / build.SOURCE_24 / "fixtures" / repo
            payload = (folder / (meta["title"] + ".fixture")).read_bytes()
            self.assertEqual("workbook:" + hashlib.sha256(payload).hexdigest(), row["sample_id"])
            notice = (folder / meta["notice"].split("/")[-1]).read_text(encoding="utf8")
            self.assertIn(meta["attribution"], notice)
            self.assertEqual(meta["license"], "MIT")
        self.assertFalse(any(name.endswith(".fixture") for name in files))
        cases = [s for s in raw["samples"] if s["targets"]
                 and all(v.get("correct") == s["targets"] for v in s["engines"].values())]
        self.assertEqual([s["name"] for s in cases], [s["name"] for s in group["details"] if s["common"]])
        for row in group["rows"]:
            times = [sum(s["engines"][row["name"]]["ms"][i] for s in cases) for i in range(1, 6)]
            self.assertEqual(row["metrics"]["reload"]["median"], sorted(times)[2])
            self.assertEqual(row["accuracy"]["total"], 23)
            self.assertEqual(row["accuracy"]["formula_total"], sum(s["checked"] for s in raw["samples"]))

    def test_rollback_default_preserves_all_archived_bytes(self):
        files = build.site_files(build.ROOT)
        newest = "2027-01-01.1"
        with patch.dict(build.DATASETS, {newest: lambda _root: {"benchmarks.json": b"new"}}):
            with patch.object(build, "DEFAULT_RELEASE", newest):
                updated = build.site_files(build.ROOT)
            with patch.object(build, "DEFAULT_RELEASE", build.RELEASE):
                rolled_back = build.site_files(build.ROOT)
        self.assertEqual(rolled_back["datasets/2027-01-01.1/benchmarks.json"], b"new")
        for name, body in files.items():
            if name.startswith("datasets/"):
                self.assertEqual(updated[name], body)
                self.assertEqual(rolled_back[name], body)
        self.assertIn(b"2027-01-01.1,2026-12-28.2,2026-12-28.1", rolled_back["index.html"])
        self.assertIn(b'<noscript><p>', rolled_back["index.html"])
        self.assertIn(b'href="datasets/2027-01-01.1/benchmarks.json"', updated["index.html"])
        self.assertIn(b'href="datasets/2026-12-28.1/benchmarks.json"', rolled_back["index.html"])
        self.assertIn(b'data-default="2027-01-01.1"', updated["index.html"])
        self.assertIn(b'data-default="2026-12-28.1"', rolled_back["index.html"])
        with patch.object(build, "DEFAULT_RELEASE", newest), self.assertRaises(build.PublishError):
            build.site_files(build.ROOT)

    def test_missing_metric_and_invalid_counts(self):
        self.assertEqual(build.metric(None), {"status": "unmeasured"})
        for bad in ({"min": 1, "median": 0, "max": 3}, {"min": 1, "median": math.nan, "max": 3},
                    {"min": 1, "median": 2, "max": 1}, {"min": True, "median": 2, "max": 3}):
            with self.subTest(bad=bad), self.assertRaises(build.PublishError):
                build.metric(bad)
        for total in (0, 4, 6, True):
            with self.subTest(total=total), self.assertRaises(build.PublishError):
                build.validate_counts((5, 0, 0, 0, 0), total)

    def test_failed_approval_preserves_artifact_and_hides_input(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            files = build.site_files(build.ROOT)
            for name in build.APPROVED:
                path = root / name
                path.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(build.ROOT / name, path)
            shutil.copytree(build.ROOT / "web/benchmarks", root / "web/benchmarks")
            site = root / "site"
            build.publish(root, site)
            build.publish(root, site)
            self.assertEqual({p.relative_to(site).as_posix(): p.read_bytes()
                              for p in site.rglob("*") if p.is_file()}, files)
            markers = ("private_fields", "SENSITIVE-RAW-C:\\fixture", "raw-workbook.xlsx")
            for name in build.APPROVED:
                with self.subTest(source=name):
                    candidate = root / name
                    original = candidate.read_bytes()
                    candidate.write_bytes(original + " ".join(markers).encode())
                    log = io.StringIO()
                    with contextlib.redirect_stderr(log):
                        self.assertEqual(build.main([str(site)], root=root), 1)
                    self.assertEqual(log.getvalue(), "Build rejected: approval mismatch.\n")
                    self.assertEqual({p.relative_to(site).as_posix(): p.read_bytes()
                                      for p in site.rglob("*") if p.is_file()}, files)
                    candidate.write_bytes(original)
            private = root / "web/benchmarks/raw-workbook.xlsx"
            private.write_text("SENSITIVE-RAW")
            self.assertEqual(build.site_files(root), files)
            self.assertTrue(all(marker.encode() not in body for marker in markers for body in files.values()))


if __name__ == "__main__":
    unittest.main()
