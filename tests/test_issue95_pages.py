import contextlib
from copy import deepcopy
import hashlib
import io
import json
import math
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from statistics import median
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
try:
    from tools.research.issue95 import build
finally:
    sys.path.pop(0)


class PagesBuildTests(unittest.TestCase):
    def test_public_rankings_use_latest_approved_runs(self):
        files = build.site_files(build.ROOT)
        self.assertEqual(set(files), {"index.html", "style.css", "board.js", "favicon.svg", "leaderboard.json"})
        self.assertNotIn(b"@VERSION@", files["index.html"])
        approved = build.read_approved(build.ROOT)
        board = json.loads(files["leaderboard.json"])
        rows = {r["name"]: r for r in board["rows"]}
        self.assertIn("hybrid", rows)
        cpu, hybrid, selector, expanded, uniform, old_batch = (
            json.loads(approved[path])
            for path in (build.CPU, build.HYBRID, build.SELECTOR, build.EXPANDED, build.PERFORMANCE, build.LIFE)
        )
        self.assertEqual(len(rows), 14)
        self.assertEqual(board["date"], selector["date"])
        self.assertEqual(board["reference_date"], expanded["date"])
        self.assertEqual(rows["hybrid"]["device"], {"cuda": 1, "cpu_only": 17, "mixed": 0, "failed": 5})
        names = ("project", "rust", "ruby", "hybrid")
        self.assertEqual([rows[name]["accuracy"]["pass"] for name in names], [18, 18, 12, 18])
        self.assertEqual([rows[name]["accuracy"]["formula_pass"] for name in names], [16416, 15357, 67, 16416])
        for name in names:
            self.assertEqual(rows[name]["accuracy"]["total"], 23)
            self.assertEqual(rows[name]["accuracy"]["formula_total"], 16475)
            self.assertEqual(rows[name]["code"]["standalone"], rows[name]["accuracy"]["pass"])
        self.assertEqual(rows["excel_to_code"]["accuracy"]["pass"], 2)
        independent = {name: [0.0] * 5 for name in rows}
        for sample, new, gpu, old in zip((s for s in expanded["samples"] if s["checked"]), cpu["workbooks"],
                                         hybrid["workbooks"], uniform["samples"], strict=True):
            self.assertEqual((gpu["id"], sample["input_sha256"]), (new["id"], new["input_sha256"]))
            peers = {}
            accuracy = {}
            for name in rows:
                if name == "hybrid":
                    run = gpu["auto"]
                    accuracy[name] = run["correct"]
                    if run["status"] == "pass":
                        peers[name] = (median(r["ns"] for r in run["rounds"][1:]), run["runtime_peak_mib"],
                                       run["reserved_peak_bytes"] / 2**20)
                elif name in names:
                    run = new[name]
                    accuracy[name] = run["correct"]
                    if accuracy[name] == sample["targets"]:
                        peers[name] = (median(run["samples_ns"][1:]), run["peak_mib"], 0)
                else:
                    accuracy[name] = sample["engines"][name].get("correct", 0)
                    run = old["engines"][name]
                    if run.get("correct") == sample["targets"]:
                        peers[name] = (median(run["run_ns"][1:]), run["peak_mib"], 0)
            for name, points in independent.items():
                points[0] += 30 * (accuracy[name] == sample["targets"]) / 23
                points[1] += 30 * accuracy[name] / sample["checked"] / 23
                if name in peers:
                    ns, rss, vram = peers[name]
                    points[2] += 20 / 23
                    points[3] += 15 * min(t for t, _, _ in peers.values()) / ns / 23
                    points[4] += 5 * min(h + d for _, h, d in peers.values()) / (rss + vram) / 23
        for name, row in rows.items():
            self.assertAlmostEqual(row["score"], sum(independent[name]))
            for part, expected in zip(("pass", "accuracy", "standalone", "speed", "memory"),
                                      independent[name], strict=True):
                self.assertAlmostEqual(row["points"][part], expected)
        self.assertEqual(list(rows), sorted(rows, key=lambda name: -rows[name]["score"]))
        self.assertAlmostEqual(rows["hybrid"]["metrics"]["vram"], 80928 / 2**20)
        self.assertEqual((board["policies"], board["scenarios"], board["checked"]), (10000, 3, 750000))
        self.assertEqual(set(board["life"]), {"hybrid", "rust", "project", "formualizer", "pycel", "codcel", "excel", "lifelib"})
        failures = {n: r["failure"] for n, r in old_batch["engines"].items() if "failure" in r}
        self.assertEqual(board["unavailable"], {**failures, "ruby": "no_selector"})
        self.assertEqual(board["timeout_s"], 180)
        self.assertEqual(set(board["life"]) | set(board["unavailable"]), set(rows) | {"excel", "lifelib"})
        self.assertTrue(set(board["life"]).isdisjoint(board["unavailable"]))
        for name in ("project", "rust", "hybrid"):
            runs = selector["engines"][name]["rounds"]
            row = board["life"][name]
            self.assertEqual(row["date"], selector["date"])
            self.assertEqual(row["first_s"], runs[0]["elapsed_s"])
            self.assertEqual(row["seconds"], median(run["elapsed_s"] for run in runs[1:]))
            self.assertEqual(row["peak_mib"], max(run["peak_mib"] for run in runs))
            self.assertEqual(row["vram_mib"], max(run.get("execution", {}).get("reserved_peak_bytes", 0)
                                                  for run in runs) / 2**20)
            self.assertEqual(row["maximum"], max(run["maximum"] for run in runs))
            self.assertEqual(row["workers"], 1 if name == "hybrid" else 12)
            source = selector["engines"][name]
            self.assertEqual(row["deploy_s"], source["convert_s"] + source.get("compile_s", 0))
        for name in set(board["life"]) - {"project", "rust", "hybrid", "lifelib"}:
            old = old_batch["engines"][name]
            row = board["life"][name]
            self.assertEqual(row["date"], old_batch["date"])
            self.assertIsNone(row["deploy_s"])
            self.assertEqual(row["first_s"], old["samples_s"][0])
            self.assertEqual({k: row[k] for k in ("seconds", "peak_mib", "maximum", "workers")},
                             {k: old[k] for k in ("seconds", "peak_mib", "maximum", "workers")})

    def test_policy_batches_use_the_parallel_replay_and_separate_deployment(self):
        approved = build.read_approved(build.ROOT)
        data = json.loads(approved[build.BATCHES])
        board = build.current_results(approved)
        small, scale = board["life"]["lifelib"], board["scale"]
        self.assertEqual((small["workers"], small["environment"], small["date"]), (12, "Windows", "2026-12-30"))
        self.assertAlmostEqual(small["seconds"], 2.8530985)
        self.assertEqual(small["peak_mib"], 2328.2265625)
        self.assertIsNone(small["deploy_s"])
        self.assertEqual((scale["policies"], scale["scenarios"], scale["checked"], scale["excel_checked"]),
                         (100000, 100, 250000000, 25200))
        self.assertEqual(set(scale["life"]), {"project", "rust", "hybrid", "lifelib", "formualizer"})
        for name, row in scale["life"].items():
            run = data["engines"][name]
            self.assertEqual(row["first_s"], run["samples_s"][0])
            if name == "formualizer":
                self.assertEqual(row["rounds"], 2)
                self.assertEqual(row["seconds"], sum(run["samples_s"]) / 2)
            else:
                self.assertEqual(row["rounds"], 6)
                self.assertEqual(row["seconds"], median(run["samples_s"][1:]))
            self.assertEqual(row["peak_mib"], max(run["peaks_mib"]))
            self.assertEqual(row["workers"], 1 if name == "hybrid" else 12)
            self.assertEqual(row["maximum"], run.get("maximum"))
            self.assertEqual(row["deploy_s"], None if name == "lifelib" else
                             run["convert_s"] + run.get("compile_s", 0))
        self.assertEqual(scale["life"]["hybrid"]["vram_mib"], 93.14303588867188)
        for change in (
            lambda d: d["lifelib_10k"].update(workers=1),
            lambda d: d["engines"]["project"]["samples_s"].pop(),
            lambda d: d["engines"]["lifelib"].update(identical_outputs=5),
            lambda d: d["engines"]["formualizer"].update(identical_outputs=1),
            lambda d: d["engines"]["formualizer"]["samples_s"].pop(),
            lambda d: d["engines"]["rust"].pop("compile_s"),
            lambda d: d["engines"]["hybrid"].update(checked=249999999),
            lambda d: d["engines"]["hybrid"]["kernel_counts"].pop(),
            lambda d: d["excel_sample"].update(maximum=0.01),
        ):
            invalid = deepcopy(data)
            change(invalid)
            with self.assertRaises(build.PublishError):
                build.windows_batches(invalid)

    def test_public_rankings_reject_incomplete_or_false_gpu_evidence(self):
        approved = build.read_approved(build.ROOT)
        cpu, hybrid, selector = (json.loads(approved[name]) for name in (build.CPU, build.HYBRID, build.SELECTOR))
        gpu_index = next(i for i, row in enumerate(hybrid["workbooks"]) if row["auto"]["placement"] == "cuda")
        def one_fallback(data):
            row = data["workbooks"][gpu_index]
            previous = row["auto"]["rounds"][-1]
            row["auto"]["rounds"][-1] = dict(row["cpu"]["rounds"][-1], ns=previous["ns"],
                                             reserved_peak_bytes=previous["reserved_peak_bytes"],
                                             device_imported=True)
            row["auto"]["placement"] = "mixed"
            data["coverage"]["auto"]["placement"].pop("cuda")
            data["coverage"]["auto"]["placement"]["mixed"] = 1

        def all_cpu(data):
            row = data["workbooks"][gpu_index]
            row["auto"] = deepcopy(row["cpu"])
            data["coverage"]["auto"] = deepcopy(data["coverage"]["cpu"])

        for alter in (one_fallback, all_cpu):
            with self.subTest(missing_device=alter.__name__):
                data = deepcopy(hybrid)
                alter(data)
                with self.assertRaisesRegex(ValueError, "missing six-round device evidence"):
                    build.current_results({**approved, build.HYBRID: json.dumps(data).encode()})

        cases = (
            (build.CPU, cpu, lambda data: data["workbooks"][0]["project"]["samples_ns"].pop()),
            (build.CPU, cpu, lambda data: data["workbooks"][0].update(target_file_sha256="0" * 64)),
            (build.HYBRID, hybrid, lambda data: data["workbooks"][gpu_index]["auto"]["rounds"].pop()),
            (build.HYBRID, hybrid, lambda data: data["workbooks"][gpu_index].update(
                auto=dict(deepcopy(data["workbooks"][gpu_index]["cpu"]), placement="cuda"))),
            (build.SELECTOR, selector, lambda data: data["engines"]["hybrid"]["rounds"].pop()),
            (build.SELECTOR, selector, lambda data: data["engines"]["hybrid"]["rounds"][-1].update(checked=749999)),
            (build.SELECTOR, selector, lambda data: data["engines"]["hybrid"]["rounds"][-1].update(
                execution=deepcopy(data["probes"]["full_cpu"]["execution"]))),
        )
        for i, (path, original, alter) in enumerate(cases):
            with self.subTest(case=i):
                data = deepcopy(original)
                alter(data)
                with self.assertRaises(ValueError):
                    build.current_results({**approved, path: json.dumps(data).encode()})

    def test_public_rankings_isolate_other_gpu_environment(self):
        approved = build.read_approved(build.ROOT)
        hybrid = json.loads(approved[build.HYBRID])
        hybrid["environment"]["logical_cpu_affinity"] = [7]
        result = build.current_results({**approved, build.HYBRID: json.dumps(hybrid).encode()})
        reference = json.loads(build.site_files(build.ROOT)["leaderboard.json"])
        rows = {r["name"]: r for r in result["rows"]}
        self.assertFalse(rows["hybrid"]["comparable"])
        self.assertEqual(result["rows"][-1]["name"], "hybrid")
        self.assertEqual(rows["hybrid"]["paired_cpu"]["workbooks"], 1)
        self.assertEqual(rows["hybrid"]["paired_cpu"]["direct_targets"], 9900)
        same_fields = approved[build.HYBRID] + b" "
        isolated = build.current_results({**approved, build.HYBRID: same_fields})
        self.assertFalse(isolated["rows"][-1]["comparable"])
        for row in reference["rows"]:
            if row["name"] != "hybrid":
                self.assertGreaterEqual(rows[row["name"]]["score"] + 1e-12, row["score"])

    def test_device_reservations_reduce_memory_points(self):
        books = [{"targets": 1, "checked": 1, "engines": {
            "project": {"correct": 1, "performance": {"correct": 1, "median_ns": 10, "convert_ms": 1, "peak_mib": 10}},
            "hybrid": {"correct": 1, "performance": {"correct": 1, "median_ns": 10, "convert_ms": 1,
                                                     "peak_mib": 5, "reserved_peak_bytes": 95 * 2**20}},
        }}]
        cpu, gpu = build.score_rows(books, {"project": "", "hybrid": ""}, {})
        self.assertEqual((cpu["points"]["memory"], gpu["points"]["memory"]), (5, 0.5))

    def test_shared_plan_comparison_keeps_archives_separate(self):
        files = build.archive_files(build.ROOT)
        self.assertEqual(files['backend-comparison.json'], (build.ROOT / build.BACKENDS).read_bytes().replace(b'\r\n', b'\n'))
        self.assertIn(b'backends.html', files['index.html'])
        self.assertNotIn(b'issue132', files['leaderboard.json'])
        runs = json.loads(files['backend-comparison.json'])
        books = json.loads(build.read_approved(build.ROOT)[build.EXPANDED])['samples']
        self.assertEqual((runs['scope']['workbooks'], runs['scope']['targets'], runs['scope']['comparable']), (23, 16478, 16475))
        self.assertEqual(runs['coverage']['ruby']['outcomes']['pass'], 12)
        for item, field, value in (
            (runs['coverage']['ruby'], 'correct', 0),
            (runs['matched'], 'workbook_ids', [1]),
            (runs['cuda']['fallback'], 'kernel_count', 1),
            (runs['cuda']['device']['samples'][0], 'host_to_device_bytes', 0),
            (runs['cuda_three_arrays']['device']['samples'][0], 'host_to_device_bytes', 128),
        ):
            with patch.dict(item, {field: value}), self.assertRaises(ValueError):
                build.backend_comparison.validate(runs, books)

    def test_loop_comparison_is_separate_from_the_ranking(self):
        files = build.archive_files(build.ROOT)
        runs = json.loads(files["rust-loops.json"])
        self.assertEqual(files["rust-loops.json"], build.read_approved(build.ROOT)[build.LOOPS])
        self.assertIn(b'?view=loops', files["index.html"])
        self.assertNotIn(b'issue121', files["leaderboard.json"])
        books = json.loads(files["measurements.json"])["samples"]
        for side in ("before", "after"):
            self.assertEqual(len(runs["samples"][side]), 23)
            self.assertEqual([s["rows"] for s in runs["synthetic"][side]], [106, 1060])
        for row in runs["synthetic"]["after"]:
            self.assertEqual((row["bodies"], row["loops"]), (1, 1))
        formal = runs["formal_python"]["compared_to_baseline"]
        for item, field, value in [
            (formal["paired_ratios"], "saved", 0),
            (formal["result"]["candidate"][0]["increased"], "samples_ns", [1]),
            (formal["artifacts"]["candidate"], "metadata_bytes", 755045),
            (runs["synthetic"]["after"][1], "bodies", 1060),
            (runs["selector"]["after"]["rust"], "samples_ms", [1]),
            (runs["samples"]["after"][0], "targets", 0),
            (runs["retests"], "samples", []),
            (runs["shared_formula"], "mapped_formula_members", 461),
            (runs, "selector_static_regeneration", False),
        ]:
            with patch.dict(item, {field: value}), self.assertRaises(build.PublishError):
                build.validate_loops(runs, books)

    def test_expanded_leaderboard(self):
        files = build.archive_files(build.ROOT)
        group, = json.loads(files["leaderboard.json"])["groups"]
        raw = json.loads(files["measurements.json"])
        self.assertEqual(len(group["rows"]), 12)
        self.assertEqual([s["name"] for s in group["details"]], [s["name"] for s in raw["samples"]])
        self.assertTrue(all(s["checked"] > 0 for s in raw["samples"]))
        common = [s for s in group["details"] if s["common"]]
        self.assertEqual((len(common), sum(s["targets"] for s in common)), (9, 47))
        self.assertEqual(sum(bool(r["metrics"]) for r in group["rows"]), 11)
        for row in group["rows"]:
            runs = [s["engines"][row["name"]] for s in raw["samples"]]
            self.assertEqual(len(runs), 23)
            valid = []
            score = 0
            for sample, run in zip(raw["samples"], runs):
                score += 30 * (run.get("correct") == sample["targets"])
                score += 30 * run.get("correct", 0) / sample["checked"]
                perf = run["performance"]
                if perf.get("correct") != sample["targets"]:
                    self.assertNotIn("speed_points", perf)
                    self.assertNotIn("memory_points", perf)
                    self.assertTrue(perf.get("reason") or "correct" in perf)
                    continue
                valid.append(perf)
                peers = [e["performance"] for e in sample["engines"].values()
                         if e["performance"].get("correct") == sample["targets"]]
                best = min(median(r["run_ns"][1:]) for r in peers)
                score += 20 + 15 * best / median(perf["run_ns"][1:])
                score += 5 * min(r["peak_mib"] for r in peers) / perf["peak_mib"]
            self.assertAlmostEqual(row["score"], score / 23)
            self.assertEqual(row["code"]["standalone"], len(valid))
            if valid:
                self.assertEqual(row["metrics"], {
                    "conversion": median(r["convert_ms"] for r in valid),
                    "time": median(median(r["run_ns"][1:]) for r in valid) / 1000,
                    "ram": max(r["peak_mib"] for r in valid),
                })
            rates = [r.get("correct", 0) / s["checked"] for r, s in zip(runs, raw["samples"])]
            self.assertAlmostEqual(row["accuracy"]["mean_accuracy"], sum(rates) / 23)
            self.assertEqual(row["accuracy"]["total"], 23)
            self.assertEqual(row["accuracy"]["formula_total"], 16475)
            self.assertEqual(row["accuracy"]["formula_pass"], sum(r.get("correct", 0) for r in runs))
        rows = {r["name"]: r for r in group["rows"]}
        self.assertEqual(rows["rust"]["code"]["standalone"], 5)
        self.assertEqual(rows["excel_grapher"]["code"]["standalone"], 12)
        self.assertEqual(rows["codcel"]["code"], {"edit": 8, "standalone": 9})
        self.assertEqual(rows["excel2py"]["accuracy"]["pass"], 0)
        self.assertFalse(rows["excel2py"]["metrics"])
        for name, passes in {"formualizer": 16, "pycel": 13, "formulas": 14, "afc": 3, "excel2py": 0}.items():
            self.assertEqual(rows[name]["code"]["standalone"], passes)
            runs = [s["engines"][name] for s in raw["samples"]]
            self.assertTrue(all("export_correct" in r or r.get("export_error") for r in runs))
            self.assertEqual(sum(r["export"] for r in runs), passes)
        self.assertEqual(group["trials"], {
            "matched": {"files": 5, "project": 89.187, "rust": 0.159},
            "graphs": 19, "previous_ms": 28.08, "common_model_ms": 5.27, "all_ms": 632.05, "passed": 18,
            "reload_ms": 482.94, "model_ms": 184.37, "rust_count": 5,
            "rust_ms": 4.65, "python_ms": 241.71, "build_s": 9.83,
        })
        for sample in raw["samples"]:
            project = sample["engines"]["project"]
            if "error" not in project["rust_trial"]:
                self.assertEqual(project["rust_trial"]["correct"], sample["targets"])
            if not project["local_analysis"]["graphs"]:
                self.assertIn("error", project["local_analysis"])

    def test_lifelib_speed_requires_the_entire_batch(self):
        files = build.archive_files(build.ROOT)
        group, = json.loads(files["leaderboard.json"])["groups"]
        data = json.loads(files["measurements.json"])
        batch = data["life10k"]
        self.assertEqual(set(group["life"]), set(data["versions"]) | {"excel", "lifelib"})
        self.assertEqual(set(data["versions"]), {r["name"] for r in data["ranking"]})
        self.assertEqual(batch["policies"] * batch["scenarios"] * batch["fields"], 750000)
        for case in batch["excel"]["scenarios"]:
            self.assertEqual((case["checked_values"], case["outside_tolerance"], case["nonfinite"]),
                             (250000, 0, 0))
        engines = batch["engines"]
        passed = {k for k, v in group["life"].items() if "seconds" in v}
        self.assertEqual(passed, {"project", "rust", "formualizer", "pycel", "codcel", "lifelib", "excel"})
        self.assertGreater(group["life"]["formulas"]["partial_peak_mib"], 0)
        self.assertNotIn("peak_mib", group["life"]["formulas"])
        for name in passed:
            native = name in ("excel", "lifelib")
            self.assertEqual(engines[name]["standalone"], not native)
            self.assertEqual(engines[name]["workers"], 1 if native else 12)
            self.assertEqual(len(engines[name]["peaks_mib"]), 6)
            self.assertFalse(group["life"][name].get("direct"))
            self.assertEqual(group["life"][name]["peak_mib"], max(engines[name]["peaks_mib"]))
            self.assertEqual(group["life"][name]["seconds"], median(engines[name]["samples_s"][1:]))
        for name, changes in [("codcel", {"workers": 1}), ("pycel", {"peaks_mib": [1]}),
                              ("excel", {"peak_mib": 0}), ("afc", {"peak_mib": 1})]:
            with patch.dict(engines[name], changes), self.assertRaises(build.PublishError):
                build.life_results(batch, data["versions"])
        for field, bad in [("checked", 749999), ("maximum", 0.00001), ("seconds", 0),
                           ("peak_mib", 0), ("standalone", False)]:
            with patch.dict(engines["project"], {field: bad}), self.assertRaises(build.PublishError):
                build.life_results(batch, data["versions"])

    def test_scope_and_exact_values(self):
        files = build.archive_files(build.ROOT)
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
        self.assertEqual(build.archive_files(build.ROOT), files)

    def test_public_fixtures_and_shared_denominator(self):
        files = build.archive_files(build.ROOT)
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
        files = build.archive_files(build.ROOT)
        newest = "2027-01-01.1"
        with patch.dict(build.DATASETS, {newest: lambda _root: {"benchmarks.json": b"new"}}):
            with patch.object(build, "DEFAULT_RELEASE", newest):
                updated = build.archive_files(build.ROOT)
            with patch.object(build, "DEFAULT_RELEASE", build.RELEASE):
                rolled_back = build.archive_files(build.ROOT)
        self.assertEqual(rolled_back["datasets/2027-01-01.1/benchmarks.json"], b"new")
        for name, body in files.items():
            if name.startswith("datasets/"):
                self.assertEqual(updated[name], body)
                self.assertEqual(rolled_back[name], body)
        self.assertIn(b"2027-01-01.1,2026-12-28.4,2026-12-28.3,2026-12-28.2,2026-12-28.1", rolled_back["index.html"])
        self.assertIn(b'<noscript><p>', rolled_back["index.html"])
        self.assertIn(b'href="datasets/2027-01-01.1/benchmarks.json"', updated["index.html"])
        self.assertIn(b'href="datasets/2026-12-28.1/benchmarks.json"', rolled_back["index.html"])
        self.assertIn(b'data-default="2027-01-01.1"', updated["index.html"])
        self.assertIn(b'data-default="2026-12-28.1"', rolled_back["index.html"])
        with patch.object(build, "DEFAULT_RELEASE", newest), self.assertRaises(build.PublishError):
            build.archive_files(build.ROOT)

    def test_latest_comparison_uses_shared_passing_workbooks(self):
        files = build.archive_files(build.ROOT)
        old_files = f"datasets/{build.AFTER_108_RELEASE}/"
        new_files = f"datasets/{build.AFTER_118_RELEASE}/"
        old, *other_groups = json.loads(files[old_files + "benchmarks.json"])["groups"]
        new, *unchanged = json.loads(files[new_files + "benchmarks.json"])["groups"]
        self.assertEqual(other_groups, unchanged)
        self.assertEqual(old["comparison"]["release"], build.SYNTHETIC_RELEASE)
        self.assertEqual(new["comparison"]["release"], build.AFTER_108_RELEASE)
        self.assertEqual(build.DEFAULT_RELEASE, build.AFTER_118_RELEASE)
        self.assertEqual(files[old_files + "catalog-export.json"], files[new_files + "catalog-export.json"])
        for release, digest in (
            (build.RELEASE, "b3e131c46ee5d2e5e4437218ee900ec048176d213004681b5142decb9729c2b1"),
            (build.SYNTHETIC_RELEASE, "c4ba09904b6cc446f1531fa61ef587d19b7605b0471eeb52ca425e09069e61af"),
            (build.AFTER_108_RELEASE, "a1c4fa77ebd99ab59e5080df1e4aa135861c55f6f0e2e9e9e52b8b1b2783e437"),
        ):
            self.assertEqual(hashlib.sha256(files[f"datasets/{release}/benchmarks.json"]).hexdigest(), digest)

        before, after = (json.loads(files[prefix + "samples24-measurements.json"])
                         for prefix in (old_files, new_files))
        comparison = new["comparison"]
        shared = {s["name"] for s in old["details"] if s["common"]} & {
            s["name"] for s in new["details"] if s["common"]
        }
        self.assertEqual(comparison["files"], len(shared))
        self.assertEqual(comparison["cells"], sum(s["targets"] for s in old["details"] if s["name"] in shared))
        for row in comparison["rows"]:
            previous = next(r for r in old["rows"] if r["name"] == row["name"])
            self.assertEqual(row["accuracy"], previous["accuracy"])
            self.assertEqual(row["code"], previous["code"])
            for key, run in (("before", before), ("after", after)):
                engines = [s["engines"][row["name"]] for s in run["samples"] if s["name"] in shared]
                self.assertEqual(row[key]["first_load"], sum(e["ms"][0] for e in engines))
                self.assertEqual(row[key]["reload"], median(sum(e["ms"][i] for e in engines) for i in range(1, 6)))
                self.assertEqual(row[key]["file_peak"], median(e["mib"] for e in engines))
            for key in ("first_load", "reload"):
                self.assertEqual(row["speedup"][key], row["before"][key] / row["after"][key])
        self.assertEqual(len(comparison["rows"]), 4)

        removed = next(s for s in after["samples"] if s["name"] in shared)
        removed["engines"]["project"]["correct"] = 0
        reduced = build.synthetic_comparison(before, after, old, build.AFTER_108_RELEASE)
        self.assertEqual(reduced["files"], len(shared) - 1)
        self.assertEqual(reduced["cells"], comparison["cells"] - removed["targets"])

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
