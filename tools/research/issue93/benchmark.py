"""Reproduce the Issue #93 benchmark on a private, synthetic Excel workbook."""

import argparse
from datetime import datetime, timezone
import os
from pathlib import Path
import platform
import shutil
from statistics import median
import subprocess
import sys
from threading import Event, Thread
from time import perf_counter

from tools.research.issue92 import catalog

from .engines import PINS, THREAD_LIMITS
from .fixture import CASES, PUBLIC_SCOPE, SOURCE, TARGETS, WORKBOOK, create_workbook, make_workload, write_json
from .formualizer_engine import MODES
from .reconcile import STATUS, capture, compare, verify_receipt


ROOT = Path(__file__).resolve().parents[3]
ENGINES = ("project", *PINS)
ENGINE_NOT_REQUESTED = "External engines require the explicit --engine-python option"
REASON = {
    "fail": "calculation, conversion or reconciliation failed",
    "timeout": "exceeded the per-process timeout",
    "unsupported": "engine explicitly reported an unsupported operation",
}


def stats(values):
    return {"min": min(values), "median": median(values), "max": max(values)} if values else None


def ratios(samples):
    baseline = samples["project"]
    identity = ("workload_sha256", "measurement_boundary", "execution_scope", "python")

    def eligible(runs):
        return len(runs) >= 3 and all(baseline[0].get(field) for field in identity) and all(
            row.get("fallback") is False and 0 < row.get("caller_seconds", 0) < float("inf")
            and row["comparison"]["cases"]["pass"] == len(CASES)
            and all(row.get(field) == baseline[0].get(field) for field in identity)
            for row in runs
        )

    if not eligible(baseline):
        return {}
    reference = median(row["caller_seconds"] for row in baseline)
    return {name: median(row["caller_seconds"] for row in runs) / reference
            for name, runs in samples.items() if name != "project" and len(runs) == len(baseline)
            and eligible(runs)}


SAMPLE_SECONDS = 0.005


def monitor(pid, stop, samples, errors):
    # Same-time process-tree working-set sum, as in #88 and #90.
    import psutil

    while not stop.is_set():
        started = perf_counter()
        working_sets = {}
        try:
            root = psutil.Process(pid)
            for item in [root, *root.children(recursive=True)]:
                try:
                    memory = item.memory_info()
                    working_sets[item.pid] = memory.wset if sys.platform == "win32" else memory.rss
                except psutil.NoSuchProcess:
                    if item.pid == pid:
                        return
        except psutil.NoSuchProcess:
            return
        except (OSError, psutil.Error) as exc:
            errors.append(str(exc))
            return
        ended = perf_counter()
        samples.append({"start": started, "end": ended, "working_sets": working_sets,
                        "total_bytes": sum(working_sets.values())})
        stop.wait(max(0, SAMPLE_SECONDS - (ended - started)))


def run_sample(engine, interpreter, out, sample, timeout, formualizer_mode="full"):
    from psutil import NoSuchProcess, Process

    destination = out / engine / str(sample)
    destination.mkdir(parents=True)
    command = [str(interpreter), "-B", "-m", "tools.research.issue93.engines",
               engine, str(out), str(destination)]
    if engine == "formualizer":
        command.append(formualizer_mode)
    environment = os.environ | THREAD_LIMITS | {"PYTHONPATH": str(ROOT / "src")}
    stop = Event()
    observations, errors = [], []
    timed_out = False
    started = perf_counter()
    with (destination / "console.log").open("wb") as console:
        with subprocess.Popen(command, cwd=ROOT, env=environment,
                              stdout=console, stderr=subprocess.STDOUT) as child:
            sampler = Thread(target=monitor, args=(child.pid, stop, observations, errors), daemon=True)
            sampler.start()
            try:
                child.wait(timeout=timeout)
            except subprocess.TimeoutExpired:
                timed_out = True
                try:
                    for descendant in reversed(Process(child.pid).children(recursive=True)):
                        try:
                            descendant.kill()
                        except NoSuchProcess:
                            pass
                except NoSuchProcess:
                    pass
                child.kill()
                child.wait()
            finally:
                ended = perf_counter()
                stop.set()
                sampler.join()
    result_path = destination / "sample.json"
    if timed_out:
        row = {"status": "timeout", "reason": f"Process exceeded {timeout:g} seconds",
               "conversion_status": "timeout"}
    elif child.returncode or not result_path.is_file():
        row = {"status": "fail", "reason": f"Exit {child.returncode}, see console.log",
               "conversion_status": "fail"}
    else:
        row = catalog.read_json(result_path)
        row["startup_seconds"] = row["startup_marker"] - started

    peak = max(observations, key=lambda point: point["total_bytes"], default=None)
    write_json(destination / "memory.json", {"samples": observations, "errors": errors})
    row.update(engine=engine, repetition=sample, command=command, exit_code=child.returncode,
               process_end_to_end_seconds=ended - started,
               memory={"target_interval_seconds": SAMPLE_SECONDS, "observations": len(observations),
                       "peak_bytes": peak["total_bytes"] if peak and not errors else None,
                       "pids_at_peak": list(peak["working_sets"]) if peak and not errors else [],
                       "mean_interval_seconds": ((observations[-1]["start"] - observations[0]["start"])
                                                 / (len(observations) - 1) if len(observations) > 1 else None),
                       "vram": "not_applicable_cpu_only"},
               log=str(destination / "console.log"), memory_trace=str(destination / "memory.json"))
    return row


def reconcile_sample(sample, reference):
    if sample["status"] == "complete":
        sample["comparison"] = compare(sample["rows"], reference)
        if "cache_probe" in sample:
            cache_comparison = compare([*reference[:-1], sample["cache_probe"]], reference)
            proven = cache_comparison["cases"]["pass"] == len(CASES)
            sample["cache_evidence"] = {"matches_restored_native_case": proven,
                                        "method": "Pycel populated cells with needs_calc=False"}
            if not proven:
                sample["timing"].pop("pure_cache_read_seconds")
        return

    # Preserve cases completed before a non-timeout engine failure; account for the remaining ones.
    rows = sample.get("rows", [])
    partial = compare(rows, reference)
    status = sample["status"]
    for detail in partial["details"][len(rows):]:
        detail.update(status=status, mismatches=[], reason=sample["reason"])
        if "failure_kind" in sample:
            detail["failure_kind"] = sample["failure_kind"]
    partial["cases"] = {state: sum(detail["status"] == state for detail in partial["details"]) for state in STATUS}
    partial["first_mismatch"] = next((
        {"case_id": detail["case_id"], **detail["mismatches"][0]} for detail in partial["details"] if detail["mismatches"]
    ), None)
    sample["comparison"] = partial


def summarize(name, samples):
    # A case passes only if it reconciles in every repetition.
    states = [next(state for state in ("fail", "timeout", "unsupported", "skipped", "pass")
                   if any(run["comparison"]["details"][index]["status"] == state for run in samples))
              for index in range(len(CASES))]
    matching = [row for row in samples if row["comparison"]["cases"]["pass"] == len(CASES)]
    failed_targets = {difference.get("target") for sample in samples
                      for detail in sample["comparison"]["details"] for difference in detail["mismatches"]}
    verified_targets = (len(TARGETS) - len(failed_targets)
                        if all(row["comparison"]["targets_compared"] == len(CASES) * len(TARGETS)
                               for row in samples) else 0)
    conversion = [sample["conversion_status"] for sample in samples]
    reasons = {REASON[state] for state in states if state in REASON}
    if "skipped" in states:
        skip_reasons = {"engine_not_requested": ENGINE_NOT_REQUESTED,
                        "pinned_release_unavailable": f"Required {name}=={PINS[name]} is unavailable"}
        reasons.update(skip_reasons[sample["skip_cause"]] for sample in samples if sample["status"] == "skipped")
    return {
        "engine": name, "version": next((row["version"] for row in samples if row.get("version")), None),
        "total": len(CASES), **{state: states.count(state) for state in STATUS},
        "reasons": sorted(reasons),
        "conversion": {"sample_workbooks": 1, "converted_workbooks": int(all(value == "pass" for value in conversion)),
                       "attempts": len(conversion), "statuses": conversion},
        "verified_formula_targets": verified_targets,
        "formula_targets_tested": len(TARGETS),
        "code_generation": "project_bundle" if name == "project" else "not_applicable",
        "execution_scope": next((row["execution_scope"] for row in samples if row.get("execution_scope")), None),
        "caller_seconds": stats([row["caller_seconds"] for row in matching]),
        "cases_per_second": stats([len(CASES) / row["caller_seconds"] for row in matching]),
        "cold_start_seconds": stats([row["startup_seconds"] for row in matching]),
        "end_to_end_seconds": stats([row["process_end_to_end_seconds"] for row in matching]),
        "first_result_seconds": stats([row["timing"]["first_result_seconds"] for row in matching]),
        "changed_input_seconds": stats([elapsed for row in matching for elapsed in row["timing"]["changed_input_seconds"]]),
        "parse_compile_seconds": stats([row["timing"]["workbook_load_or_compile_seconds"] for row in matching]),
        "cache_read_seconds": stats([row["timing"]["pure_cache_read_seconds"] for row in matching
                                     if "pure_cache_read_seconds" in row["timing"]]),
        "compute_api_seconds": stats([case["compute_api_seconds"] for row in matching for case in row["per_case_timing"]
                                      if case["compute_api_seconds"] is not None]),
        "peak_process_tree_bytes": stats([row["memory"]["peak_bytes"] for row in matching if row["memory"]["peak_bytes"]]),
    }


def comparison_table(engines, speedups, *, phases=False):
    rows = ["| Engine | Cases | Pass | Fail | Timeout | Unsupported | Skipped | Reasons |",
            "| --- | ---: | ---: | ---: | ---: | ---: | ---: | --- |"]
    for item in engines:
        engine = item["engine"] + (f" {item['version']}" if item["version"] else "")
        counts = " | ".join(str(item[key]) for key in ("total", *STATUS))
        rows.append(f"| {engine} | {counts} | {', '.join(item['reasons']) or '—'} |")
    rows += ["", "| Engine | Converted | Verified formulas | Caller ms | End-to-end ms | Cases/s | Peak MiB | Project speedup |",
             "| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |"]
    for item in engines:
        measures = []
        for key, scale in (("caller_seconds", 1000), ("end_to_end_seconds", 1000), ("cases_per_second", 1),
                           ("peak_process_tree_bytes", 1 / 1024**2)):
            value = item[key]
            measures.append(f"{value['median'] * scale:.3f}" if value is not None else "—")
        speedup = speedups.get(item["engine"])
        multiplier = f"{speedup:.3f}×" if speedup is not None else "—"
        conversion = item["conversion"]
        rows.append(f"| {item['engine']} | {conversion['converted_workbooks']}/{conversion['sample_workbooks']} "
                    f"| {item['verified_formula_targets']}/{item['formula_targets_tested']} "
                    f"| {' | '.join(measures)} | {multiplier} |")
    if phases:
        rows.append("")
        rows += ["| Engine | Cold start ms | Parse / compile ms | First result ms | Changed input ms | Compute API ms | Verified cache read ms |",
                 "| --- | ---: | ---: | ---: | ---: | ---: | ---: |"]
        for item in engines:
            phase_values = []
            for key in ("cold_start_seconds", "parse_compile_seconds", "first_result_seconds",
                        "changed_input_seconds", "compute_api_seconds", "cache_read_seconds"):
                measured = item[key]
                phase_values.append(f"{measured['median'] * 1000:.3f} [{measured['min'] * 1000:.3f}, "
                              f"{measured['max'] * 1000:.3f}]" if measured else "—")
            rows.append(f"| {item['engine']} | {' | '.join(phase_values)} |")
    return "\n".join(rows) + "\n"


def publish(root, workbook, engines, speedups, destination):
    checksum = catalog.sha256(workbook)
    rows = catalog.query_rows(root, catalog.load_rows(root, "workbook"),
                              catalog.sample_id("workbook", checksum), "aggregates")
    eligible = [row for row in rows if row["source"] == SOURCE and row["revision"] == checksum
                and row["review"]["scope"] == PUBLIC_SCOPE]
    public = catalog.export(root, eligible)["sources"]
    if len(public) != 1 or "aggregates" not in public[0]["permissions"]:
        raise ValueError("Issue #92 requires current synthetic-workbook aggregate approval for this scope")

    fields = ("engine", "version", "total", *STATUS, "reasons", "verified_formula_targets",
              "formula_targets_tested", "code_generation", "caller_seconds", "end_to_end_seconds",
              "cases_per_second", "peak_process_tree_bytes")
    projection = [
        {**{key: item[key] for key in fields}, "conversion": {
            key: item["conversion"][key] for key in ("sample_workbooks", "converted_workbooks")}}
        for item in engines
    ]
    write_json(destination / "public-comparison.json",
               {"schema": PUBLIC_SCOPE, "sample": public[0], "engines": projection, "caller_speedups": speedups})
    (destination / "public-comparison.md").write_text(comparison_table(projection, speedups), encoding="utf-8")


def benchmark(args):
    import psutil

    out = catalog.catalog_root(str(args.out))
    replay_path = None
    if args.replay:
        replay_path = catalog.catalog_root(str(args.replay.parent)) / args.replay.name
    out.mkdir(parents=True)
    workbook = out / WORKBOOK
    if replay_path is None:
        create_workbook(workbook)
    else:
        # Keep the captured XLSX bytes across hosts and openpyxl XML backends.
        shutil.copyfile(replay_path.with_name(WORKBOOK), workbook)
    workload = make_workload(workbook)
    write_json(out / "workload.json", workload)
    if replay_path is not None:
        receipt = catalog.read_json(replay_path)
        origin = "retained_native_excel"
    else:
        receipt = capture(workbook, workload, out)
        origin = "fresh_native_excel"
    reference = verify_receipt(receipt, workload)
    samples = {engine: [] for engine in ENGINES}
    attempted = ENGINES if args.engine_python else ("project",)
    # Rotate the same sequential engine set to reduce fixed first-run effects.
    for sample in range(args.repeat):
        offset = sample % len(attempted)
        for engine in attempted[offset:] + attempted[:offset]:
            interpreter = sys.executable if engine == "project" else args.engine_python
            row = run_sample(engine, interpreter, out, sample + 1, args.timeout, args.formualizer_mode)
            reconcile_sample(row, reference)
            samples[engine].append(row)
    for engine in PINS:
        if not samples[engine]:
            row = {"engine": engine, "status": "skipped", "conversion_status": "skipped",
                   "skip_cause": "engine_not_requested", "reason": ENGINE_NOT_REQUESTED}
            reconcile_sample(row, reference)
            samples[engine].append(row)
    summaries = [summarize(engine, samples[engine]) for engine in ENGINES]
    speedups = ratios(samples)
    project_bundle = out / "project" / "1" / "project-build" / "generated" / "bundle"
    quality = {"status": "skipped", "reason": "No complete generated model from the first sample"}
    if project_bundle.is_dir() and samples["project"][0]["status"] == "complete":
        command = [sys.executable, "-B", "-m", "tools.research.issue93.project",
                   str(project_bundle), str(workbook), str(out / "quality.json")]
        with (out / "quality.log").open("wb") as log:
            try:
                subprocess.run(command, cwd=ROOT, env=os.environ | {"PYTHONPATH": str(ROOT / "src")},
                               check=True, timeout=args.timeout, stdout=log, stderr=subprocess.STDOUT)
                quality = {"status": "pass", "evidence": "quality.json"}
            except subprocess.SubprocessError as exc:
                quality = {"status": "fail", "reason": str(exc), "log": "quality.log"}

    report = {
        "schema": 1, "experiment": workload, "created_utc": datetime.now(timezone.utc).isoformat(),
        "platform": {"host": platform.node(), "os": platform.platform(),
                     "cpu": os.environ.get("PROCESSOR_IDENTIFIER", platform.processor()),
                     "physical_cpus": psutil.cpu_count(logical=False), "logical_cpus": psutil.cpu_count(),
                     "ram_bytes": psutil.virtual_memory().total, "psutil": psutil.__version__},
        "measurement": {
            "engine_parallelism": "same host; one child at a time; round order rotates",
            "formualizer_mode": args.formualizer_mode if args.engine_python else None,
            "worker_count": 1, "native_pool_environment": THREAD_LIMITS, "cases_per_api_call": 1,
            "os_file_cache": "retained; no OS cache flush", "warm_same_request": "only verified Pycel cache probe",
            "call_boundary": "input adaptation/writes, calculation, target extraction and typed projection",
            "cold_start_boundary": "parent launch request to child harness marker before engine setup",
            "end_to_end_boundary": "parent launch request through child JSON write and exit including setup",
            "compute_boundary": "formulas.calculate and the selected Formualizer evaluation API only; evaluate_cells includes native result conversion",
            "memory_boundary": "sampled sum of root and current descendants' working sets (Windows) or RSS (other OS)",
            "build_scope": "project includes trace/plan/compile/write; other engines load their evaluator directly",
            "speedup_policy": "requires all cases and repeats verified against Excel, same Python/workload/boundary/execution scope, no fallback",
            "project_quality": "quality.json, measured separately from benchmark phases",
        },
        "reference": {"source": origin, "provenance": receipt["provenance"], "rows": reference,
                      "receipt_path": str(replay_path or out / "native-receipt.json")},
        "workbook_cache": {"source": "xlsx_saved_formula_cache", "status": "excluded_empty",
                           "authority": False},
        "other_references": {"upstream_retained": "unused", "engine_results": "independent_computations"},
        "engines": summaries, "samples": samples, "caller_speedups": speedups, "project_quality": quality,
    }
    write_json(out / "comparison.json", report)
    (out / "comparison.md").write_text(comparison_table(summaries, speedups, phases=True), encoding="utf-8")
    if args.catalog:
        publish(catalog.catalog_root(str(args.catalog)), workbook, summaries, speedups, out)
    passed_references = sum(summary["pass"] == len(CASES) for summary in summaries[1:])
    return int(summaries[0]["pass"] != len(CASES) or quality["status"] != "pass"
               or any(summary["fail"] or summary["timeout"] for summary in summaries)
               or (args.engine_python is not None and passed_references < 2))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True, help="fresh directory outside Git worktrees")
    authority = parser.add_mutually_exclusive_group(required=True)
    authority.add_argument("--capture", action="store_true", help="recalculate in an isolated Windows Excel instance")
    authority.add_argument("--replay", type=Path, help="verified native-receipt.json from a previous capture")
    parser.add_argument("--engine-python", type=Path, help="Python interpreter from the pinned reference-engine venv")
    parser.add_argument("--formualizer-mode", choices=MODES, default="full", help="Formualizer calculation and read path")
    parser.add_argument("--catalog", type=Path, help="Issue #92 catalog with approved aggregate scope")
    parser.add_argument("--repeat", type=int, default=6)
    parser.add_argument("--timeout", type=float, default=60, help="maximum seconds per child")
    args = parser.parse_args()
    if args.repeat < 3 or args.timeout <= 0:
        parser.error("--repeat must be at least 3 and --timeout must be positive")
    if args.engine_python:
        args.engine_python = args.engine_python.absolute()
        if not args.engine_python.is_file() or not (args.engine_python.parent.parent / "pyvenv.cfg").is_file():
            parser.error("--engine-python must point to a Python virtual environment")
    if args.capture and sys.platform != "win32":
        parser.error("--capture requires Windows and desktop Excel; use --replay offline")
    try:
        return benchmark(args)
    except (ImportError, OSError, RuntimeError, ValueError, subprocess.SubprocessError) as exc:
        parser.exit(2, f"{exc}\n")


if __name__ == "__main__":
    raise SystemExit(main())
