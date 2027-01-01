"""Measure and verify paired local research runs using the frozen A/B/C contracts."""

import argparse
from ast import literal_eval
from hashlib import sha256
from itertools import zip_longest
import json
import os
from pathlib import Path
import platform
from shutil import disk_usage
from statistics import median
import subprocess
import sys
from threading import Event, Thread
from time import perf_counter

from excel_to_act.steps.step4.selector_hybrid import _digest
from excel_to_act.steps.step4.selector_model import _source
from tools.research.issue153.fixtures import B_COLUMNS, B_TARGETS, ROOT, VERSION
from tools.research.issue153.protocol import (
    Difference,
    _finite,
    compare_modular,
    compare_selector,
    file_sha,
    json_line,
    read_rows,
    validate_rounds,
    write_rows,
)
from tools.research.issue94.assets import external


ROUNDS = 6
SHARD = 4096
DEFAULTS = {
    "A": ("modular_serial", "modular_batch"),
    "B": ("selector_python", "selector_hybrid"),
    "C": ("selector_python", "selector_hybrid"),
}


def _read(path):
    return json.loads(path.read_bytes())


def _bound(root, descriptor):
    path = root / descriptor["path"]
    if not path.is_file() or file_sha(path) != descriptor["sha256"]:
        raise Difference(0, "asset sha256", descriptor, str(path))
    return path


def _target_order(adapter, expected, actual):
    for column, (want, got) in enumerate(zip_longest(expected, actual), 1):
        if want != got:
            raise Difference(0, f"{adapter} target column {column}", want, got)


def _python_targets(path):
    with path.open(encoding="utf-8") as stream:
        for line in stream:
            if line.startswith("TARGETS = "):
                return literal_eval(line.removeprefix("TARGETS = "))
    return []


def _selector_columns(folder, row):
    contract = row["contract"]
    targets = contract["targets"]
    by_target = dict(zip(targets, contract["columns"], strict=True))
    ordered_plan = _read(folder / row["plan"]["path"])
    ordered_sha = _digest(ordered_plan)
    actual = {}
    plan = None
    for name, backend in row["adapters"].items():
        entry = Path(backend["entry"])
        if backend["adapter"] == "selector_hybrid":
            hybrid_plan = entry.with_name("plan.json").as_posix()
            model_source = entry.with_name("model.py").as_posix()
            for path in (hybrid_plan, model_source):
                if path not in backend["files"]:
                    raise Difference(0, "hybrid artifact", "bound " + path, "missing")
            plan = _read(folder / hybrid_plan)
            ordered = plan["targets"]
            _target_order(name, targets, ordered)
            _target_order(name, targets, _python_targets(folder / model_source))
            if plan.get("source_sha256") != row["source"]["sha256"]:
                raise Difference(
                    0, f"{name} source sha256", row["source"]["sha256"], plan.get("source_sha256")
                )
            if plan.get("ordered_sha256") != ordered_sha:
                raise Difference(
                    0, f"{name} ordered plan sha256", ordered_sha, plan.get("ordered_sha256")
                )
        elif backend["adapter"] == "selector_python":
            ordered = _python_targets(folder / entry)
            _target_order(name, targets, ordered)
        else:
            continue
        actual[name] = [by_target[target] for target in ordered]
    for name, backend in row["adapters"].items():
        adapter = backend["adapter"]
        if adapter not in {"selector_python", "selector_rust"}:
            continue
        if plan is None:
            raise Difference(
                0, f"{name} ordered plan", "confirmed hybrid plan for the same source", None
            )
        entry = Path(backend["entry"])
        if adapter == "selector_python":
            expected = _source(ordered_plan, contract["selector"], targets, *plan["bounds"])
            observed = (folder / entry).read_text(encoding="utf-8")
            if observed != expected:
                raise Difference(
                    0,
                    f"{name} ordered source",
                    sha256(expected.encode()).hexdigest(),
                    sha256(observed.encode()).hexdigest(),
                )
            continue
        source = entry.with_suffix(".rs").as_posix()
        receipt = entry.with_suffix(".build.json").as_posix()
        for path in (source, receipt):
            if path not in backend["files"]:
                raise Difference(0, "Rust artifact", "bound " + path, "missing")
        expected_text = _source(
            ordered_plan, contract["selector"], targets, *plan["bounds"], rust=True
        )
        if (folder / source).read_text(encoding="utf-8") != expected_text:
            raise Difference(
                0, "Rust ordered source", "source emitted from the checked ordered plan", source
            )
        binding = {
            "plan_sha256": row["plan"]["sha256"],
            "source_sha256": backend["files"][source],
            "binary_sha256": backend["files"][entry.as_posix()],
        }
        if _read(folder / receipt) != binding:
            raise Difference(0, "Rust compilation receipt", binding, _read(folder / receipt))
        actual[name] = [by_target[target] for target in plan["targets"]]
    return actual


def dataset(root, case):
    manifest_path = root / "manifest.json"
    bulk = _read(manifest_path)
    if bulk.get("version") != VERSION:
        raise Difference(0, "manifest.version", VERSION, bulk.get("version"))
    row = bulk[case]
    folder = root / case
    contract = row["contract"]
    if case == "B" and (
        contract["columns"] != list(B_COLUMNS)
        or contract["targets"] != list(B_TARGETS)
        or contract["id_columns"] != 2
        or contract["tolerance"] != 1e-6
    ):
        raise Difference(0, "B contract", [list(B_COLUMNS), list(B_TARGETS), 2, 1e-6], contract)
    for field in ("source", "plan", "requests"):
        _bound(folder, row[field])
    reference = row["reference"]
    if "parts" in reference:
        if sha256(json_line(reference["parts"])).hexdigest() != reference["sha256"]:
            raise Difference(
                0, "reference shard inventory", reference["sha256"], reference["parts"]
            )
        position = 1
        for part in reference["parts"]:
            _bound(folder, part)
            if part["first_position"] != position or not 1 <= part["rows"] <= SHARD:
                raise Difference(position, "reference shard boundary", position, part)
            position += part["rows"]
        if position - 1 != reference["rows"] or reference["rows"] != row["requests"]["rows"]:
            raise Difference(
                position, "reference shard count", row["requests"]["rows"], position - 1
            )
    else:
        _bound(folder, reference)
    for backend in row["adapters"].values():
        for name, digest in backend["files"].items():
            _bound(folder, {"path": name, "sha256": digest})
        if backend["entry"] not in backend["files"]:
            raise Difference(0, "entry point", "bound generated artifact", backend["entry"])
        if row["contract"]["kind"] == "selector" and (
            backend.get("columns") != contract["columns"]
            or backend.get("targets") != contract["targets"]
        ):
            raise Difference(0, "adapter target order", contract["targets"], backend.get("targets"))
    if contract["kind"] == "selector":
        row["verified_columns"] = _selector_columns(folder, row)
    return folder, row


def _environment():
    return {
        "node": platform.node(),
        "system": platform.platform(),
        "machine": platform.machine(),
        "processor": platform.processor(),
        "python": platform.python_version(),
        "python_executable_sha256": file_sha(Path(sys.executable)),
        "logical_cpus": os.cpu_count(),
    }


def _sampler(proc, done, samples):
    psutil = _psutil()
    if psutil is None:
        return
    try:
        main = psutil.Process(proc.pid)
    except psutil.Error:
        return
    while not done.is_set():
        try:
            processes = [main, *main.children(recursive=True)]
            memory = [child.memory_info().rss for child in processes]
            samples.append(
                {
                    "at": perf_counter(),
                    "rss_bytes": sum(memory),
                    "pids": [child.pid for child in processes],
                    "cpu_ids": main.cpu_affinity(),
                }
            )
        except psutil.NoSuchProcess:
            pass
        except psutil.AccessDenied:
            return
        done.wait(0.010)


def _psutil():
    try:
        import psutil
    except ImportError:
        return None
    return psutil


def _affinity():
    if hasattr(os, "sched_getaffinity"):
        return sorted(os.sched_getaffinity(0)), lambda cpus: os.sched_setaffinity(0, cpus)
    psutil = _psutil()
    if psutil is None:
        raise RuntimeError(
            "Windows CPU-budget enforcement requires the existing psutil measurement environment"
        )
    caller = psutil.Process()
    return caller.cpu_affinity(), caller.cpu_affinity


def _native_api(boot):
    return {
        "pid": boot["pid"],
        "output_bytes": boot["native_output_bytes"],
        "phase_ns": {},
        "counts": {},
        "execution": {
            "host_runtime": "rust",
            "requested": "cpu",
            "actual": "cpu",
            "processes": 1,
            "device_rows": 0,
            "device_targets": [],
            "failures": int(boot["returncode"] != 0),
            "driver": None,
            "shards": [],
        },
    }


def _execute(folder, manifest, backend, mode, out, repeats, cpu_ids, timeout):
    out.mkdir()
    metadata = manifest["adapters"][backend]
    adapter = metadata["adapter"]
    entry = str(folder / metadata["entry"])
    requests = folder / manifest["requests"]["path"]
    command = [
        sys.executable,
        "-B",
        "-m",
        "tools.research.issue153.backend",
        entry,
        adapter,
        mode,
        str(requests),
        str(out),
        str(repeats),
        str(SHARD),
    ]
    native_cli = adapter == "selector_rust"
    env = None
    if native_cli:
        if repeats != 1:
            raise ValueError("The standalone Rust CLI has no resident API")
        command = [entry]
    elif sys.platform == "win32" and sys.prefix != sys.base_prefix:
        # Match multiprocessing on Windows so Popen tracks the interpreter, not the venv launcher.
        command[0] = sys._base_executable
        env = {**os.environ, "__PYVENV_LAUNCHER__": sys.executable}
    allowed, set_affinity = _affinity()
    if not cpu_ids or not set(cpu_ids) <= set(allowed):
        raise ValueError(f"Requested CPU budget {cpu_ids!r} is outside allowed CPUs {allowed!r}")
    free_before = disk_usage(out).free
    samples, done = [], Event()
    with (
        (out / "process.log").open("xb") as logs,
        requests.open("rb") as stdin,
        (out / ("1.jsonl" if native_cli else "stdout.log")).open("xb") as stdout,
    ):
        set_affinity(cpu_ids)
        start = perf_counter()
        try:
            proc = subprocess.Popen(
                command,
                cwd=ROOT,
                stdin=stdin if native_cli else subprocess.DEVNULL,
                stdout=stdout,
                stderr=logs,
                env=env,
            )
        finally:
            set_affinity(allowed)
        sampler = Thread(target=_sampler, args=(proc, done, samples), daemon=True)
        sampler.start()
        timed_out = False
        try:
            proc.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            timed_out = True
            proc.kill()
            proc.wait()
        finally:
            stop = perf_counter()
            done.set()
            sampler.join()
    write_rows(out / "rss.jsonl", samples)
    boot = {
        "command": command,
        "pid": proc.pid,
        "returncode": proc.returncode,
        "duration": stop - start,
        "interval": [start, stop],
        "cwd": str(ROOT),
        "timed_out": timed_out,
        "space_baseline_free_bytes": free_before,
        "space_after_free_bytes": disk_usage(out).free,
    }
    if native_cli:
        boot["native_output_bytes"] = (out / "1.jsonl").stat().st_size
    (out / "process.json").write_bytes(json_line(boot))
    if native_cli:
        return boot, [] if boot["returncode"] else [_native_api(boot)], samples
    return boot, list(read_rows(out / "api.jsonl")) if (out / "api.jsonl").exists() else [], samples


def _scope(boot, api, samples, context, side, backend, host_scope, iteration, output):
    api_window = api.get("interval")
    window = boot["interval"] if host_scope == "cold" else api_window or boot["interval"]
    observed = [s for s in samples if window[0] <= s["at"] <= window[1]]
    rss = [s["rss_bytes"] for s in observed]
    execution = dict(api.get("execution", {}))
    counts = dict(api.get("counts", {}))
    failure = execution.get("failure")
    process_code = boot["returncode"]
    exit_after_api = process_code != 0 and (host_scope == "cold" or iteration == ROUNDS)
    if not api or exit_after_api and not failure:
        reason = (
            "timeout"
            if boot["timed_out"]
            else "process_exit_after_api"
            if api
            else "missing_api_receipt"
        )
        failure = {"reason": reason, "message": f"Process exit code {process_code}"}
    if not api:
        execution.update(
            requested=context["request_mode_by_side"][side],
            actual="unobserved",
            host_runtime="rust" if backend == "selector_rust" else "python",
            processes=None,
            device_rows=None,
            device_targets=None,
            driver=None,
            shards=[],
        )
        counts.update(valid_rows=None, device_rows=None)
    if failure:
        execution.update(failure=failure, failures=1)
        counts["failures"] = 1
    shards = execution["shards"]
    device = [s for s in shards if s.get("device") == "cuda"]
    phase_ns = dict(api.get("phase_ns", {}))
    if host_scope == "cold":
        phase_ns["startup_import_and_model"] = api.get("startup_import_and_model_ns")
        phase_ns["after_output_until_exit"] = (
            round(max(0, boot["interval"][1] - api_window[1]) * 1e9)
            if api_window is not None
            else None
        )
    for source, name in (
        ("initialization", "device_initialization"),
        ("compile", "device_compile"),
        ("module_load", "device_module_load"),
        ("pack", "device_pack"),
        ("kernel_sync", "device_host_launch_to_sync"),
        ("writeback", "device_restore"),
        ("host_to_device", "host_to_device"),
        ("device_to_host", "device_to_host"),
    ):
        if any(source + "_ns" in shard for shard in shards):
            phase_ns[name] = sum(shard.get(source + "_ns", 0) for shard in shards)
    missing = {
        "cuda_events": "Generated runtime has no CUDA event timing; host launch-to-sync is recorded separately.",
        "validate": "Input validation is internal to the API; post-exit output checks are separate.",
        "preprocess": "CPU routing is included in device packing, or in the CPU API call.",
        "merge": "Ordered streaming write; there is no separate merge phase.",
        "temporary_peak": "Available disk space before and after the process is recorded; transient peak is unobserved.",
    }
    if host_scope == "cold":
        if phase_ns["startup_import_and_model"] is None:
            missing["startup_import_and_model"] = (
                "No separate import or model initialization timing was observed."
            )
        if api_window is None:
            missing["after_output_until_exit"] = (
                "No independent end-of-output timestamp was observed."
            )
    if not api:
        missing["child_execution"] = (
            "No API receipt. Process status is observed; contribution and stages are unknown."
        )
    if not observed:
        missing["actual_cpu_ids"] = (
            "CPU budget inherited at launch; no sampler observation in this interval."
        )
    if not rss:
        missing["peak_rss"] = "No process-tree sample in this interval."
    if not device:
        missing["peak_vram"] = (
            "Device did not contribute."
            if api
            else "Device contribution and memory are unobserved."
        )
    else:
        missing["peak_vram"] = (
            "Only controlled allocation/workspace peak is available; driver/context memory is unobserved."
        )
    return {
        "side": side,
        "scope": host_scope,
        "round": iteration,
        "backend": backend,
        "context": context,
        "pid": boot["pid"],
        "returncode": process_code if host_scope == "cold" or failure else 0,
        "process_returncode": process_code,
        "process_log": (Path(output).parent / "process.log").as_posix(),
        "host_seconds": (
            boot["duration"] if host_scope == "cold" else phase_ns["api"] / 1e9 if api else None
        ),
        "host_window_seconds": window[1] - window[0] if host_scope == "cold" or api else None,
        "cuda_event_seconds": None,
        "phase_ns": phase_ns,
        "output": output,
        "output_bytes": api.get("output_bytes"),
        "execution": execution,
        "counts": counts,
        "missing": missing,
        "resources": {
            "observed_cpu_ids": sorted({cpu for sample in observed for cpu in sample["cpu_ids"]}),
            "observed_process_ids": sorted({pid for sample in observed for pid in sample["pids"]}),
            "observed_tree_peak_rss_bytes": max(rss, default=None),
            "rss_samples": len(rss),
            "device_reported_reserved_peak_bytes": max(
                (s["reserved_peak_bytes"] for s in device), default=None
            ),
            "host_to_device_bytes": (
                sum(s.get("host_to_device_bytes", 0) for s in device) if api else None
            ),
            "device_to_host_bytes": (
                sum(s.get("device_to_host_bytes", 0) for s in device) if api else None
            ),
            "space_baseline_free_bytes": boot["space_baseline_free_bytes"],
            "space_after_free_bytes": boot["space_after_free_bytes"],
        },
    }


def _digests(path):
    digests, segment, rows, size = [], sha256(), 0, 0
    with path.open("rb") as stream:
        for line in stream:
            segment.update(line)
            rows += 1
            size += len(line)
            if rows % SHARD == 0:
                digests.append({"rows": SHARD, "sha256": segment.hexdigest()})
                segment = sha256()
    if rows % SHARD:
        digests.append({"rows": rows % SHARD, "sha256": segment.hexdigest()})
    return {"rows": rows, "bytes": size, "shards": digests}


def _reference_rows(folder, parts):
    position = 0
    for part in parts:
        seen = 0
        for seen, row in enumerate(read_rows(folder / part["path"]), 1):
            position += 1
            yield row
        if "rows" in part and seen != part["rows"]:
            raise Difference(position, "reference shard rows", part["rows"], seen)


def _verify_output(record, folder, manifest, out, first):
    start = perf_counter()
    evidence = _digests(out / record["output"])
    read_and_digest_seconds = perf_counter() - start
    reference_check_seconds = None
    contract = manifest["contract"]
    key = (
        record["side"],
        record["backend"],
        record["context"]["requests_sha256"],
        record["context"]["reference_sha256"],
        record["context"]["contract_sha256"],
        record["context"]["artifact_sha256"][record["side"]],
    )
    if key in first and first[key][0] == evidence:
        check = {**first[key][1], "method": "verified_shard_digest", "verified_against": "cold-1"}
    else:
        check_start = perf_counter()
        reference = manifest["reference"]
        parts = reference.get("parts", [reference])
        rows = _reference_rows(folder, parts)
        args = (
            read_rows(out / record["output"]),
            rows,
            read_rows(folder / manifest["requests"]["path"]),
            contract,
        )
        if contract["kind"] == "selector":
            check = compare_selector(*args, manifest["verified_columns"][record["backend"]])
        else:
            check = compare_modular(*args)
        reference_check_seconds = perf_counter() - check_start
        check["method"] = "independent_full"
        first.setdefault(key, (evidence, check))
    if evidence["bytes"] != record["output_bytes"]:
        raise Difference(0, "written byte count", record["output_bytes"], evidence["bytes"])
    return {
        **check,
        **evidence,
        "output_readback_seconds": perf_counter() - start,
        "output_read_and_digest_seconds": read_and_digest_seconds,
        "independent_reference_check_seconds": reference_check_seconds,
        "independent_reference_checked": reference_check_seconds is not None,
    }


def _summary(rows, warm=False):
    result = {}
    for side in dict.fromkeys(row["side"] for row in rows):
        samples = [row for row in rows if row["side"] == side]
        seconds = [row["host_seconds"] for row in samples]
        if warm:
            result[side] = {
                "first_seconds": seconds[0],
                "repeat_count": len(seconds[1:]),
                "repeat_median_seconds": median(seconds[1:]),
                "repeat_range_seconds": [min(seconds[1:]), max(seconds[1:])],
            }
        else:
            result[side] = {
                "first_seconds": seconds[0],
                "count": len(seconds),
                "median_seconds": median(seconds),
                "range_seconds": [min(seconds), max(seconds)],
            }
        rss = [row["resources"]["observed_tree_peak_rss_bytes"] for row in samples]
        result[side]["peak_rss_bytes"] = max(
            (peak for peak in rss if peak is not None), default=None
        )
    return result


def _context(root, manifest, names, modes, cpus, device, host):
    return {
        "host": host,
        "cpu_ids": cpus,
        "device_budget": device,
        "manifest_sha256": file_sha(root / "manifest.json"),
        "requests_sha256": manifest["requests"]["sha256"],
        "reference_sha256": manifest["reference"]["sha256"],
        "contract_sha256": sha256(json_line(manifest["contract"])).hexdigest(),
        "artifact_sha256": {
            side: sha256(json_line(manifest["adapters"][name]["files"])).hexdigest()
            for side, name in names.items()
        },
        "backend_by_side": names,
        "request_mode_by_side": modes,
        "runner_sha256": {
            name: file_sha(Path(__file__).with_name(name))
            for name in ("backend.py", "measure.py", "protocol.py")
        },
    }


def _valid_interval(window):
    return (
        isinstance(window, list)
        and len(window) == 2
        and all(map(_finite, window))
        and window[0] < window[1]
    )


def _verify_receipt(record, manifest, folder, out, context):
    side, scope, iteration = (record[key] for key in ("side", "scope", "round"))
    where = f"cold-{side}-{iteration}" if scope == "cold" else f"resident-{side}"
    output = f"{where}/{1 if scope == 'cold' else iteration}.jsonl"
    raw = out / where
    boot = _read(raw / "process.json")
    process_window = boot.get("interval")
    process_seconds = boot.get("duration")
    if (
        not _valid_interval(process_window)
        or not _finite(process_seconds)
        or process_seconds != process_window[1] - process_window[0]
    ):
        raise Difference(
            iteration,
            f"{scope} process interval",
            "finite start and exit bounding the duration",
            repr(process_window),
        )
    metadata = manifest["adapters"][record["backend"]]
    entry = str(folder / metadata["entry"])
    command = boot["command"]
    if metadata["adapter"] == "selector_rust":
        api = _native_api(boot)
        if command != [entry]:
            raise Difference(iteration, "Rust launch entry", entry, command)
    else:
        repetitions = 1 if scope == "cold" else ROUNDS
        expected_args = [
            "-B",
            "-m",
            "tools.research.issue153.backend",
            entry,
            metadata["adapter"],
            record["execution"]["requested"],
            str(folder / manifest["requests"]["path"]),
            str(raw),
            str(repetitions),
            str(SHARD),
        ]
        if command[1:] != expected_args:
            raise Difference(iteration, "launch command", expected_args, command[1:])
        raw_api = list(read_rows(raw / "api.jsonl"))
        if len(raw_api) != repetitions:
            raise Difference(iteration, "API receipt count", repetitions, len(raw_api))
        api = raw_api[0 if scope == "cold" else iteration - 1]
    if scope == "resident":
        api_window = api.get("interval")
        if not _valid_interval(api_window) or not (
            process_window[0] <= api_window[0] < api_window[1] <= process_window[1]
        ):
            raise Difference(
                iteration,
                "resident API interval",
                {"positive_window_inside_process": process_window},
                repr(api_window),
            )
        api_ns = api.get("phase_ns", {}).get("api")
        if type(api_ns) is not int or not 0 < api_ns <= (api_window[1] - api_window[0]) * 1e9:
            raise Difference(
                iteration,
                "resident API time",
                "positive measured duration within the API window",
                repr(api_ns),
            )
    if metadata["adapter"] == "selector_python":
        _target_order(
            record["backend"], manifest["contract"]["targets"], api.get("output_targets", [])
        )
    if boot["pid"] != api["pid"]:
        raise Difference(iteration, "observed process ID", boot["pid"], api["pid"])
    expected = _scope(
        boot,
        api,
        list(read_rows(raw / "rss.jsonl")),
        context,
        side,
        record["backend"],
        scope,
        iteration,
        output,
    )
    for field, value in expected.items():
        if record.get(field) != value:
            raise Difference(iteration, f"raw receipt {field}", value, record.get(field))
    affinity = expected["resources"]["observed_cpu_ids"]
    if affinity and affinity != record["context"]["cpu_ids"]:
        raise Difference(iteration, "observed cpu_ids", record["context"]["cpu_ids"], affinity)
    if record["execution"]["actual"] == "hybrid":
        device = record["execution"]["driver"].get("device_name", "")
        device_limit = context["device_budget"].casefold().removesuffix(" one device").strip()
        if not device or not device_limit or device_limit not in device.casefold():
            raise Difference(iteration, "observed CUDA device", context["device_budget"], device)
        plan_relative = Path(metadata["entry"]).with_name("plan.json").as_posix()
        plan = _read(folder / plan_relative)
        for stats in record["execution"]["shards"]:
            if stats.get("plan_sha256") != metadata["files"].get(plan_relative):
                raise Difference(
                    iteration,
                    "delivered device plan",
                    metadata["files"].get(plan_relative),
                    stats.get("plan_sha256"),
                )
            if stats.get("device") == "cuda" and stats["device_targets"] != plan["device_targets"]:
                raise Difference(
                    iteration,
                    "CUDA result writeback targets",
                    plan["device_targets"],
                    stats["device_targets"],
                )

    return process_window if scope == "cold" else api_window


def _coverage(folder, manifest, first):
    contract = manifest["contract"]
    rows, metrics = first["rows"], first["checked"]
    result = {"verified_rows_per_round": rows, "status": "declared_requests_only"}
    if contract["kind"] == "modular":
        return {**result, "verified_formula_cells_per_round": metrics}
    result["verified_metrics_per_round"] = metrics
    if contract["id_columns"] != 2:
        return result
    full_rows = contract["policies"] * contract["scenarios"]
    full = False
    if rows == full_rows:
        # One bit per selector permits any supplied order without retaining the requests.
        seen = bytearray((full_rows + 7) // 8)
        full = True
        for selector in read_rows(folder / manifest["requests"]["path"]):
            offset, bit = divmod(selector - 1, 8)
            if seen[offset] & (1 << bit):
                full = False
                break
            seen[offset] |= 1 << bit
    return {
        **result,
        "status": "full" if full else "sample_only",
        "declared_full_rows": full_rows,
        "declared_full_metrics": full_rows * (len(contract["targets"]) - contract["id_columns"]),
        "full_scale_verified": full,
    }


def verify(root, case, out):
    """Recheck actual files against the independent reference and bound round records."""
    root, out = root.resolve(), out.resolve()
    current, validating = None, []
    try:
        folder, manifest = dataset(root, case)
        spec = _read(out / "comparison.json")
        context = _context(
            root,
            manifest,
            spec["backend_by_side"],
            spec["request_mode_by_side"],
            spec["cpu_ids"],
            spec["device_budget"],
            spec["host"],
        )
        cold = list(read_rows(out / "cold.jsonl"))
        validating = cold
        validate_rounds(cold, context, "cold")
        resident_file = out / "resident.jsonl"
        resident_sides = tuple(
            side
            for side, name in spec["backend_by_side"].items()
            if manifest["adapters"][name]["adapter"] != "selector_rust"
        )
        resident = list(read_rows(resident_file)) if resident_file.exists() else []
        validating = resident
        validate_rounds(resident, context, "resident", resident_sides)
        first, checks = {}, {"baseline": {}, "candidate": {}}
        previous_end = {}
        for position, current in enumerate(cold + resident, 1):
            side, round_no, scope = current["side"], current["round"], current["scope"]
            backend, mode = spec["backend_by_side"][side], spec["request_mode_by_side"][side]
            if (current["backend"], current["execution"]["requested"]) != (backend, mode):
                raise Difference(
                    round_no,
                    "execution binding",
                    [backend, mode],
                    [current["backend"], current["execution"]["requested"]],
                )
            window = _verify_receipt(current, manifest, folder, out, context)
            timeline = (scope, None if scope == "cold" else side)
            preceding = previous_end.get(timeline)
            if preceding is not None and window[0] < preceding:
                field = "cold process order" if scope == "cold" else "resident API order"
                raise Difference(position, field, {"start_at_or_after": preceding}, window)
            previous_end[timeline] = window[1]
            key = f"{scope}-{round_no}"
            checks[side][key] = _verify_output(current, folder, manifest, out, first)
    except Difference as exc:
        position = exc.detail["position"]
        if current is None and 0 < position <= len(validating):
            current = validating[position - 1]
        result = {
            "qualified": False,
            "first_difference": exc.detail,
            "record": [current.get(k) for k in ("side", "scope", "round")] if current else None,
        }
        if current:
            execution = current.get("execution", {})
            if execution.get("failure"):
                result["failure"] = {
                    **execution["failure"],
                    "backend": current["backend"],
                    "requested": execution["requested"],
                    "actual": execution["actual"],
                    "device_rows": execution["device_rows"],
                    "device_targets": execution["device_targets"],
                    "failures": execution["failures"],
                    "process_returncode": current["process_returncode"],
                    "process_log": current["process_log"],
                }
        return result
    except (OSError, KeyError, ValueError, TypeError) as exc:
        return {
            "qualified": False,
            "first_difference": {
                "position": 0,
                "field": "evidence",
                "expected": "complete bound records",
                "actual": str(exc),
            },
        }
    warm = _summary(resident, warm=True)
    for side in ("baseline", "candidate"):
        warm.setdefault(
            side,
            {
                "status": "unavailable",
                "reason": "Existing standalone Rust CLI has no resident public API.",
            },
        )
    return {
        "qualified": True,
        "evidence_level": manifest["reference"]["level"],
        "cold": _summary(cold),
        "resident": warm,
        "coverage": _coverage(folder, manifest, checks["baseline"]["cold-1"]),
        "scopes": {
            "cold": "new process through ordered output write and exit, excludes file readback",
            "resident": "sum of ordered API call durations per side in one process; input read, encoding and output write separate",
            "stages": "overlap is possible; host wall time is measured independently",
            "output_readback_seconds": "total output verification outside the measured wall time",
            "output_read_and_digest_seconds": "raw output file reads and shard digest computation",
            "independent_reference_check_seconds": (
                "re-read output, requests and independent reference and compare values; "
                "null when a trusted shard digest matches"
            ),
            "independent_reference_checked": "whether this round was compared value by value",
        },
        "checks": checks,
    }


def run(
    root,
    case,
    out,
    *,
    baseline=None,
    candidate=None,
    cpu_ids=None,
    mode="cpu",
    device_budget="none",
    timeout=1800,
):
    root, out = root.resolve(), out.resolve()
    folder, manifest = dataset(root, case)
    if manifest["reference"]["level"] == "independent_source_supplied":
        external(out)
    if mode != "cpu" and device_budget == "none":
        raise ValueError("A device-capable request must declare its device budget")
    if (
        mode != "cpu"
        and manifest["adapters"][candidate or DEFAULTS[case][1]]["adapter"] != "selector_hybrid"
    ):
        raise ValueError("Device mode requires a generated hybrid candidate")
    names = dict(baseline=baseline or DEFAULTS[case][0], candidate=candidate or DEFAULTS[case][1])
    modes = dict(baseline="cpu", candidate=mode)
    cpus = sorted(set(cpu_ids or _affinity()[0]))
    context = _context(root, manifest, names, modes, cpus, device_budget, _environment())
    out.mkdir()
    (out / "comparison.json").write_bytes(json_line(context))
    for iteration in range(1, ROUNDS + 1):
        for side, name in names.items():
            destination = out / f"cold-{side}-{iteration}"
            boot, api, samples = _execute(
                folder, manifest, name, modes[side], destination, 1, cpus, timeout
            )
            record = _scope(
                boot,
                api[0] if api else {},
                samples,
                context,
                side,
                name,
                "cold",
                iteration,
                f"{destination.name}/1.jsonl",
            )
            with (out / "cold.jsonl").open("ab") as stream:
                stream.write(json_line(record))
    by_side = {}
    for side, name in names.items():
        if manifest["adapters"][name]["adapter"] == "selector_rust":
            continue
        destination = out / f"resident-{side}"
        boot, api, samples = _execute(
            folder, manifest, name, modes[side], destination, ROUNDS, cpus, timeout
        )
        if len(api) < ROUNDS and not (api and api[-1]["execution"].get("failure")):
            api.append({})
        by_side[side] = [
            _scope(
                boot,
                row,
                samples,
                context,
                side,
                name,
                "resident",
                iteration,
                f"{destination.name}/{iteration}.jsonl",
            )
            for iteration, row in enumerate(api, 1)
        ]
    write_rows(
        out / "resident.jsonl",
        (row for pair in zip_longest(*by_side.values()) for row in pair if row is not None),
    )
    report = verify(root, case, out)
    (out / "report.json").write_bytes(json_line(report))
    return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=["run", "verify"])
    parser.add_argument("fixtures", type=Path)
    parser.add_argument("case", choices=list(DEFAULTS))
    parser.add_argument("output", type=Path)
    parser.add_argument(
        "--baseline",
        choices=[*{name for names in DEFAULTS.values() for name in names}, "selector_rust"],
    )
    parser.add_argument(
        "--candidate",
        choices=[*{name for names in DEFAULTS.values() for name in names}, "selector_rust"],
    )
    parser.add_argument("--cpu-id", type=int, action="append")
    parser.add_argument("--mode", choices=["cpu", "auto", "require-device"], default="cpu")
    parser.add_argument("--device-budget", default="none")
    parser.add_argument("--timeout", type=float, default=1800)
    result = parser.parse_args()
    if result.action == "run":
        try:
            report = run(
                result.fixtures,
                result.case,
                result.output,
                baseline=result.baseline,
                candidate=result.candidate,
                cpu_ids=result.cpu_id,
                mode=result.mode,
                device_budget=result.device_budget,
                timeout=result.timeout,
            )
        except Difference as exc:
            report = {"qualified": False, "first_difference": exc.detail}
    else:
        report = verify(result.fixtures, result.case, result.output)
    print(
        json.dumps({k: v for k, v in report.items() if k != "checks"}, ensure_ascii=False, indent=2)
    )
    sys.exit(0 if report["qualified"] else 1)
