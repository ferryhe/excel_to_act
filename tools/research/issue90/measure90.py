"""Validate the generated model, supervise isolated batch callers, and checkpoint raw samples."""

import argparse
from array import array
import ctypes
from datetime import datetime, timezone
import hashlib
import os
from pathlib import Path
import platform
import shutil
import subprocess
import sys
import time

import psutil

from batch90 import PROGRESS
from results90 import atomic_json, sample_file
from workload90 import CHUNK_SIZE, HERE, SCENARIOS, load_requests
from design import canonical, digest, PERIODS
from measure88 import choose_cores, native_oracle, read, request_list, snapshot
from reconcile import COLD_RUNS, FORMULAS, NAMES, WARM_CALLS, compare
from replay88 import use_model, python_batch


ROOT = HERE.parents[2]
SAMPLE_SECONDS = 0.050
SIZES = (10_000, 100_000)
PATHS = ("python-1", "python-2", "pyo3-1", "pyo3-2", "cuda", "subprocess-1", "subprocess-2")


def now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def require_comparison(rows, oracle, requests):
    report = compare(rows, oracle, [request["case_id"] for request in requests])
    if report["differences"]:
        raise ValueError(f"Original or extended request reconciliation failed: {report}")
    return report


def gate(prepared, output):
    bundle = prepared / "generated/bundle"
    model = use_model(bundle)
    process = psutil.Process()
    small, original = (request_list(prepared, size) for size in ("small", "large"))
    native = native_oracle(prepared, small, read(prepared / "native/provenance.json"))
    requests = load_requests(prepared, max(SIZES))
    sampled = [requests[index] for index in (399, 400, 1999, 2000, 39_999, 40_000, 399_996, 399_999)]
    del requests

    def independent(batch):
        rows = []
        for request in batch:
            result = model.run_model(request["inputs"], request["external_data"])
            if (result["status"] != "pass" or result["execution_mode"] != "variable_input"
                    or result["calculated_value_count"] != FORMULAS):
                raise ValueError("Generated single-request model did not do the expected calculation")
            rows.append({"case_id": request["case_id"], "targets": sorted(result["targets"].items())})
        return rows

    reports = {}
    for name, batch, oracle in [("native", small, native),
                                ("original", original, independent(original)),
                                ("extended", sampled, independent(sampled))]:
        t = time.perf_counter()
        rows, work = python_batch(model, batch, 1, process, t)
        reports[name] = {"comparison": require_comparison(rows, oracle, batch), "work": work}
    atomic_json(output / "python-gate.json", {"reports": reports, "inputs": fingerprints(prepared, ["python-1"])})


def fingerprints(prepared, modes):
    common = [HERE / name for name in ("batch90.py", "measure90.py", "results90.py", "workload90.py")]
    baseline = [path for part in ("issue71_cpu", "issue88")
                for path in (HERE.parent / part).iterdir() if path.suffix in (".py", ".rs")]
    optional_names = ("accelerated90.py", "build90.py", "verify90.py", "Cargo.toml", "Cargo.lock",
                      "extension.rs", "parallel.rs", "subprocess.rs")
    optional = [HERE / name for name in optional_names] if any(
        not mode.startswith("python-") for mode in modes) else []
    inputs = [prepared / name for name in ("large.json", "small.json", "trace.json", "design.json",
                                           "term-life-issue71.xlsx", "research-interface.json")]
    inputs.extend(path for sub in ("generated/bundle", "native")
                  for path in (prepared / sub).iterdir() if path.is_file())
    if optional:
        inputs.extend(path for path in (prepared / "binaries").iterdir() if path.is_file())
    return {"common": {path.relative_to(ROOT).as_posix(): digest(path) for path in common + baseline},
            "optional": {path.relative_to(ROOT).as_posix(): digest(path) for path in optional},
            "prepared": {path.relative_to(prepared).as_posix(): digest(path) for path in inputs}}


def check_fingerprints(prepared, frozen):
    for group, base in (("common", ROOT), ("optional", ROOT), ("prepared", prepared)):
        for name, sha in frozen[group].items():
            if digest(base / name) != sha:
                raise ValueError(f"Frozen measurement input changed: {base / name}")


def launch(command, log, affinity, observer):
    previous = observer.cpu_affinity()
    observer.cpu_affinity(affinity)
    try:
        started = time.perf_counter()
        process = subprocess.Popen(command, stdout=log, stderr=subprocess.STDOUT, cwd=ROOT)
    finally:
        observer.cpu_affinity(sorted(set(previous) - set(affinity)) or previous)
    return started, process


def memory_report(starts, ends, sizes, trees, lower, upper, required):
    from bisect import bisect_left, bisect_right

    first, last = bisect_left(starts, lower), bisect_right(ends, upper)
    matching = [i for i in range(first, last) if required.issubset(trees[i])]
    peak = max(matching, key=sizes.__getitem__, default=None)
    intervals = len(matching) - 1
    return {"peak_bytes": sizes[peak] if peak is not None else 0,
            "at_peak_pids": trees[peak] if peak is not None else [],
            "samples": len(matching), "all_in_window_samples": max(0, last - first),
            "all_in_window_peak_bytes": max(sizes[first:last], default=0) if first < last else 0,
            "actual_mean_interval_seconds": (starts[matching[-1]] - starts[matching[0]]) / intervals
            if intervals > 0 else None}



def memory_progress(process, status, destination, calls, count, name):
    starts = array("d")
    ends = array("d")
    sizes = array("Q")
    trees = []
    seen = {}

    errors = []
    last_status = 0.0
    # Keep per-process raw samples without retaining Python dicts across long batches.
    while process.poll() is None:
        tick = time.perf_counter()
        try:
            sample = snapshot(process.pid)
            pids = tuple(sorted(sample["working_sets"]))
            starts.append(sample["start"])
            ends.append(sample["end"])
            sizes.append(sample["total_bytes"])
            trees.append(seen.setdefault(pids, pids))
        except psutil.NoSuchProcess:
            pass
        except (psutil.Error, OSError) as error:
            errors.append(str(error))
        if tick >= last_status + 15:
            progress = destination / "progress.bin"
            if progress.exists():
                raw = progress.read_bytes()
                if len(raw) == PROGRESS.size:
                    pid, batch, done, start, end = PROGRESS.unpack(raw)
                    if pid == process.pid and 0 <= done <= count and start <= end:
                        rate = done / (end - start) if end > start else 0
                        seconds_left = ((calls - batch) * count - done) / rate if rate else None
                        status.update({"sample": batch, "cases_completed_in_sample": done,
                                       "cases_per_sample": count, "eta_seconds_current_process": seconds_left})
            status.update({"updated_utc": now(), "directory": name, "pid": process.pid, "calls": calls,
                           "latest_working_set_bytes": sizes[-1] if sizes else None})
            atomic_json(status["path"], {k: v for k, v in status.items() if k != "path"})
            last_status = tick
        time.sleep(max(0, SAMPLE_SECONDS - (time.perf_counter() - tick)))
    return starts, ends, sizes, trees, errors


def process_samples(out, prepared, policies, mode, phase, process_index, cores, sha, run_id, status, oracle=None):
    tag = f"{policies}/{mode}/{phase}-{process_index}"
    destination = out / tag
    destination.mkdir(parents=True, exist_ok=True)
    completion = destination / "done.json"
    if completion.exists():
        record = read(completion)
        if record["workload_sha256"] != sha or record["run_fingerprint"] != run_id:
            raise ValueError(f"Checkpoint workload changed for {tag}")
        return
    if (destination / "process.log").exists():
        raise RuntimeError(f"Previous attempt has no completion checkpoint: {destination}")
    workers = 2 if mode.endswith("-2") else 1
    calls = WARM_CALLS + 1 if phase == "retained" else 1
    affinity = cores[:workers]
    oracle_path = oracle or sample_file(out / str(policies) / "python-1" / "cold-0", 0, "jsonl.gz")
    command = [sys.executable, "-B", str(HERE / "batch90.py"), str(prepared), str(destination),
               str(policies), mode, str(workers), str(calls), ",".join(map(str, affinity)), sha]
    if oracle is not None or (mode, phase, process_index) != ("python-1", "cold", 0):
        if not oracle_path.is_file() or not (oracle_path.parent / "done.json").is_file():
            raise RuntimeError(f"No validated generated Python oracle for {policies} policies")
        command += ["--oracle", str(oracle_path)]
    atomic_json(destination / "command.json", command)
    (destination / "progress.bin").write_bytes(bytes(PROGRESS.size))
    for name in ("sample", "cases_completed_in_sample", "eta_seconds_current_process"):
        status.pop(name, None)
    observer = psutil.Process()
    previous = observer.cpu_affinity()
    with (destination / "process.log").open("wb") as log:
        started, process = launch(command, log, affinity, observer)
        try:
            starts, ends, sizes, trees, errors = memory_progress(process, status, destination,
                                                               calls, policies * SCENARIOS, tag)
        finally:
            observer.cpu_affinity(previous)
    with (destination / "working-set.tsv").open("w", encoding="ascii") as output:
        print("start\tend\tbytes\tpids", file=output)
        for start, end, size, pids in zip(starts, ends, sizes, trees, strict=True):
            identities = ",".join(map(str, pids))
            print(f"{start:.9f}\t{end:.9f}\t{size}\t{identities}", file=output)
    if process.returncode or errors:
        atomic_json(destination / "failure.json", {"returncode": process.returncode, "memory_errors": errors})
        raise RuntimeError(f"{tag} failed. Details at {destination}")
    timings = []
    for index in range(calls):
        sample = read(sample_file(destination, index, "json"))
        start, end = sample["api_window"]
        lower = started if phase == "cold" else start
        required = {process.pid, *map(int, sample["affinity"])}
        memory = memory_report(starts, ends, sizes, trees, lower, end, required)
        if (sample["workload_sha256"] != sha or sample["pid"] != process.pid or end <= lower
                or not memory["samples"] or sample["comparison"]["differences"]):
            raise ValueError(f"Incomplete timing, identity, memory or reconciliation evidence for {tag}/{index}")
        timings.append({"sample": index, "phase": "first" if phase == "retained" and index == 0
                        else "warm" if phase == "retained" else phase,
                        "caller_seconds": sample["api_seconds"] if phase == "retained" else
                        end - lower - sample["progress_observation_seconds"] - sample["progress_setup_seconds"],
                        "memory": memory})
    atomic_json(completion, {"pid": process.pid, "workload_sha256": sha, "run_fingerprint": run_id,
                             "timings": timings})
    print(f"{now()} completed {tag} ({calls} calls)", flush=True)


def external_oracles(source, sizes, workload_shas):
    frozen = read(source / "freeze-python-1.json")
    results = {}
    paths = {}
    for policies in sizes:
        folder = source / str(policies) / "python-1" / "cold-0"
        done = read(folder / "done.json")
        sample = read(sample_file(folder, 0, "json"))
        comparison = sample["comparison"]
        if (done["run_fingerprint"] != frozen["run_fingerprint"]
                or done["workload_sha256"] != workload_shas[policies]
                or sample["workload_sha256"] != workload_shas[policies]
                or comparison["oracle_created"] is not True or comparison["differences"]
                or comparison["cases"] != policies * SCENARIOS
                or comparison["targets"] != policies * SCENARIOS * len(NAMES)):
            raise ValueError(f"Source did not validate a same-workload generated Python oracle for {policies}")
        paths[policies] = sample_file(folder, 0, "jsonl.gz")
        results[str(policies)] = digest(paths[policies])
    return paths, {"run_fingerprint": frozen["run_fingerprint"], "results": results}


def run(prepared, out, modes, sizes, oracle_run=None):
    if not (out / "python-gate.json").is_file():
        raise RuntimeError("Run the independent generated Python and Excel gate before timing")
    cores = choose_cores(psutil.Process().cpu_affinity(), 2)
    frozen = fingerprints(prepared, modes)
    gate_receipt = read(out / "python-gate.json")
    if any(not isinstance(gate_receipt["reports"].get(name), dict)
           or gate_receipt["reports"][name]["comparison"]["differences"]
           for name in ("native", "original", "extended")):
        raise ValueError("Python gate did not verify the original Excel and generated results")
    gated_inputs = gate_receipt["inputs"]
    if gated_inputs["common"] != frozen["common"] or any(
            frozen["prepared"].get(name) != sha for name, sha in gated_inputs["prepared"].items()):
        raise ValueError("Inputs or timing harness changed since the generated Python gate")
    env = {"host": platform.platform(), "cpu": os.environ.get("PROCESSOR_IDENTIFIER"),
           "cores": cores, "memory_bytes": psutil.virtual_memory().total,
           "memory_free_at_start": psutil.virtual_memory().available,
           "source_commit": subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=ROOT, text=True).strip(),
           "python": sys.version, "python_executable_sha256": digest(Path(sys.executable)),
           "psutil": psutil.__version__, "sample_interval_target_seconds": SAMPLE_SECONDS,
           "cuda_driver": subprocess.check_output(["nvidia-smi", "--query-gpu=index,name,driver_version,memory.total",
                                                  "--format=csv"], text=True).strip()
           if shutil.which("nvidia-smi") else None}
    accelerator_gate = out / "accelerator-gate.json"
    if frozen["optional"]:
        accelerators = read(accelerator_gate)
        samples = accelerators["samples"]
        for mode in ("pyo3-1", "pyo3-2", "subprocess-1", "subprocess-2"):
            comparison = samples[f"{mode}/original"]["comparison"]
            if comparison["cases"] != 400 or comparison["differences"]:
                raise ValueError(f"Original release regression did not pass for {mode}")
        if any(samples[name]["comparison"]["cases"] != 4 or samples[name]["comparison"]["differences"]
               for name in ("pyo3-1/excel", "pyo3-2/excel", "cuda/excel")):
            raise ValueError("Accelerator native Excel gate did not verify all four cases")
        for name, sha in accelerators["optional_rust"]["artifacts"].items():
            if frozen["prepared"].get(f"binaries/{name}") != sha:
                raise ValueError(f"Measured accelerator binary differs from the gate: {name}")
    comparable_env = {key: value for key, value in env.items() if key != "memory_free_at_start"}
    provenance = {"inputs": frozen, "environment": comparable_env, "targets": NAMES, "periods": PERIODS,
                  "chunk_size": CHUNK_SIZE, "scenarios": SCENARIOS, "modes": modes, "sizes": sizes,
                  "gate_sha256": digest(out / "python-gate.json"),
                  "accelerator_gate_sha256": digest(accelerator_gate) if frozen["optional"] else None}
    workload_shas = {policies: hashlib.sha256(canonical({
        "policies": policies, "scenarios": SCENARIOS, "chunk_size": CHUNK_SIZE,
        "original": frozen["prepared"]["large.json"], "periods": PERIODS,
        "generator": frozen["common"]["tools/research/issue90/workload90.py"]
    })).hexdigest() for policies in sizes}
    oracle_paths = {}
    if oracle_run is not None:
        oracle_paths, provenance["oracle_source"] = external_oracles(oracle_run, sizes, workload_shas)
    run_id = hashlib.sha256(canonical(provenance)).hexdigest()
    freeze_path = out / f"freeze-{modes[0]}.json"
    if freeze_path.exists():
        if read(freeze_path)["run_fingerprint"] != run_id:
            raise ValueError("Timing sources, prepared inputs, environment or gate changed since the previous attempt")
    else:
        atomic_json(freeze_path, {**provenance, "run_fingerprint": run_id, "created_utc": now(),
                                  "memory_free_at_start": env["memory_free_at_start"]})
    state = {"path": out / "progress.json", "runner_pid": os.getpid(), "started_utc": now(),
             "modes": modes, "sizes": sizes, "completed_processes": 0,
             "total_processes": len(modes) * len(sizes) * (COLD_RUNS + 1)}
    if sys.platform == "win32" and not ctypes.windll.kernel32.SetThreadExecutionState(0x80000001):
        raise OSError("Windows could not keep the machine awake for the timing runner")
    try:
        for policies in sizes:
            for mode in modes:
                for phase, count in (("cold", COLD_RUNS), ("retained", 1)):
                    for index in range(count):
                        check_fingerprints(prepared, frozen)
                        process_samples(out, prepared, policies, mode, phase, index,
                                        cores["logical_ids"], workload_shas[policies], run_id, state,
                                        oracle_paths.get(policies))
                        state["completed_processes"] += 1
        check_fingerprints(prepared, frozen)
        if oracle_run is not None and external_oracles(oracle_run, sizes, workload_shas)[1] != provenance["oracle_source"]:
            raise ValueError("Source oracle changed during the matched timing run")
        state["completed"] = True
    finally:
        if sys.platform == "win32":
            ctypes.windll.kernel32.SetThreadExecutionState(0x80000000)
        atomic_json(state["path"], {k: v for k, v in state.items() if k != "path"})


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("phase", choices=("gate", "run"))
    parser.add_argument("prepared", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--modes", nargs="+", choices=PATHS, default=PATHS)
    parser.add_argument("--sizes", type=int, nargs="+", default=SIZES)
    parser.add_argument("--oracle-run", type=Path, help="reuse the verified Python references from a prior run")
    cli = parser.parse_args()
    cli.output.mkdir(exist_ok=True)
    if cli.phase == "gate":
        gate(cli.prepared.resolve(), cli.output.resolve())
    else:
        run(cli.prepared.resolve(), cli.output.resolve(), cli.modes, cli.sizes,
            cli.oracle_run.resolve() if cli.oracle_run else None)
