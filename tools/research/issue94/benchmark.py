"""Run the optional six-path lifelib cluster benchmark on one host."""

import argparse
import csv
from importlib.metadata import version
import json
import os
from pathlib import Path
import platform
import shutil
import subprocess
import sys
import sysconfig
from threading import Event, Thread
from time import perf_counter_ns, sleep

import numpy as np

from tools.research.issue92.catalog import sha256

from .assets import CASES, CHANGED, COLD, MODES, REVISION, WARM, external, load_inputs, read_snapshots, stage
from .project import CHUNK, Candidates, pin_process
from .reconcile import reconcile
from .upstream import Upstream


MODULE = "tools.research.issue94.benchmark"
HERE = Path(__file__).resolve().parent
REPO = HERE.parents[2]
THREADS = {name: "1" for name in ("OPENBLAS_NUM_THREADS", "OMP_NUM_THREADS", "MKL_NUM_THREADS", "NUMEXPR_NUM_THREADS")}
DEPS = {"numpy": "1.26.4", "pandas": "1.5.3", "modelx": "0.33.0",
        "openpyxl": "3.1.5", "psutil": "7.2.2", "torch": "2.14.1+cu130"}
RUN_FILES = ("assets.py", "benchmark.py", "project.py", "reconcile.py", "upstream.py",
             "Cargo.toml", "Cargo.lock", "projection.rs", "../issue92/catalog.py")


def write_json(path, value):
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(value, allow_nan=False, indent=2) + "\n", encoding="utf-8")
    temp.replace(path)


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


def seconds(start, end):
    return (end - start) / 1e9


def build(destination):
    destination.mkdir(parents=True)
    elapsed = perf_counter_ns()
    command = ["cargo", "build", "--release", "--locked", "--manifest-path", str(HERE / "Cargo.toml")]
    env = {
        **os.environ,
        "CARGO_TARGET_DIR": str(destination / "target"),
        "PYO3_PYTHON": sys.executable,
        "PYO3_BUILD_EXTENSION_MODULE": "1",
    }
    with (destination / "build.log").open("w", encoding="utf-8") as log:
        subprocess.run(command, env=env, stdout=log, stderr=subprocess.STDOUT, check=True)
    elapsed = seconds(elapsed, perf_counter_ns())
    name = "_issue94_rust.pyd" if os.name == "nt" else "_issue94_rust.so"
    shared = "_issue94_rust.dll" if os.name == "nt" else (
        "lib_issue94_rust.dylib" if sys.platform == "darwin" else "lib_issue94_rust.so"
    )
    binary = destination / name
    shutil.copyfile(destination / "target" / "release" / shared, binary)
    write_json(
        destination / "build.json",
        {
            "profile": "release",
            "seconds": elapsed,
            "binary": name,
            "sha256": sha256(binary),
            "extension_suffix": sysconfig.get_config_var("EXT_SUFFIX"),
            "rustc": subprocess.check_output(["rustc", "--version"], text=True).strip(),
            "cargo": subprocess.check_output(["cargo", "--version"], text=True).strip(),
            "sources": {
                name: sha256(HERE / name) for name in ("Cargo.toml", "Cargo.lock", "projection.rs")
            },
        },
    )


def child(args):
    pin_process(args.cores)
    (args.out / f"member-{os.getpid()}").touch()
    start = perf_counter_ns()
    implementation = Upstream(args.cluster) if args.mode == "upstream" else Candidates(
        args.mode, args.cluster, args.binary, args.cores, args.out
    )
    setup = seconds(start, perf_counter_ns())
    base_calls = [("cold", CASES)] if args.phase == "cold" else [
        ("first", CASES), *(("warm", CASES) for _ in range(WARM)),
    ] if args.phase == "retained" else [("seed", CASES)]
    calls = base_calls if args.phase == "cold" else [*base_calls, ("changed", CHANGED), ("restored", CASES)]
    try:
        for i, (label, cases) in enumerate(calls):
            start = perf_counter_ns()
            result, phases = implementation.call(cases)
            end = perf_counter_ns()
            values, ids, scenarios, fields = result
            path = args.out / f"sample-{i}"
            np.savez(path.with_suffix(".npz"), values=values, ids=ids)
            write_json(path.with_suffix(".json"), {
                "label": label, "start_ns": start, "end_ns": end, "caller_s": seconds(start, end),
                "phases": phases, "fields": fields, "cases": scenarios,
                "evidence_s": seconds(end, perf_counter_ns()),
                "metrics": {"pid": os.getpid(), "cores": args.cores},
            })
            del result, values, ids
        cache_hit = implementation.cache_probe(CASES) if args.mode == "upstream" and args.phase == "retained" else None
        write_json(args.out / "child.json", {"setup_s": setup, "device": getattr(implementation, "device", None),
                                              "pid": os.getpid(),
                                              "cache_hit_api_s": cache_hit, "calls": len(calls)})
    finally:
        implementation.close()


def sampled_call(destination, mode, phase, cluster, binary, cores, timeout):
    import psutil

    destination.mkdir()
    command = [sys.executable, "-B", "-W", "ignore::FutureWarning", "-m", MODULE, "child", mode,
               phase, str(cluster), str(binary), str(destination), "--cores", *map(str, cores)]
    write_json(destination / "command.json", command)
    samples = []
    with (destination / "process.log").open("w", encoding="utf-8") as log:
        launched = perf_counter_ns()
        proc = subprocess.Popen(command, cwd=REPO, env={**os.environ, **THREADS},
                                stdout=log, stderr=subprocess.STDOUT)
        main = psutil.Process(proc.pid)
        done = Event()
        known = (main,)
        discoveries = []

        def discover():
            nonlocal known
            while not done.is_set():
                try:
                    tree = (main, *main.children(recursive=True))
                    current = tuple((child.pid, child.create_time()) for child in tree)
                    if not discoveries or current != discoveries[-1][1]:
                        discoveries.append((perf_counter_ns(), current))
                    known = tree
                    registered = {int(path.name.removeprefix("member-")) for path in destination.glob("member-*")}
                    expected = 3 if mode == "python-2" else 1
                    if len(registered) == expected and registered.issubset(pid for pid, _ in current):
                        return
                except psutil.NoSuchProcess:
                    pass
                done.wait(0.020)

        discovery = Thread(target=discover)
        discovery.start()
        timed_out = False
        try:
            while proc.poll() is None:
                started = perf_counter_ns()
                if seconds(launched, started) > timeout:
                    for proc_child in main.children(recursive=True):
                        try:
                            proc_child.kill()
                        except psutil.NoSuchProcess:
                            pass
                    proc.kill()
                    proc.wait()
                    timed_out = True
                    break
                try:
                    reading = [(p.pid, p.memory_info().rss) for p in known]
                    samples.append((started, perf_counter_ns(), reading))
                except psutil.NoSuchProcess:
                    pass
                sleep(0.001)
        finally:
            ended = perf_counter_ns()
            done.set()
            discovery.join()
    with (destination / "rss.csv").open("w", encoding="utf-8", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(["start_ns", "end_ns", "bytes", "pid_to_bytes"])
        for begin, end, reading in samples:
            writer.writerow([begin, end, sum(b for _, b in reading), json.dumps(dict(reading))])
    child_info = read_json(destination / "child.json") if proc.returncode == 0 else None
    evaluator = child_info["pid"] if child_info else None
    observed = {creation for _, tree in discoveries for pid, creation in tree if pid == evaluator}
    write_json(destination / "process.json", {"launched_ns": launched, "pid": proc.pid, "ended_ns": ended,
                                               "evaluator_pid": evaluator, "tree_discoveries": discoveries,
                                               "returncode": proc.returncode, "status": (
                                                   "timeout" if timed_out else "ok" if proc.returncode == 0 else "error"
                                               )})
    if timed_out or proc.returncode != 0:
        raise RuntimeError(f"{mode} {phase} failed. See the private run receipt")
    if len(observed) != 1:
        raise RuntimeError("Actual evaluator PID was not independently observed in the launched process tree")
    return launched, samples, child_info, proc.pid


def load_result(directory, i):
    base = directory / f"sample-{i}"
    metadata = read_json(base.with_suffix(".json"))
    with np.load(base.with_suffix(".npz"), allow_pickle=False) as data:
        return metadata, (data["values"], data["ids"], tuple(map(tuple, metadata["cases"])),
                          tuple(map(tuple, metadata["fields"])))


def memory(samples, start, end, required_pids):
    selected = [(begin, finish, reading) for begin, finish, reading in samples
                if start <= begin <= finish <= end]
    complete = [(begin, finish, reading) for begin, finish, reading in selected
                if set(required_pids).issubset(pid for pid, _ in reading)]
    if not complete:
        raise ValueError("No simultaneous RSS sample with the launcher, actual evaluator and active workers")
    at_peak = max(complete, key=lambda sample: sum(size for _, size in sample[2]))
    return {"bytes": sum(size for _, size in at_peak[2]), "samples": len(complete),
            "all_window_samples": len(selected), "at_peak_ns": at_peak[:2], "rss_pid_bytes": at_peak[2]}


def input_guards(cluster):
    policies, _, _ = load_inputs(cluster)
    remaining = policies[:, 2] * 12 - policies[:, 5]
    markers = {
        "existing_duration": int(np.count_nonzero(policies[:, 5] > 0)),
        "maturity_in_horizon": int(np.count_nonzero((remaining >= 0) & (remaining < 240))),
        "at_least_one_year_end": int(np.count_nonzero(remaining >= 12)),
        "maturity_at_year_boundary": int(np.count_nonzero((remaining > 0) & (remaining % 12 == 0))),
        "chunk_seams": len(range(CHUNK, len(policies), CHUNK)),
    }
    if not all(markers.values()):
        raise ValueError("Pinned inputs do not cover one of the duration/year/maturity/chunk guards")
    return markers


def check_build(build_path):
    receipt = read_json(build_path / "build.json")
    if receipt.get("extension_suffix") != sysconfig.get_config_var("EXT_SUFFIX"):
        raise ValueError("Rebuild the PyO3 extension for this Python ABI")
    binary = build_path / receipt["binary"]
    if (receipt["profile"] != "release" or sha256(binary) != receipt["sha256"]
            or receipt["sources"] != {name: sha256(HERE / name) for name in ("Cargo.toml", "Cargo.lock", "projection.rs")}):
        raise ValueError("The Rust build receipt does not match the release binary and source files")
    return receipt, binary


def measurement_sources():
    return {name: sha256(HERE / name) for name in RUN_FILES}


def run(args):
    import psutil

    out, build_path = map(external, (args.out, args.build))
    upstream = args.upstream.resolve()
    if upstream.is_relative_to(REPO):
        raise ValueError("Check out the pinned lifelib source outside this repository")
    out.mkdir(parents=True)
    current = {key: version(key) for key in DEPS}
    if current != DEPS or sys.version_info[:3] != (3, 11, 9):
        raise RuntimeError("Install the pinned optional workload dependencies and Python 3.11.9")
    if len(set(args.cores)) != 2 or not set(args.cores) <= set(psutil.Process().cpu_affinity()):
        raise ValueError("Select two distinct available logical CPUs")
    receipt, binary = check_build(build_path)
    cluster = out / "assets"
    assets = stage(args.catalog, upstream, cluster)
    sources = measurement_sources()
    write_json(out / "inputs.json", {"revision": REVISION, "assets": assets, "sources": sources})
    start = perf_counter_ns()
    snapshot = read_snapshots(cluster)
    snapshot_s = seconds(start, perf_counter_ns())
    markers = input_guards(cluster)
    host = {
        "os": platform.system(), "python": platform.python_version(), "dependencies": current,
        "cpu": platform.processor(), "logical_cpus": psutil.cpu_count(), "cores": args.cores,
        "rust": receipt, "snapshot_read_s": snapshot_s, "guards": markers,
        "gpu": subprocess.check_output(["nvidia-smi", "--query-gpu=name,driver_version,memory.total",
                                       "--format=csv,noheader,nounits"], text=True).strip().splitlines(),
    }
    write_json(out / "environment.json", host)
    seed_dir = out / "independent-upstream"
    sampled_call(seed_dir, "upstream", "seed", cluster, binary, args.cores[:1], args.timeout)
    _, oracle = load_result(seed_dir, 0)
    _, changed = load_result(seed_dir, 1)
    _, restored = load_result(seed_dir, 2)
    differences = reconcile(changed, (oracle[0], oracle[1], CHANGED, oracle[3]))
    changed_counts = [row["outside_tolerance"] for row in differences["scenarios"]]
    gate = {"snapshot": reconcile(oracle, snapshot), "restored": reconcile(restored, oracle),
            "changed_axes": differences["axes"], "changed_distinct": changed_counts}
    write_json(out / "independent-upstream.json", gate)
    if (not gate["snapshot"]["passed"] or not gate["restored"]["passed"] or differences["nonfinite"] != 0
            or len(changed_counts) != len(CHANGED) or changed_counts[0] or not all(changed_counts[1:])):
        raise RuntimeError("The independent upstream reference did not pass its snapshot or change checks")
    del restored
    for mode in MODES:
        cores = args.cores if mode.endswith("-2") else args.cores[:1]
        for phase, i in (*(("cold", i) for i in range(COLD)), ("retained", 0)):
            directory = out / f"{mode}-{phase}-{i}"
            print(f"{mode} {phase} {i}", flush=True)
            launch, samples, process, launcher = sampled_call(
                directory, mode, phase, cluster, binary, cores, args.timeout
            )
            results = []
            for k in range(process["calls"]):
                metadata, returned = load_result(directory, k)
                begin = launch if phase == "cold" else metadata["start_ns"]
                end = metadata["end_ns"]
                if metadata["metrics"]["pid"] != process["pid"]:
                    raise ValueError("The evaluator PID changed during the measured process")
                required = (launcher, process["pid"], *metadata["phases"].get("worker_pids", ()))
                is_changed = metadata["label"] == "changed"
                comparison = {"upstream": reconcile(returned, changed if is_changed else oracle)}
                if not is_changed:
                    comparison["snapshot"] = reconcile(returned, snapshot)
                results.append({
                    "label": metadata["label"], "start_ns": begin, "end_ns": end,
                    "wall_s": seconds(begin, end), "caller_s": metadata["caller_s"],
                    "phases": metadata["phases"], "comparison": comparison,
                    "memory": memory(samples, begin, end, required),
                    "evidence_s": metadata["evidence_s"], "result_sha256": sha256(directory / f"sample-{k}.npz"),
                })
                del returned
            write_json(directory / "validation.json", {"process": process, "results": results})
            if not all(check["passed"] for result in results for check in result["comparison"].values()):
                raise RuntimeError(f"{mode} {phase} failed reconciliation. See the private run receipt")
    if (assets != {name: sha256(cluster / name) for name in assets} or check_build(build_path)[0] != receipt
            or measurement_sources() != sources):
        raise ValueError("Inputs, measurement code or Rust binary changed during the measurement")
    write_json(out / "complete.json", {"revision": REVISION, "modes": MODES, "cold": COLD, "warm": WARM})


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    build_command = commands.add_parser("build")
    build_command.add_argument("out", type=Path)
    run_command = commands.add_parser("run")
    run_command.add_argument("--catalog", type=Path, required=True)
    run_command.add_argument("--upstream", type=Path, required=True)
    run_command.add_argument("--build", type=Path, required=True)
    run_command.add_argument("--out", type=Path, required=True)
    run_command.add_argument("--cores", type=int, nargs=2, required=True)
    run_command.add_argument("--timeout", type=float, default=180)
    child_command = commands.add_parser("child", help=argparse.SUPPRESS)
    child_command.add_argument("mode", choices=MODES)
    child_command.add_argument("phase", choices=("cold", "retained", "seed"))
    for name in ("cluster", "binary", "out"):
        child_command.add_argument(name, type=Path)
    child_command.add_argument("--cores", type=int, nargs="+", required=True)
    args = parser.parse_args()
    if args.command == "build":
        build(external(args.out))
    elif args.command == "child":
        for name in ("cluster", "binary", "out"):
            setattr(args, name, external(getattr(args, name)))
        child(args)
    else:
        destination = external(args.out)
        existed = destination.exists()
        try:
            run(args)
        except (OSError, RuntimeError, TypeError, ValueError, subprocess.SubprocessError) as error:
            if not existed and destination.is_dir():
                write_json(destination / "failure.json", {"error": str(error), "type": type(error).__name__})
            raise


if __name__ == "__main__":
    main()
