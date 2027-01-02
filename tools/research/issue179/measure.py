"""Measure research-only selector arms at a common persistent, verified-output boundary."""

import argparse
from contextlib import ExitStack, closing
from fractions import Fraction
from hashlib import sha256
from itertools import islice, zip_longest
import json
import os
from pathlib import Path
import platform
import re
from shutil import copyfileobj, disk_usage
from statistics import median
import subprocess
import sys
from threading import Event, Thread
from time import perf_counter_ns, time_ns
from uuid import uuid4

from excel_to_act.steps.step4.resource_budget import (
    linux_cgroup_paths,
    memory_budget,
    memory_snapshot,
)
from tools.research.issue153.measure import SHARD, _affinity, _bound, _digests, _psutil
from tools.research.issue153.protocol import (
    Difference,
    compare_selector,
    file_sha,
    json_line,
    read_rows,
    write_rows,
)
from tools.research.issue165.measure import _expand_cpus
from tools.research.issue165.math_build import math_implementation
from tools.research.issue165.replay import (
    _check_execution,
    _check_requests,
    _identifier_projection,
    check_contract,
    checked_plan,
    math_environment,
)
from tools.research.issue179.pairs import combined_work, fingerprint

LEGACY_PROCESSES = 12
SCHEMA = "issue179.measurement.v2"
psutil = _psutil()


def load(path):
    return json.loads(path.read_bytes())


def _resolve(base, path):
    return (base / path).resolve()


def frozen_input(recipe, base):
    manifest_path = _resolve(base, recipe["manifest"])
    folder = manifest_path.parent / recipe["case"]
    manifest = load(manifest_path)[recipe["case"]]
    source = (
        _resolve(base, recipe["source"])
        if "source" in recipe
        else folder / manifest["source"]["path"]
    )
    if file_sha(source) != manifest["source"]["sha256"]:
        raise Difference(0, "frozen source", manifest["source"]["sha256"], file_sha(source))
    requests = _bound(folder, manifest["requests"])
    reference = manifest["reference"]
    parts = reference.get("parts", [reference])
    if "parts" in reference and sha256(json_line(parts)).hexdigest() != reference["sha256"]:
        raise Difference(0, "reference shard inventory", reference["sha256"], parts)
    position = 1
    for part in parts:
        if "parts" in reference and (
            part["first_position"] != position or not 1 <= part["rows"] <= SHARD
        ):
            raise Difference(position, "reference shard boundary", position, part)
        _bound(folder, part)
        position += part.get("rows", 0)
    rows = manifest["requests"]["rows"]
    if not rows or reference["rows"] != rows or ("parts" in reference and position - 1 != rows):
        raise Difference(0, "reference rows", rows, reference["rows"])
    profile = {
        "id": fingerprint(
            {
                "manifest": file_sha(manifest_path),
                "case": recipe["case"],
                "source": manifest["source"]["sha256"],
            }
        ),
        "requests": manifest["requests"]["sha256"],
        "reference": reference["sha256"],
    }
    return folder, manifest, requests, parts, profile


def reference_rows(folder, parts):
    position = 0
    for part in parts:
        digest = sha256()
        count = 0
        for count, row in enumerate(read_rows(folder / part["path"], digest=digest), 1):
            position += 1
            yield row
        actual = digest.hexdigest()
        if actual != part["sha256"]:
            raise Difference(position, "consumed reference digest", part["sha256"], actual)
        if "rows" in part and count != part["rows"]:
            raise Difference(position, "reference shard rows", part["rows"], count)


def seconds_remaining(deadline_ns, clock=perf_counter_ns):
    remaining = deadline_ns - clock()
    if remaining <= 0:
        raise TimeoutError("machine_budget_exhausted")
    return remaining / 1e9


def _checked_rows(rows, checkpoint):
    for position, row in enumerate(rows):
        if position % SHARD == 0:
            checkpoint()
        yield row
    checkpoint()


def measured_file_sha(path, checkpoint):
    digest = sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            checkpoint()
            digest.update(block)
    checkpoint()
    return digest.hexdigest()


def verify_output(output, frozen, key, verified, *, project_ids=None, checkpoint=None):
    folder, manifest, requests, parts, profile = frozen
    began = perf_counter_ns()
    digests = (
        _digests(output, checkpoint=checkpoint) if checkpoint is not None else _digests(output)
    )
    digest_ns = perf_counter_ns() - began
    rows = manifest["requests"]["rows"]
    key = (key, fingerprint(profile), fingerprint(manifest["contract"]))
    digest = fingerprint(digests)
    if digests["rows"] == rows and verified.get(key, {}).get("check", {}).get("digest") == digest:
        return {
            **verified[key]["check"],
            "method": "verified_shard_digest",
            "digest_ns": digest_ns,
            "full_check_ns": None,
        }
    began = perf_counter_ns()
    consumed = sha256()
    contract = manifest["contract"]
    if project_ids is None and contract["id_columns"] == 0:

        def project_ids(_):
            return ()

    with (
        closing(read_rows(output)) as actual,
        closing(reference_rows(folder, parts)) as expected,
        closing(read_rows(requests, digest=consumed)) as order,
    ):
        # The actual iterator spans every comparison, including a row-count difference.
        positioned = actual if checkpoint is None else _checked_rows(actual, checkpoint)
        check = compare_selector(
            positioned, expected, order, contract, contract["columns"], project_ids=project_ids
        )
    if digests["rows"] != rows:
        raise Difference(0, "frozen output row count", rows, digests["rows"])
    if consumed.hexdigest() != profile["requests"]:
        raise Difference(0, "consumed request digest", profile["requests"], consumed.hexdigest())
    if key in verified:
        baseline = verified[key]["verified_output"]
        with baseline.open("rb") as previous, output.open("rb") as current:
            rows_in_order = zip_longest(previous, current)
            if checkpoint is not None:
                rows_in_order = _checked_rows(rows_in_order, checkpoint)
            for position, (left, right) in enumerate(rows_in_order, 1):
                if left != right:
                    raise Difference(
                        position,
                        "ordered digest drift after full reference check",
                        verified[key]["check"]["digest"],
                        digest,
                    )
        raise Difference(
            0,
            "ordered output changed during verification",
            verified[key]["check"]["digest"],
            digest,
        )
    result = {
        **check,
        **digests,
        "digest": digest,
        "method": "independent_full",
        "identifiers_checked": rows * contract["id_columns"],
        "digest_ns": digest_ns,
        "full_check_ns": perf_counter_ns() - began,
    }
    verified[key] = {"check": result, "verified_output": output}
    return result


def _capture(command):
    try:
        return (
            subprocess.check_output(
                command, stderr=subprocess.DEVNULL, timeout=5, text=True
            ).strip()
            or None
        )
    except (OSError, subprocess.SubprocessError):
        return None


def _read_cgroup(group, filename):
    path = group / filename
    return path.read_text().strip() if path.is_file() else None


def _linux_cgroup():
    info = {"cpu_quota": None, "cgroup_memory_max": None, "cgroup_peak_supported": False}
    try:
        paths = linux_cgroup_paths(Path("/proc"))
        if not paths:
            reason = "no_cgroup_v2_membership" if paths == () else "member_mount_unresolved"
            return {**info, "cgroup_observation_error": reason}, None, None
        levels = [
            {
                "path": str(group),
                "cpu_max": _read_cgroup(group, "cpu.max"),
                "memory_max": _read_cgroup(group, "memory.max"),
            }
            for group in paths
        ]
        quotas = [level["cpu_max"] for level in levels if level["cpu_max"] is not None]
        restricted_cpu = [quota for quota in quotas if not quota.startswith("max ")]
        governing_cpu = (
            min(restricted_cpu, key=lambda quota: Fraction(*map(int, quota.split())))
            if restricted_cpu
            else next(iter(quotas), None)
        )
        restricted_memory = [
            (int(level["memory_max"]), index)
            for index, level in enumerate(levels)
            if level["memory_max"] not in (None, "max")
        ]
        if restricted_memory:
            memory, index = min(restricted_memory)
            governing = paths[index]
            memory = str(memory)
        else:
            governing = paths[0]
            memory = "max" if any(level["memory_max"] == "max" for level in levels) else None
        missing = [
            field
            for field, value in (("cpu.max", governing_cpu), ("memory.max", memory))
            if value is None
        ]
        return (
            {
                "cpu_quota": governing_cpu,
                "cgroup_memory_max": memory,
                "cgroup_peak_supported": (governing / "memory.peak").is_file(),
                "cgroup_levels": levels,
                "cgroup_observation_error": ", ".join(missing) or None,
            },
            paths[0],
            governing,
        )
    except (OSError, ValueError, ZeroDivisionError) as problem:
        return {**info, "cgroup_observation_error": str(problem)}, None, None


def _output_partitions():
    if psutil is not None:
        return [
            (part.mountpoint, part.fstype, part.opts) for part in psutil.disk_partitions(all=True)
        ]
    if sys.platform != "linux":
        raise ValueError("output filesystem observation requires psutil on this platform")
    partitions = []
    for line in Path("/proc/self/mounts").read_text().splitlines():
        fields = line.split()
        if len(fields) >= 4:
            mount, filesystem, options = fields[1:4]
            mount = re.sub(r"\\([0-7]{3})", lambda value: chr(int(value[1], 8)), mount)
            partitions.append((mount, filesystem, options))
    return partitions


def current_cpu_ids():
    """Read the process affinity rather than the machine's CPU sample IDs."""
    try:
        cpu_ids, _ = _affinity()
    except (OSError, RuntimeError, getattr(psutil, "Error", OSError)) as error:
        raise ValueError("current process CPU affinity is unavailable") from error
    if not cpu_ids:
        raise ValueError("current process CPU affinity is unavailable")
    return sorted(cpu_ids)


def environment(directory):
    target = directory.resolve()
    partitions = (part for part in _output_partitions() if target.is_relative_to(part[0]))
    partition = max(partitions, key=lambda part: len(part[0]), default=None)
    if partition is None:
        raise ValueError("output filesystem could not be identified")
    mount, filesystem, options = partition
    cgroup = (
        _linux_cgroup()[0]
        if sys.platform == "linux"
        else {"cpu_quota": None, "cgroup_memory_max": None, "cgroup_peak_supported": False}
    )
    cpu_power = (
        _capture(["powercfg", "/getactivescheme"])
        if sys.platform == "win32"
        else _capture(["cat", "/sys/devices/system/cpu/cpu0/cpufreq/scaling_governor"])
    )
    gpu = _capture(
        [
            "nvidia-smi",
            "--query-gpu=uuid,name,driver_version,memory.total",
            "--format=csv,noheader,nounits",
        ]
    )
    return {
        "host": platform.node(),
        "system": platform.platform(),
        "cpu": platform.processor(),
        "python": platform.python_version(),
        "filesystem": filesystem,
        "mount": mount,
        "mount_options": options,
        "cpu_quota": cgroup["cpu_quota"],
        "power_policy": cpu_power,
        "gpu": gpu,
        **cgroup,
    }


def _cpu_sample_ids():
    if sys.platform == "linux":
        return [
            int(fields[0][3:])
            for line in Path("/proc/stat").read_text().splitlines()
            if (fields := line.split(maxsplit=1))
            and fields[0].startswith("cpu")
            and fields[0][3:].isdigit()
        ]
    if sys.platform == "win32":
        from ctypes import WinDLL, c_ushort

        get_group_count = WinDLL("kernel32").GetActiveProcessorGroupCount
        get_group_count.restype = c_ushort
        if get_group_count() == 1:
            return list(range(psutil.cpu_count() or 0))
    return []


def _probe(cpu_ids=None, *, cgroup_details=False):
    freq = psutil.cpu_freq()
    observation = {
        "background_cpu_pct": psutil.cpu_percent(interval=0.1) if cpu_ids is None else None,
        "available_bytes": psutil.virtual_memory().available,
        "frequency_mhz": freq.current if freq else None,
        "cgroup_used_bytes": None,
    }
    if cpu_ids is not None:
        observation["background_cpu_ids"] = None
        observation["whole_machine_cpu_pct"] = None
        try:
            indices = _cpu_sample_ids()
            per_cpu = psutil.cpu_percent(interval=0.1, percpu=True)
            observation["whole_machine_cpu_pct"] = sum(per_cpu) / len(per_cpu) if per_cpu else None
            samples = dict(zip(indices, per_cpu)) if len(indices) == len(per_cpu) else {}
            if set(cpu_ids) <= samples.keys() and cpu_ids and indices == _cpu_sample_ids():
                observation["background_cpu_ids"] = list(cpu_ids)
                observation["background_cpu_pct"] = sum(samples[cpu] for cpu in cpu_ids) / len(
                    cpu_ids
                )
        except (OSError, ValueError, psutil.Error):
            pass
    if sys.platform == "linux":
        info, member, governing = _linux_cgroup()
        observation["cgroup_observation_error"] = info["cgroup_observation_error"]
        observation["cgroup_member_used_bytes"] = None
        try:
            if governing is not None:
                used = _read_cgroup(governing, "memory.current")
                own = used if member == governing else _read_cgroup(member, "memory.current")
                observation["cgroup_used_bytes"] = int(used) if used is not None else None
                observation["cgroup_member_used_bytes"] = int(own) if own is not None else None
                if used is None or own is None:
                    observation["cgroup_observation_error"] = "memory.current unavailable"
                if cpu_ids is not None or cgroup_details:
                    levels = info["cgroup_levels"]
                    known = {str(governing): used, str(member): own}
                    usage = {}
                    for level in levels:
                        if level["memory_max"] not in (None, "max"):
                            path = level["path"]
                            current = (
                                known[path]
                                if path in known
                                else _read_cgroup(Path(path), "memory.current")
                            )
                            usage[path] = int(current) if current is not None else None
                    observation.update(cgroup_levels=levels, cgroup_memory_usage=usage)
        except (OSError, ValueError) as problem:
            observation["cgroup_observation_error"] = str(problem)
    return observation


def _used_memory(info, limits):
    mode = limits.get("memory_accounting", "sampled_process_tree_address_space")
    if mode == "sampled_process_tree_rss":
        return info.rss
    return getattr(info, "private", info.vms)


def _sample(proc, stop, sample, limits, budget_hit=None):
    try:
        parent = psutil.Process(proc.pid)
        while not stop.is_set():
            parts = []
            for child in [parent, *parent.children(recursive=True)]:
                try:
                    info = child.memory_info()
                    parts.append(
                        (child.pid, info.rss, _used_memory(info, limits), child.cpu_affinity())
                    )
                except psutil.NoSuchProcess:
                    continue
            if parts:
                sample["rss_bytes"] = max(sample["rss_bytes"], sum(part[1] for part in parts))
                sample["accounted_bytes"] = max(
                    sample["accounted_bytes"], sum(part[2] for part in parts)
                )
                sample["simultaneous_processes"] = max(sample["simultaneous_processes"], len(parts))
                sample["affinity_matches"] &= all(part[3] == limits["cpu_ids"] for part in parts)
                if budget_hit is None:
                    own_rss = next((part[1] for part in parts if part[0] == proc.pid), 0)
                    sample["coordinator_rss_bytes"] = max(sample["coordinator_rss_bytes"], own_rss)
                elif sample["accounted_bytes"] > limits["memory_bytes"]:
                    budget_hit.set()
                    break
            stop.wait(0.010)
    except psutil.NoSuchProcess:
        pass
    except psutil.Error as problem:
        sample["observation_error"] = str(problem)


def _process(command, log, limits, timeout, *, env=None, deadline_ns=None):
    stop, budget_hit = Event(), Event()
    sampled = {
        "rss_bytes": 0,
        "accounted_bytes": 0,
        "simultaneous_processes": 0,
        "affinity_matches": True,
        "observation_error": None,
    }
    if deadline_ns is not None:
        seconds_remaining(deadline_ns)
    with (
        log.open("xb") as stream,
        subprocess.Popen(command, stdout=stream, stderr=subprocess.STDOUT, env=env) as proc,
    ):
        thread = Thread(target=_sample, args=(proc, stop, sampled, limits, budget_hit))
        thread.start()
        timed_out = False
        descendants = []
        started = perf_counter_ns()
        try:
            while proc.poll() is None:
                now = perf_counter_ns()
                timed_out = now - started > timeout * 1e9 or (
                    deadline_ns is not None and now >= deadline_ns
                )
                if budget_hit.is_set() or timed_out:
                    try:
                        descendants = psutil.Process(proc.pid).children(recursive=True)
                    except psutil.NoSuchProcess:
                        pass
                    for child in descendants:
                        try:
                            child.kill()
                        except psutil.NoSuchProcess:
                            continue
                    proc.kill()
                    break
                stop.wait(0.005)
        finally:
            stop.set()
            thread.join()
            if proc.poll() is None:
                proc.kill()
            code = proc.wait()
            if descendants:
                _, alive = psutil.wait_procs(descendants, timeout=1.0)
                if alive:
                    sampled["observation_error"] = (
                        f"{len(alive)} child processes had not exited after termination"
                    )
    return code, timed_out, sampled


def prepare_shards(requests, root, rows, expected, *, checkpoint=None):
    """Split by input position so a stable concatenation also handles repeated and reversed selectors."""
    digest = sha256()
    total_bytes = 0
    sources = []
    with requests.open("rb") as stream:
        for index in range(LEGACY_PROCESSES):
            count = rows * (index + 1) // LEGACY_PROCESSES - rows * index // LEGACY_PROCESSES
            path = root / f"{index:02}.requests"
            sources.append(path)
            with path.open("xb") as shard:
                lines = islice(stream, count)
                if checkpoint is not None:
                    lines = _checked_rows(lines, checkpoint)
                for line in lines:
                    total_bytes += len(line)
                    digest.update(line)
                    shard.write(line)
        if stream.read(1) or digest.hexdigest() != expected:
            raise Difference(0, "legacy prepared input digest", expected, digest.hexdigest())
    return sources, total_bytes


def _legacy_compute(binary, sources, root, limits, timeout, *, deadline_ns=None, guard_launch=None):
    began = perf_counter_ns()
    processes, slices = [], []
    accounting = {
        "rss_bytes": 0,
        "accounted_bytes": 0,
        "simultaneous_processes": 0,
        "affinity_matches": True,
        "observation_error": None,
    }
    failure = None
    with ExitStack() as stack:
        try:
            for index, source in enumerate(sources):
                if deadline_ns is not None and perf_counter_ns() >= deadline_ns:
                    failure = "machine_budget_exhausted"
                    break
                output = root / f"{index:02}.rows"
                log = stack.enter_context((root / f"{index:02}.log").open("xb"))
                if guard_launch is not None:
                    try:
                        guard_launch()
                    except (OSError, ValueError) as problem:
                        failure = problem
                        break
                child = subprocess.Popen(
                    [binary],
                    stdin=stack.enter_context(source.open("rb")),
                    stdout=stack.enter_context(output.open("xb")),
                    stderr=log,
                )
                processes.append(child)
                slices.append(output)
            while failure is None:
                active = []
                for child in processes:
                    status = child.poll()
                    if status is not None:
                        if status != 0:
                            failure = "process_exit"
                        continue
                    try:
                        process = psutil.Process(child.pid)
                        info = process.memory_info()
                        active.append(
                            (info.rss, _used_memory(info, limits), process.cpu_affinity())
                        )
                    except psutil.NoSuchProcess:
                        continue
                accounting["rss_bytes"] = max(
                    accounting["rss_bytes"], sum(item[0] for item in active)
                )
                accounting["accounted_bytes"] = max(
                    accounting["accounted_bytes"], sum(item[1] for item in active)
                )
                accounting["simultaneous_processes"] = max(
                    accounting["simultaneous_processes"], len(active)
                )
                accounting["affinity_matches"] &= all(
                    item[2] == limits["cpu_ids"] for item in active
                )
                if accounting["accounted_bytes"] > limits["memory_bytes"]:
                    failure = "resource_budget"
                if sum(path.stat().st_size for path in (*sources, *slices)) > limits["temp_bytes"]:
                    failure = "temporary_budget"
                now = perf_counter_ns()
                if deadline_ns is not None and now >= deadline_ns:
                    failure = "machine_budget_exhausted"
                elif now - began > timeout * 1e9:
                    failure = "timeout"
                if failure or all(child.returncode is not None for child in processes):
                    break
                Event().wait(0.010)
        finally:
            for child in processes:
                if child.poll() is None:
                    child.kill()
            for child in processes:
                child.wait()
    return slices, accounting, failure, [child.returncode for child in processes]


def _merge(slices, target, temp_bytes, input_bytes, *, checkpoint=None):
    before = sum(part.stat().st_size for part in slices)
    if input_bytes + 2 * before > temp_bytes:
        raise ValueError("temporary budget cannot cover ordered merge")
    with target.open("xb") as output:
        started = perf_counter_ns()
        for part in slices:
            with part.open("rb") as source:
                if checkpoint is None:
                    copyfileobj(source, output, 1024 * 1024)
                else:
                    for block in iter(lambda: source.read(1024 * 1024), b""):
                        checkpoint()
                        output.write(block)
        output.flush()
        merge = perf_counter_ns() - started
        started = perf_counter_ns()
        if checkpoint is not None:
            checkpoint()
        os.fsync(output.fileno())
        if checkpoint is not None:
            checkpoint()
    return merge, perf_counter_ns() - started


def _artifact_stamp(path):
    status = path.stat()
    return (status.st_dev, status.st_ino, status.st_size, status.st_mtime_ns, status.st_ctime_ns)


def _artifacts(arm, base, manifest):
    binary = _resolve(base, arm["binary"])
    receipt_path = (
        _resolve(base, arm["receipt"]) if "receipt" in arm else binary.with_suffix(".build.json")
    )
    receipt_bytes = receipt_path.read_bytes()
    receipt = json.loads(receipt_bytes)
    binary_sha = file_sha(binary)
    if receipt["binary_sha256"].lower() != binary_sha:
        raise ValueError("binary differs from compilation receipt")
    provider = None
    if arm["mode"] == "legacy":
        source = _resolve(base, arm["source"])
        plan_sha = file_sha(source)
        if receipt["source_sha256"].lower() != plan_sha:
            raise ValueError("legacy source differs from compilation receipt")
        plan, projection = None, None
        plan_file = ("source", source, plan_sha)
    else:
        bundle = _resolve(base, arm["bundle"])
        plan = checked_plan(bundle)
        if plan["source_sha256"] != manifest["source"]["sha256"]:
            raise ValueError("native bundle differs from the frozen workbook")
        plan_sha = file_sha(bundle / "plan.json")
        if receipt["plan_sha256"].lower() != plan_sha or arm["variant"] not in plan["variants"].get(
            arm["mode"], ()
        ):
            raise ValueError("unbound build or unavailable execution mode")
        check_contract(manifest["contract"], plan)
        projection = _identifier_projection(
            manifest["contract"], plan, load(bundle / "binding.json").get("identity_keys")
        )
        plan_file = ("plan", bundle / "plan.json", plan_sha)
        if plan.get("selection_preflight"):
            provider, _ = math_implementation(bundle, binary, plan, receipt)
        elif "cpu_math" in plan:
            math_environment(bundle, binary)
    options = arm.get("options", {})
    if not set(options) <= {
        "workers",
        "layout",
        "pipeline",
        "block-rows",
        "in-flight",
        "cache-entries",
        "device-bytes",
        "device-ordinal",
    }:
        raise ValueError("unknown research execution option")
    binding = {
        "binary": binary_sha,
        "build": sha256(receipt_bytes).hexdigest(),
        "plan": plan_sha,
        "mode": arm["mode"],
        "variant": arm["variant"],
        "options": options,
        "combined": arm.get("combined", False),
    }
    if provider is not None:
        binding["math"] = provider
    paths = [
        ("binary", binary, binding["binary"]),
        ("receipt", receipt_path, binding["build"]),
        plan_file,
    ]

    def verify_launch(checkpoint):
        stamps = {}
        for name, path, expected in paths:
            stamp = _artifact_stamp(path)
            digest = file_sha(path) if checkpoint is None else measured_file_sha(path, checkpoint)
            if digest != expected:
                raise Difference(0, f"frozen artifact {name}", expected, digest)
            stamps[name, path] = stamp

        def guard_launch():
            for (name, path), stamp in stamps.items():
                if _artifact_stamp(path) != stamp:
                    raise Difference(
                        0, f"frozen artifact {name}", "launch-verified file", "file changed"
                    )

        env = None
        if provider is not None:
            actual_provider, env = math_implementation(bundle, binary, plan, receipt)
            if actual_provider != provider:
                raise Difference(0, "frozen math provider", provider, actual_provider)
        elif plan is not None and "cpu_math" in plan:
            env = math_environment(bundle, binary)
        if env is not None and env["SELECTOR_MATH_RECEIPT"] != binding["build"]:
            raise Difference(
                0, "frozen artifact math receipt", binding["build"], env["SELECTOR_MATH_RECEIPT"]
            )
        if checkpoint is not None:
            checkpoint()
        guard_launch()
        return env, guard_launch

    return binary, plan, projection, receipt, verify_launch, binding


def _native_evidence(
    stats, plan, complete, input_path, frozen, binding, limits, *, checkpoint=None
):
    _check_execution(stats, plan, complete)
    if any(
        stats[key] != plan[key]
        for key in ("source_sha256", "ordered_sha256", "mapping_sha256", "kernel_sha256")
    ):
        raise ValueError("execution receipt differs from the checked plan")
    if stats["requested"] != binding["mode"] or stats["variant"] != binding["variant"]:
        raise ValueError("execution receipt reports a different mode or variant")
    if _expand_cpus(stats["cpu_affinity"]) != limits["cpu_ids"]:
        raise ValueError("execution receipt reports a different CPU affinity")
    request_sha, executed_sha = _check_requests(
        input_path, complete / "requests.bin", stats, checkpoint=checkpoint
    )
    if request_sha != frozen["requests"]:
        raise Difference(0, "executed request digest", frozen["requests"], request_sha)
    options = binding["options"]
    if "layout" in options and stats.get("layout") != options["layout"]:
        raise ValueError("requested layout did not run")
    if options.get("workers", 1) > 1:
        active = sum(rows > 0 for rows in stats["compute_rows"])
        if not stats["prepare_rows"] and active < 2:
            raise ValueError("worker threads did not contribute results")
    combined = combined_work(stats)
    if binding["combined"] and not combined:
        raise ValueError("all five optimizations were not observed together")
    if stats.get("observation_missing") or stats.get("adjustment_status") == "observation_missing":
        raise ValueError("runtime resource observations missing")
    return executed_sha, combined


def run_session(
    name,
    artifacts,
    frozen,
    root,
    limits,
    verified,
    timeout,
    *,
    batches=1,
    deadline_ns=None,
    launch=None,
):
    stop = Event()
    sample = {
        "rss_bytes": 0,
        "coordinator_rss_bytes": 0,
        "accounted_bytes": 0,
        "simultaneous_processes": 0,
        "affinity_matches": True,
        "observation_error": None,
    }
    thread = Thread(target=_sample, args=(psutil.Process(), stop, sample, limits))
    thread.start()
    try:
        result = _run_session(
            name,
            artifacts,
            frozen,
            root,
            limits,
            verified,
            timeout,
            batches=batches,
            deadline_ns=deadline_ns,
            launch=launch,
        )
    finally:
        stop.set()
        thread.join()
    return {**result, "session_process_tree": sample}


def _run_session(
    name, artifacts, frozen, root, limits, verified, timeout, *, batches, deadline_ns, launch=None
):
    binary, plan, projection, _, verify_launch, binding = artifacts
    _, manifest, requests, _, profile = frozen
    root.mkdir()
    began = perf_counter_ns()
    record = {
        "name": name,
        "session_id": uuid4().hex,
        "start_ns": began,
        "timestamp_ns": time_ns(),
        "status": "failed",
        "outputs": [],
        "checks": [],
        "native": [],
        "exit_statuses": [],
        "phases": {},
        "execution": {
            "mode": binding["mode"],
            "variant": binding["variant"],
            "batches": batches,
            "device_verified": False,
            "combined_verified": False,
            "configuration_in_scope": False,
            "adjustments": "not_applicable" if plan is None else [],
        },
    }
    checkpoint = None
    if deadline_ns is not None:

        def checkpoint():
            seconds_remaining(deadline_ns)

    try:
        if checkpoint is not None:
            checkpoint()
        if launch is None:
            launch = verify_launch(checkpoint)
            record["artifact_preflight_ns"] = perf_counter_ns() - began
            began = perf_counter_ns()
            record["start_ns"], record["timestamp_ns"] = began, time_ns()
        env, guard_launch = launch
        if plan is None:
            if batches != 1:
                raise ValueError("the historical program only supports cold batch sessions")
            phase = perf_counter_ns()
            sources, input_bytes = prepare_shards(
                requests,
                root,
                manifest["requests"]["rows"],
                profile["requests"],
                checkpoint=checkpoint,
            )
            record["phases"]["input_preparation_ns"] = perf_counter_ns() - phase
            if input_bytes >= limits["temp_bytes"]:
                raise ValueError("legacy input exceeds temporary budget")
            phase = perf_counter_ns()
            slices, peak, failure, codes = _legacy_compute(
                binary,
                sources,
                root,
                limits,
                timeout,
                deadline_ns=deadline_ns,
                guard_launch=guard_launch,
            )
            record["resources"] = peak
            record["exit_statuses"] = codes
            record["phases"]["processes_including_encoding_and_shard_writes_ns"] = (
                perf_counter_ns() - phase
            )
            if isinstance(failure, (OSError, ValueError)):
                raise failure
            if failure:
                raise ValueError(failure)
            output = root / "rows.jsonl"
            merge, sync = _merge(
                slices, output, limits["temp_bytes"], input_bytes, checkpoint=checkpoint
            )
            record["phases"].update(ordered_merge_and_write_ns=merge, sync_ns=sync)
            record["processes_spawned"] = len(codes)
            outputs = [output]
        else:
            command = [
                str(binary),
                binding["mode"],
                binding["variant"],
                str(root / "native"),
                str(batches),
                str(limits["temp_bytes"]),
                str(requests),
            ]
            if limits["memory_accounting"] != "sampled_process_tree_rss":
                command.extend(("--memory-bytes", str(limits["memory_bytes"])))
            for option, value in binding["options"].items():
                command.extend([f"--{option}"] if value is True else [f"--{option}", str(value)])
            phase = perf_counter_ns()
            guard_launch()
            code, timeout_hit, peak = _process(
                command, root / "process.log", limits, timeout, env=env, deadline_ns=deadline_ns
            )
            record["phases"]["native_process_wall_ns"] = perf_counter_ns() - phase
            record["resources"] = peak
            record["exit_statuses"] = [code]
            native = [root / "native" / str(index) for index in range(1, batches + 1)]
            for attempt in native:
                receipt = attempt / "complete/stats.json"
                if not receipt.is_file():
                    receipt = attempt / "failure.json"
                if receipt.is_file():
                    record["native"].append(load(receipt))
            if checkpoint is not None:
                checkpoint()
            if code != 0:
                raise ValueError("timeout" if timeout_hit else "process_exit")
            outputs = [attempt / "complete/rows.jsonl" for attempt in native]
            if len(record["native"]) != batches:
                raise ValueError("missing execution receipts")
            phase = perf_counter_ns()
            checks = [
                _native_evidence(
                    stats,
                    plan,
                    output.parent,
                    requests,
                    profile,
                    binding,
                    limits,
                    checkpoint=checkpoint,
                )
                for stats, output in zip(record["native"], outputs, strict=True)
            ]
            record["phases"]["execution_readback_ns"] = perf_counter_ns() - phase
            record["executed_request_digests"] = [check[0] for check in checks]
            rss_peak = max((stats.get("peak_rss_bytes") or 0) for stats in record["native"])
            memory_field = {
                "sampled_process_tree_rss": "peak_rss_bytes",
                "sampled_process_tree_private_commit": "peak_private_commit_bytes",
                "sampled_process_tree_address_space": "peak_address_space_bytes",
            }
            measured = max(
                (stats.get(memory_field[limits["memory_accounting"]]) or 0)
                for stats in record["native"]
            )
            peak["os_peak_rss_bytes"] = rss_peak
            peak["accounted_bytes"] = max(peak["accounted_bytes"], measured)
            record["execution"]["combined_verified"] = all(check[1] for check in checks)
            record["execution"]["device_verified"] = binding["mode"] == "require-device"
            record["execution"]["adjustments"] = [
                {
                    "cause": {
                        "process_growth": "implementation",
                        "external_pressure": "external",
                    }.get(change["reason"], "unknown"),
                    "native": change,
                }
                for stats in record["native"]
                for change in stats.get("adjustments", [])
            ]
        if (
            max(peak["rss_bytes"], peak.get("os_peak_rss_bytes", 0)) <= 0
            or peak["accounted_bytes"] > limits["memory_bytes"]
            or not peak["affinity_matches"]
            or peak["observation_error"]
        ):
            raise ValueError("process_tree_resource_observation")
        guard_launch()
        for output in outputs:
            record["outputs"].append(output.relative_to(root).as_posix())
            check = verify_output(
                output,
                frozen,
                fingerprint(binding),
                verified,
                project_ids=projection,
                checkpoint=checkpoint,
            )
            record["checks"].append(check)
        if checkpoint is not None:
            checkpoint()
        record["status"] = "reconciled"
        record["execution"]["configuration_in_scope"] = True
    except (OSError, ValueError, KeyError, psutil.Error) as problem:
        record["failure"] = problem.detail if isinstance(problem, Difference) else str(problem)
    record["wall_ns"] = perf_counter_ns() - began
    record["end_ns"] = began + record["wall_ns"]
    return record


def _summary(records):
    result = {}
    for row in records:
        result.setdefault(row["name"], []).append(row)
    for name, rows in result.items():
        passing = [row["wall_ns"] for row in rows[1:] if row["status"] == "reconciled"]
        qualified = len(rows) == 6 and all(row["status"] == "reconciled" for row in rows)
        result[name] = {
            "first_ns": rows[0]["wall_ns"],
            "completed": len(rows),
            "reconciled": sum(row["status"] == "reconciled" for row in rows),
            "qualified_for_ranking": qualified,
            "later_median_ns": median(passing) if qualified else None,
            "later_range_ns": [min(passing), max(passing)] if qualified else None,
            "diagnostic_later_ns": passing,
            "peak_rss_bytes": max(
                max(
                    row.get("resources", {}).get(key, 0)
                    for key in ("rss_bytes", "os_peak_rss_bytes")
                )
                for row in rows
            ),
        }
    return result


def _thin(directory, record):
    """Retain the first complete artifact and all failed material; remove redundant owned payload only."""
    if record["status"] != "reconciled" or any(
        check["method"] != "verified_shard_digest" for check in record["checks"]
    ):
        return
    for name in record["outputs"]:
        output = directory / name
        output.unlink()
        spool = output.with_name("requests.bin")
        if spool.is_file():
            spool.unlink()
    if record["execution"]["mode"] == "legacy":
        for suffix in ("requests", "rows"):
            for index in range(LEGACY_PROCESSES):
                (directory / f"{index:02}.{suffix}").unlink()


def _limits(config, host, *, allow_unavailable=False):
    budget = memory_budget(memory_snapshot())
    available = budget["additional_bytes"]
    requested = config.get("memory_bytes")
    if requested is not None and (type(requested) is not int or requested <= 0):
        raise ValueError("explicit memory budget must be positive")
    if type(config["temp_bytes"]) is not int or config["temp_bytes"] <= 0:
        raise ValueError("temporary budget must be positive")
    ceiling = min(available, requested) if requested is not None else available
    if not allow_unavailable and (budget["reason"] != "admitted" or ceiling <= 0):
        raise ValueError("preflight could not freeze positive memory headroom")
    mode = config.get("memory_mode", "process")
    if mode == "cgroup":
        if sys.platform != "linux" or not str(host["cgroup_memory_max"]).isdigit():
            raise ValueError(
                "physical-memory mode requires a verified finite Linux cgroup memory.max"
                f" ({host.get('cgroup_observation_error') or 'no finite governing limit'})"
            )
        accounting = "sampled_process_tree_rss"
    elif mode == "process":
        accounting = (
            "sampled_process_tree_private_commit"
            if sys.platform == "win32"
            else "sampled_process_tree_address_space"
        )
    else:
        raise ValueError("unknown memory mode")
    limits = {
        "cpu_ids": config["cpu_ids"],
        "memory_bytes": ceiling,
        "temp_bytes": config["temp_bytes"],
        "memory_accounting": accounting,
        "requested_memory_bytes": requested,
        "cgroup_memory_max": int(host["cgroup_memory_max"]) if mode == "cgroup" else None,
    }
    return budget, limits


def run(recipe_path, root, *, pilot=False, thin=False, resident_batches=0):
    if psutil is None:
        raise RuntimeError(
            "execution measurements require psutil from the existing native dependency group"
        )
    recipe_path, root = recipe_path.resolve(), root.resolve()
    config = load(recipe_path)
    frozen = frozen_input(config, recipe_path.parent)
    artifacts = {
        name: _artifacts(arm, recipe_path.parent, frozen[1]) for name, arm in config["arms"].items()
    }
    allowed, affinity = _affinity()
    requested = config["cpu_ids"]
    if sorted(set(requested)) != requested or not requested or not set(requested) <= set(allowed):
        raise ValueError("preflight CPU affinity does not admit the requested CPU set")
    host = environment(root.parent)
    budget, limits = _limits(config, host)
    if disk_usage(root.parent).free < limits["temp_bytes"]:
        raise ValueError("preflight temporary output capacity is insufficient")
    root.mkdir()
    config_record = {
        "schema": SCHEMA,
        "matrix_id": uuid4().hex,
        "environment": host,
        "limits": limits,
        "memory_preflight": budget,
        "input": frozen[-1],
        "contract": fingerprint(frozen[1]["contract"]),
        "workload": {"rows": frozen[1]["requests"]["rows"], "contract": frozen[1]["contract"]},
        "builds": {name: info[3] for name, info in artifacts.items()},
        "arms": {name: info[-1] for name, info in artifacts.items()},
        "arm_order": list(artifacts),
        "timeout_seconds": config["timeout"],
        "cache_state": config.get("cache_state"),
        "rounds": 1 if pilot or resident_batches else 6,
        "purpose": "resident_observation"
        if resident_batches
        else "pilot"
        if pilot
        else "development",
        "batches_per_session": resident_batches or 1,
        "resident_exclusions": [name for name, values in artifacts.items() if values[1] is None]
        if resident_batches
        else [],
    }
    probe_options = {}
    if limits.get("memory_accounting") == "sampled_process_tree_rss":
        probe_options["cgroup_details"] = True
        config_record["cgroup_observation"] = "scoped"
    write_rows(root / "configuration.json", (config_record,))
    context = fingerprint(config_record)
    bindings = {name: fingerprint(info[-1]) for name, info in artifacts.items()}
    names, records, verified = config_record["arm_order"], [], {}
    try:
        affinity(requested)
        for round_number in range(1, config_record["rounds"] + 1):
            order = names if round_number % 2 else reversed(names)
            for name in order:
                if resident_batches and artifacts[name][1] is None:
                    continue
                if disk_usage(root).free < limits["temp_bytes"] * (resident_batches or 1):
                    raise ValueError("temporary capacity changed before another arm could start")
                directory = root / f"{round_number:02}-{name}"
                if file_sha(frozen[2]) != frozen[-1]["requests"]:
                    raise ValueError("pre-session request digest differs from the frozen input")
                before = _probe(**probe_options)
                result = run_session(
                    name,
                    artifacts[name],
                    frozen,
                    directory,
                    limits,
                    verified,
                    config["timeout"],
                    batches=resident_batches or 1,
                )
                result.update(
                    round=round_number,
                    binding=bindings[name],
                    context=context,
                    observation={
                        "before": before,
                        "after": _probe(**probe_options),
                        "cache_state": config.get("cache_state"),
                    },
                )
                with (root / "rounds.jsonl").open("ab") as stream:
                    stream.write(json_line(result))
                records.append(result)
                if thin:
                    _thin(directory, result)
    finally:
        affinity(allowed)
        write_rows(root / "summary.json", (_summary(records),))
    return _summary(records)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("recipe", type=Path)
    parser.add_argument("output", type=Path)
    stage = parser.add_mutually_exclusive_group()
    stage.add_argument("--pilot", action="store_true")
    stage.add_argument("--resident-batches", type=int, default=0)
    parser.add_argument("--thin-verified-repeats", action="store_true")
    args = parser.parse_args()
    if args.resident_batches and args.resident_batches < 2:
        parser.error("--resident-batches requires at least two batches per process")
    result = run(
        args.recipe,
        args.output,
        pilot=args.pilot,
        thin=args.thin_verified_repeats,
        resident_batches=args.resident_batches,
    )
    print(json_line(result).decode(), end="")
    if any(row["reconciled"] != row["completed"] for row in result.values()):
        parser.exit(1)


if __name__ == "__main__":
    main()
