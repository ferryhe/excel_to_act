"""Paired single-input replay. Only the validated aggregate may leave the private run directory."""

from collections import Counter
import hashlib
import json
import os
from pathlib import Path
import re
from statistics import median
import sys


HERE = Path(__file__).resolve().parent
MODES = ("cpu", "auto")
# Ordered target/reference file hashes verified against both archived #132 backend runs.
FROZEN = "64fba12efbe2d6bc7cd1e72ff3f3824c1aa5008e3b2534888583805ea8436d75"
IDENTITY = ("id", "input_sha256", "targets", "checked")
RUN = """
import json, sys
from pathlib import Path
from time import perf_counter_ns
sys.path.insert(0, "generated/bundle")
from hybrid import HybridModel
with HybridModel() as runner:
    for i in range(6):
        start = perf_counter_ns()
        result = runner.run_model(sys.argv[1])
        elapsed = perf_counter_ns() - start
        evidence = result["hybrid"]
        evidence["device_imported"] = "cuda.bindings.driver" in sys.modules
        Path(f"{sys.argv[1]}-{i}.json").write_text(json.dumps(
            [elapsed, evidence, result["targets"]], allow_nan=False))
        del result
"""


def _json(path):
    return json.loads(path.read_bytes())


def _digest(data):
    return hashlib.sha256(data).hexdigest()


def _assets(rows):
    return _digest(json.dumps([[r["target_file_sha256"], r["reference_file_sha256"]] for r in rows]).encode())


def _package(bundle):
    return _digest(json.dumps({p.name: _digest(p.read_bytes()) for p in sorted(bundle.iterdir())}).encode())


def _generate(source):
    from excel_parity_support import generate_standalone, read_source, source_programs, standalone_plan

    targets = _json(Path("targets.json"))
    _, trace = read_source(source, targets, complete_arrays=True)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    generate_standalone(source, standalone_plan(trace, raw), trace, source_programs(trace),
                        raw, targets, "base", Path.cwd(), hybrid=True)


def _allocation(bundle):
    groups = _json(bundle / "hybrid_plan.json")["groups"]
    candidates = []
    for i, group in enumerate(groups):
        if group["device"] == "cuda":
            item = {key: group[key] for key in (
                "members", "lanes", "operations", "input_bytes", "output_bytes",
                "estimated_cpu_ns", "estimated_cuda_ns", "cached", "shared_members")}
            links = [group["direct"], group["downstream"]]
            candidates.append(dict(item, id=i, direct_targets=len(links[0]), downstream_targets=len(links[1]),
                                   target_ordinals_sha256=_digest(json.dumps(links).encode())))
    return dict(groups=len(groups), members=sum(g["members"] for g in groups),
                reasons=dict(Counter(g["reason"] for g in groups)), candidates=candidates,
                max_cpu_lanes=max((g.get("lanes", 0) for g in groups if g["device"] == "cpu"), default=0))


def _placement(status, rounds):
    if status != "pass":
        return "failed"
    used = sum(bool(r["direct_targets"] or r["downstream_targets"]) for r in rounds)
    return "cpu_only" if not used else "cuda" if used == 6 else "mixed"


def _measure(work, mode, row, targets, expected):
    from replay import matches, timed

    run = timed([sys.executable, "-I", "-B", "-c", RUN, mode], work, mode)
    result = dict(process_ms=run["ms"], runtime_peak_mib=run["peak_mib"])
    if "status" in run:
        return dict(result, status="execution_failed", placement="failed", correct=0)
    candidates = {g["id"] for g in row["allocation"]["candidates"]}
    correct, rounds = set(targets), []
    for i in range(6):
        elapsed, stats, output = _json(work / f"{mode}-{i}.json")
        if stats.pop("mode") != mode or set(targets) != output.keys():
            raise ValueError("generated model returned a different mode or target set")
        matched = {t for t in targets if t in expected and matches(expected[t], output[t])}
        correct.intersection_update(matched)
        groups = stats.pop("groups")
        observed = [g for g in groups if g["id"] in candidates]
        rounds.append(dict(stats, ns=elapsed, correct=len(matched), candidates=observed,
                           cpu_groups=sum(g["device"] == "cpu" for g in groups)))
    status = ("execution_difference" if len(correct) != row["checked"] else
              "missing_reference" if len(targets) != len(correct) else "pass")
    return dict(result, status=status, correct=len(correct), placement=_placement(status, rounds),
                first_ms=rounds[0]["ns"] / 1e6, repeat_ms=median(r["ns"] for r in rounds[1:]) / 1e6,
                reserved_peak_bytes=max(r["reserved_peak_bytes"] for r in rounds), rounds=rounds)


def _sample(work, book, frozen, private):
    from replay import prepare, timed

    work.mkdir()
    index = frozen["id"]
    source, digest, targets, expected = prepare(work, index, book)
    row = dict(id=index, input_sha256=digest, targets=len(targets), checked=book["checked"],
               target_file_sha256=_digest((private / "targets.json").read_bytes()),
               reference_file_sha256=_digest((private / "base.json").read_bytes()))
    convert = timed([sys.executable, __file__, "generate", source.name], work, "generate")
    row.update(conversion_ms=convert["ms"], conversion_peak_mib=convert["peak_mib"])
    source.unlink()
    if "status" in convert:
        for mode in MODES:
            row[mode] = dict(status="conversion_failed", placement="failed", correct=0)
        return row
    bundle = work / "generated/bundle"
    if list(work.rglob("*.xls*")):
        raise ValueError("source workbook still available")
    row.update(package_sha256=_package(bundle), package_bytes=sum(p.stat().st_size for p in bundle.iterdir()),
               allocation=_allocation(bundle))
    for mode in MODES:
        row[mode] = _measure(work, mode, row, targets, expected)
        if _package(bundle) != row["package_sha256"]:
            raise ValueError("generated package changed during the paired run")
    return row


def _coverage(rows):
    return {mode: dict(correct=sum(row[mode]["correct"] for row in rows),
                       placement=dict(Counter(row[mode]["placement"] for row in rows))) for mode in MODES}


def _require(ok, detail):
    if not ok:
        raise ValueError(detail)


def _validate_round(row, mode, sample, allocated):
    allocation = row["allocation"]
    candidates = allocation["candidates"]
    _require(0 <= sample["correct"] <= row["checked"] and sample["ns"] > 0 and
             all(type(value) is int and value >= 0 for key, value in sample.items() if key.endswith("_ns")) and
             len(candidates) == len(sample["candidates"]), "invalid round coverage")
    launches = uploads = upload_calls = downloads = direct = used = 0
    minimum_linked = maximum_downstream = 0
    for expected, actual in zip(candidates, sample["candidates"], strict=True):
        _require(expected["id"] == actual["id"] and expected["members"] == actual["members"]
                 and actual["device"] in ("cpu", "cuda"), "wrong executed group")
        if "lanes" in actual:
            launches += 1
            downloads += expected["output_bytes"]
            size = expected["input_bytes"]
            if actual["id"] in allocated:
                size -= 8 * expected["cached"]
            allocated[actual["id"]] = expected["input_bytes"] + expected["output_bytes"]
            uploads += size
            upload_calls += int(size > 0)
            _require(mode == "auto" and actual["lanes"] == expected["lanes"] > 0 and
                     actual["operations"] == expected["operations"] > 0 and
                     (actual["device"] == "cuda" or actual["reason"] == "nonfinite_result"),
                     "wrong parallel workload")
        if actual["device"] == "cuda":
            used += 1
            direct += actual["direct_targets"]
            # Different groups may share downstream targets or feed another group's direct targets.
            minimum_linked = max(minimum_linked, actual["direct_targets"] + actual["downstream_targets"])
            maximum_downstream += actual["downstream_targets"]
            _require("lanes" in actual and actual["direct_targets"] == expected["direct_targets"]
                     and actual["downstream_targets"] == expected["downstream_targets"], "unproven target links")
    _require(sample["cpu_groups"] + used == allocation["groups"] and
             sample["kernel_count"] == sample["device_to_host_calls"] ==
             sample["synchronized_round_trips"] == launches and
             sample["device_to_host_bytes"] == downloads and
             sample["host_to_device_bytes"] == uploads and sample["host_to_device_calls"] == upload_calls and
             sample["reserved_peak_bytes"] == sum(allocated.values()), "inconsistent device execution")
    downstream = sample["downstream_targets"]
    _require(sample["direct_targets"] == direct and 0 <= downstream <= maximum_downstream
             and minimum_linked <= direct + downstream <= row["targets"]
             and bool(used) == bool(direct or downstream), "wrong device contribution")
    if launches:
        _require(sample["device_imported"] and sample["kernel_sync_ns"] > 0 and sample["device_to_host_ns"] > 0,
                 "missing synchronized device timing")
    if mode == "cpu" or not candidates:
        _require(not sample["device_imported"] and not any(sample[key] for key in
                 ("initialization_ns", "compile_ns", "module_load_ns", "reserved_peak_bytes")),
                 "small or forced CPU work initialized CUDA")


def validate(data):
    previous = _json(HERE / "backend-comparison.json")
    rows = data["workbooks"]
    _require(data["schema_version"] == "issue143.v1" and data["scope"] == previous["scope"]
             and len(rows) == len(previous["workbooks"]) == 23 and _assets(rows) == FROZEN
             and len(data["environment"]["logical_cpu_affinity"]) == 1, "wrong frozen replay scope")
    for row, frozen in zip(rows, previous["workbooks"], strict=True):
        _require(all(row[key] == frozen[key] for key in IDENTITY) and
                 row["conversion_ms"] > 0 and row["conversion_peak_mib"] > 0, "wrong frozen workbook")
        if "allocation" in row:
            plan = row["allocation"]
            _require(re.fullmatch("[0-9a-f]{64}", row["package_sha256"]) and row["package_bytes"] > 0
                     and sum(plan["reasons"].values()) == plan["groups"]
                     and plan["reasons"].get("parallel_numeric", 0) == len(plan["candidates"]),
                     "invalid package or allocation")
            for candidate in plan["candidates"]:
                _require(0 <= candidate["id"] < plan["groups"] and candidate["lanes"] >= 512
                         and candidate["estimated_cpu_ns"] > candidate["estimated_cuda_ns"] > 0
                         and 0 <= 8 * candidate["cached"] <= candidate["input_bytes"]
                         and 8 * candidate["members"] == candidate["output_bytes"]
                         and re.fullmatch("[0-9a-f]{64}", candidate["target_ordinals_sha256"]),
                         "invalid candidate evidence")
        for mode in MODES:
            result = row[mode]
            status = result["status"]
            _require(status in ("conversion_failed", "execution_failed", "execution_difference",
                                "missing_reference", "pass") and
                     all(status == "pass" or frozen[old]["status"] != "pass" for old in ("python", "rust"))
                     and result["placement"] == _placement(status, result.get("rounds", ())),
                     "lost workbook coverage or wrong placement")
            if status in ("conversion_failed", "execution_failed"):
                _require(result["correct"] == 0 and "rounds" not in result and
                         (status == "conversion_failed") == ("allocation" not in row), "invalid failure")
                continue
            rounds = result["rounds"]
            _require(len(rounds) == 6 and result["first_ms"] == rounds[0]["ns"] / 1e6 and
                     result["repeat_ms"] == median(r["ns"] for r in rounds[1:]) / 1e6 and
                     result["reserved_peak_bytes"] == max(r["reserved_peak_bytes"] for r in rounds)
                     and result["runtime_peak_mib"] > 0 and result["process_ms"] > 0, "invalid timing")
            _require(0 <= result["correct"] <= min(r["correct"] for r in rounds) and
                     (status == "pass") == (result["correct"] == row["targets"]) and
                     (status == "missing_reference") == (result["correct"] == row["checked"] < row["targets"]),
                     "invalid result counts")
            allocated = {}
            for sample in rounds:
                _validate_round(row, mode, sample, allocated)
            if allocated:
                _require(all(sum(r[key] for r in rounds) > 0 for key in
                             ("initialization_ns", "compile_ns", "module_load_ns")), "missing CUDA setup")
    _require(data["coverage"] == _coverage(rows) and any(r["auto"]["placement"] == "cuda" for r in rows),
             "missing six-round device evidence")


def replay(out):
    from importlib.metadata import version
    import platform
    import subprocess

    _require(__debug__ and len(os.sched_getaffinity(0)) == 1, "enable assertions and pin one logical CPU")
    out.mkdir()
    previous = _json(HERE / "backend-comparison.json")
    data = Path(os.environ["ISSUE121_DATA"])
    books = _json(data / "original.json")["samples"]
    rows = []
    for frozen in previous["workbooks"]:
        index = frozen["id"]
        row = _sample(out / f"{index:02}", books[index - 1], frozen, data / "data" / str(index))
        rows.append(row)
        print(index, row["auto"]["placement"], row["auto"]["correct"], row["targets"], flush=True)
    environment = dict(python=platform.python_version(), system=platform.platform(),
                       logical_cpu_affinity=sorted(os.sched_getaffinity(0)), cuda_bindings=version("cuda-bindings"),
                       nvrtc=version("nvidia-cuda-nvrtc"), device=subprocess.check_output(
                           ["nvidia-smi", "--query-gpu=name,driver_version,compute_cap", "--format=csv,noheader",
                            "-i", "0"], text=True).strip())
    summary = dict(schema_version="issue143.v1", environment=environment, scope=previous["scope"],
                   memory_scope="CUDA buffers including cached inputs, no pool, excluding context and modules",
                   workbooks=rows, coverage=_coverage(rows))
    validate(summary)
    (out / "summary.json").write_text(json.dumps(summary, indent=2, allow_nan=False) + "\n")


if __name__ == "__main__":
    action, path = sys.argv[1:]
    if action == "generate":
        _generate(Path(path))
    elif action == "run":
        replay(Path(path).resolve())
    elif action == "validate":
        validate(_json(Path(path)))
    else:
        raise SystemExit("expected generate, run or validate")
