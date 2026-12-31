"""Paired public selector layout ablation with full, independently checked result rows."""

import argparse
import json
import math
import os
from pathlib import Path
from random import Random
from resource import RUSAGE_SELF, getrusage
from statistics import median
import subprocess
import sys
from time import perf_counter_ns

from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid
from tools.research.issue153.protocol import compare_selector, file_sha, read_rows, write_rows
from tools.research.issue157.fixtures import PROJECTION, TERMS, fixture

ARMS = ("original", "sorted", "bounded", "sorted-bounded", "policy", "combined", "cpu")
SYNTHETIC_POLICIES = TERMS * 4 + (12, 13, 240)
SYNTHETIC_SCENARIOS = 35
RSS_BUDGET_BYTES = 2**30


def reference(selector, lower, terms, loan):
    policy, scenario = (selector - lower) % len(terms), (selector - lower) // len(terms)
    term = terms[policy]
    end = term + 2 * scenario if term > 0 else term
    horizon = max(0, min(PROJECTION, term))
    terminal_fee = 1 <= end <= PROJECTION
    if loan:
        balances = [6000 - 20 * month for month in range(1, horizon + 1)]
        return [policy + 1, scenario + 1, sum(balances),
                sum(20 + balance / 100 for balance in balances) + 3 * terminal_fee,
                3 * terminal_fee, balances[-1] if horizon == PROJECTION else 0]
    flows = [[(month, 10) for month in range(1, horizon + 1)],
             [(end, 70)] if terminal_fee else [],
             [(month, 2) for month in range(1, max(0, min(PROJECTION, end)) + 1)],
             [(term, 3)] if 1 <= term <= PROJECTION else []]
    annual = [0] * (PROJECTION // 12)
    present = []
    for i, amounts in enumerate(flows):
        present.append(math.fsum(amount / 1.01**month for month, amount in amounts))
        for month, amount in amounts:
            annual[(month - 1) // 12] += amount if i == 0 else -amount
    return [policy + 1, scenario + 1, *annual, *present, present[0] - math.fsum(present[1:])]


def _prepare(root, loan):
    start = perf_counter_ns()
    root.mkdir()
    source = root / "source.xlsx"
    args, declaration = fixture(source, loan=loan, terms=SYNTHETIC_POLICIES, scenarios=SYNTHETIC_SCENARIOS)
    proof = prepare_selector_evidence(source, *args, declaration)
    write_selector_hybrid(source, root / "bundle", *args, evidence=proof, device_layouts=True)
    export_ns = perf_counter_ns() - start
    plan = json.loads((root / "bundle/plan.json").read_bytes())
    if not plan["device_layouts"]["groups"]:
        raise ValueError("public fixture has no proved CUDA group periods")
    lower, upper = args[-2:]
    grid = list(range(lower, upper + 1))
    Random(159).shuffle(grid)
    cap = min(plan["tile"], 1 << (len(grid) - 1).bit_length())
    long_rows = [n for n in grid if SYNTHETIC_POLICIES[(n - lower) % len(SYNTHETIC_POLICIES)] >= PROJECTION]
    zero = [n for n in grid if SYNTHETIC_POLICIES[(n - lower) % len(SYNTHETIC_POLICIES)] <= 0]
    profiles = {"mixed": grid + (grid * 2)[:cap - len(grid) + 3],
                "equal": long_rows[:cap], "small": [upper, lower, upper],
                "sparse": grid[::17] + grid[::97], "zero": zero[:cap]}
    receipts = {}
    for name, order in profiles.items():
        folder = root / name
        folder.mkdir()
        requests, expected = folder / "requests.jsonl", folder / "reference.jsonl"
        write_rows(requests, order)
        write_rows(expected, (reference(n, lower, SYNTHETIC_POLICIES, loan) for n in order))
        receipts[name] = {"requests_sha256": file_sha(requests), "reference_sha256": file_sha(expected),
                          "requests": len(order)}
    return {"export_ns": export_ns, "source_sha256": file_sha(source), "plan_sha256": file_sha(root / "bundle/plan.json"),
            "coordinate_evidence_sha256": proof["sha256"], "artifact_files": plan["files"],
            "contract": {"columns": args[1], "id_columns": 2, "tolerance": 1e-6,
                         "lower": lower, "policies": len(SYNTHETIC_POLICIES), "scenarios": SYNTHETIC_SCENARIOS},
            "profiles": receipts}


def _attempt(runner, arm, order, target):
    from batch import model, write_rows as write_results

    start = perf_counter_ns()
    if arm == "cpu":
        with model.batch(reuse=True, bounded=True) as scope:
            rows = scope.run(order)
            stats = {"device": "cpu", "device_targets": [], "bounded": scope.bounded, **scope.stats}
    else:
        with runner.batch(reuse=True, columns=False) as scope:
            rows = scope.run(order, "require-device", layout=arm)
            stats = runner.stats
    calculated = perf_counter_ns()
    with target.open("x", encoding="utf8") as output:
        digest = write_results(rows, output)
    finished = perf_counter_ns()
    return {"arm": arm, "api_ns": calculated - start, "ordered_output_ns": finished - start,
            "encode_write_close_ns": finished - calculated, "rss_peak_bytes": getrusage(RUSAGE_SELF).ru_maxrss * 1024,
            "output": str(target), "result_sha256": digest, "execution": stats}


def _worker(bundle, profile, schedule, scope):
    sys.path.insert(0, str(bundle))
    from batch import SelectorModel

    read = perf_counter_ns()
    order = list(read_rows(profile / "requests.jsonl"))
    request_parse_ns = perf_counter_ns() - read
    setup = perf_counter_ns()
    with SelectorModel() as model:
        open_ns = perf_counter_ns() - setup
        for number, arms in enumerate(schedule, 1):
            for arm in arms:
                target = profile / f"{scope}-{number}-{arm}.jsonl"
                receipt = _attempt(model, arm, order, target)
                print(json.dumps({**receipt, "round": number, "scope": scope, "bundle_open_ns": open_ns,
                                  "request_parse_ns": request_parse_ns}, allow_nan=False), flush=True)


def _launch(root, profile, schedule, scope):
    start = perf_counter_ns()
    process = subprocess.run(
        [sys.executable, "-B", "-m", "tools.research.issue159.ablation", "--worker", str(root / "bundle"),
         str(profile), json.dumps(schedule), scope],
        capture_output=True, text=True, timeout=300,
    )
    wall_ns = perf_counter_ns() - start
    if process.returncode:
        raise RuntimeError(f"{scope} {profile.name} failed after {wall_ns} ns\n{process.stdout}{process.stderr}")
    for line in process.stdout.splitlines():
        yield json.loads(line), wall_ns


def _check(receipt, profile, info, contract, expected_useful):
    arm = receipt["arm"]
    stats = receipt["execution"]
    if receipt["rss_peak_bytes"] > RSS_BUDGET_BYTES:
        raise ValueError(f"{arm} exceeds the 1 GiB RSS budget")
    if arm == "cpu":
        if stats["device"] != "cpu" or stats["device_targets"] or not stats["bounded"]:
            raise ValueError("fixed CPU did not use the verified bounded CPU path")
    else:
        if (stats["device"] != "cuda" or not stats["device_targets"] or stats["device_rows"] != info["requests"]
                or not stats["kernel_count"] == stats["synchronized_round_trips"] > 0
                or stats["device_to_host_calls"] != stats["synchronized_round_trips"]
                or stats["writeback_rows"] != info["requests"]
                or not stats.get("cuda_event_ns", 0) > 0
                or stats["processed_group_periods"] + stats["omitted_group_periods"] != stats["full_group_periods"]):
            raise ValueError(f"{arm} lacks a valid device contribution")
        useful = stats["useful_group_periods"]
        if expected_useful is not None and useful != expected_useful:
            raise ValueError(f"{arm} used a different effective workload")
        expected_useful = useful
    started = perf_counter_ns()
    requests, expected, output = profile / "requests.jsonl", profile / "reference.jsonl", Path(receipt["output"])
    if file_sha(requests) != info["requests_sha256"] or file_sha(expected) != info["reference_sha256"]:
        raise ValueError("bound requests or reference changed during the ablation")
    def ids(selector):
        scenario, policy = divmod(selector - contract["lower"], contract["policies"])
        return policy + 1, scenario + 1

    checked = compare_selector(read_rows(output), read_rows(expected), read_rows(requests),
                               contract, contract["columns"], project_ids=ids)
    receipt.update(reconciliation=checked, readback_and_check_ns=perf_counter_ns() - started,
                   output_sha256=file_sha(output), output_bytes=output.stat().st_size)
    return expected_useful


def _summary(receipts):
    result = {}
    for label, scope, measure in (("cold", "cold", "process_wall_ns"),
                                  ("resident_api", "resident", "api_ns"),
                                  ("resident_ordered_output", "resident", "ordered_output_ns")):
        for arm in ARMS:
            values = [record[measure] for record in receipts if record["scope"] == scope and record["arm"] == arm]
            result.setdefault(label, {})[arm] = {"first_ns": values[0], "later_ns": values[1:]}
            if len(values) > 1:
                result[label][arm].update(later_median_ns=median(values[1:]), later_min_ns=min(values[1:]),
                                          later_max_ns=max(values[1:]))
    return result


def run(output, rounds, cpu_id):
    os.sched_setaffinity(0, [cpu_id])
    output.mkdir()
    gpu = subprocess.check_output(
        ["nvidia-smi", "--query-gpu=name,uuid,driver_version,memory.total", "--format=csv,noheader"], text=True
    ).splitlines()
    records = {}
    with (output / "rounds.jsonl").open("x", encoding="utf8") as log:
        for name, loan in (("cash-flow", False), ("loan", True)):
            root = output / name
            manifest = records[name] = _prepare(root, loan)
            (root / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf8")
            for profile_name, info in manifest["profiles"].items():
                profile = root / profile_name
                scored = profile_name == "mixed"
                schedule = [ARMS if i % 2 == 0 else ARMS[::-1] for i in range(rounds if scored else 1)]
                useful, receipts = None, []
                if scored:
                    for number, arms in enumerate(schedule, 1):
                        for arm in arms:
                            for row, wall in _launch(root, profile, [[arm]], f"cold-{number}"):
                                row.update(round=number, scope="cold", process_wall_ns=wall)
                                useful = _check(row, profile, info, manifest["contract"], useful)
                                row.update(structure=name, profile=profile_name)
                                log.write(json.dumps(row, allow_nan=False) + "\n")
                                log.flush()
                                receipts.append(row)
                for row, wall in _launch(root, profile, schedule, "resident"):
                    row["resident_process_wall_ns"] = wall
                    useful = _check(row, profile, info, manifest["contract"], useful)
                    row.update(structure=name, profile=profile_name)
                    log.write(json.dumps(row, allow_nan=False) + "\n")
                    log.flush()
                    receipts.append(row)
                if scored:
                    manifest["ablation"] = _summary(receipts)
    (output / "summary.json").write_text(json.dumps(
        {"cpu_affinity": [cpu_id], "gpu": gpu, "host_rss_budget_bytes": RSS_BUDGET_BYTES,
         "rounds": rounds, "fixtures": records}, indent=2, allow_nan=False) + "\n", encoding="utf8")


def main():
    if sys.argv[1:2] == ["--worker"]:
        bundle, profile, schedule, scope = sys.argv[2:]
        _worker(Path(bundle), Path(profile), json.loads(schedule), scope)
        return
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--rounds", type=int, default=6)
    parser.add_argument("--cpu-id", type=int, default=min(os.sched_getaffinity(0)))
    args = parser.parse_args()
    if args.rounds < 1:
        parser.error("rounds must be positive")
    run(args.output.resolve(), args.rounds, args.cpu_id)


if __name__ == "__main__":
    main()
