"""Generate and repeat ordered selector trials outside the approval workflow."""

import argparse
from array import array
from contextlib import closing
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import subprocess
from time import perf_counter_ns

from excel_to_act.steps.step4.execution_plan import constraint_digest
from excel_to_act.steps.step4.ordered_output import _publication_locks, _staging_file, _sync
from excel_to_act.steps.step4.period_bounds import SEGMENT_SCHEMA
from excel_to_act.steps.step4.selector_evidence import _address, _proof_limit, _proof_phase
from tools.research.issue153.fixtures import B_COLUMNS, B_INPUT, B_TARGETS
from tools.research.issue153.protocol import Difference, _finite, compare_selector, file_sha, json_line, read_rows
from tools.research.issue165.generate import generate


def read_json(path):
    return json.loads(path.read_bytes())


def _read_build_evidence(path, memory_bytes):
    with path.open("rb") as stream:
        size = os.fstat(stream.fileno()).st_size
        # Source bytes and decoded text can coexist with the parsed lists and boxed coordinates.
        _proof_phase("evidence file decoding", memory_bytes, None, prediction=16 * size, buffers=6 * size + 1)
        with _proof_limit(memory_bytes):
            data = stream.read(size + 1)
            if len(data) != size:
                raise ValueError("selector evidence file changed while reading")
            return json.loads(data)


def checked_plan(bundle):
    plan = read_json(bundle / "plan.json")
    if plan["files"].get("binding.json") != plan["mapping_sha256"]:
        raise ValueError("selector binding digest does not match the generated plan")
    for name, digest in plan["files"].items():
        if file_sha(bundle / name) != digest:
            raise ValueError(f"generated selector file differs from plan: {name}")
    if (segments := plan.get("period_segments")) is not None:
        proof = read_json(bundle / "period-segments.json")
        binding = (plan["execution_constraints"] or {}).get("binding")
        if (
            segments["schema_version"] != SEGMENT_SCHEMA
            or proof["schema_version"] != SEGMENT_SCHEMA
            or segments["sha256"] != plan["files"].get("period-segments.json")
            or segments["kernel_sha256"] != plan["files"].get("kernel-segments.cu")
            or proof["binding"] != binding
            or proof["ordered_sha256"] != plan["ordered_sha256"]
            or proof["mapping_sha256"] != plan["mapping_sha256"]
        ):
            raise ValueError("selector period segments do not match the verified plan or version")
    return plan


def compile_bundle(bundle, binary, rustc):
    bundle, binary = bundle.resolve(), binary.resolve()
    checked_plan(bundle)
    plan_sha = file_sha(bundle / "plan.json")
    receipt_path = binary.with_suffix(".build.json")
    if binary.exists() or receipt_path.exists():
        raise FileExistsError("use a fresh selector binary path")
    command = [rustc, "--edition=2021", "-Awarnings", "-O", str(bundle / "selector.rs"), "-o", str(binary)]
    version = subprocess.check_output([rustc, "--version"], text=True).strip()
    start = perf_counter_ns()
    subprocess.run(command, check=True)
    elapsed = perf_counter_ns() - start
    checked_plan(bundle)
    if plan_sha != file_sha(bundle / "plan.json"):
        raise ValueError("selector plan changed during compilation")
    receipt = {
        "rustc": version, "command": command, "build_ns": elapsed,
        "plan_sha256": plan_sha,
        "binary_sha256": file_sha(binary), "binary_bytes": binary.stat().st_size,
    }
    with receipt_path.open("xb") as stream:
        stream.write(json_line(receipt))
    return receipt


def _check_execution(stats, plan):
    planned = plan["device_targets"]
    if stats["failures"] != 0 or stats["fallbacks"] != 0 or stats["processes"] != 1:
        raise Difference(0, "execution", "one successful native process without fallback", stats)
    if stats["rows"] < 1 or stats["written_rows"] != stats["rows"]:
        raise Difference(0, "written rows", stats["rows"], stats["written_rows"])
    segments = stats["variant"] in ("segment-full", "segmented")
    if segments:
        _check_segment_work(stats, plan)
    if stats["actual"] == "cpu" and stats["requested"] in ("cpu", "auto"):
        for key in ("device_rows", "kernel_count", "synchronized_round_trips", "device_to_host_calls"):
            if stats[key] != 0:
                raise Difference(0, key, 0, stats[key])
        if stats["device_targets"] or stats["device"]:
            raise Difference(0, "CPU device evidence", [], stats["device_targets"])
    elif stats["actual"] == "hybrid" and stats["requested"] == "require-device":
        if not planned or not stats["device"] or stats["device_targets"] != planned:
            raise Difference(0, "device contribution", planned, stats["device_targets"])
        for key in ("device_rows", "writeback_rows"):
            if stats[key] != stats["rows"]:
                raise Difference(0, key, stats["rows"], stats[key])
        capacity = stats["capacity"]
        if not 1 <= capacity <= plan["tile"]:
            raise Difference(0, "device capacity", plan["tile"], capacity)
        launches = (stats["rows"] + capacity - 1) // capacity
        for key in ("shards", "kernel_count", "synchronized_round_trips",
                    "device_to_host_calls", "host_to_device_calls"):
            if stats[key] != launches:
                raise Difference(0, key, launches, stats[key])
        if stats["writeback_cells"] != stats["rows"] * len(planned):
            raise Difference(0, "device target cells", stats["rows"] * len(planned), stats["writeback_cells"])
        returned = launches * capacity * (len(planned) + 1 + 2 * segments) * 8
        if stats["device_to_host_bytes"] != returned:
            raise Difference(0, "device-to-host bytes", returned, stats["device_to_host_bytes"])
    else:
        raise Difference(0, "requested/actual mode", stats["requested"], stats["actual"])


def _check_segment_work(stats, plan):
    proof = plan.get("period_segments")
    if proof is None or stats["segment_sha256"] != proof["sha256"]:
        raise Difference(
            0, "period segment binding", (proof or {}).get("sha256"), stats["segment_sha256"]
        )
    if stats["variant"] not in plan["variants"][stats["requested"]]:
        raise Difference(
            0, "period segment variant", plan["variants"][stats["requested"]], stats["variant"]
        )
    device = stats["requested"] == "require-device"
    if device and stats["segment_kernel_sha256"] != proof["kernel_sha256"]:
        raise Difference(
            0, "period segment kernel", proof["kernel_sha256"], stats["segment_kernel_sha256"]
        )
    cut = stats["variant"] == "segmented"
    rows = stats["rows"]
    periods = stats["omitted_segment_periods"]
    instructions = stats["skipped_formula_instructions"]
    total_periods = rows * proof["group_periods_per_row"]
    total_instructions = rows * (plan["device_steps"] + plan["host_steps"])
    if (
        stats["segment_cut"] is not cut
        or type(periods) is not int
        or type(instructions) is not int
        or not 0 <= periods <= total_periods
        or not 2 * periods <= instructions <= rows * proof["skippable_slots_per_row"]
        or (not periods and instructions)
        or (not cut and periods)
        or stats["processed_segment_periods"] + periods != total_periods
        or stats["retained_formula_instructions"] + instructions != total_instructions
        or stats["device_dispatched_formula_instructions"]
        != (rows * plan["device_steps"] - instructions if device else 0)
    ):
        raise Difference(
            0, "period segment work", "matching ordered spans and work counters", stats
        )


_B_SELECTOR = _address(B_INPUT)
_B_TARGET_ORDER = tuple(map(_address, B_TARGETS))
_B_TARGET_SET = frozenset(_B_TARGET_ORDER)


def check_contract(contract, plan):
    tolerance = contract.get("tolerance")
    if not _finite(tolerance):
        raise Difference(0, "absolute tolerance", "finite nonnegative number", repr(tolerance))
    if tolerance < 0:
        raise Difference(0, "absolute tolerance", "finite nonnegative number", tolerance)
    bound_targets = tuple(map(_address, plan["targets"]))
    if _address(plan["selector"]) != _B_SELECTOR or set(bound_targets) != _B_TARGET_SET:
        return

    if bound_targets != _B_TARGET_ORDER:
        raise Difference(0, "B target order", list(B_TARGETS), plan["targets"])
    if tuple(map(_address, contract["targets"])) != _B_TARGET_ORDER:
        raise Difference(0, "B target order", list(B_TARGETS), contract["targets"])
    if contract["columns"] != list(B_COLUMNS):
        raise Difference(0, "B columns", list(B_COLUMNS), contract["columns"])
    if contract["id_columns"] != 2:
        raise Difference(0, "B identifier columns", 2, contract["id_columns"])
    if tolerance > 1e-6:
        raise Difference(0, "B absolute tolerance", "at most 1e-6", tolerance)


def _identifier_projection(contract, plan, identity_keys=None):
    targets, names = contract["targets"], contract["columns"]
    count = contract["id_columns"]
    normalized_targets = list(map(_address, targets))
    if normalized_targets != list(map(_address, plan["targets"])):
        raise Difference(0, "target order", targets, plan["targets"])
    if not isinstance(names, list) or len(names) != len(targets) or any(
            not isinstance(name, str) or not name for name in names):
        raise Difference(0, "columns", "one name per target in bound order", names)
    if type(count) is not int or not 0 <= count <= min(2, len(names)):
        raise Difference(0, "identifier columns", "zero, one or two leading targets", count)
    if count == 0:
        return lambda _: ()
    constraints = plan["execution_constraints"]
    if constraints is None:
        return None

    scope = constraints["scope"]
    by_target = {identity["position_output"]: (axis, None) for axis, identity in scope["identities"].items()}
    for axis, keys in (identity_keys or {}).items():
        by_target.setdefault(scope["identities"][axis]["identity_output"], (axis, keys))
    declared = normalized_targets[:count]
    if count == 1 and declared == [_address(plan["selector"])]:
        return None
    if any(target not in by_target for target in declared):
        raise Difference(0, "identifier target order", list(by_target), declared)
    identifiers = [by_target[target] for target in declared]
    mapping = scope["coordinate_map"]
    sizes = mapping["sizes"]
    for field, axis in (("policies", "P"), ("scenarios", "S")):
        if field in contract and contract[field] != sizes[axis]:
            raise Difference(0, field, sizes[axis], contract[field])
    lower, upper = scope["bounds"]

    def project(selector):
        if type(selector) is not int or not lower <= selector <= upper:
            raise ValueError("selector outside verified coordinate bounds")
        offset = selector - lower
        if "explicit" in mapping:
            _, p, s = mapping["explicit"][offset]
            digits = {"P": p, "S": s}
        else:
            minor = mapping["quotient_remainder"]
            major = "S" if minor == "P" else "P"
            quotient, remainder = divmod(offset, sizes[minor])
            digits = {minor: remainder + 1, major: quotient + 1}
        return tuple(digits[axis] if keys is None else keys[digits[axis] - 1]
                     for axis, keys in identifiers)

    return project


_SELECTOR_TEXT = re.compile(r"\+?[0-9]+")
# Match Rust str::trim and the native 64-byte input-line limit.
_SELECTOR_WHITESPACE = (
    " \t\n\r\v\f\u0085\u00a0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a"
    "\u2028\u2029\u202f\u205f\u3000"
)


def _read_selector(line):
    if 0 < len(line) <= 64:
        text = line.decode("utf-8", errors="replace").strip(_SELECTOR_WHITESPACE)
        if _SELECTOR_TEXT.fullmatch(text):
            return int(text)
    return None


def _check_requests(supplied, executed, stats):
    size = stats["rows"] * 8
    if stats.get("request_encoding") != "u64le" or stats["input_spool_bytes"] != size:
        raise Difference(0, "executed request encoding", {"u64le_bytes": size},
                         {"encoding": stats.get("request_encoding"), "bytes": stats["input_spool_bytes"]})
    source_hash, executed_hash = sha256(), sha256()
    with supplied.open("rb") as source, executed.open("rb") as raw:
        for position in range(1, stats["rows"] + 1):
            expected = raw.read(8)
            if len(expected) != 8:
                raise Difference(position, "executed selector bytes", 8, len(expected))
            selector = int.from_bytes(expected, "little")
            line = source.readline(65)
            actual = _read_selector(line)
            if selector != actual:
                raise Difference(position, "executed selector", selector, actual)
            source_hash.update(line)
            executed_hash.update(expected)
        if raw.read(1):
            raise Difference(0, "executed request bytes", size, "trailing data")
        if line := source.readline(65):
            raise Difference(stats["rows"] + 1, "executed selector", None, _read_selector(line))
    return source_hash.hexdigest(), executed_hash.hexdigest()


def _executed_order(path):
    with path.open("rb") as stream:
        while raw := stream.read(8):
            yield int.from_bytes(raw, "little")


def _save_reconciliation(path, report):
    with _staging_file(path, path.parent) as (stream, staged):
        stream.write(json_line(report))
        _sync(stream)
        stream.close()
        staged.replace(path)


def require_references(references):
    if not references:
        raise ValueError("at least one reference is required for ordered reconciliation")


def verify_attempt(bundle, attempt, requests, contract, references, *, frozen=None):
    """Check the native attempt and preserve each distinct set of verification evidence."""
    require_references(references)
    plan = checked_plan(bundle)
    receipt = attempt / "reconciliation.json"
    with _publication_locks(receipt):
        return _reconcile(bundle, plan, attempt, receipt, requests, contract, references, frozen)


def _reconcile(bundle, plan, attempt, receipt, requests, contract, references, frozen):
    complete, quarantine = attempt / "complete", attempt / "quarantine"
    previous = read_json(receipt) if receipt.exists() else None
    later_failure = attempt / "reconciliation_failure.json"
    first_failed = previous is not None and previous.get("status") == "reconciliation_failed"
    if quarantine.exists() or later_failure.is_file() or first_failed:
        if complete.is_dir() and not quarantine.exists():
            complete.rename(quarantine)
        raise Difference(0, "execution state", "complete", "quarantined")
    if not complete.is_dir():
        raise Difference(0, "execution state", "complete", "missing")

    executed = complete / "requests.bin"
    output = complete / "rows.jsonl"
    stats, checks, identity = {}, {}, {}
    try:
        raw_stats = (complete / "stats.json").read_bytes()
        stats = json.loads(raw_stats)
        _check_execution(stats, plan)
        check_contract(contract, plan)
        binding = read_json(bundle / "binding.json")
        project_ids = _identifier_projection(contract, plan, binding.get("identity_keys"))
        for key in ("source_sha256", "ordered_sha256", "mapping_sha256", "kernel_sha256"):
            if stats[key] != plan[key]:
                raise Difference(0, key, plan[key], stats[key])
        if output.stat().st_size != stats["output_bytes"]:
            raise Difference(0, "ordered output bytes", stats["output_bytes"], output.stat().st_size)

        request_sha, executed_sha = _check_requests(requests, executed, stats)
        reference_hashes = {name: file_sha(path) for name, path in references.items()}
        if frozen is not None:
            if request_sha != frozen[requests]:
                raise Difference(0, "frozen requests", frozen[requests], request_sha)
            for name, path in references.items():
                if reference_hashes[name] != frozen[path]:
                    raise Difference(0, f"frozen reference {name}", frozen[path], reference_hashes[name])
        started = perf_counter_ns()
        identity = {
            "contract_sha256": constraint_digest(contract),
            "execution_receipt_sha256": sha256(raw_stats).hexdigest(),
            "executed_requests_sha256": executed_sha,
            "file_sha256": file_sha(output),
            "reference_hashes": reference_hashes,
        }
        initial_readback_ns = perf_counter_ns() - started
        if previous is not None:
            for key in ("execution_receipt_sha256", "executed_requests_sha256"):
                if previous[key] != identity[key]:
                    raise Difference(0, key, previous[key], identity[key])
        receipt_id = constraint_digest(identity)
        supplement = attempt / "reconciliations" / f"{receipt_id}.json"
        if previous is not None and previous.get("reconciliation_id") == receipt_id:
            return previous
        if supplement.is_file():
            return read_json(supplement)

        for name, ref in references.items():
            started = perf_counter_ns()
            digest = sha256()
            # Close the active readers before quarantining on a bind-mounted Windows volume.
            with (closing(read_rows(output)) as actual, closing(read_rows(ref, digest=digest)) as expected,
                  closing(_executed_order(executed)) as order):
                check = compare_selector(actual, expected, order, contract, contract["columns"],
                                         project_ids=project_ids)
            observed = digest.hexdigest()
            if observed != reference_hashes[name]:
                raise Difference(0, f"reference consumed during {name}", reference_hashes[name], observed)
            current = file_sha(ref)
            if current != observed:
                raise Difference(0, f"reference changed during {name}", observed, current)
            checks[name] = {**check, "reference_sha256": observed, "check_ns": perf_counter_ns() - started}
        started = perf_counter_ns()
        values = sha256()
        for row in read_rows(output):
            values.update(array("d", row))
        output_sha = values.hexdigest()
        for path, expected in ((output, identity["file_sha256"]), (executed, executed_sha)):
            observed = file_sha(path)
            if observed != expected:
                raise Difference(0, f"{path.name} changed during reconciliation", expected, observed)
        if previous is not None and previous["output_sha256"] != output_sha:
            raise Difference(0, "executed output values changed", previous["output_sha256"], output_sha)
        result = {
            **identity, "reconciliation_id": receipt_id, "execution": stats, "checks": checks,
            "request_sha256": request_sha, "output_sha256": output_sha,
            "readback_and_digest_ns": initial_readback_ns + perf_counter_ns() - started,
        }
    except (OSError, ValueError, KeyError, TypeError) as problem:
        error = (problem if isinstance(problem, Difference) else
                 Difference(0, "reconciliation evidence", "readable bound attempt", str(problem)))
        report = {**identity, "status": "reconciliation_failed", "first_difference": error.detail,
                  "checks_before_failure": checks, "execution": stats}
        failure = receipt if previous is None else later_failure
        try:
            _save_reconciliation(failure, report)
        finally:
            complete.rename(quarantine)
        if error is problem:
            raise
        raise error from problem

    destination = receipt if previous is None else supplement
    destination.parent.mkdir(exist_ok=True)
    _save_reconciliation(destination, result)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="action", required=True)
    build = sub.add_parser("build")
    build.add_argument("source", type=Path)
    build.add_argument("bundle", type=Path)
    build.add_argument("--selector", required=True)
    build.add_argument("--target", action="append", required=True)
    build.add_argument("--lower", type=int, required=True)
    build.add_argument("--upper", type=int, required=True)
    build.add_argument("--evidence", type=Path)
    build.add_argument("--memory-bytes", type=int)
    build.add_argument("--period-segments", action="store_true")
    compile_step = sub.add_parser("compile")
    compile_step.add_argument("bundle", type=Path)
    compile_step.add_argument("binary", type=Path)
    compile_step.add_argument("--rustc", default="rustc")
    verify = sub.add_parser("verify")
    verify.add_argument("bundle", type=Path)
    verify.add_argument("attempt", type=Path)
    verify.add_argument("requests", type=Path)
    verify.add_argument("contract", type=Path)
    verify.add_argument("--independent", type=Path, required=True)
    verify.add_argument("--excel", type=Path)
    pair = sub.add_parser("pair")
    pair.add_argument("bundle", type=Path)
    pair.add_argument("binary", type=Path)
    pair.add_argument("output", type=Path)
    pair.add_argument("requests", type=Path)
    pair.add_argument("contract", type=Path)
    pair.add_argument("--independent", type=Path, required=True)
    pair.add_argument("--excel", type=Path)
    pair.add_argument("--cpu-id", type=int, required=True, action="append")
    pair.add_argument("--memory-bytes", type=int)
    pair.add_argument("--temp-bytes", type=int, required=True)
    pair.add_argument("--rounds", type=int, default=6)
    pair.add_argument("--resident-rounds", type=int, default=6)
    pair.add_argument("--resident-sessions", type=int, default=1)
    pair.add_argument("--candidate-mode", choices=["cpu", "require-device"], default="require-device")
    pair.add_argument("--baseline-variant", default="full")
    pair.add_argument("--candidate-variant", default="full")
    args = parser.parse_args()
    if args.action == "build":
        evidence = _read_build_evidence(args.evidence, args.memory_bytes) if args.evidence else None
        plan = generate(
            args.source,
            args.bundle,
            args.selector,
            args.target,
            args.lower,
            args.upper,
            evidence=evidence,
            memory_bytes=args.memory_bytes,
            period_segments=args.period_segments,
        )
        print(json.dumps(plan["variants"]))
    elif args.action == "compile":
        print(json.dumps(compile_bundle(args.bundle, args.binary, args.rustc)))
    else:
        references = {"independent": args.independent}
        if args.excel:
            references["native_excel"] = args.excel
        contract = read_json(args.contract)
        if args.action == "verify":
            print(json.dumps(verify_attempt(args.bundle, args.attempt, args.requests, contract, references)))
        else:
            from tools.research.issue165.measure import run_pairs

            report = run_pairs(
                args.bundle, args.binary, args.output, args.requests, contract, references,
                cpu_ids=args.cpu_id, memory_bytes=args.memory_bytes, temp_bytes=args.temp_bytes,
                rounds=args.rounds, resident_rounds=args.resident_rounds, resident_sessions=args.resident_sessions,
                candidate_mode=args.candidate_mode,
                baseline_variant=args.baseline_variant, candidate_variant=args.candidate_variant,
            )
            print(json.dumps(report))
            if not report["all_reconciled"]:
                parser.exit(1)


if __name__ == "__main__":
    main()
