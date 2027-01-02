"""Run a single opt-in research trial against an immutable saved-scenario case."""

import argparse
import json
import os
from pathlib import Path
import signal
import subprocess
import sys
import sysconfig
import tempfile
from time import monotonic

from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step4.ordered_output import _limits

from .candidate import checked_expression, draft, fixed_rule, project
from .evidence import Stop, _pinned, check_trial, load_case
from .observations import localize
from .regeneration import regenerate, run_bundle

_MAX_MEMORY = 1_610_612_736
_MAX_SECONDS = 120
_MAX_ROUNDS = 2


def _permit(request):
    _, permit = _pinned(request["authorization"])
    if permit.get("schema_version") != "issue166.authorization.v1":
        raise Stop("unauthorized")
    if (
        permit.get("audience") not in {"development", "verifier"}
        or type(permit.get("inject")) is not bool
    ):
        raise Stop("unauthorized")
    category = permit.get("disposition")
    if category in {"return_to_design", "shared_parser_164", "normal_regeneration"}:
        raise Stop(category)
    if category != "candidate_expression" or not isinstance(permit.get("address"), str):
        raise Stop("unauthorized")
    budget = permit["budget"]
    if (
        budget.keys() != {"rounds", "seconds", "memory_bytes", "paid_calls"}
        or type(budget["rounds"]) is not int
        or not 0 < budget["rounds"] <= _MAX_ROUNDS
        or type(budget["seconds"]) is not int
        or not 0 < budget["seconds"] <= _MAX_SECONDS
        or type(budget["memory_bytes"]) is not int
        or not 0 < budget["memory_bytes"] <= _MAX_MEMORY
        or type(budget["paid_calls"]) is not int
        or budget["paid_calls"] != 0
    ):
        raise Stop("invalid_budget")
    if (
        ("injection" in request) != permit["inject"]
        or "overlay" in request
        and permit["audience"] != "verifier"
        or "proposal" in request
        and (permit["audience"] != "development" or request["arm"] != "C")
        or "overlay" in request
        and request["arm"] == "A"
    ):
        raise Stop("unauthorized")
    if permit["audience"] == "verifier":
        replay = {"arm": request["arm"]}
        for name in ("overlay", "injection"):
            replay[name + "_sha256"] = (
                wf.hash_bytes(wf.json_bytes(request[name])) if name in request else None
            )
        if permit.get("replay") != replay:
            raise Stop("unfrozen_verifier_replay")
    elif permit["inject"] and permit.get("injection_sha256") != wf.hash_bytes(
        wf.json_bytes(request["injection"])
    ):
        raise Stop("unfrozen_development_injection")
    return permit


def _public_outcome(result):
    return {
        "status": result["status"],
        "coverage": result["coverage"],
        "difference_count": len(result["mismatches"])
        + len(result.get("independent_mismatches", [])),
        "paths": result["paths"]["status"],
    }


def _faults(result):
    return {
        (item["kind"], item.get("address", item.get("target")), item.get("reference", "excel"))
        for item in [*result["mismatches"], *result.get("independent_mismatches", [])]
    }


def _decision(before, after):
    if not after["coverage"]:
        return "missing_coverage"
    old, new = _faults(before), _faults(after)
    if new - old:
        return "regression"
    if not new:
        return "adopted"
    if new >= old:
        return "no_progress"
    return "remaining_differences"


def _project_location(location):
    return {"diagnostic": project(location), "bindings": location["bindings"]}


def _artifact_id(built):
    return wf.hash_bytes(wf.json_bytes(built["bundle_hashes"]))


def execute(request, directory, permit, deadline, env, progress):
    """Run only trusted generated modules. No proposal callback receives this case."""
    if monotonic() >= deadline:
        raise Stop("timeout")
    root = Path(request["workflow"]).resolve(strict=True)
    case = load_case(root, permit)
    audience = permit["audience"]
    arm = request["arm"]
    address = permit["address"]
    trace_path = case["trace_path"]
    baseline_programs = {}

    def remaining():
        time = deadline - monotonic()
        if time <= 0:
            raise Stop("timeout")
        return time

    def generate(label, choose):
        remaining()
        built = regenerate(root, trace_path, directory / (label + "-build"), address, choose)
        artifact = _artifact_id(built)
        if label != "initial":
            progress["proposal" if label == "frozen" else label] = artifact
            _checkpoint(directory, progress)
        model = run_bundle(built, directory / (label + "-run"), remaining(), env)
        result = check_trial(case, built["manifest"], model)
        current = load_case(root, permit)
        if case["bindings"] != current["bindings"]:
            raise Stop("trial_evidence_changed")
        remaining()
        return {"artifact": artifact, "comparison": result}

    def inject(approved):
        baseline_programs["source"] = approved
        seed = checked_expression(request["injection"], approved)
        if seed == approved:
            raise Stop("injection_did_not_change_program")
        baseline_programs["initial"] = seed
        return seed

    baseline = generate("initial", inject if permit["inject"] else None)
    initial = baseline["comparison"]
    if not permit["inject"] and initial.get("excel_comparison", initial) != case["official"]:
        raise Stop("normal_regeneration")
    public = {
        "arm": arm,
        "initial": baseline["artifact"],
        "first": baseline["artifact"],
        "final": baseline["artifact"],
        "rule": None,
        "proposal": None,
        "rounds": 0,
        "initial_outcome": _public_outcome(initial),
    }
    progress.update(public)
    _checkpoint(directory, progress)
    if audience == "verifier":
        if "overlay" in request:
            candidate = generate(
                "frozen", lambda approved: checked_expression(request["overlay"], approved)
            )
            if candidate["artifact"] == baseline["artifact"]:
                raise Stop("duplicate_candidate")
            public.update(
                rounds=1,
                proposal=candidate["artifact"],
                final=candidate["artifact"],
                proposal_outcome=_public_outcome(candidate["comparison"]),
            )
        return public | {"status": "verifier_replay"}

    if initial["status"] == "pass":
        return public | {"status": "original_pass", "decision": "empty_first_divergence"}
    if initial["first_divergence"] is None and initial.get("independent_mismatches"):
        return public | {"status": "independent_reference_mismatch"}
    try:
        location = localize(initial, case["trace"], case["target_cells"], address)
    except ValueError as exc:
        raise Stop("unresolved_ambiguous_or_unauthorized_location") from exc
    location |= {
        "status": "located",
        "audience": audience,
        "bindings": case["bindings"]
        | {
            "initial": baseline["artifact"],
            "authorization": request["authorization"]["sha256"],
        },
    }
    public |= _project_location(location)
    if arm == "A":
        return public | {"status": "located"}

    def original_program(approved):
        return baseline_programs.get("initial", approved)

    spec = (
        fixed_rule(baseline_programs["source"], baseline_programs["initial"])
        if baseline_programs
        else None
    )
    current = initial
    if spec is not None:
        public["rounds"] += 1
        progress["rounds"] = public["rounds"]
        _checkpoint(directory, progress)
        rule = generate("rule", lambda approved: checked_expression(spec, approved))
        if rule["artifact"] == baseline["artifact"]:
            return public | {"status": "duplicate_candidate"}
        current = rule["comparison"]
        rule_decision = _decision(initial, current)
        public.update(
            rule=rule["artifact"],
            rule_outcome=_public_outcome(current),
            rule_decision=rule_decision,
        )
        if rule_decision == "adopted":
            public["final"] = rule["artifact"]
            return public | {"status": "development_pass"}
        if rule_decision in {"regression", "no_progress", "missing_coverage"}:
            return public | {"status": rule_decision}

    if "proposal" not in request:
        return public | {"status": "awaiting_proposal" if arm == "C" else "rule_did_not_repair"}
    if public["rounds"] >= permit["budget"]["rounds"]:
        return public | {"status": "round_budget_exhausted"}

    def select(approved):
        try:
            return draft(request["proposal"], location, approved, original_program(approved))
        except ValueError as exc:
            reasons = {
                "stale proposal bindings": "stale_proposal",
                "stale original generated expression": "stale_proposal",
                "candidate makes no progress": "no_progress",
            }
            raise Stop(reasons.get(str(exc), "rejected_candidate")) from exc

    public["rounds"] += 1
    progress["rounds"] = public["rounds"]
    _checkpoint(directory, progress)
    proposal = generate("proposal", select)
    public.update(
        proposal=proposal["artifact"], proposal_outcome=_public_outcome(proposal["comparison"])
    )
    if proposal["artifact"] in {public["initial"], public["rule"]}:
        return public | {"status": "duplicate_candidate"}
    decision = _decision(initial, proposal["comparison"])
    if decision == "adopted":
        public["final"] = proposal["artifact"]
    return public | {"status": "development_pass" if decision == "adopted" else decision}


def _environment(directory):
    safe = {name: os.environ[name] for name in ("SystemRoot", "WINDIR") if name in os.environ}
    return safe | dict.fromkeys(("TEMP", "TMP", "TMPDIR"), str(directory))


def _write(path, payload):
    with path.open("xb") as handle:
        handle.write(wf.json_bytes(payload))


def _checkpoint(directory, progress):
    temporary = directory / "checkpoint.next"
    _write(temporary, progress)
    temporary.replace(directory / "checkpoint.json")


def _memory_evidence(limits):
    evidence = {"memory_accounting": limits["memory_accounting"]}
    if os.name == "nt":
        try:
            import pywin32_bootstrap  # noqa: F401
            import win32job

            counters = win32job.QueryInformationJobObject(
                None,
                win32job.JobObjectExtendedLimitInformation,
            )
        except (ImportError, OSError):
            return evidence | {"peak_memory_bytes": None}
        return evidence | {
            "peak_memory_bytes": counters["PeakJobMemoryUsed"],
            "memory_limit_bytes": counters["JobMemoryLimit"],
        }
    import resource

    # Sum the two high-water marks to bound the worker plus its one generated child.
    peak = (
        resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        + resource.getrusage(
            resource.RUSAGE_CHILDREN,
        ).ru_maxrss
    )
    return evidence | {"observed_rss_upper_bound_bytes": peak * 1024}


def _child(directory, output):
    started = monotonic()
    progress = {}
    limits = None
    try:
        request = json.load(sys.stdin.buffer)
        permit = _permit(request)
        budget = permit["budget"]
        # Linux without a shared limit enforces a separate half-cap in each of two processes.
        limits, _ = _limits(
            budget["memory_bytes"] if os.name == "nt" else budget["memory_bytes"] // 2, 1, 4
        )
        result = execute(
            request,
            directory,
            permit,
            started + budget["seconds"],
            _environment(directory),
            progress,
        )
    except Stop as exc:
        result = {"status": str(exc)}
    except subprocess.TimeoutExpired:
        result = {"status": "timeout"}
    except MemoryError:
        result = {"status": "memory_budget_exhausted"}
    except (KeyError, OSError, RuntimeError, TypeError, ValueError):
        result = {"status": "invalid_or_blocked_evidence"}
    memory = _memory_evidence(limits) if limits is not None else {}
    _write(
        output,
        progress | result | memory | {"elapsed_seconds": monotonic() - started, "paid_calls": 0},
    )


_CHILD = (
    "import sys; from pathlib import Path; root=Path(sys.argv[1]); packages=Path(sys.argv[2]); "
    "sys.path[:0]=list(map(str,(root,root/'src',packages,packages/'win32',packages/'win32/lib'))); "
    "from tools.research.issue166.trial import _child; _child(*map(Path,sys.argv[3:]))"
)


def run(request, out, scratch):
    if (
        not isinstance(request, dict)
        or not {"workflow", "authorization", "arm"} <= request.keys()
        or request.keys() - {"workflow", "authorization", "arm", "injection", "proposal", "overlay"}
        or request["arm"] not in {"A", "B", "C"}
    ):
        raise Stop("invalid_request")
    permit = _permit(request)
    root = Path(request["workflow"]).resolve(strict=True)
    out, scratch = Path(out).resolve(), Path(scratch).resolve(strict=True)
    if (
        not scratch.is_dir()
        or scratch.is_relative_to(root)
        or out.is_relative_to(root)
        or out.exists()
    ):
        raise Stop("research_output_must_be_new_and_outside_workflow")
    payload = wf.json_bytes(request)
    if len(payload) > 64_000:
        raise Stop("oversized_research_request")
    began = monotonic()
    with tempfile.TemporaryDirectory(prefix="issue166-", dir=scratch) as folder:
        area = Path(folder)
        receipt = area / "receipt.json"
        code_root = Path(__file__).resolve().parents[3]
        limit = permit["budget"]["seconds"]
        # Use the same base interpreter directly so a Windows timeout targets the job owner.
        executable = sys._base_executable if os.name == "nt" else sys.executable
        dependencies = sysconfig.get_path("purelib")
        with subprocess.Popen(
            [
                executable,
                "-I",
                "-B",
                "-c",
                _CHILD,
                str(code_root),
                dependencies,
                str(area),
                str(receipt),
            ],
            env=_environment(area) | {"OPENBLAS_NUM_THREADS": "1", "OMP_NUM_THREADS": "1"},
            cwd=area,
            stdin=subprocess.PIPE,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            start_new_session=os.name != "nt",
        ) as proc:
            try:
                proc.communicate(payload, timeout=max(0.001, limit - (monotonic() - began)))
                result = (
                    wf.read_json(receipt)
                    if proc.returncode == 0 and receipt.exists()
                    else {"status": "unmeasured_or_failed_worker"}
                )
            except subprocess.TimeoutExpired:
                if os.name == "nt":
                    proc.kill()
                else:
                    os.killpg(proc.pid, signal.SIGKILL)
                proc.wait()
                checkpoint = area / "checkpoint.json"
                result = (wf.read_json(checkpoint) if checkpoint.exists() else {}) | {
                    "status": "timeout"
                }
    result |= {"elapsed_seconds": monotonic() - began, "scope": "research_only", "paid_calls": 0}
    _write(out, result)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--request", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--scratch", type=Path, required=True)
    args = parser.parse_args()
    try:
        result = run(wf.read_json(args.request), args.out, args.scratch)
    except (KeyError, OSError, RuntimeError, TypeError, ValueError):
        parser.exit(
            2, "Research trial stopped before export. Verify the authorization and case evidence.\n"
        )
    print(json.dumps({"status": result["status"]}))


if __name__ == "__main__":
    main()
