"""Run the approved case matrix without writing formal validation or approval records."""

from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory

from . import conversion_workflow as workflow
from .batch_probe import GUARD_UNAVAILABLE
from .calculation_plan import plan_status
from .step5 import workflow as validation
from .step5.variations import approved_cases


TRIAL_EXECUTION_SCHEMA = "step5.batch_trial_execution.v1"


class BatchTrialBlocked(ValueError):
    def __init__(self, result):
        self.result = result
        super().__init__(result["reason"])


class TrialGuardUnavailable(ValueError):
    """The isolated interpreter could not install the planned operating system limits."""


def _requests(bundle, *, contract=None):
    if contract is None:
        contract = validation._exact_case_contract(bundle)
    cases = contract["support_domain"]["cases"]
    if len(cases) < 2:
        raise ValueError("A CPU trial requires at least two approved requests.")
    return [{"case_id": trace["case_id"], **request}
            for trace, request in approved_cases(cases, contract["verified_cases"])]


def _invoke(folder, source, workers, *, guard=None):
    destination = source.with_name(f"result-{workers}.json")
    arguments = [str(folder), str(source), str(destination), str(workers)]
    if guard:
        arguments.extend(str(value) for value in guard)
    executable = sys._base_executable if guard else sys.executable
    process = subprocess.run(
        [executable, "-I", "-B", "-S", str(Path(__file__).with_name("batch_probe.py")), *arguments],
        cwd=folder,
        capture_output=True,
        text=True,
        errors="replace",
    )
    if process.returncode:
        if guard and process.returncode == GUARD_UNAVAILABLE:
            raise TrialGuardUnavailable("Trial memory guard could not be installed.")
        if guard:
            raise ValueError("Guarded Python trial failed.")
        raise ValueError("CPU trial failed. " + process.stderr[-1000:])
    return workflow.read_json(destination)


def run_batch_trial(
    root: Path, workers: int, log=lambda message: None, *, recommendation=None
) -> dict:
    if type(workers) is not int or workers not in range(1, 5):
        raise ValueError("Choose between one and four CPU workers")
    if recommendation is None:
        root, manifest = workflow.load_workflow(root)
        workflow._require_upstream_writable(manifest)
        log("正在核验模型和已确认的请求。")
        _, revision, report, bundle = validation._stage4(root)
        pointer = report.get("calculation_plan") or {}
        if (
            "axes" not in pointer.get("summary", {})
            or pointer != manifest.get("calculation_plan")
            or plan_status(root, manifest)["status"] != "pass"
        ):
            raise ValueError(
                "Run calculation planning and regenerate the model before the CPU trial."
            )
        requests = _requests(bundle)
        request_bytes, count = workflow.json_bytes(requests), len(requests)
        run = _invoke
    else:
        from .calculation_execution import prepare_trial, unavailable

        log("正在核验模型和已确认的请求。")
        checked, advice, run = prepare_trial(root, recommendation, workers)
        root, manifest, revision, report, bundle, request_bytes = checked
        pointer, count = report["calculation_plan"], advice["request_count"]
    with TemporaryDirectory(prefix="calculation-trial-") as temp:
        folder = Path(temp) / "bundle"
        source = Path(temp) / "requests.json"
        source.write_bytes(request_bytes)
        validation._copy_bundle_files(bundle, report["bundle"]["files"], folder)
        if recommendation is not None:
            validation._bundle_file_paths(folder, report["bundle"]["files"])
        log("正在运行逐案对照。")
        reference = run(folder, source, 0)
        log("正在运行 CPU 批量试算。")
        batch = run(folder, source, workers)
    if batch["hashes"] != reference["hashes"] or len(batch["hashes"]) != count:
        if recommendation is not None:
            raise BatchTrialBlocked(
                unavailable("run_failed", resource=batch["revalidated_resource"])
            )
        raise ValueError("CPU batch differs from serial execution. No comparison has been saved.")
    stats = batch["stats"]
    summary = {
        "workers": workers,
        "workersUsed": stats["workers_used"],
        "seconds": batch["seconds"],
        "timer_scope": batch["timer_scope"],
        "formulaReuses": stats["formula_reuses"],
        "requestReuses": stats["request_reuses"],
        "formulaReusesByAxes": stats.get("formula_reuses_by_axes", {}),
        "cases": count,
        "matched": count,
        "mismatchCount": 0,
        "outputs": batch["outputs"],
    }
    if workflow.load_workflow(root)[1] != manifest:
        if recommendation is not None:
            raise BatchTrialBlocked(unavailable("stale"))
        raise ValueError("Workflow changed during the CPU trial.")
    receipt = {"generation": revision["artifact"]["json_sha256"],
               "plan": pointer["artifact"]["json_sha256"], "summary": summary}
    result = {"status": "pass", "calculationBatch": summary}
    if recommendation is not None:
        from .calculation_execution import trial_receipt

        receipt["execution"] = result["execution"] = trial_receipt(advice, reference, batch)
    workflow._atomic_write(root / "calculation" / "batch.json", workflow.json_bytes(receipt))
    return result


def saved_trial(root, generation_sha, plan_sha):
    try:
        trial = workflow.read_json(root / "calculation" / "batch.json")
        if (trial["generation"] == generation_sha and trial["plan"] == plan_sha
                and isinstance(trial["summary"], dict)):
            summary = trial["summary"]
            execution = trial.get("execution")
            if (
                isinstance(execution, dict)
                and execution.get("schema_version") == TRIAL_EXECUTION_SCHEMA
            ):
                binding = execution.get("binding")
                if (
                    isinstance(binding, dict)
                    and binding.get("generation") == generation_sha
                    and binding.get("plan") == plan_sha
                ):
                    return {**summary, "execution": execution}
            return summary
    except (OSError, ValueError, TypeError, KeyError):
        pass  # Optional display only, never used for formal acceptance.
    return None
