"""Run the approved case matrix without writing formal validation or approval records."""

from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory

from . import conversion_workflow as workflow
from .calculation_plan import plan_status
from .step5 import workflow as validation
from .step5.variations import approved_cases


def _requests(bundle):
    contract = validation._exact_case_contract(bundle)
    cases = contract["support_domain"]["cases"]
    if len(cases) < 2:
        raise ValueError("A CPU trial requires at least two approved requests.")
    return [{"case_id": trace["case_id"], **request}
            for trace, request in approved_cases(cases, contract["verified_cases"])]


def _invoke(folder, source, workers):
    destination = source.with_name(f"result-{workers}.json")
    process = subprocess.run(
        [sys.executable, "-I", "-B", "-S", str(Path(__file__).with_name("batch_probe.py")),
         str(folder), str(source), str(destination), str(workers)],
        cwd=folder, capture_output=True, text=True, errors="replace")
    if process.returncode:
        raise ValueError("CPU trial failed. " + process.stderr[-1000:])
    return workflow.read_json(destination)


def run_batch_trial(root: Path, workers: int, log=lambda message: None) -> dict:
    if type(workers) is not int or workers not in range(1, 5):
        raise ValueError("Choose between one and four CPU workers")
    root, manifest = workflow.load_workflow(root)
    workflow._require_upstream_writable(manifest)
    log("正在核验模型和已确认的请求。")
    _, revision, report, bundle = validation._stage4(root)
    pointer = report.get("calculation_plan") or {}
    if ("axes" not in pointer.get("summary", {}) or pointer != manifest.get("calculation_plan")
            or plan_status(root, manifest)["status"] != "pass"):
        raise ValueError("Run calculation planning and regenerate the model before the CPU trial.")
    requests = _requests(bundle)
    with TemporaryDirectory(prefix="calculation-trial-") as temp:
        folder = Path(temp) / "bundle"
        source = Path(temp) / "requests.json"
        source.write_bytes(workflow.json_bytes(requests))
        validation._copy_bundle_files(bundle, report["bundle"]["files"], folder)
        log("正在运行逐案对照。")
        reference = _invoke(folder, source, 0)
        log("正在运行 CPU 批量试算。")
        batch = _invoke(folder, source, workers)
    if batch["hashes"] != reference["hashes"] or len(batch["hashes"]) != len(requests):
        raise ValueError("CPU batch differs from serial execution. No comparison has been saved.")
    stats = batch["stats"]
    summary = {"workers": workers, "workersUsed": stats["workers_used"],
               "seconds": batch["seconds"], "timer_scope": batch["timer_scope"],
               "formulaReuses": stats["formula_reuses"],
               "requestReuses": stats["request_reuses"],
               "formulaReusesByAxes": stats.get("formula_reuses_by_axes", {}),
               "cases": len(requests), "matched": len(requests), "mismatchCount": 0,
               "outputs": batch["outputs"]}
    if workflow.load_workflow(root)[1] != manifest:
        raise ValueError("Workflow changed during the CPU trial.")
    receipt = {"generation": revision["artifact"]["json_sha256"],
               "plan": pointer["artifact"]["json_sha256"], "summary": summary}
    workflow._atomic_write(root / "calculation" / "batch.json", workflow.json_bytes(receipt))
    return {"status": "pass", "calculationBatch": summary}


def saved_trial(root, generation_sha, plan_sha):
    try:
        trial = workflow.read_json(root / "calculation" / "batch.json")
        if (trial["generation"] == generation_sha and trial["plan"] == plan_sha
                and isinstance(trial["summary"], dict)):
            return trial["summary"]
    except (OSError, ValueError, TypeError, KeyError):
        pass  # Optional display only, never used for formal acceptance.
    return None
