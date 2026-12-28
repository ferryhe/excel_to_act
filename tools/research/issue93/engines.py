"""Measure the project and each explicitly opted-in reference path in its own process."""

from importlib.metadata import PackageNotFoundError, version
import logging
from pathlib import Path
import platform
import sys
from time import perf_counter

from tools.research.issue92.catalog import read_json, sha256

from . import formualizer_engine
from .fixture import INPUTS, TARGETS, WORKBOOK, digest, target_addresses, write_json
from .reconcile import EXCEL_ERRORS, result_row


ENTRY = perf_counter()
WORK = {"project": "fresh_requested_formula_cells", "formulas": "fresh_requested_formula_cells",
        "formualizer": "incremental_workbook", "pycel": "incremental_targets"}
PINS = {"formualizer": formualizer_engine.PIN, "formulas": "1.3.4", "pycel": "1.0b30"}
BOUNDARY = "set_ordered_editable_inputs_and_return_all_formula_targets.v1"
THREAD_LIMITS = dict.fromkeys(
    ("OMP_NUM_THREADS", "OPENBLAS_NUM_THREADS", "MKL_NUM_THREADS", "NUMEXPR_NUM_THREADS", "RAYON_NUM_THREADS"), "1"
)
ERROR_KINDS = {"Null": "#NULL!", "Div": "#DIV/0!", "Value": "#VALUE!", "Ref": "#REF!",
               "Name": "#NAME?", "Num": "#NUM!", "Na": "#N/A", "Spill": "#SPILL!", "Calc": "#CALC!",
               "Circ": "#CIRC!", "Error": "#ERROR!", "NImpl": "#N/IMPL!", "Cancelled": "#CANCELLED!"}


def version_for(engine):
    try:
        return version(engine)
    except PackageNotFoundError:
        return None


def normalize(value, engine):
    if hasattr(value, "item") and getattr(value, "size", 1) == 1:
        value = value.item()
    if engine == "formualizer" and isinstance(value, dict) and value.get("type") == "Error":
        return {"excel_error": ERROR_KINDS[value["kind"]]}
    if engine == "pycel" and isinstance(value, str) and value in EXCEL_ERRORS:
        # shortcut: Pycel exposes bare error strings; this frozen workbook never returns error-like text.
        return {"excel_error": value}
    if engine == "formulas" and type(value).__name__ == "XlError":
        return {"excel_error": str(value)}
    if value is None or type(value) in (bool, str, int, float, dict):
        return value
    raise ValueError(f"{engine} returned unsupported scalar type {type(value).__name__}")


def setup(engine, path, destination, timings, formualizer_mode="full"):
    addresses = target_addresses()
    inputs = [value[0] for value in INPUTS.values()]
    before = perf_counter()
    if engine == "project":
        from . import project
    elif engine == "formualizer":
        workbook_type = formualizer_engine.probe()
    elif engine == "formulas":
        import formulas
    else:
        from pycel import ExcelCompiler

    timings["engine_import_seconds"] = perf_counter() - before
    before = perf_counter()
    if engine == "project":
        bundle = project.build(path, destination / "project-build")
        timings["workbook_load_or_compile_seconds"] = perf_counter() - before
        before = perf_counter()
        model = project.open_model(bundle)
        timings["generated_model_import_seconds"] = perf_counter() - before
        return lambda values: (project.evaluate(model, values), None), None
    if engine == "formualizer":
        workbook = formualizer_engine.load(workbook_type, path)
        inputs = [formualizer_engine.position(address) for address in inputs]
        positions = {name: formualizer_engine.position(address) for name, address in addresses.items()}
        timings["workbook_load_or_compile_seconds"] = perf_counter() - before
        timings["workbook_loads"] = 1

        def evaluate(values):
            return formualizer_engine.evaluate(workbook, formualizer_mode, positions,
                                               zip(inputs, values, strict=True))

        return evaluate, None
    if engine == "formulas":
        workbook = formulas.ExcelModel().loads(str(path)).finish()
        prefix = f"'[{path.name}]MODEL'!"
        keys = {name: f"{prefix}{address.split('!')[1]}" for name, address in addresses.items()}
        inputs = [f"{prefix}{address.split('!')[1]}" for address in inputs]
        timings["workbook_load_or_compile_seconds"] = perf_counter() - before

        def evaluate(values):
            given = dict(zip(inputs, values, strict=True))
            start = perf_counter()
            outputs = workbook.calculate(inputs=given, outputs=list(keys.values()))
            pure = perf_counter() - start
            return {name: outputs[key].value[0, 0] for name, key in keys.items() if key in outputs}, pure

        return evaluate, None

    workbook = ExcelCompiler(filename=str(path))
    timings["workbook_load_or_compile_seconds"] = perf_counter() - before

    def read_targets():
        return {name: workbook.evaluate(address) for name, address in addresses.items()}

    def evaluate(values):
        for address, value in zip(inputs, values, strict=True):
            workbook.evaluate(address)  # Pycel requires the input cell to be registered first.
            workbook.set_value(address, value)
        return read_targets(), None

    def probe_cache():
        # The pinned implementation evaluates only when needs_calc is true.
        if not all(address in workbook.cell_map and not workbook.cell_map[address].needs_calc
                   for address in addresses.values()):
            raise ValueError("Pycel targets do not all have resident values after baseline restoration")
        start = perf_counter()
        values = read_targets()
        return values, perf_counter() - start

    return evaluate, probe_cache


def child(engine, experiment, destination, formualizer_mode="full"):
    logging.getLogger().setLevel(logging.ERROR)
    path = experiment / WORKBOOK
    workload = read_json(experiment / "workload.json")
    if workload["workbook_sha256"] != sha256(path):
        raise ValueError("Benchmark workbook bytes changed")
    installed = version_for(engine if engine != "project" else "excel-to-act")
    record = {"engine": engine, "version": installed, "python": platform.python_version(),
              "python_executable": sys.executable,
              "libraries": {name: version_for(name) for name in ("openpyxl", "numpy", "networkx", "schedula")},
              "startup_marker": ENTRY, "measurement_boundary": BOUNDARY, "fallback": False,
              "workload_sha256": digest(workload), "execution_scope": WORK[engine],
              "conversion_status": "skipped", "rows": [],
              "timing": {}, "per_case_timing": []}
    if engine == "formualizer":
        record["formualizer_mode"] = formualizer_mode
        if formualizer_mode == "targets":
            record["execution_scope"] = "incremental_targets"
    if engine != "formualizer" and engine in PINS and installed != PINS[engine]:
        record.update(status="skipped", skip_cause="pinned_release_unavailable",
                      reason=f"Requires {engine}=={PINS[engine]}, found {installed or 'absent'}")
        write_json(destination / "sample.json", record)
        return
    timings = record["timing"]
    try:
        evaluate, probe_cache = setup(engine, path, destination, timings, formualizer_mode)
        record["conversion_status"] = "pass"
        for request in workload["cases"]:
            record["current_case"] = request["case_id"]
            values = tuple(value for _, value in request["inputs"])
            start = perf_counter()
            outputs, compute = evaluate(values)
            projection = {name: normalize(outputs[name], engine) for name in TARGETS if name in outputs}
            row = result_row(request["case_id"], projection)
            phases = compute if engine == "formualizer" else {"compute_api_seconds": compute}
            record["per_case_timing"].append({"case_id": request["case_id"],
                                               "caller_seconds": perf_counter() - start, **phases})
            record["rows"].append(row)
        timings["first_result_seconds"] = record["per_case_timing"][0]["caller_seconds"]
        timings["changed_input_seconds"] = [row["caller_seconds"] for row in record["per_case_timing"][1:]]
        record["caller_seconds"] = sum(row["caller_seconds"] for row in record["per_case_timing"])
        if probe_cache is not None:
            values, seconds = probe_cache()
            normalized = {name: normalize(value, engine) for name, value in values.items()}
            record["cache_probe"] = result_row(workload["cases"][-1]["case_id"], normalized)
            timings["pure_cache_read_seconds"] = seconds
        record["status"] = "complete"
    except formualizer_engine.PinUnavailable as exc:
        record.update(status="skipped", skip_cause="pinned_release_unavailable", reason=str(exc))
    except Exception as exc:
        # Keep the phase, successfully returned cases and actionable traceback in private evidence.
        import traceback

        record["status"] = "unsupported" if isinstance(exc, NotImplementedError) else "fail"
        if isinstance(exc, formualizer_engine.Rejected):
            record["failure_kind"] = "rejected"
        elif isinstance(exc, formualizer_engine.MissingTargets):
            record["failure_kind"] = "missing"
        if record["conversion_status"] == "skipped":
            record["conversion_status"] = record["status"]
        record["reason"] = traceback.format_exc()
    write_json(destination / "sample.json", record)


if __name__ == "__main__":
    child(sys.argv[1], Path(sys.argv[2]), Path(sys.argv[3]), *sys.argv[4:])
