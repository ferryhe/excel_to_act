"""Repeat a reviewed IFERROR or IFNA test on the current bundle and a private Excel copy."""

from functools import partial
from importlib import import_module
import json
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory, mkdtemp


def _python_control(spec, target, variant, request):
    sys.path.insert(0, str(Path.cwd()))
    import model

    families = import_module("formula_families_" + variant).FAMILY_FUNCTIONS
    layout = json.loads(Path(f"variant_{variant}.json").read_bytes())
    cells = {row["address"].casefold(): row for row in layout["formula_cells"]}
    source = cells[spec["forced_cell"].casefold()]
    destination = cells[target["origin"].casefold()]
    variable = re.escape(destination["variable_id"])
    family = re.compile(rf"(?:compute_)?{variable}(?:_variant_[1-9][0-9]*)?")
    normal = model.run_model(**request)
    values_by_cell = {addr.casefold(): value for addr, value in normal["cells"].items()}
    control = {addr: values_by_cell[addr.casefold()] for addr in (spec["forced_cell"], target["origin"])}
    outcome = {}

    def instrument(original, values, refs, *indices):
        result = original(values, refs, *indices)
        if list(indices) == destination["indices"]:
            items = values[source["variable_id"]]
            *parents, last = source["indices"]
            for index in parents:
                items = items[index]
            previous = items[last]
            if outcome or previous != control[spec["forced_cell"]] or result != control[target["origin"]]:
                raise ValueError("Generated control differs from the reviewed test site")
            branches = values["__branches__"]
            try:
                values["__branches__"] = {}
                items[last] = model.runtime.ExcelError("#N/A")
                outcome.update(python=original(values, refs, *indices), branch_hits=values["__branches__"])
            finally:
                values["__branches__"] = branches
                items[last] = previous
        return result

    for key, original in families.items():
        if family.fullmatch(key):
            families[key] = partial(instrument, original)
    if normal["status"] != "pass" or model.run_model(**request) != normal or not outcome:
        raise ValueError("The fault test did not reproduce the normal run")
    return {**outcome, "control": control}


def _excel_control(book_path, layout, raw, request, spec, target, directory):
    from excel_to_act.steps.step3.calculation import _formula_signature
    from excel_to_act.steps.step5.scenario_excel import _coordinates, _excel_value, capture_scenarios

    scenario = {"case_id": "control", "inputs": {r["qualified_address"]: r["value"] for r in raw["input_overrides"]},
                "rates": {addr: val for ext in layout["external_bindings"] for addr, val in zip(
                    ext["addresses"], request["external_data"][ext["variable_id"]]["values"], strict=True)},
                "targets": {}}
    outcome = {}

    def fault(excel, book):
        def cell(address):
            sheet, col, row, _, _ = _coordinates(address, scalar=True)
            return book.Worksheets.Item(sheet).Cells.Item(row, col)

        dependency, result = cell(spec["forced_cell"]), cell(target["origin"])
        dependency.Formula = "=NA()"
        excel.CalculateFullRebuild()
        expected_formula = target["formula"]
        actual_formula = result.Formula
        signature = _formula_signature(expected_formula) if "_xlfn.ifna(" in expected_formula.lower() else None
        if (excel.CalculationState != 0
                or (actual_formula != expected_formula
                    and (signature is None or _formula_signature(actual_formula) != signature))
                or _excel_value(dependency.Value2, dependency) != spec["forced_value"]):
            raise ValueError("Excel 异常测试与已确认的公式或错误类型不一致")
        outcome["excel"] = _excel_value(result.Value2, result)

    capture_scenarios(book_path, [scenario], [spec["forced_cell"], target["origin"]],
                      output=directory, after_capture=fault)
    return outcome["excel"], json.loads((directory / "control.json").read_bytes())["cells"]


def prepare_exception_reports(root: Path, workflow: dict, stage4: dict, log) -> list[Path]:
    """Find recorded probes for this bundle and run its remaining declared tests."""
    from excel_to_act.steps import conversion_workflow as wf
    from excel_to_act.workbench.evidence import checked_path

    manifest_sha = wf.hash_file(Path(stage4["bundle"]["manifest_path"]))
    previous = wf.current_revision(workflow, 5)
    existing = []
    for label, ref in (previous or {}).get("input_files", {}).items():
        if label.startswith("exception:"):
            path = checked_path(ref, "异常分支验证记录")
            if wf.read_json(path).get("bundle_manifest_sha256") == manifest_sha:
                existing.append(path)
    work = root / "studio-work"
    work.mkdir(exist_ok=True)
    if work.resolve() != work:
        raise ValueError("Studio 的工作目录必须位于当前转换内。")
    managed = work / "exceptions"
    if managed.is_dir():
        existing.extend(path for path in sorted(managed.glob("*.json")) if path not in existing)
    return ensure_probes(root, stage4, existing, log)


def ensure_probes(root: Path, stage4: dict, existing: list[Path], log) -> list[Path]:
    from excel_to_act.steps import conversion_workflow as wf
    from excel_to_act.steps.step5.workflow import _copy_bundle_files, _exact_case_matrix

    bundle = Path(stage4["bundle"]["path"])
    layout = wf.read_json(bundle / "input_layout.json")
    if not isinstance(layout.get("branch_catalog"), dict):
        raise ValueError("旧版模型缺少分支覆盖记录。请先在第 3 步检查并提交设计，再重新生成第 5 步模型。")
    catalog = layout["branch_catalog"]
    found = {wf.read_json(path)["arm"] for path in existing}
    reports = list(existing)
    for arm, spec in catalog.get("exception_tests", {}).items():
        if arm in found:
            continue
        site = arm.rsplit("/", 1)[0]
        target = catalog["sites"][site]
        if (not arm.endswith((":iferror/fallback", ":ifna/fallback"))
                or spec["forced_value"] != {"excel_error": "#N/A"}):
            raise ValueError(f"尚不支持自动复现该异常测试 · {arm}")
        log(f"正在复验异常分支 · {arm}")
        cases, verified = _exact_case_matrix(layout["variable_contract"])
        for case, metadata in zip(cases, verified, strict=True):
            raw = wf.read_json(Path(case["raw_request"]["path"]))
            if raw["scenario_id"] == spec["case_id"]:
                break
        else:
            raise ValueError(f"找不到异常测试的对照情景 · {arm}")
        for key in ("raw_request", "public_request"):
            if wf.hash_file(Path(case[key]["path"])) != case[key]["sha256"]:
                raise ValueError("已确认的对照输入发生变化")
        request = wf.read_json(Path(case["public_request"]["path"]))
        source = Path(wf.load_workflow(root)[1]["source"]["step1_source_copy_path"])
        if wf.hash_file(source) != stage4["source_sha256"]:
            raise ValueError("工作簿发生变化")
        with TemporaryDirectory() as work:
            directory = Path(work)
            _copy_bundle_files(bundle, stage4["bundle"]["files"], directory)
            run = subprocess.run([sys.executable, "-I", str(Path(__file__).resolve())], cwd=work,
                                 input=json.dumps([spec, target, metadata["variant_id"], request]).encode(),
                                 capture_output=True, timeout=180)
            if run.returncode:
                raise ValueError("Python 异常测试失败 · " + run.stderr.decode(errors="replace")[-400:])
            probe = json.loads(run.stdout)
            excel, control = _excel_control(source, layout, raw, request, spec, target, directory)
        if (control != probe["control"] or probe["branch_hits"].get(site) != 2
                or excel != spec["expected"] or probe["python"] != excel):
            raise ValueError(f"异常测试与已确认的预期不符 · {arm}")
        path = Path(mkdtemp(dir=root / "studio-work", prefix="probe-")) / "receipt.json"
        path.write_bytes(wf.json_bytes({**probe, **spec, "source_sha256": stage4["source_sha256"],
            "bundle_manifest_sha256": wf.hash_file(Path(stage4["bundle"]["manifest_path"])),
            "arm": arm, "original_formula": target["formula"], "cell": target["origin"],
            "excel": excel, "match": True, "included_in_coverage": False}))
        reports.append(path)
    return reports


if __name__ == "__main__":
    print(json.dumps(_python_control(*json.load(sys.stdin))))
