"""Editable, source-bound variation drafts. Only submission creates a workflow revision."""

from __future__ import annotations

from contextlib import closing
from math import isfinite
from pathlib import Path
from random import Random
import re

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step3.input_boundary import _variable_coordinates
from excel_to_act.views import studio_actions as actions, studio_codex as codex
from excel_to_act.views.studio_excel import defined_cells
from excel_to_act.workbench.evidence import checked_path, submitted_cases


def _binding(manifest):
    stage = wf.current_revision(manifest, 2)
    return [manifest["source"]["workbook_sha256"], stage and stage["revision"],
            stage and stage["artifact"]["json_sha256"]]


def _read(path):
    try:
        return wf.read_json(path)
    except FileNotFoundError:
        return {}


def _current(matrix, manifest):
    if matrix.get("binding") != _binding(manifest):
        return {}
    if matrix.get("published"):
        design = wf.current_revision(manifest, 3)
        if not design or design["artifact"]["json_sha256"] != matrix["published"]:
            return {}
    return matrix


def _check_generation(path, saved, manifest_path, original):
    if wf.hash_file(manifest_path) != original:
        raise ValueError("工作流已发生变化，请刷新")
    if _read(path) != saved:
        raise ValueError("情景矩阵已更新，请刷新。")


def snapshot(root, manifest):
    matrix = _current(_read(root / "studio-work" / "matrix.json"), manifest)
    return {k: v for k, v in matrix.items() if k not in ("binding", "files")}


def _compatible(base, value):
    if type(base) is bool:
        return type(value) is bool
    if type(base) is str:
        return (isinstance(value, str) and 0 < len(value.strip()) <= 255
                and not value.lstrip().startswith("="))
    return type(value) in (float, int) and abs(value) <= 2**53 - 1 and isfinite(value)


def _alternatives(value):
    if type(value) is bool:
        return [not value]
    if isinstance(value, str):
        return []
    delta = 1 if int(value) == value else max(abs(value) / 10, 0.0001)
    return [x for x in (round(value + delta, 12), round(value - delta, 12))
            if x != value and _compatible(value, x)]


def _list_values(cell, expression, *, literals_only=False):
    if expression.startswith('"') and expression.endswith('"'):
        return expression[1:-1].split(",")
    book = cell.parent.parent
    ref = expression.lstrip("=")
    name = book.defined_names.get(ref)
    if name is not None:
        locations = list(name.destinations) if name.type == "RANGE" else []
        if len(locations) != 1:
            return []
        sheet, ref = locations[0]
        sheet = sheet.replace("''", "'")
        if sheet not in book.sheetnames:
            return []
    else:
        sheet = cell.parent.title
    try:
        x, y, end_x, end_y = range_boundaries(ref)
    except ValueError:
        return []
    if not all((x, y, end_x, end_y)) or (end_x-x+1)*(end_y-y+1) > 512:
        return []
    cells = [c for row in book[sheet].iter_rows(min_row=y, max_row=end_y, min_col=x, max_col=end_x)
             for c in row if c.value is not None]
    # Literal members are known choices, not an exhaustive list for a dynamic dropdown.
    if literals_only:
        return [c.value for c in cells if c.data_type not in ("f", "e") and _compatible(cell.value, c.value)]
    if any(c.data_type in ("f", "e") for c in cells):
        return []
    return [c.value for c in cells]


def _limits(cell):
    for rule in cell.parent.data_validations.dataValidation:
        if cell.coordinate not in rule.cells:
            continue
        low, high = rule.formula1, rule.formula2
        if rule.type == "list" and low:
            choices = _list_values(cell, low)
            if type(cell.value) in (int, float):
                try:
                    choices = [float(v) for v in choices]
                except (TypeError, ValueError):
                    choices = []
            if choices and all(_compatible(cell.value, v) for v in choices):
                return {"allowed": list(dict.fromkeys(choices))}
            literals = _list_values(cell, low, literals_only=True)
            if literals:
                return {"dynamic": low[:120], "literalChoices": list(dict.fromkeys(literals))}
        if (rule.type in ("whole", "decimal") and rule.operator in (None, "between")
                and type(cell.value) in (int, float)):
            try:
                bounds = [float(low), float(high)]
            except (ValueError, TypeError):
                bounds = []
            if bounds and all(_compatible(cell.value, v) for v in bounds):
                return {"bounds": bounds, "whole": rule.type == "whole"}
        return {"dynamic": str(low or rule.type)[:120]}
    return {}


def _options(cell, limits=None):
    limits = _limits(cell) if limits is None else limits
    bounds = limits.get("bounds", [])
    if not limits:
        return _alternatives(cell.value), []
    values = [v for v in limits.get("allowed", limits.get("literalChoices", bounds)) if v != cell.value]
    if len(values) > 6:
        values = [values[0], values[len(values)//2], values[-1]]
    return list(dict.fromkeys(values)), bounds


def _valid_option(item, value):
    bounds = item.get("bounds")
    return (_compatible(item["base"], value) and value != item["base"]
            and (not item.get("allowed") or value in item["allowed"])
            and (not bounds or bounds[0] <= value <= bounds[1])
            and (not item.get("whole") or int(value) == value))


def _parse_option(item, text):
    value = text.strip()
    if type(item["base"]) is bool:
        return {"true": True, "false": False}.get(value.lower())
    if type(item["base"]) is str:
        return value
    try:
        return float(value)
    except ValueError:
        return None


def _generate(inputs, seed):
    chosen = [x for x in inputs if x["enabled"] and x["options"]]
    cases = [{"id": "saved", "kind": "baseline", "values": {}}]
    seen = set()

    def add(kind, changes):
        key = tuple(sorted(changes.items()))
        if key and key not in seen:
            cases.append({"id": f"{kind}_{len(cases):03}", "kind": kind, "values": changes})
            seen.add(key)

    for item in chosen:
        for value in item["options"]:
            add("boundary" if value in item.get("bounds", []) else "single", {item["address"]: value})
    if len(chosen) > 1:
        add("combined", {i["address"]: i["options"][0] for i in chosen})
        rng = Random(seed)
        for _ in range(3):
            add("random", {i["address"]: rng.choice(i["options"])
                           for i in rng.sample(chosen, rng.randint(2, len(chosen)))})
    return cases


def _new(root, manifest, outputs, log):
    if not isinstance(outputs, str) or not outputs.strip():
        raise ValueError("输出的 Excel 定义名称或单元格，每行一个")
    analysis, targets, catalog = actions._draft_inputs(root, manifest, outputs, log)
    draft = wf.read_json(catalog)
    source = Path(manifest["source"]["step1_source_copy_path"])
    if wf.hash_file(source) != manifest["source"]["workbook_sha256"]:
        raise ValueError("工作簿已变化，请重新提取。")
    book = load_formula_workbook(source)
    try:
        names = {address: name for name, address in defined_cells(book).items()}
        inputs = []
        for address in _raw_input_addresses(draft):
            sheet, local = address.rsplit("!", 1)
            cell = book[sheet][local]
            base = cell.value
            if (cell.data_type in ("e", "f") or type(base) not in (bool, str, int, float)
                    or not _compatible(base, base)):
                continue
            left = book[sheet].cell(cell.row, cell.column - 1) if cell.column > 1 else None
            label = left.value if left and left.data_type == "s" else ""
            limits = _limits(cell)
            options, bounds = _options(cell, limits)
            inputs.append({"address": address, "name": names.get(address) or (label or "")[:80] or address,
                           "base": base, "options": options, "named": address in names,
                           "bounds": bounds, **limits, "enabled": False})
    finally:
        book.close()
    if not inputs:
        raise ValueError("未发现可变的源标量。请检查输出及输入范围。")
    inputs.sort(key=lambda i: (not i["options"], not i["named"], i["address"] == i["name"]))
    for i in inputs[:8]:
        i["enabled"] = bool(i["options"])
    return {"inputs": inputs, "outputs": [t["selector"] for t in wf.read_json(targets)["targets"]],
            "seed": 42, "cases": _generate(inputs, 42), "binding": _binding(manifest),
            "files": {key: {"path": str(path), "sha256": wf.hash_file(path)} for key, path in
                      (("analysis", analysis / "analysis.json"), ("targets", targets), ("catalog", catalog))}}


def _raw_input_addresses(catalog):
    return (address for variable in catalog["variables"] if variable["role"] == "source_raw"
            for _, address in _variable_coordinates(variable))


def _validate_cases(matrix, cases, *, complete):
    active = {i["address"]: i for i in matrix["inputs"] if i["enabled"]}
    if (not isinstance(cases, list) or not 1 <= len(cases) <= 512
            or cases[0] != {"id": "saved", "kind": "baseline", "values": {}}):
        raise ValueError("必须保留首行基线，最多 512 个情景。")
    ids, signatures, singles = {"saved"}, set(), set()
    combined = False
    for row in cases[1:]:
        if (not isinstance(row, dict) or set(row) != {"id", "kind", "values"}
                or not isinstance(row["id"], str) or not re.fullmatch(r"[a-zA-Z][a-zA-Z0-9_-]{0,63}", row["id"])
                or row["id"].casefold() in ids or row["kind"] not in ("single", "combined", "boundary", "random")
                or not isinstance(row["values"], dict) or not row["values"]):
            raise ValueError("请使用唯一的英文情景编号，并至少修改一个输入。")
        ids.add(row["id"].casefold())
        values = row["values"]
        for address, value in values.items():
            if address not in active or not _valid_option(active[address], value):
                raise ValueError(f"{row['id']} · {address} · 请检查源类型、Excel 允许范围和基线值。")
        key = tuple(sorted(values.items()))
        if key in signatures:
            raise ValueError(f"{row['id']} · 与已有情景重复。")
        signatures.add(key)
        if (row["kind"] == "single" and len(key) != 1) or (row["kind"] == "combined" and len(key) < 2):
            raise ValueError("请核对单项或组合情景的变动字段数。")
        if len(key) == 1:
            singles.update(values)
        else:
            combined = True
    if complete and (not active or active.keys() - singles or (len(active) > 1 and not combined)):
        raise ValueError("请为每个启用字段提供单项变化。多个字段还需至少一个组合情景。")


def _recognize(root, manifest, matrix, language, log, *, goal=""):
    from excel_to_act.views.studio_inputs import studio_summary, verify_and_save

    candidates = [i for i in matrix["inputs"] if i["enabled"]]
    if not candidates:
        raise ValueError("请先选择要测试的输入。")
    if len(candidates) > 64:
        raise ValueError("请将识别范围缩小到 64 个输入以内。")
    objects = [{"key": i["address"], "sources": [i["address"]], "base": i["base"],
                "candidate_values": i["options"], "excel_bounds": i.get("bounds", []),
                "whole": i.get("whole"), "allowed": i.get("allowed"), "dynamic": i.get("dynamic"),
                "literalChoices": i.get("literalChoices"),
                "fields": {"label": i["name"], "alternative": ""}} for i in candidates]
    log("Codex 正在为已选输入建议测试值。")
    result = codex._validated(codex._invoke({
        "task": "为每个已选输入建议测试值。"
                "每个建议的 alternative 用换行分隔 1 至 6 个不同于基线的测试值，优先低、中、高和边界。"
                "数值用原始比例，布尔值用 true 或 false。可用 label 补充业务名。"
                "遵循 allowed、excel_bounds 和整数约束。dynamic 是动态规则，优先使用下拉框中已知的常量 literalChoices。"
                "candidate_values 只是程序抽样。reason 说明范围依据和联动限制，不要杜撰业务上下限。"
                "结合业务判断，忽略无关标签和固定参数。不要直接确认情景。",
        "message": goal or "请为已选输入给出有依据的测试建议。",
        "language": language, "outputs": matrix["outputs"], "objects": objects,
    }), objects)
    by_address = {i["address"]: i for i in candidates}
    fields = []
    for suggestion in result["suggestions"]:
        item = by_address[suggestion["key"]]
        changes = suggestion["changes"]
        values = []
        for text in changes.get("alternative", "").splitlines():
            value = _parse_option(item, text)
            if _valid_option(item, value) and value not in values:
                values.append(value)
        if values:
            fields.append(dict(item, role="selected", options=values[:6], reason=suggestion["reason"],
                               label=changes.get("label", item["name"])[:100]))
    if not fields:
        raise ValueError("没有可用的建议值。请在 Excel 中选取输入并填写测试值。")
    source = manifest["source"]
    path = Path(source["step1_source_copy_path"])
    with closing(load_workbook(path, read_only=True)) as book:
        targets = {selector: actions._selector_address(book, selector) for selector in matrix["outputs"]}
    out = actions._evidence_dir(root, "recommend-")
    report = verify_and_save(path, source["workbook_sha256"], {"targets": targets, "trace": "selected", "goal": goal},
                             fields, language, log, out=out, origin="values")
    missing = set(by_address) - {i["address"] for i in report["fields"] if i["options"]}
    if missing:
        raise ValueError("以下已选输入没有通过 Excel 实算的建议值，草稿未修改 · " + ", ".join(sorted(missing)))
    for field in report["fields"]:
        by_address[field["address"]].update(options=field["options"], suggested=True, reason=field["reason"])
    matrix["recognition"] = studio_summary(report, language, out)


def _from_excel(root, manifest, body, language, log):
    outputs = body.get("outputs", "")
    auto = body.get("auto") is True
    selected = body.get("inputs", [])
    goal = body.get("message", "")
    if (not isinstance(selected, list) or len(selected) > 64 or not all(isinstance(a, str) for a in selected)
            or not isinstance(goal, str) or len(goal) > 2000):
        raise ValueError("请将识别范围缩小到 64 个输入以内。")
    choice = None
    source = manifest["source"]
    if auto and not outputs:
        from excel_to_act.views.studio_inputs import choose_output

        choice = choose_output(Path(source["step1_source_copy_path"]), source["workbook_sha256"], goal, language, log)
        outputs = choice["name"]
    matrix = _new(root, manifest, outputs, log)
    if choice:
        matrix["outputAdvice"] = [{"name": outputs, "reason": choice["reason"]}]
    if selected:
        missing = set(selected) - {i["address"] for i in matrix["inputs"]}
        if missing:
            raise ValueError("所选单元格不是这些输出依赖的源输入 · " + ", ".join(sorted(missing)))
        options = body.get("options", {})
        if not isinstance(options, dict) or options.keys() - set(selected):
            raise ValueError("请核对变化取值的输入地址。")
        for item in matrix["inputs"]:
            address = item["address"]
            item["enabled"] = address in selected
            if address in options:
                values = options[address]
                if (not isinstance(values, list) or not 1 <= len(values) <= 6
                        or not all(_valid_option(item, v) for v in values)):
                    raise ValueError(address + " · 请提供 1 至 6 个有效变化值。")
                item["options"] = list(dict.fromkeys(values))
    if auto and selected:
        _recognize(root, manifest, matrix, language, log, goal=goal)
    elif auto:
        from excel_to_act.views.studio_inputs import recommend, studio_summary

        out = actions._evidence_dir(root, "recommend-")
        evidence = recommend(Path(source["step1_source_copy_path"]), source["workbook_sha256"],
                             matrix["outputs"], goal, language, log, out=out, origin="matrix",
                             eligible={i["address"] for i in matrix["inputs"]}, choice=choice)
        verified = {i["address"]: i for i in evidence["fields"] if i["recommended"]}
        if not verified:
            raise ValueError("Excel 未验证出影响当前输出的业务输入。请核对输出或手选输入。")
        for item in matrix["inputs"]:
            match = verified.get(item["address"])
            item["enabled"] = bool(match)
            if match:
                item.update(name=match["label"] or item["name"], options=match["options"],
                            suggested=True, reason=match["reason"])
        matrix["recognition"] = studio_summary(evidence, language, out)
    matrix["cases"] = _generate(matrix["inputs"], matrix["seed"])
    _validate_cases(matrix, matrix["cases"], complete=False)
    return matrix


def _review(matrix, language, log, checks=None):
    fields = ("address", "name", "base", "bounds", "allowed", "whole", "dynamic", "literalChoices")
    inputs = [{k: i[k] for k in fields if k in i}
              for i in matrix["inputs"] if i["enabled"]]
    log("Codex 正在独立复核情景矩阵。")
    result = codex._validated(codex._invoke({
        "language": language, "outputs": matrix["outputs"], "inputs": inputs, "cases": matrix["cases"],
        "excel_checks": checks,
        "vectors": matrix.get("vectors", {}),
        "seed": matrix["seed"], "message": "请独立复核这份业务情景矩阵。",
        "task": "独立复核情景矩阵草案，核查源字段、基线、单项与联合变化、明显矛盾、遗漏及边界。"
                "values 只列变化项，其他项取基线。changedVectors 为对应向量相对基线的变化位置数。"
                "literalChoices 是动态下拉表中直接读取的常量选项，其他动态选项需另行核对。"
                "若有 excel_checks，按本次列举情景评价。validation_pass_count 是逐字段在 Excel 实算后"
                "有校验并通过的次数，未读到规则不代表不合法。同基线输出不必然表示错误。"
                "区分测试值和业务许可范围。仅评价矩阵的测试设计，"
                "无需证明业务正确性或已实算。请指出需要人工核对的内容。不要返回建议对象或替代人工确认。",
    }), [])
    if checks and (checks["invalid_inputs"] or checks["invalid_outputs"]):
        result["decision"] = "reject"
    return {"answer": result["answer"], "decision": result["decision"], **({"checks": checks} if checks else {})}


def run(root: Path, data: dict, body: dict, log):
    manifest, _ = wf.require_stage_approved(root, 2)
    path = actions._work_dir(root) / "matrix.json"
    saved = _read(path)
    matrix = _current(saved, manifest)
    revision = matrix.get("revision", "")
    if body.get("revision", "") != revision and not (body["op"] == "inspect" and not matrix):
        raise ValueError("情景矩阵已更新，请刷新。")
    op = body["op"]
    language = body.get("language", "zh-CN")
    if op == "baseline":
        if body.get("confirmed") is not True or not isinstance(body.get("outputs"), str) or not body["outputs"].strip():
            raise ValueError("请核对输出名称。")
        return actions._submit_inputs(root, manifest, body["outputs"], log, baseline=True)
    if op == "inspect":
        matrix = {**submitted_cases(data, log), "binding": _binding(manifest)}
    elif op == "generate":
        manifest_path = root / wf.MANIFEST_NAME
        original = data["live"]["manifest"]
        if wf.hash_file(manifest_path) != original or wf.load_workflow(root)[1] != manifest:
            raise ValueError("工作流已发生变化，请刷新")
        matrix = _from_excel(root, manifest, body, language, log)
        if saved:
            _check_generation(path, saved, manifest_path, original)
            wf._atomic_write(path.with_name(f"matrix-backup-{saved['revision']}.json"), wf.json_bytes(saved))
    elif not matrix:
        raise ValueError("请先生成情景矩阵。")
    elif matrix.get("published"):
        if op not in ("review", "recognize") or matrix["published"] != data["stages"][2]["jsonSha256"]:
            raise ValueError("已提交的情景只读，请重新读取当前设计。")
        current = submitted_cases(data, log)
        if op == "review":
            matrix["review"] = _review(current, language, log)
        else:
            _recognize(root, manifest, current, language, log)
            matrix["recognition"] = current["recognition"]
            matrix["inputs"] = current["inputs"]
    elif op == "confirm":
        review = matrix.get("review")
        if body.get("confirmed") is not True or not review or matrix.get("submitted"):
            raise ValueError("请先复核当前矩阵并确认提交。")
        if review.get("decision") != "approve":
            raise ValueError("请核对复核意见并重新复核。当前矩阵复核通过后才能提交。")
        _validate_cases(matrix, matrix["cases"], complete=True)
        from excel_to_act.views.studio_matrix_native import prepare_boundary

        files = {key: checked_path(ref, key) for key, ref in matrix["files"].items()}
        result = actions._checked(prepare_boundary(
            root, files["analysis"].parent, files["targets"], files["catalog"], matrix, log), log)
        matrix["submitted"] = wf.load_workflow(root)[1]["input_boundary"]["revision"]
    elif op in ("review", "diagnose"):
        from excel_to_act.views import studio_matrix_assist as assist

        _validate_cases(matrix, matrix["cases"], complete=op == "review")
        checks = assist.excel_checks(manifest, matrix, log) if body.get("excel") is True else None
        if op == "diagnose":
            return assist.diagnose(data, matrix, body.get("message", ""), language, checks)
        matrix["review"] = _review(matrix, language, log, checks)
    elif op in ("checkMappings", "fixMappings"):
        from excel_to_act.views.studio_matrix_native import mapping_gaps

        if not matrix.get("submitted"):
            raise ValueError("请从已提交的情景矩阵检查映射。")
        gaps = mapping_gaps(root, manifest, matrix, log)
        digest = wf.hash_bytes(wf.json_bytes(gaps))
        if op == "checkMappings":
            return {"mappingGaps": {"items": gaps, "digest": digest, "revision": revision}}
        if not gaps or body.get("confirmed") is not True or body.get("digest") != digest:
            raise ValueError("请重新检查并确认缺失的固定来源。")
        wf._atomic_write(actions._work_dir(root) / f"matrix-backup-{revision}.json", wf.json_bytes(matrix))
        matrix.setdefault("fixedMappings", []).extend(gaps)
        matrix.pop("review", None)
        matrix.pop("submitted")
    elif op == "repair":
        from excel_to_act.views.studio_matrix_assist import repaired

        if body.get("confirmed") is not True:
            raise ValueError("请确认草稿修改。")
        proposal = repaired(matrix, body["changes"])
        wf._atomic_write(actions._work_dir(root) / f"matrix-backup-{revision}.json", wf.json_bytes(matrix))
        matrix = proposal
        matrix.pop("review", None)
        matrix.pop("submitted", None)
        matrix.pop("recognition", None)
    elif op in ("recognize", "rebuild", "save"):
        if op == "recognize":
            _recognize(root, manifest, matrix, language, log)
        elif op == "rebuild":
            matrix.pop("recognition", None)
            selected = body["selected"]
            known = {i["address"] for i in matrix["inputs"]}
            if not isinstance(selected, dict) or selected.keys() - known or not 1 <= len(selected) <= 64:
                raise ValueError("请选择 1 至 64 个可变字段。")
            for item in matrix["inputs"]:
                item["enabled"] = item["address"] in selected
                if item["enabled"]:
                    options = selected[item["address"]]
                    if (not isinstance(options, list) or not 1 <= len(options) <= 6
                            or any(not _valid_option(item, v) for v in options)):
                        raise ValueError(item["address"] + " · 请提供 1 至 6 个有效变化值。")
                    if options != item["options"]:
                        item.pop("suggested", None)
                        item.pop("reason", None)
                    item["options"] = list(dict.fromkeys(options))
        else:
            _validate_cases(matrix, body["cases"], complete=False)
            matrix["cases"] = body["cases"]
        if op != "save":
            matrix["cases"] = _generate(matrix["inputs"], matrix["seed"])
        matrix.pop("review", None)
        matrix.pop("submitted", None)
    else:
        raise ValueError("不支持的情景操作。")
    matrix["revision"] = wf.hash_bytes(wf.json_bytes(matrix))
    payload = wf.json_bytes(matrix)
    if op == "generate":
        _check_generation(path, saved, manifest_path, original)
    elif op != "confirm" and wf.hash_file(root / wf.MANIFEST_NAME) != data["live"]["manifest"]:
        raise ValueError("工作流已发生变化，请刷新")
    wf._atomic_write(path, payload)
    if op == "confirm":
        return result
    return {"status": "pass", "count": len(matrix["cases"]), **({"review": matrix["review"]} if op == "review" else {})}
