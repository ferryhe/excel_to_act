"""Trace selected outputs, classify their sources and test one change at a time in Excel."""

from collections import Counter
from contextlib import closing
import json
from math import isclose, isfinite
from pathlib import Path
import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError

from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step3.calculation import CalculationBlocked, FormulaEvaluator
from excel_to_act.steps.native_policy import has_native_macro_policy
from excel_to_act.steps.step5.scenario_excel import capture_scenarios
from excel_to_act.views import studio_candidates as candidates, studio_codex as codex
from excel_to_act.views import studio_matrix as matrix
from excel_to_act.views.studio_actions import _selector_target
from excel_to_act.views.studio_excel import _suggest, defined_cells


def _static_sources(book, targets):
    # Unsupported evaluation functions can still have ordinary, resolvable Excel references.
    resolve = candidates._resolver(book)
    pending = list(targets)
    visited, sources, ranges = set(), {}, set()
    while pending:
        cell = pending.pop()
        if cell in visited or cell.data_type != "f":
            continue
        visited.add(cell)
        try:
            tokens = Tokenizer(getattr(cell.value, "text", cell.value)).items
        except (TokenizerError, IndexError, TypeError, ValueError):
            continue
        for token in tokens:
            if token.subtype != "RANGE" or not (ref := resolve(cell.parent.title, token.value)):
                continue
            sheet, left, top, right, bottom = ref
            if left != right or top != bottom:
                if ref in ranges:
                    continue
                ranges.add(ref)
            for source in candidates._members(book[sheet], left, top, right, bottom):
                if source.data_type == "f":
                    pending.append(source)
                elif candidates._raw(source):
                    sources.setdefault(candidates._address(source), candidates._address(cell))
    return sources


def _trace(source, selectors, eligible=None):
    with closing(FormulaEvaluator(source)) as evaluator:
        book = evaluator.workbook
        targets = dict(_selector_target(book, name) for name in selectors)
        cells = [book[sheet][local] for sheet, local in (a.rsplit("!", 1) for a in targets.values())]
        if not cells or any(c.data_type != "f" for c in cells):
            raise ValueError("请先确定公式输出。")
        tables, counts = Counter(), Counter()
        try:
            for cell in cells:
                evaluator.evaluate_cell(cell.parent.title, cell.row, cell.column)
            sources = {a: None for a, item in evaluator.cells.items() if item["role"] == "source_value"}
            for edge in evaluator.edges.values():
                key = edge["prerequisite"]
                if key in sources:
                    counts[key] += 1
                    if not sources[key]:
                        sources[key] = edge["consumer"]
                if edge["relationship"] in ("range_read", "lookup_table"):
                    tables[key] += 1
            method = "baseline"
        except (CalculationBlocked, RecursionError):
            sources = _static_sources(book, cells)
            method = "static"
        names = {v: k for k, v in defined_cells(book).items()}
        fields = []
        for address, used_by in sources.items():
            if eligible is not None and address not in eligible:
                continue
            sheet, local = address.rsplit("!", 1)
            cell = book[sheet][local]
            if (not candidates._raw(cell) or not matrix._compatible(cell.value, cell.value)
                    or evaluator._key(sheet, cell.row, cell.column) in evaluator.array_cells):
                continue
            labels = candidates._labels(book[sheet], cell)
            fields.append({"address": address, "name": names.get(address, ""), "labels": labels,
                           "base": cell.value, "usedBy": used_by, "directUses": counts[address]})
        # Repeated projection formulas can outnumber an important policy field's direct references.
        fields.sort(key=lambda i: (not i["labels"], -i["directUses"]))
        named = [i for i in fields if i["name"]]
        unnamed = [i for i in fields if not i["name"]]
        # The unnamed shortlist has its own budget, even in workbooks with hundreds of names.
        fields = named + unnamed[:64]
        for item in fields:
            sheet, local = item["address"].rsplit("!", 1)
            cell = book[sheet][local]
            limits = matrix._limits(cell)
            item.update(limits, options=matrix._options(cell, limits)[0])
        return {"targets": targets, "trace": method, "sourceCount": len(sources), "fields": fields,
                "namedCount": len(named), "unnamedCount": len(unnamed), "candidateCount": len(fields),
                "ranges": [key for key, _ in tables.most_common(12)]}


_ROLES = ("model_point", "conditional", "assumption", "product", "fixed")


def _classify(trace, goal, language):
    fields = {item["address"]: item for item in trace["fields"]}
    if not fields:
        raise ValueError("所选输出未追踪到可测试的原始输入。")
    schema = codex._schema(fields={"type": "array", "items": codex._schema(
        address=codex._TEXT, label=codex._TEXT, role={"type": "string", "enum": list(_ROLES)}, reason=codex._TEXT,
        values={"type": "array", "items": codex._TEXT})})
    result = codex._invoke({
        "task": "只分析已确定的 targets 的上游原始值。按业务重要性从 fields 返回最多 12 个代表性字段，"
                "优先列全逐保单或逐笔变化的 model_point（包括金额），与有特定开关才生效的 conditional 区分。"
                "注意区分主被保人和其他相关人的属性，有其他相关人属性时也列为 conditional 并扰动验证。"
                "分别列出有代表性的 assumption 定价假设、product 产品配置和 fixed 固定参数，不能当成逐笔输入。"
                "查表区、向量和列标题不作为逐笔输入。使用原 address，label 填简短业务名，reason 简述业务依据。"
                "为 model_point 和 conditional 各给 1 至 2 个单独变化的合法测试值，其他类别 values 为空。"
                "遵守 allowed、literalChoices、bounds、whole 及业务联动，尽量选接近基线的不同值。"
                "数值用原始比例，布尔值用 true/false。不要宣称已验证。",
        "message": goal, "language": language, **trace,
    }, response_schema=schema)
    if not isinstance(result, dict) or not isinstance(result.get("fields"), list):
        raise ValueError("Codex 未返回输入分类。")
    classified = {}
    for row in result["fields"]:
        if not isinstance(row, dict) or not isinstance(row.get("address"), str):
            continue
        address = row["address"]
        if (address not in fields or address in classified or row.get("role") not in _ROLES
                or not codex._short_text(row.get("reason"), 600) or not isinstance(row.get("values"), list)):
            continue
        item = fields[address]
        values = []
        if row["role"] in ("model_point", "conditional"):
            for text in row["values"]:
                if not isinstance(text, str):
                    continue
                value = matrix._parse_option(item, text)
                if matrix._valid_option(item, value) and value not in values:
                    values.append(value)
        label = row.get("label")
        classified[address] = {**item, "role": row["role"], "reason": row["reason"], "options": values[:2],
                               "label": label if codex._short_text(label, 100) else item["name"]}
        if len(classified) == 12:
            break
    if not classified:
        raise ValueError("Codex 未能将分类绑定到已追踪的输入。")
    return list(classified.values())


def _verify(source, digest, targets, fields, log, folder):
    base = {i["address"]: i["base"] for i in fields if i["options"]}
    probes = [(i, v) for i in fields for v in i["options"]]
    if not probes:
        raise ValueError("没有可用于 Excel 单变量验证的合法测试值，请明确业务输入或测试范围。")
    cases = [{"case_id": "baseline", "inputs": base, "rates": {}, "targets": targets}]
    for n, (item, value) in enumerate(probes, 1):
        cases.append({**cases[0], "case_id": f"probe_{n}", "inputs": {**base, item["address"]: value}})
    cases.append({**cases[0], "case_id": "restore"})
    log(f"Excel 正在副本中验证 {len(base)} 个字段、{len(probes)} 次单独变化，并复算基线。")
    folder.mkdir()
    try:
        capture_scenarios(source, cases, [], output=folder, check_validation=True)
    except ImportError as exc:
        raise ValueError("Excel 实算需要 Windows 桌面 Excel 和 pywin32。请安装 excel-to-act[excel]。") from exc
    results = []
    for case in cases:
        row = wf.read_json(folder / (case["case_id"] + ".json"))
        if (row["source_sha256"] != digest or row["inputs"] != case["inputs"]
                or row["case_id"] != case["case_id"] or row["targets"].keys() != targets.keys()
                or row.get("calculation_state") != 0 or not has_native_macro_policy(row)):
            raise ValueError("Excel 实算证据与待验证的工作簿、输入或输出不一致。")
        results.append(row)
    if wf.hash_file(source) != digest:
        raise ValueError("工作簿已变化，请重新提取。")

    def numeric(values):
        return all(type(v) in (int, float) and isfinite(v) for v in values.values())

    def changed(values):
        return [k for k, v in values.items() if not isclose(v, baseline[k], rel_tol=1e-10, abs_tol=1e-12)]

    baseline = results[0]["targets"]
    restored = results[-1]["targets"]
    if not numeric(baseline) or not numeric(restored) or changed(restored):
        raise ValueError("Excel 基线非数值或恢复后发生变化，无法确认单变量影响。")
    if any(v is False for v in results[0]["validation"].values()):
        raise ValueError("Excel 基线未通过输入有效性检查，请核对初始值。")
    for item in fields:
        item.update(options=[], tests=[], recommended=False)
    for (item, value), row in zip(probes, results[1:-1], strict=True):
        outputs = row["targets"]
        valid = not any(v is False for v in row["validation"].values())
        if any(item.get(k) for k in ("dynamic", "allowed", "bounds")):
            valid = valid and row["validation"].get(item["address"]) is True
        valid = valid and numeric(outputs)
        affected = changed(outputs) if valid else []
        item["tests"].append({"case": row["case_id"], "value": value, "outputs": outputs,
                              "valid": valid, "changed": affected})
        if affected:
            item["options"].append(value)
            item["recommended"] = item["role"] == "model_point"
    return baseline


def verify_and_save(source, digest, trace, fields, language, log, *, out, origin):
    if wf.hash_file(source) != digest:
        raise ValueError("工作簿已变化，请重新提取。")
    native = out / "native"
    baseline = _verify(source, digest, trace["targets"], fields, log, native)
    report = {**trace, "schema": "step3.input_recommendation.v1", "source_sha256": digest,
              "origin": origin, "fields": fields, "baseline": baseline,
              "restored": wf.read_json(native / "restore.json")["targets"],
              "records": {p.name: wf.hash_file(p) for p in sorted(native.glob("*.json"))}}
    wf._atomic_write(out / "report.md", details(report, language).encode("utf-8"))
    report["report_sha256"] = wf.hash_file(out / "report.md")
    wf._atomic_write(out / "recommendation.json", wf.json_bytes(report))
    log(f"Excel · {out / 'report.md'}")
    return report


def recommendation_intent(message, language, *, invoke=None):
    schema = codex._schema(intent={"type": "string", "enum": ["verify_inputs", "chat"]}, target=codex._TEXT)
    result = (invoke or codex._invoke)({
        "task": "只判断本条消息的意图。用户明确要求开展一次新推荐、倒推或实算验证时，选择 verify_inputs。"
                "只问哪些输入影响某个输出、公式和依据在哪、核对或查看既有证据时，选择 chat。"
                "例如‘先识别影响 GP 的输入，分类后用 Excel 实算’。如明确指定单个输出名称或 Sheet!地址，"
                "target 原文返回该名称或地址，其他情况返回空字符串。问答、解释、只讨论不实算、"
                "只找输出、修改或配置现有输入或情景、复核和修复选 chat。",
        "message": message, "language": language,
    }, response_schema=schema)
    if not isinstance(result, dict) or result.get("intent") not in ("verify_inputs", "chat"):
        raise ValueError("请明确是否需要独立识别并验证输入。")
    if result["intent"] == "chat":
        return None
    target = result.get("target")
    return [target] if isinstance(target, str) and target and target in message else []


def studio_summary(report, language, out):
    digest = wf.hash_file(out / "recommendation.json")
    return summary(report, language) + f"\n\n[excel-evidence:{out.name}:{digest}]"


def _verified_evidence(root, run, source_digest, *, digest=None, target=None):
    if not re.fullmatch(r"recommend-[a-zA-Z0-9_-]+", run):
        raise ValueError("无效的实算记录。")
    folder = root.parent / f".{root.name}-studio-evidence" / run
    path = folder / "recommendation.json"
    if folder.resolve() != folder or path.resolve() != path:
        raise ValueError("实算记录已变化。")
    raw = path.read_bytes()
    actual_digest = wf.hash_bytes(raw)
    if digest is not None and digest != actual_digest:
        raise ValueError("实算记录已变化。")
    report = json.loads(raw)
    if report["source_sha256"] != source_digest:
        raise ValueError("工作簿或 Excel 实算证据不一致。")
    if target is not None:
        targets = report.get("targets")
        if not isinstance(targets, dict):
            return None
        selectors = [name for name, address in targets.items() if target in (name, address)]
        if len(selectors) != 1:
            return None
    else:
        selectors = []
    markdown = folder / "report.md"
    native = folder / "native"
    if (markdown.resolve() != markdown or native.resolve() != native
            or wf.hash_file(markdown) != report["report_sha256"]
            or any(Path(k).name != k or (native / k).resolve() != native / k
                   or wf.hash_file(native / k) != v for k, v in report["records"].items())):
        raise ValueError("工作簿或 Excel 实算证据不一致。")
    return folder, report, actual_digest, next(iter(selectors), None)


def read_evidence(root, run, digest):
    source = wf.load_workflow(root)[1]["source"]["workbook_sha256"]
    folder, _, _, _ = _verified_evidence(root, run, source, digest=digest)
    return (folder / "report.md").read_text(encoding="utf-8")


def saved_input_verification(root, source, target):
    """Read the latest verified workbook-bound receipt for an exact selector or address."""
    parent = root.parent / f".{root.name}-studio-evidence"
    if not parent.is_dir() or parent.resolve() != parent:
        return None
    for folder in sorted((item for item in parent.glob("recommend-*") if item.is_dir()),
                         key=lambda item: (item.stat().st_mtime_ns, item.name), reverse=True):
        try:
            evidence = _verified_evidence(root, folder.name, source, target=target)
            if evidence is None:
                continue
            _, report, digest, selector = evidence
            if report["schema"] != "step3.input_recommendation.v1":
                continue

            def recorded(case, output):
                name = case + ".json"
                expected = report["records"][name]
                native = folder / "native" / name
                raw = native.read_bytes()
                if wf.hash_bytes(raw) != expected:
                    raise ValueError("Excel 实算记录已变化。")
                row = json.loads(raw)
                if (row["case_id"] != case or row["source_sha256"] != source or row["calculation_state"] != 0
                        or not has_native_macro_policy(row) or row["targets"][selector] != output):
                    raise ValueError("工作簿或 Excel 实算证据不一致。")
                return row

            baseline = recorded("baseline", report["baseline"][selector])
            restored = recorded("restore", report["restored"][selector])
            if restored["inputs"] != baseline["inputs"]:
                continue
            rows = []
            for field in report["fields"]:
                address = field["address"]
                for test in field["tests"]:
                    case = test["case"]
                    probe = recorded(case, test["outputs"][selector])
                    if (address not in baseline["inputs"] or baseline["inputs"][address] != field["base"]
                            or probe["inputs"] != {**baseline["inputs"], address: test["value"]}):
                        raise ValueError("Excel 实算输入与回执不一致。")
                    value = probe["targets"][selector]
                    valid = test["valid"] is True and not any(flag is False for flag in probe["validation"].values())
                    changed = valid and not isclose(value, baseline["targets"][selector], rel_tol=1e-10, abs_tol=1e-12)
                    rows.append({"address": address, "case": case, "base": baseline["inputs"][address],
                                 "value": probe["inputs"][address], "excel": value, "valid": valid, "changed": changed})
            if rows:
                return {"scope": "input_verification", "workbookSha256": source, "sourceSha256": digest,
                        "run": folder.name, "target": selector, "targetAddress": report["targets"][selector],
                        "baseline": report["baseline"][selector], "restored": report["restored"][selector],
                        "rows": rows}
        except (OSError, ValueError, KeyError, TypeError):
            continue
    return None


def choose_output(source, digest, goal, language, log):
    log("Codex 正在根据工作簿公式独立选择主输出。")
    facts = candidates.scan(source, digest)
    advice = _suggest(facts["outputs"], None, {"locale": language, "message": goal}, facts["unresolvedFormulas"])
    if not advice["suggestions"]:
        raise ValueError("未能确定业务主输出。请指定名称或公式单元格。")
    choice = advice["suggestions"][0]
    row = next(row for row in facts["outputs"] if row["address"] == choice["address"])
    return {"name": choice["name"] or choice["address"], "reason": choice["reason"],
            "downstream": row.get("otherSheetCalculations", {})}


def recommend(source, digest, selectors, goal, language, log, *, out, origin, eligible=None, choice=None):
    if wf.hash_file(source) != digest:
        raise ValueError("工作簿已变化，请重新提取。")
    if not selectors:
        choice = choose_output(source, digest, goal, language, log)
        selectors = [choice["name"]]
    log("正在从输出倒推原始输入 · " + ", ".join(selectors))
    trace = _trace(source, selectors, eligible)
    log(f"Codex 正在分类 · {trace['sourceCount']} 个源单元格，{len(trace['fields'])} 个候选。")
    fields = _classify(trace, goal, language)
    trace.update(goal=goal)
    if choice:
        trace.update(downstream=choice["downstream"], outputReason=choice["reason"])
    return verify_and_save(source, digest, trace, fields, language, log, out=out, origin=origin)


def summary(report, language):
    en = language == "en"
    labels = dict(zip(_ROLES, ("Model point", "Conditional", "Assumption", "Product rule", "Fixed")
                      if en else ("业务输入", "条件输入", "定价假设", "产品配置", "固定参数"), strict=True))
    labels["selected"] = "User selection" if en else "手选字段"
    targets = report["targets"]
    lines = [f"**{key}** · {address} · Excel {report['baseline'][key]:.9g}" for key, address in targets.items()]
    if report.get("outputReason"):
        lines.append(report["outputReason"])
    if report.get("downstream"):
        lines.append(("Used in calculations on " if en else "作为计算输入供下列表使用 · ")
                     + ", ".join(report["downstream"]))
    if report["trace"] == "static":
        lines.append("Static references only. Dynamic inputs may be missing." if en
                     else "本次仅能静态追踪，动态引用可能有遗漏。")
    lines.extend(["", "**Verified inputs**" if en else "**Excel 实算验证通过的业务输入**"])
    if not any(i["recommended"] or (i["role"] == "selected" and i["options"]) for i in report["fields"]):
        lines.append("No verified business inputs." if en else "本次没有验证通过的业务输入。")
    others = []
    for item in report["fields"]:
        name = item.get("label") or item["name"] or next(iter(item.get("labels", [])), "")
        label = f"{name} ({item['address']})"
        if item["recommended"] or (item["role"] == "selected" and item["options"]):
            test = next(t for t in item["tests"] if t["changed"])
            values = ", ".join(f"{k} {test['outputs'][k]:.9g}" for k in test["changed"])
            lines.append(f"- {label} · {item['base']} → {test['value']} · {values}")
        else:
            note = labels[item["role"]]
            if item["tests"]:
                if item["options"]:
                    note += " · changed" if en else " · 有影响"
                elif any(t["valid"] for t in item["tests"]):
                    note += " · unchanged in test" if en else " · 本次未观察到变化"
                else:
                    note += " · invalid test" if en else " · 测试无效"
            others.append(f"- {label} · {note}")
    if others:
        lines.extend(["", "**Other sources**" if en else "**其他来源，未自动选入**", *others])
    if report.get("ranges"):
        lines.append(("Referenced ranges · " if en else "引用区域示例 · ") + ", ".join(report["ranges"][:3]))
    count = sum(len(i["tests"]) for i in report["fields"])
    lines.append(f"Excel ran {count} single changes and verified the restored baseline." if en
                 else f"Excel 完成 {count} 次单变量测试，恢复原值后已核对基线。")
    return "\n".join(lines)


def details(report, language):
    en = language == "en"
    lines = [summary(report, language), "", "## Excel", "",
             "| Case | Field | Role | Base | Test | Output | Result |" if en else
             "| 编号 | 输入 | 分类 | 原值 | 测试值 | 实算输出 | 结果 |", "|---|---|---|---|---|---|---|"]
    for item in report["fields"]:
        for test in item["tests"]:
            status = (("Invalid" if en else "无效") if not test["valid"] else
                      ("Changed" if en else "有变化") if test["changed"] else ("Unchanged" if en else "无变化"))
            values = ", ".join(f"{k}={v}" for k, v in test["outputs"].items())
            row = [test["case"], item["address"], item["role"], item["base"], test["value"], values, status]
            lines.append("| " + " | ".join(str(x).replace("|", "\\|").replace("\n", " ") for x in row) + " |")
    if "candidateCount" in report:
        lines.extend(["", f"{report['sourceCount']} sources · {report['candidateCount']} candidates"
                      f" · {report['namedCount']} named · {report['candidateCount'] - report['namedCount']} unnamed"])
    lines.extend(["", "Baseline · " + str(report["baseline"]), "Restore · " + str(report["restored"]),
                  "Source SHA-256 · " + report["source_sha256"], "Origin · " + report["origin"]])
    return "\n".join(lines) + "\n"
