"""Read a bounded window of the sealed workbook without evaluating its contents."""

from contextlib import closing
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import CellCoordinatesException

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step3.naming import workbook_names
from excel_to_act.views import studio_codex as codex
from excel_to_act.views.studio_actions import _selector_address
from excel_to_act.views.studio_candidates import output_candidates, scan


def read_formula_capabilities(root: Path, *, manifest: str, authorize=None, **options) -> dict:
    from excel_to_act.report.capabilities import capability_report

    def check():
        current = wf.hash_file(root / wf.MANIFEST_NAME)
        if authorize:
            authorize(current)
        if current != manifest:
            raise ValueError("工作流版本已变更，请刷新工作台。")

    check()
    _, saved = wf.load_workflow(root)
    source = saved["source"]
    if wf.workflow_origin(saved) != "native" or not source.get("step1_source_copy_path"):
        raise ValueError("当前项目没有可浏览的封存工作簿。")
    report = capability_report(Path(source["step1_source_copy_path"]),
                               expected_sha256=source["workbook_sha256"], **options)
    check()
    return report


def defined_cells(book):
    result = {}
    for name in book.defined_names:
        try:
            result[name] = _selector_address(book, name)
        except (ValueError, TypeError, AttributeError, CellCoordinatesException):
            continue
    return result


def display_names(source, digest, calculations, *, inputs=None, headers=None):
    try:
        if wf.hash_file(source) != digest:
            return {}
        groups = [obj["output"]["sources"] for obj in calculations.values()]
        groups.extend(obj["value"]["sources"] for obj in (inputs or {}).values())
        return workbook_names(source, groups, headers)
    except (OSError, ValueError, KeyError, BadZipFile):
        return {}


def _formula(cell):
    if cell.data_type != "f":
        return ""
    return cell.value if isinstance(cell.value, str) else getattr(cell.value, "text", "") or ""


def _window_end_row(row):
    return min(1048576, row + 31)


def _window(book, source, sheet, row, column, names):
    ws = book[sheet]
    if ws.max_row is None or ws.max_column is None:
        ws.calculate_dimension(force=True)
    end_row, end_col = _window_end_row(row), min(16384, column + 13)
    bounds = dict(min_row=row, min_col=column, max_row=end_row, max_col=end_col)
    labels = {}
    for name, address in names.items():
        labels.setdefault(address, []).append(name)
    cells = []
    with closing(load_workbook(source, read_only=True, data_only=True, keep_links=False)) as saved:
        for formulas, values in zip(ws.iter_rows(**bounds), saved[sheet].iter_rows(**bounds), strict=True):
            for cell, cached in zip(formulas, values, strict=True):
                if cell.value is None:
                    continue
                address = f"{sheet}!{cell.coordinate}"
                value = cached.value if cell.data_type == "f" else cell.value
                cells.append({"address": address, "row": cell.row, "column": cell.column,
                              "value": "" if value is None else str(value), "formula": _formula(cell),
                              "names": labels.get(address, []),
                              **({"input": True} if cell.data_type not in ("f", "e")
                                 and type(value) in (bool, float, int, str)
                                 and (not isinstance(value, str) or (0 < len(value.strip()) <= 255
                                      and not value.lstrip().startswith("="))) else {})})
    return {"sheet": sheet, "sheets": book.sheetnames, "row": row, "column": column,
            "rowCount": end_row - row + 1, "columnCount": end_col - column + 1,
            "maxRow": ws.max_row or 1, "maxColumn": ws.max_column or 1, "cells": cells,
            "names": [{"name": k, "address": v} for k, v in names.items()]}


def _suggest(candidates, sheet, body, unresolved):
    message = body.get("message", "")
    if not isinstance(message, str) or len(message) > 2000:
        raise ValueError("请将选取目标控制在 2000 字以内。")
    ordered = output_candidates(candidates, message, 120, active=body.get("active"), sheet=sheet)
    scope = {str(n): item for n, item in enumerate(ordered, 1)}
    if not scope:
        raise ValueError("未找到可推荐的公式。请切换到结果区域再试。")
    schema = codex._schema(answer=codex._TEXT, suggestions={"type": "array", "items": codex._schema(
        id=codex._TEXT, reason=codex._TEXT)})
    reply = codex._invoke({
        "task": "为 Excel 转换选择业务主输出，只从 candidates 选择单个数值公式。"
                "默认返回一个原始 id 和具体理由，明确要求多个输出时按优先级最多返回 8 个。"
                "若没有合适输出，返回空数组。说明依据和需要人工核对的地方。不要替用户决定或批准。"
                + codex._OUTPUT_GUIDANCE,
        "language": body.get("locale"), "message": message or "推荐一个主输出并说明理由。",
        "sheet": sheet, "active": next((k for k, x in scope.items() if x["address"] == body.get("active")), None),
        "candidates": scope, "unresolvedFormulas": unresolved,
    }, response_schema=schema)
    if (not isinstance(reply, dict) or not codex._short_text(reply.get("answer"), 10000)
            or not isinstance(reply.get("suggestions"), list)):
        raise ValueError("Codex 的回复缺少有效结论。")
    chosen = {}
    for suggestion in reply["suggestions"]:
        if not isinstance(suggestion, dict) or not codex._short_text(suggestion.get("reason"), 2000):
            continue
        row = scope.get(str(suggestion.get("id")))
        if row and row["address"] not in chosen:
            chosen[row["address"]] = {key: row[key] for key in ("name", "address", "formula")}
            chosen[row["address"]]["reason"] = suggestion["reason"]
        if len(chosen) >= (8 if message.strip() else 1):
            break
    return {"answer": reply["answer"], "suggestions": list(chosen.values())}


def read_excel(root: Path, body: dict) -> dict:
    if wf.hash_file(root / wf.MANIFEST_NAME) != body.get("manifest"):
        raise ValueError("工作流已发生变化，请刷新")
    _, manifest = wf.load_workflow(root)
    source = Path(manifest["source"]["step1_source_copy_path"])
    digest = manifest["source"]["workbook_sha256"]
    if wf.hash_file(source) != digest:
        raise ValueError("工作簿已变化，请重新提取。")
    row, column = body.get("row", 1), body.get("column", 1)
    if (type(row) is not int or type(column) is not int or not 1 <= row <= 1048576 or not 1 <= column <= 16384
            or body.get("op") not in ("grid", "suggest")):
        raise ValueError("请选择有效的 Excel 区域。")
    with closing(load_formula_workbook(source, read_only=True, keep_links=False, row_limit=_window_end_row(row))) as book:
        names = defined_cells(book)
        sheet = body.get("sheet") or book.active.title
        if sheet not in book.sheetnames:
            raise ValueError("请选择有效的 Excel 工作表。")
        if body["op"] == "grid":
            return _window(book, source, sheet, row, column, names)
        grid = _window(book, source, sheet, row, column, names)
        cells = grid["cells"]
        focus = next((c for c in cells if c["address"] == body.get("active")), None)
        if focus:
            cells.sort(key=lambda c: abs(c["row"] - focus["row"]) + abs(c["column"] - focus["column"]))
    facts = scan(source, digest)
    outputs = facts["outputs"]
    known = {c["address"] for c in outputs}
    nearby = [{"name": "", "address": c["address"], "formula": c["formula"][:600], "terminal": False}
              for c in cells if c["address"] not in known and c["formula"]]
    return _suggest(nearby[:24] + outputs, sheet, body, facts["unresolvedFormulas"])
