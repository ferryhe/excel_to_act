"""Replay the recorded ten-template challenge. Never execute model-supplied text."""

import argparse
import hashlib
import json
import math
import re
from decimal import ROUND_HALF_UP, Decimal, localcontext
from fractions import Fraction
from pathlib import Path
from types import SimpleNamespace

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

TOL = Decimal("1e-8")
ARMS = ("original", "rule", "agent")
DIGESTS = {
    "repair-prompt.txt": "eb084075e8ff392b8742cbc11e545ecf3e2452b2b58b94164bae93c7ace951a0",
    "repair-response.txt": "5408c57ff6af5ef4762cee70994ce9c28e42d6b0e9f4ad46bab6c8ff7d9d203e",
}
# Values were selected after seeing the response. Strings preserve decimal inputs.
INPUTS = {
    "n": ("期初在保", "件", "100", "0", "80"),
    "q": ("死亡概率", "每月", "0.2", "0", "1"),
    "death": ("死亡件数", "件", "20", "0", "80"),
    "lapse": ("生存后退保概率", "每月", "0.25", "0", "1"),
    "cash": ("期初现金流", "元", "125", "100", "100"),
    "rate": ("当期有效利率", "每月", "0.25", "0", "-0.1"),
    "period": ("月序号", "月", "1", "12", "13"),
    "prem": ("保费", "元", "120", "90", "120"),
    "money": ("待舍入金额", "元", "1.125", "-1.125", "0"),
    "cap": ("给付上限", "元", "80", "80", "80"),
    "claim": ("索赔", "元", "50", "80", "95"),
    "expense": ("费用", "元", "10", "10", "35"),
}


def round_excel(x, digits):
    """Tie away from zero for these decimal literals, not a full Excel runtime."""
    scale = 10**digits
    y = Fraction(str(abs(x))) * scale + Fraction(1, 2)
    return math.copysign(math.floor(y) / scale, x)


# Each key has exactly one manually transcribed implementation. The original
# snippets and all ten reviewed answers come from the two digest-pinned files.
IMPLEMENTATIONS = {
    "n*q": lambda x: x.n * x.q,
    "n-death*(1-lapse)": lambda x: x.n - x.death * (1 - x.lapse),
    "(n-death)*(1-lapse)": lambda x: (x.n - x.death) * (1 - x.lapse),
    "cash/(1+rate)**period": lambda x: x.cash / (1 + x.rate) ** x.period,
    "cash/(1+rate)**(period-1)": lambda x: x.cash / (1 + x.rate) ** (x.period - 1),
    "prem if period<=12 else 0": lambda x: x.prem if x.period <= 12 else 0,
    "round(money,2)": lambda x: round(x.money, 2),
    "round_excel(money,2)": lambda x: round_excel(x.money, 2),
    "0 if n==0 else death/n": lambda x: 0 if x.n == 0 else x.death / x.n,
    "max(cap,claim)": lambda x: max(x.cap, x.claim),
    "min(cap,claim)": lambda x: min(x.cap, x.claim),
    "prem-claim-expense": lambda x: x.prem - x.claim - x.expense,
    "n*lapse": lambda x: x.n * x.lapse,
    "n*(1-q)*lapse": lambda x: x.n * (1 - x.q) * x.lapse,
    "max(0,n-death)": lambda x: max(0, x.n - x.death),
}
# Fixed source formulas only. Replace variable tokens with quoted, sheet-qualified
# cell references so the workbook needs neither named ranges nor external links.
TEMPLATES = [
    ("死亡件数", "=n*q"),
    ("期末在保", "=(n-death)*(1-lapse)"),
    ("期初现值", "=cash/(1+rate)^(period-1)"),
    ("首年保费", "=IF(period<=12,prem,0)"),
    ("金额取分", "=ROUND(money,2)"),
    ("死亡比例", "=IF(n=0,0,death/n)"),
    ("限额给付", "=MIN(cap,claim)"),
    ("净现金流", "=prem-claim-expense"),
    ("退保件数", "=n*(1-q)*lapse"),
    ("剩余件数", "=MAX(0,n-death)"),
]


def reference(x):
    """Independent decimal equations. Do not call the candidate implementations."""
    survivors = x.n - x.death
    pv = x.cash
    for _ in range(1, int(x.period)):
        pv /= 1 + x.rate
    return (
        x.n * x.q,
        survivors - survivors * x.lapse,
        pv,
        Decimal(0) if x.period > 12 else x.prem,
        x.money.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
        x.death / x.n if x.n else Decimal(0),
        x.claim if x.claim < x.cap else x.cap,
        x.prem - (x.expense + x.claim),
        (x.n - x.n * x.q) * x.lapse,
        survivors if survivors > 0 else Decimal(0),
    )


def read_record(filename):
    text = Path(__file__).with_name(filename).read_text(encoding="utf-8")
    if hashlib.sha256(text.encode()).hexdigest() != DIGESTS[filename]:
        raise ValueError(f"Record changed, review manually: {filename}")
    return text.splitlines()


def replay():
    prompt = read_record("repair-prompt.txt")[1:]
    answer = read_record("repair-response.txt")
    cases = {k: {name: v[j] for name, v in INPUTS.items()} for j, k in enumerate("ABC", 2)}
    refs = {
        k: reference(SimpleNamespace(**{n: Decimal(v) for n, v in case.items()}))
        for k, case in cases.items()
    }
    rows = []
    failed = {a: set() for a in ARMS}
    for i, ((label, formula), src, dst) in enumerate(zip(TEMPLATES, prompt, answer, strict=True)):
        key = f"{i+1:02d}"
        source, original = src.split(" | ")
        id_out, edited = dst.split("|")
        if source != f"{key} {formula}" or id_out != key:
            raise ValueError(f"ID or source mismatch at {key}")
        texts = (original, original.replace("round(", "round_excel("), edited)
        for j, (group, case) in enumerate(cases.items()):
            values = SimpleNamespace(**{n: float(v) for n, v in case.items()})
            values.period = int(case["period"])
            col = "EFG"[j]
            links = {name: f"'输入'!${col}${r}" for r, name in enumerate(INPUTS, 8)}
            excel = re.sub(r"[a-z]+", lambda m: links[m[0]], formula)
            ref = refs[group][i]
            result = {
                "id": key, "label": label, "case": group, "excel_cell": f"E{8+len(rows)}",
                "formula": excel, "decimal": str(ref),
            }
            for arm, text in zip(ARMS, texts, strict=True):
                value = IMPLEMENTATIONS[text](values)
                error = abs(Decimal(value) - ref)
                passed = error <= TOL
                result[arm] = {
                    "expression": text, "value": value, "abs_error": str(error), "pass": passed,
                }
                if not passed:
                    failed[arm].add(key)
            rows.append(result)
    summary = {
        a: {
            "failed_ids": sorted(failed[a]),
            "failed_cases": sum(not r[a]["pass"] for r in rows),
            "fixed_vs_original": sorted(failed["original"] - failed[a]),
            "regressed_vs_original": sorted(failed[a] - failed["original"]),
        } for a in ARMS
    }
    expected = (["02", "03", "05", "07", "09"], ["02", "03", "07", "09"], [])
    for arm, ids, count in zip(ARMS, expected, (10, 8, 0), strict=True):
        if failed[arm] != set(ids) or summary[arm]["failed_cases"] != count:
            raise ValueError(f"Results differ from the published challenge: {arm}")
    return {
        "records_sha256_lf": DIGESTS, "inputs": cases, "absolute_tolerance": str(TOL),
        "desktop_excel_run": False, "reference": "Decimal (50 significant digits)",
        "summary": summary, "rows": rows,
    }


def line(sheet, row, values, *, heading=False):
    sheet.row_dimensions[row].height = 14
    for col, value in enumerate(values, 2):
        cell = sheet.cell(row, col, value)
        cell.alignment = Alignment(vertical="center", horizontal="center" if heading else None)
        cell.font = Font(name="Helvetica Neue", size=10, color="233B50", bold=heading)
        if heading:
            cell.fill = PatternFill("solid", fgColor="F2F2F2")
    if heading:
        sheet.cell(row, 1, "x").font = Font(name="Helvetica Neue", size=10, color="C9D3DB")
        sheet.cell(row, 1).alignment = Alignment(vertical="center")


def initialize(sheet, title, widths):
    sheet.sheet_view.showGridLines = False
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    for side in ("left", "right", "top", "bottom"):
        setattr(sheet.page_margins, side, 0.25)
    for j, width in enumerate([2.83203125, *widths], 1):
        sheet.column_dimensions[get_column_letter(j)].width = width
        if j > 1:
            sheet.cell(2, j).border = Border(bottom=Side(style="thin", color="AEC6D4"))
            sheet.cell(2, j).alignment = Alignment(vertical="center")
    sheet.row_dimensions[2].height = 24
    sheet["B2"] = title
    sheet["B2"].font = Font(name="Helvetica Neue", size=14, bold=True, color="233B50")
    sheet["B2"].alignment = Alignment(vertical="center", horizontal="left")
    line(sheet, 3, [sheet.title])


def workbook(path, rows):
    book = Workbook()
    book.calculation.calcMode = "autoNoTable"
    book.calculation.fullCalcOnLoad = True
    book.calculation.iterate = False
    out = book.active
    out.title = "核对"
    inp = book.create_sheet("输入")
    help_tab = book.create_sheet("START.HERE")
    initialize(inp, "三组合成输入", [16, 26, 13, 16, 16, 16, 16])
    inp.freeze_panes = "E8"
    inp.print_title_rows = "1:7"
    line(inp, 5, ["原值检查", '=IF(COUNTIFS(H8:H19,"原值")=ROWS(H8:H19),"原始输入","请还原")'])
    headings = ["变量", "含义", "单位", "A", "B", "C"]
    line(inp, 7, [*headings, "逐行检查"], heading=True)
    line(inp, 22, ["原始快照", "下表仅供复原，请勿改动"])
    line(inp, 23, headings, heading=True)
    for r, (name, (label, unit, *nums)) in enumerate(INPUTS.items(), 8):
        items = [name, label, unit, *map(float, nums)]
        check = (
            f'=IF(AND(COUNT(E{r}:G{r})=3,E{r}=E{r+16},F{r}=F{r+16},G{r}=G{r+16}),'
            '"原值","请还原")'
        )
        line(inp, r, [*items, check])
        inp[f"H{r}"].alignment = Alignment(horizontal="center", vertical="center")
        line(inp, r + 16, items)
        for col in "EFG":
            cell = inp[f"{col}{r}"]
            cell.fill = PatternFill("solid", fgColor="FFF2CC")
            cell.font = Font(name="Helvetica Neue", size=10, color="1949A4")
            fmt = "0.0%" if unit == "每月" else ("0.000" if name == "money" else "#,##0")
            cell.number_format = inp[f"{col}{r+16}"].number_format = fmt

    initialize(out, "合成迁移实验的逐项核对", [12, 21, 10, 16, 16, 16, 16, 16, 13, 13, 13, 13])
    out.freeze_panes = "E8"
    out.print_title_rows = "1:7"
    line(out, 5, ["输入", "='输入'!C5", None, "绝对容差", float(TOL)])
    out["F5"].number_format = "0.0E+00"
    line(out, 6, ["E 列为原公式，F 至 I 列为固定快照。右侧四项分别对照 F 列。请在桌面 Excel 重算，尤其核查 E21 的负数舍入。"])
    line(out, 7, [
        "模板", "业务量", "组", "Excel", "Decimal", "原式", "规则", "Agent",
        "核 Excel", "核原式", "核规则", "核 Agent",
    ], heading=True)
    for r, item in enumerate(rows, 8):
        checks = [
            f'=IF($C$5<>"原始输入","请还原",IF(COUNT({c}{r},F{r},$F$5)<>3,"缺值",'
            f'IF(ABS({c}{r}-F{r})<=$F$5,"一致","差异")))'
            for c in "EGHI"
        ]
        line(out, r, [
            item["id"], item["label"], item["case"], item["formula"], float(item["decimal"]),
            *(item[a]["value"] for a in ARMS), *checks,
        ])
        for c in "EFGHI":
            out[f"{c}{r}"].number_format = "0.00000000"
        for c in "JKLM":
            out[f"{c}{r}"].alignment = Alignment(horizontal="center", vertical="center")
        if (r - 8) % 3 == 0:
            for cell in out[r][1:]:
                cell.border = Border(top=Side(style="thin", color="C5D5DF"))
    out.conditional_formatting.add("J8:M37", FormulaRule(
        formula=['J8<>"一致"'], font=Font(color="922B21", bold=True),
        fill=PatternFill("solid", fgColor="FCE7E1"),
    ))
    line(out, 39, ["统计量", "计数口径", "Excel", "原式", "规则", "Agent"], heading=True)
    line(out, 40, ["差异行数", "逐行，分母 30"])
    line(out, 41, ["失败模板", "三组必过，分母 10"])
    for src, dest in zip("JKLM", "DEFG", strict=True):
        area = f"{src}8:{src}37"
        out[f"{dest}40"] = (
            f'=IF(COUNTIFS({area},"一致")+COUNTIFS({area},"差异")=ROWS({area}),'
            f'COUNTIFS({area},"差异"),"待核")'
        )
        terms = [f'MIN(1,COUNTIFS({src}{r}:{src}{r+2},"差异"))' for r in range(8, 38, 3)]
        out[f"{dest}41"] = f'=IF({dest}40="待核","待核",SUM({",".join(terms)}))'
        for r in (40, 41):
            out[f"{dest}{r}"].font = Font(name="Helvetica Neue", size=10, bold=True)
            out[f"{dest}{r}"].alignment = Alignment(vertical="center", horizontal="right")
    initialize(help_tab, "Start here | For your agent (and you)", [22, 101])
    help_tab.sheet_properties.tabColor = "748994"
    for r, data in enumerate([
        ("范围", "十条独立公式各用 A、B、C 三组数。数值在收到修复意见后选定。"),
        ("原生复核", "在桌面 Excel 副本中完全重算。核对 E8:E37 与 JSON 的 decimal 字段。"),
        ("读数", "核对第 40 行统计差异观测，第 41 行统计至少有一组差异的模板。"),
        ("单位", "01、02、09、10 为件数，06 为比例，其余为元。各行相互独立。"),
        ("试改与复原", "只改输入 E8:G19，核对 E 列随之重算。将 E24:G35 的值复制回原区以恢复。"),
        ("记录", "repair.py 生成快照。新输入下应重新计算三臂与参考，原快照不能沿用。"),
        ("负数舍入", "核对 E21 的预期值为 -1.13。非微软预览可能得 -1.12，保留差异并核查重算环境。"),
        ("边界", "脚本不调用桌面 Excel。样例未估计生产降错率。详见 repair-checks.md。"),
    ], 5):
        line(help_tab, r, data)
    book.save(path)
    # Confirm serialized formula bindings only. This does not calculate Excel.
    saved = load_workbook(path, read_only=True)
    try:
        cells = saved["核对"].iter_rows(min_row=8, max_row=37, min_col=5, max_col=5)
        for (cell,), row in zip(cells, rows, strict=True):
            if cell.coordinate != row["excel_cell"] or cell.value != row["formula"]:
                raise ValueError(f"Formula mismatch at {row['excel_cell']}")
    finally:
        saved.close()


CHECKS = """# 桌面核对步骤

本目录记录一次合成演示。repair.py 未运行桌面 Excel，也未重新调用模型。
repair-results.json 的十进制参考以字符串保存。按模板 id 和 case 对齐，禁止重排序核对表。

1. 先核对输入表 E8:G19 与 JSON 的 inputs。只在隔离 Excel 实例中打开副本，禁用宏、事件及链接更新。
2. 在 Windows 桌面 Excel 按 Ctrl+Alt+Shift+F9 重建依赖并完全重算，等候计算结束。
   记录 Excel 版本、文件摘要、输入、公式和未格式化值。不要把原始缓存当作结果。
3. 在核对表核实 C5 为“原始输入”、F5 为 1e-8。逐行比对 E8:E37 和 JSON 的 decimal，
   要求数值有限且绝对差不超过 1e-8。F 列仅为参考的 Excel 数值副本，G:I 是三臂快照。
   如遇空值、公式不符、错误或参考分歧，停止签收并调查。不可改阈值、改参考或忽略行。
4. 原输入下，预期 D40:G40 依次为 0、10、8、0，D41:G41 为 0、5、4、0。
   非微软预览曾在核对 E21 得到 -1.12，参考为 -1.13。请保留公式和参考独立查核。
   将输入表 E11 从 25% 改到 0%，检查核对表 E11 和 E32 是否从 60、20 变为 80、0。
   快照此时失效，应显示“待核”。还原并完全重算，核对所有原值。
5. 此项仅核对原表达式。真实迁移还需要独立精算复核、留出场景和模型审批。
"""


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    out = parser.parse_args().out
    with localcontext() as context:
        context.prec = 50
        results = replay()
    out.mkdir(parents=True, exist_ok=True)
    if any(out.iterdir()):
        parser.error("Choose a new or empty output directory to preserve prior results.")
    workbook(out / "repair.xlsx", results["rows"])
    (out / "repair-results.json").write_text(
        json.dumps(results, ensure_ascii=False, indent=2, allow_nan=False) + "\n", encoding="utf-8"
    )
    (out / "repair-checks.md").write_text(CHECKS, encoding="utf-8")
    print(json.dumps(results["summary"], indent=2))


if __name__ == "__main__":
    main()
