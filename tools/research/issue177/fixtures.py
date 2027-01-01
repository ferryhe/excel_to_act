"""Replayable reservoir inventory with period offsets, recovery and post-shutdown work."""

import argparse
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
from tools.research.issue153.protocol import write_rows
from tools.research.issue165.generate import generate


PERIODS = 26
LOWER = 7
REMAINING = (0, 1, 11, 12, 13, 25, 26, 29, -2, 11.5, 2**31)
RATES = (2, 4, 6)
SHEET = "Reservoir"
COLUMNS_PER_PERIOD = tuple(get_column_letter(period + 2) for period in range(PERIODS))
COLUMNS = [
    "facility",
    "profile",
    "total_release",
    "net_1",
    "net_2",
    "net_3",
    "present_value",
    "last_stock",
    "last_release",
    "lookback",
    "audit",
    *(f"stock_{period}" for period in range(PERIODS)),
]
TARGETS = [f"{SHEET}!{cell}1" for cell in "BCFGHIJKLMN"] + [
    f"{SHEET}!{col}5" for col in COLUMNS_PER_PERIOD
]
ARGS = (f"{SHEET}!A1", TARGETS, LOWER, LOWER + 2 * len(REMAINING) - 1)


def endpoint(facility, profile, shift=0):
    remaining = REMAINING[facility] + 2 * profile + shift
    origin = 4 + 2 * (facility % 3)
    if facility < len(REMAINING) - 2:
        origin += remaining % 2
    else:
        remaining = int(remaining)  # One fractional source term and one oversized exact operand.
    return origin, (origin + remaining) / 2, remaining


def fixture(path, *, shift=0, faults=()):
    """Fault tuples use (zero-based period, guarded or audit, division, lookup or power)."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    settings = workbook.create_sheet("Settings")
    size = len(REMAINING)
    sheet["A1"] = LOWER
    sheet["B1"] = f"=MOD(A1-{LOWER},{size})+1"
    sheet["C1"] = f"=(A1-B1-{LOWER - 1})/{size}+1"
    sheet["D1"] = f"=INDEX(Settings!A1:B{size},B1,C1)"
    sheet["E1"] = f"=INDEX(Settings!D1:E{size},B1,C1)"
    sheet["A2"] = -3
    for i, rate in enumerate(RATES, 1):
        settings[f"G{i}"] = rate
    for facility in range(size):
        for profile in (0, 1):
            origin, term, _ = endpoint(facility, profile, shift)
            settings.cell(facility + 1, profile + 1, origin)
            settings.cell(facility + 1, profile + 4, term)

    def fault(period, site):
        expressions = {
            "division": "1/($C$1-2)",
            "lookup": "INDEX(Settings!$G$1:$G$3,$C$1+4)",
            "power": "(-1)^($C$1/4)",
        }
        for index, area, kind in faults:
            if (index, area) == (period, site):
                return f"IF($C$1=2,{expressions[kind]},0)"
        return "0"

    for period in range(PERIODS):
        col = COLUMNS_PER_PERIOD[period]
        previous = f"{COLUMNS_PER_PERIOD[period - 1]}5" if period else "1"
        sheet[f"{col}4"] = f"=$D$1+{period}"
        rate = f"INDEX(Settings!$G$1:$G$3,1+MOD($C$1+{period},3))"
        sheet[f"{col}5"] = f"=IF({col}4<$E$1*2,{previous}+{rate}+{fault(period, 'guarded')},0)"
        sheet[f"{col}6"] = f"={col}5*$A$2"
        sheet[f"{col}7"] = f"=IF({col}4=$E$1*2-1,7,0)"
        sheet[f"{col}8"] = f"=IF({col}4=$E$1*2+1,-4,IF({col}4=$E$1*2+4,8,0))"
        sheet[f"{col}9"] = f"={col}6+{col}7+{col}8"
        sheet[f"{col}10"] = 2.0 ** (-period - 1)
        sheet[f"{col}12"] = "=" + fault(period, "audit")
    last = COLUMNS_PER_PERIOD[-1]
    sheet["F1"] = f"=SUM(B6:{last}6)"
    for name, first, end in zip("GHI", (0, 12, 24), (11, 23, PERIODS - 1), strict=True):
        sheet[f"{name}1"] = f"=SUM({COLUMNS_PER_PERIOD[first]}9:{COLUMNS_PER_PERIOD[end]}9)"
    sheet["J1"] = f"=SUMPRODUCT(B9:{last}9,B10:{last}10)"
    sheet["K1"] = f"={last}5"
    sheet["L1"] = f"={last}6"
    sheet["M1"] = f"=B5+{last}9"
    sheet["N1"] = f"=SUM(B12:{last}12)"
    workbook.save(path)
    workbook.close()
    return {
        "source": "Public reservoir schedules",
        "axes": {
            "P": {"position": TARGETS[0], "size": size},
            "S": {"position": TARGETS[1], "size": 2},
        },
        "mapping": {"quotient_remainder": "P"},
        "lookups": {f"Settings!A1:B{size}": ["P", "S"], f"Settings!D1:E{size}": ["P", "S"]},
    }


def reference(selector, *, shift=0):
    """Independent event amounts and cumulative inventory for the public normal requests."""
    profile, facility = divmod(selector - LOWER, len(REMAINING))
    _, _, remaining = endpoint(facility, profile, shift)
    active = min(PERIODS, max(0, remaining))
    rates = [RATES[(profile + 1 + i) % 3] for i in range(active)]
    stocks = [1 + sum(rates[: i + 1]) for i in range(active)] + [0] * (PERIODS - active)
    release = [-3.0 * stock for stock in stocks]
    net = list(release)
    for period, amount in ((remaining - 1, 7), (remaining + 1, -4), (remaining + 4, 8)):
        if 0 <= period < PERIODS:
            net[period] += amount
    years = [sum(net[start : start + 12]) for start in (0, 12, 24)]
    pv = sum(value * 2.0 ** (-period - 1) for period, value in enumerate(net))
    return [
        facility + 1,
        profile + 1,
        sum(release),
        *years,
        pv,
        stocks[-1],
        release[-1],
        stocks[0] + net[-1],
        0,
        *stocks,
    ]


def requests():
    return [LOWER, LOWER + 6, LOWER, *range(ARGS[-1], LOWER - 1, -1)]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument(
        "--unknown", action="store_true", help="replay the same formulas without selector evidence"
    )
    args = parser.parse_args()
    out = args.output
    out.mkdir()
    source = out / "reservoir.xlsx"
    declaration = fixture(source)
    evidence = None if args.unknown else prepare_selector_evidence(source, *ARGS, declaration)
    generate(source, out / "bundle", *ARGS, evidence=evidence, period_segments=True)
    selectors = requests()
    (out / "requests.txt").write_text("".join(f"{n}\n" for n in selectors), encoding="ascii")
    write_rows(out / "reference.jsonl", (reference(n) for n in selectors))
    contract = {"targets": TARGETS, "columns": COLUMNS, "id_columns": 2, "tolerance": 1e-6}
    (out / "contract.json").write_text(json.dumps(contract) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
