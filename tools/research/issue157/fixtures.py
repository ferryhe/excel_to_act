"""Public selector workbooks for proving and measuring bounded period execution."""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import get_column_letter


TERMS = (0, 1, 11, 12, 13, 239, 240, 245, -2)
PROJECTION = 240


def fixture(path, *, loan=False, challenge=False, all_long=False):
    book = Workbook()
    sheet = book.active
    sheet.title = "Ledger" if loan else "Cash flows"
    address = sheet.title + "!"
    lower, size = 7, len(TERMS)
    sheet["A1"] = lower
    sheet["B1"] = f"=MOD(A1-{lower},{size})+1"
    sheet["C1"] = f"=(A1-B1-{lower - 1})/{size}+1"
    for row, term in enumerate(TERMS, 4):
        for column, lag in ((2, 0), (3, 2)):
            sheet.cell(row, column, max(0, term) + lag if term > 0 else term)
        sheet.cell(row, 1, 245 if all_long else term)
        if all_long:
            sheet.cell(row, 2, 245)
            sheet.cell(row, 3, 247)
    sheet["D1"] = "=INDEX(A4:A12,B1)"
    sheet["E1"] = "=INDEX(B4:C12,B1,C1)"
    if loan:
        def column(period):
            return get_column_letter(period + 10)

        for month in range(1, PROJECTION + 1):
            col = column(month)
            previous = f"{column(month - 1)}4" if month > 1 else "6000"
            # Business periods start at 9. The worksheet uses a horizontal balance recurrence.
            period = month + 8
            sheet[f"{col}3"] = period
            sheet[f"{col}4"] = f"=IF({col}3<=$D$1+8,{previous}-20,0)"
            sheet[f"{col}5"] = f"=IF({col}3<=$D$1+8,20+{col}4/100,0)"
            sheet[f"{col}6"] = f"=IF({col}3=$E$1+8,3,0)"
            sheet[f"{col}7"] = f"=IF({col}3<=$E$1+8,{col}5+{col}6,0)"
        first, last = column(1), column(PROJECTION)
        # Demand the state in forward order before asking for terminal balance.
        sheet["F1"] = f"=SUM({first}4:{last}4)"
        sheet["G1"] = f"=SUM({first}7:{last}7)"
        sheet["H1"] = f"=SUM({first}6:{last}6)"
        sheet["I1"] = f"={last}4"
        targets = [address + col + "1" for col in "BCFGHI"]
    else:
        first = 16
        for month in range(1, PROJECTION + 1):
            row = first + month - 1
            sheet[f"F{row}"] = month
            due = f"=IF(F{row}=$E$1,70,0)"
            if challenge:
                due = f"=IF(F{row}=$E$1,IF($C$1=2,1/($D$1-$D$1),70),0)"
            sheet[f"G{row}"] = f"=IF(F{row}<=$D$1,10,0)"
            sheet[f"H{row}"] = due
            sheet[f"I{row}"] = f"=IF(F{row}<=$E$1,2,0)"
            sheet[f"J{row}"] = f"=IF(F{row}=$D$1,3,0)"
            sheet[f"K{row}"] = f"=G{row}-H{row}-I{row}-J{row}"
            for col, item, limit in zip("LMNO", "GHIJ", "DEED", strict=True):
                endpoint = "$" + limit + "$1"
                sheet[f"{col}{row}"] = f"=IF(F{row}<={endpoint},{item}{row}/1.01^{month},0)"
            if challenge:
                # A restart and last-period lookback are independently observable.
                sheet[f"P{row}"] = f"=IF(F{row}=$E$1,0,IF(F{row}=240,G{first}+5,0))"
        targets = [address + "B1", address + "C1"]
        for year, begin in enumerate(range(1, PROJECTION + 1, 12)):
            col = get_column_letter(17 + year)
            sheet[f"{col}1"] = f"=SUM(K{first + begin - 1}:K{first + begin + 10})"
            targets.append(f"{address}{col}1")
        for col, flow in zip(("AK", "AL", "AM", "AN"), "LMNO", strict=True):
            sheet[f"{col}1"] = f"=SUM({flow}{first}:{flow}{first + PROJECTION - 1})"
            targets.append(f"{address}{col}1")
        sheet["AO1"] = ("=AK1-AL1-AM1-AN1" if not challenge else
                        f"=AK1-AL1-AM1-AN1+P{first + PROJECTION - 1}")
        targets.append(address + "AO1")
    path = Path(path)
    book.save(path)
    book.close()
    args = (address + "A1", targets, lower, lower + 2 * size - 1)
    declaration = {
        "source": "Public synthetic projection orders",
        "axes": {"P": {"position": targets[0], "size": size}, "S": {"position": targets[1], "size": 2}},
        "mapping": {"quotient_remainder": "P"},
        "lookups": {address + "A4:A12": ["P", None], address + "B4:C12": ["P", "S"]},
    }
    return args, declaration
