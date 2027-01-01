"""Public selector cases for native CPU mathematics and independent Excel replay."""

import argparse
from contextlib import closing
from pathlib import Path

from openpyxl import Workbook


# base, exponent, divisor. Cases are one-based, as in the workbook's INDEX calls.
CASES = (
    (132, 1 / 9, 5),
    (-2, 3, 3),
    (-2, -2, -3),
    (0, 2, -3),
    (1.0000001, 0.5, 0.25),
    (6, -1, -3),
    (-6, 2, 3),
    (2, -1074, 2),
    (2, -1075, 3),
    (-2, 0.5, 3),
    (0, 0, 1),
    (0, -1, 1),
    (2, 1024, 2),
    (4, 0.5, 0),
    (0, 0, 0),
    (2, 0, 1),
)
SELECTOR = "Math!A1"
TARGETS = [f"Math!{column}1" for column in "EFGHIJKLMNOP"]
ARGS = (SELECTOR, TARGETS, 1, len(CASES))


def fixture(path):
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Math"
        sheet["A1"] = 1
        for row, values in enumerate(CASES, 1):
            for column, value in zip("UVW", values, strict=True):
                sheet[f"{column}{row}"] = value
        for source, dest in zip("UVW", "BCD", strict=True):
            sheet[f"{dest}1"] = f"=INDEX({source}1:{source}{len(CASES)},A1)"
        sheet["E1"] = "=B1^C1"
        sheet["F1"] = "=((A1+1)/10)^0.25"
        sheet["G1"] = "=MOD(B1,-3)"
        sheet["H1"] = "=MOD(B1,D1)"
        sheet["I1"] = "=ROUND((A1-3)/8,2)"
        sheet["J1"] = "=2^3+A1"
        # The ninth root has a one-ulp GNU/UCRT split. Expose all three decisions.
        sheet["K1"] = "=IF(A1=1,(131+A1)^(1/9),1.72035995820174)"
        sheet["L1"] = "=K1*10000000000000-17203599582017"
        sheet["M1"] = "=IF(L1>0.452,11,12)"
        sheet["N1"] = "=INDEX(Z1:Z2,1+L1/0.452)"
        sheet["Z1"], sheet["Z2"] = 41, 42
        sheet["O1"] = "=ROUND(L1+0.048,0)"
        sheet["P1"] = "=IF(A1>0,7,0^(A1-A1))"
        # Recalculate separately in Excel. These selectors remain unsupported.
        sheet["Q1"], sheet["R1"], sheet["S1"] = "=POWER(B1,C1)", "=EXP(A1)", "=LN(A1)"
        sheet["T1"] = "=ROUND(2.675-A1,2)"
        book.save(path)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("path", type=Path)
    fixture(parser.parse_args().path)
