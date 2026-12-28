"""Build and describe the single synthetic workbook used in Issue #93."""

from contextlib import closing
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import re
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED

from openpyxl import Workbook, load_workbook
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils.cell import rows_from_range

from tools.research.issue92.catalog import sha256 as file_digest


WORKBOOK = "synthetic-claims.xlsx"
SOURCE = "https://github.com/ferryhe/excel_to_act/issues/93"
PUBLIC_SCOPE = "issue93.synthetic_comparison.v1"
TOLERANCE = {"absolute": 1e-12, "relative": 1e-12}
INPUTS = {
    "insured_amount": ("Model!B2", 1000, "USD", "policy"),
    "stress_scenario": ("Model!B3", 0, "0 or 1", "scenario"),
}
FIXED = {
    "base_claim_rate": ("Model!B4", 0.02, "fraction", "scenario assumption"),
    "stress_claim_rate": ("Model!B5", 0.05, "fraction", "scenario assumption"),
    "retention": ("Model!B6", 0.8, "fraction", "period assumption"),
}
TARGETS = {
    "claim_rate": ("Model!D2", "=IF(B3,B5,B4)", "fraction", "scenario", "Rate selected by scenario"),
    "period_one_claim": ("Model!D3", "=B2*D2", "USD", "policy/scenario/period 1", "Expected claim in period 1"),
    "period_two_claim": ("Model!D4", "=D3*B6", "USD", "policy/scenario/period 2; prior-period input", "Retained period 1 claim"),
    "total_claim": ("Model!D5", "=SUM(D3:D4)", "USD", "policy/scenario/cross-period", "Sum of the two period claims"),
    "is_stress": ("Model!D6", "=B3=1", "boolean", "scenario, non-projection", "Whether stress is selected"),
    "diagnostic": ("Model!D7", '=IF(B3,1/0,"ok")', "text or Excel error", "scenario, non-projection",
                   "Test probe for Excel's typed division-by-zero error"),
}
CASES = {
    "baseline": (1000, 0),
    "insured_amount_only": (1250, 0),
    "stress_branch": (1250, 1),
    "insured_amount_in_stress": (1000, 1),
    "restore_baseline": (1000, 0),
}


def digest(value):
    return sha256(json.dumps(value, allow_nan=False, sort_keys=True,
                             separators=(",", ":")).encode()).hexdigest()


def write_json(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False) + "\n",
                    encoding="utf-8")


def create_workbook(path: Path):
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Model"
        sheet.append(["Input", "Value", "Output", "Value"])
        for name, (address, value, _, _) in (INPUTS | FIXED).items():
            cell = sheet[address.split("!")[1]]
            sheet.cell(cell.row, 1, name)
            cell.value = value
        for name, (address, formula, *_) in TARGETS.items():
            cell = sheet[address.split("!")[1]]
            sheet.cell(cell.row, 3, name)
            cell.value = formula
        payload = BytesIO()
        book.save(payload)
    # openpyxl writes the current time into the ZIP headers and core properties.
    with ZipFile(payload) as generated, ZipFile(path, "x", compression=ZIP_DEFLATED) as stable:
        for name in sorted(generated.namelist()):
            data = generated.read(name)
            if name == "docProps/core.xml":
                data = re.sub(rb"(?<=\>)[^<]+(?=</dcterms:(?:modified|created)>)",
                              b"2000-01-01T00:00:00Z", data)
            stable.writestr(ZipInfo(name), data, compress_type=ZIP_DEFLATED)


def check_workbook(path):
    with (closing(load_workbook(path, keep_links=False)) as book,
          closing(load_workbook(path, data_only=True, keep_links=False)) as cached):
        sheet = book["Model"]
        formulas = {cell.coordinate: cell.value for row in sheet.iter_rows()
                    for cell in row if cell.data_type == "f"}
        expected = {address.split("!")[1]: formula for address, formula, *_ in TARGETS.values()}
        if book.sheetnames != ["Model"] or formulas != expected:
            raise ValueError("Workbook does not have the frozen synthetic formula inventory")
        if any(cached["Model"][address].value is not None for address in formulas):
            raise ValueError("Synthetic workbook contains a formula cache; recreate the workbook")
        for address, value, _, _ in (INPUTS | FIXED).values():
            cell = sheet[address.split("!")[1]]
            if type(cell.value) is not type(value) or cell.value != value:
                raise ValueError(f"Synthetic workbook literal differs at {address}")


def case_inputs(values):
    return {entry[0]: value for entry, value in zip(INPUTS.values(), values, strict=True)}


def target_addresses():
    return {name: target[0] for name, target in TARGETS.items()}


def make_workload(path):
    check_workbook(path)
    formulas = {address: formula for address, formula, *_ in TARGETS.values()}
    edges = {
        address: list(dict.fromkeys(
            f"Model!{coordinate}"
            for item in Tokenizer(formula).items if item.subtype == "RANGE"
            for row in rows_from_range(item.value) for coordinate in row
        ))
        for address, formula in formulas.items()
    }
    selected = {address for address, *_ in INPUTS.values()}

    def precedents(address):
        if address not in edges:
            return {address}
        return set().union(*(precedents(dep) for dep in edges[address]))

    return {
        "schema": PUBLIC_SCOPE,
        "workbook_sha256": file_digest(path),
        "inputs": [{"id": name, "address": address, "unit": unit, "classification": axis, "editable": name in INPUTS}
                   for name, (address, _, unit, axis) in (INPUTS | FIXED).items()],
        "cases": [{"case_id": case_id, "inputs": [[address, value] for address, value in case_inputs(row).items()]}
                  for case_id, row in CASES.items()],
        "targets": [{"id": name, "address": address, "formula": formula, "unit": unit,
                     "classification": axis, "meaning": meaning}
                    for name, (address, formula, unit, axis, meaning) in TARGETS.items()],
        "precedent_edges": edges,
        "dependency_evidence": {
            name: {"candidate_input_cells": sorted(precedents(address)),
                   "selected_editable_cells": sorted(precedents(address) & selected)}
            for name, address in target_addresses().items()
        },
        "tolerance": TOLERANCE,
    }
