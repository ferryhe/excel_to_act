"""Build the public A, B and C inputs and their independent references."""

import argparse
from copy import deepcopy
import json
import os
from pathlib import Path
import subprocess
import sys
from time import perf_counter

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid
from excel_to_act.steps.step4.selector_model import _bind, write_selector_model
from tools.research.issue153.protocol import file_sha, json_line, write_rows
from tools.research.samples24.life10k.trial import INPUT as B_INPUT, TARGETS as B_TARGETS

ROOT = Path(__file__).resolve().parents[3]
VERSION = "issue153.research.v1"
BASELINE = "eac9a797411efc39236ace1651ae4bf8344eb188"
B_POLICIES, B_SCENARIOS = 3, 3
B_COLUMNS = ("policy_id", "scenario_id", *(f"net_year_{n}" for n in range(1, 21)),
             "pv_premiums", "pv_claims", "pv_expenses", "pv_commissions", "pv_net")
C_INPUT = "Loan!A1"
C_COLUMNS = ("loan_id", "first_installment", "last_installment",
             "total_installments", "terminal_fee", "total_paid")
C_TARGETS = tuple(f"Loan!{col}6" for col in "ABCDEF")
REFERENCE_LEVEL = "independent_hand_calculation"


def b_reference(selector):
    scenario, policy = divmod(selector - 1, B_POLICIES)
    policy += 1
    scenario += 1
    term = policy + scenario
    annual = [year * policy + scenario if year <= term else 0 for year in range(1, 21)]
    premiums = policy * term * (term + 1) // 2 + scenario * term
    claims, expenses, commissions = 2 * scenario, policy, policy + 1
    return [policy, scenario, *annual, premiums, claims, expenses, commissions,
            premiums - claims - expenses - commissions]


def c_reference(selector):
    principal = 30 * selector
    installments = [principal // 3 + (principal - i * principal // 3) // 5 for i in range(3)]
    paid = sum(installments)
    fee = 2 * selector
    return [selector, installments[0], installments[-1], paid, fee, paid + fee]


def a_reference(request, period_count, projections, targets, raw, branch_site, first_row):
    values = {key: item["values"] for key, item in request["inputs"].items()}
    term, face = values["term"], values["face"]
    premium = face * values["premium_rate"]
    evidence = {name: [] for name in projections}
    closing = 0
    for offset in range(period_count):
        period = offset + 1
        active = period <= term
        opening = (values["initial"] if offset == 0 else closing) if active else 0
        mortality = values["mortality_rate"][offset] if active else 0
        deaths = opening * mortality
        lapses = (opening - deaths) * values["lapse_rate"][offset]
        closing = opening - deaths - lapses if period != term else 0
        payments, claims = opening * premium, deaths * face
        discount = 1 + values["discount_rate"][offset]
        net = payments - claims
        period_values = {
            "age_attained": values["age"] + offset, "mortality": mortality, "opening": opening,
            "deaths": deaths, "lapses": lapses,
            "maturities": opening - deaths - lapses if period == term else 0, "closing": closing,
            "premiums": payments, "claims": claims, "net_cashflow": net,
            "present_value": net / discount ** period if discount else {"excel_error": "#DIV/0!"},
            "phase": int(active) + int(period == term), "opening_arm": 1 if offset == 0 else 2,
        }
        for name, result in period_values.items():
            evidence[name].append(result)
    pv = evidence["present_value"]
    target_values = {
        "premium_per_policy": premium, "total_premiums": sum(evidence["premiums"]),
        "total_claims": sum(evidence["claims"]), "total_net_cashflow": sum(evidence["net_cashflow"]),
        "final_in_force": closing, "total_pv": next(
            (value for value in pv if isinstance(value, dict)), None),
    }
    if target_values["total_pv"] is None:
        target_values["total_pv"] = sum(pv)
    addressed = {
        f"main!{column}{first_row + index}": (name, [index], value)
        for name, column in projections.items() for index, value in enumerate(evidence[name])
    }
    addressed.update({address.replace("Main!", "main!"): (name, [], target_values[name])
                      for name, address in targets.items()})
    variables = {}
    for name, indices, value in (addressed[address] for address in sorted(addressed)):
        record = variables.setdefault(name, {"shape": [period_count] if indices else [],
                                             "demanded_values": []})
        record["demanded_values"].append({"indices": indices, "value": value})
    for record in variables.values():
        record["demanded_values"].sort(key=lambda v: v["indices"])
    return {"case_id": request["case_id"], "status": "pass", "execution_mode": "variable_input",
            "cells": {address: addressed[address][2] for address in sorted(addressed)},
            "targets": dict(sorted(target_values.items())), "branch_hits": {branch_site: 3},
            "calculated_variables": variables, "formula_count": len(addressed),
            "cell_count": len(addressed), "calculated_value_count": len(addressed),
            "calculated_variable_count": len(variables),
            "raw_inputs": {address.replace("Main!", "main!").replace("Scenario!", "scenario!"): value
                           for address, value in raw.items()}}


def _manifest(folder, source, plan, contract, build, adapters):
    return {"source": {"path": source.name, "sha256": file_sha(source)},
            "plan": {"path": plan.name, "sha256": file_sha(plan)},
            "requests": {"path": "requests.jsonl", "sha256": file_sha(folder / "requests.jsonl")},
            "reference": {"path": "reference.jsonl", "level": REFERENCE_LEVEL,
                          "sha256": file_sha(folder / "reference.jsonl")},
            "contract": contract, "build": build, "adapters": adapters}


def _artifact(folder, entry, files):
    return {"entry": entry, "files": {path.relative_to(folder).as_posix(): file_sha(path)
                                     for path in sorted(files) if path.is_file()}}


def _prepare_a(folder):
    from tools.research.issue71_cpu.design import (
        BRANCH_SITE, FIRST_ROW, PERIODS, PROJECTION, TARGETS, native_request,
    )

    command = [sys.executable, "-B", str(ROOT / "tools/research/issue71_cpu/prepare.py"), str(folder)]
    start = perf_counter()
    env = {**os.environ, "PYTHONPATH": os.pathsep.join(
        [str(ROOT / "src"), os.environ.get("PYTHONPATH", "")]).rstrip(os.pathsep)}
    subprocess.run(command, cwd=ROOT, env=env, check=True, capture_output=True)
    build = {"export_seconds": perf_counter() - start, "command": command}
    cases = json.loads((folder / "small.json").read_bytes())["requests"]
    first, variant = cases[0], cases[-1]
    error = deepcopy(first)
    error["case_id"] = "zero_discount_denominator"
    error["inputs"]["discount_rate"]["values"][0] = -1
    restored = {**first, "case_id": "restored"}
    order = [first, variant, error, restored]
    source = folder / "term-life-issue71.xlsx"
    reference = []
    for request in order:
        native = native_request(request)
        result = a_reference(request, PERIODS, PROJECTION, TARGETS,
                             native["inputs"] | native["rates"], BRANCH_SITE, FIRST_ROW)
        result["source_sha256"] = file_sha(source)
        reference.append(result)
    write_rows(folder / "requests.jsonl", order)
    write_rows(folder / "reference.jsonl", reference)
    artifacts = _artifact(folder, "generated/bundle/model.py",
                          (folder / "generated/bundle").rglob("*"))
    contract = {"kind": "modular", "detail": "full_cells", "targets": sorted(TARGETS),
                "tolerance": 1e-12}
    adapters = {name: {**artifacts, "adapter": name} for name in ("modular_serial", "modular_batch")}
    return _manifest(folder, source, folder / "design.json", contract, build, adapters)


def _b_workbook(book):
    sheet = book.active
    sheet.title = "Results"
    sheet["B5"] = 1
    sheet["C12"] = f"=MOD(B5-1,{B_POLICIES})+1"
    sheet["D12"] = f"=(B5-C12)/{B_POLICIES}+1"
    for year in range(1, 21):
        sheet.cell(12, year + 4, f"=IF({year}<=C12+D12,{year}*C12+D12,0)")
    for column, formula in zip(("Y", "Z", "AA", "AB", "AC"),
                               ("=SUM(E12:X12)", "=2*D12", "=C12", "=C12+1", "=Y12-Z12-AA12-AB12"),
                               strict=True):
        sheet[f"{column}12"] = formula
    for column, name in enumerate(B_COLUMNS, 3):
        sheet.cell(11, column, name)


def _c_workbook(book):
    sheet = book.active
    sheet.title = "Loan"
    sheet["A1"], sheet["B1"], sheet["C1"], sheet["D1"] = 1, "=A1*30", "=B1/3", 0.2
    for row in range(2, 5):
        sheet[f"A{row}"] = "=$B$1" if row == 2 else f"=D{row - 1}"
        sheet[f"B{row}"] = f"=A{row}*$D$1"
        sheet[f"C{row}"] = f"=B{row}+$C$1"
        sheet[f"D{row}"] = f"=A{row}-$C$1"
    for column, (name, formula) in enumerate(zip(
            C_COLUMNS, ("=A1", "=C2", "=C4", "=SUM(C2:C4)", "=A1*2", "=D6+E6"), strict=True), 1):
        sheet.cell(5, column, name)
        sheet.cell(6, column, formula)


def _prepare_selector(folder, workbook, order, oracle, selector, targets, names, bounds, identities):
    folder.mkdir()
    book = Workbook()
    workbook(book)
    source = folder / "source.xlsx"
    book.save(source)
    book.close()
    with source.open("rb") as stream:
        saved = load_workbook(stream, read_only=True)
        headers = [saved[address.split("!")[0]][f"{address.split('!')[1][:-2]}11"].value
                   for address in targets] if selector == B_INPUT else [
                       saved["Loan"][f"{get_column_letter(i)}5"].value for i in range(1, 7)]
        saved.close()
    if headers != list(names):
        raise ValueError("Saved output column names differ from the fixture contract")
    start = perf_counter()
    plan = folder / "ordered-plan.json"
    args = (selector, list(targets), *bounds)
    plan.write_bytes(json_line(_bind(source, *args)))
    write_selector_model(source, folder / "selector.py", *args)
    write_selector_hybrid(source, folder / "hybrid", *args)
    build = {"export_seconds": perf_counter() - start, "entrypoints": [
        "selector_model._bind", "selector_model.write_selector_model",
        "selector_hybrid.write_selector_hybrid"]}
    write_rows(folder / "requests.jsonl", order)
    write_rows(folder / "reference.jsonl", (oracle(n) for n in order))
    adapters = {
        "selector_python": _artifact(folder, "selector.py", [folder / "selector.py"]),
        "selector_hybrid": _artifact(folder, "hybrid/batch.py", (folder / "hybrid").iterdir()),
    }
    adapters = {name: {**metadata, "adapter": name, "columns": list(names), "targets": list(targets)}
                for name, metadata in adapters.items()}
    contract = {"kind": "selector", "detail": "ordered_targets", "tolerance": 1e-6,
                "columns": list(names), "targets": list(targets), "selector": selector, **identities}
    return _manifest(folder, source, plan, contract, build, adapters)


def prepare(root):
    root = root.resolve()
    root.mkdir()
    manifest = {
        "version": VERSION, "starting_revision": BASELINE,
        "fixture_source_sha256": file_sha(Path(__file__)),
        "A": _prepare_a(root / "A"),
        "B": _prepare_selector(root / "B", _b_workbook, [1, 3, 4, 7, 9, 1], b_reference,
                               B_INPUT, B_TARGETS, B_COLUMNS, (1, B_POLICIES * B_SCENARIOS),
                               {"id_columns": 2, "policies": B_POLICIES, "scenarios": B_SCENARIOS}),
        "C": _prepare_selector(root / "C", _c_workbook, [4, 1, 3, 4], c_reference,
                               C_INPUT, C_TARGETS, C_COLUMNS, (1, 5), {"id_columns": 1}),
    }
    (root / "manifest.json").write_bytes(json_line(manifest))
    return manifest


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    prepare(parser.parse_args().output)
