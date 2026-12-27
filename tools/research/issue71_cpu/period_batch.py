"""Period-major full-evidence kernel for the frozen, numeric term-life design."""

from collections import Counter
from dataclasses import dataclass
import json
import os
from pathlib import Path

from design import BRANCH_SITE, FIRST_ROW, PERIODS, PROJECTION, RATES, SCALARS, TARGETS, VERSION


def _mapping(layout):
    import model

    objects = layout["formula_cells"]
    found = {row["address"]: (row["variable_id"], row["indices"]) for row in objects}
    expected = {f"main!{col}{FIRST_ROW + index}": (name, [index])
                for name, col in PROJECTION.items() for index in range(PERIODS)}
    expected.update({address.replace("Main!", "main!"): (name, []) for name, address in TARGETS.items()})
    if (found != expected or len(found) != len(objects) or
            any(row["role"] != "ordinary_formula" for row in objects)):
        raise model.runtime.CalculationBlocked("period-major formula mapping differs from the frozen source")
    addresses = {name: [None] * PERIODS for name in PROJECTION}
    target_addresses = {}
    for row in objects:
        name, address, indices = row["variable_id"], row["address"], row["indices"]
        if indices:
            addresses[name][indices[0]] = address
        else:
            target_addresses[name] = address
    return list(found), list(dict.fromkeys(name for name, _ in found.values())), list(zip(*addresses.values())), target_addresses


def fallback_reason(case_id, overrides, requirements):
    if requirements is not None:
        if set(requirements.get("case_dependencies", ())) - {case_id}:
            return "cross_case_dependency"
        if requirements.get("axes") != "PST":
            return "unconfirmed_axes"
        if requirements.get("operations") != "static_numeric":
            return "unsupported_operations"
    for name, col in RATES.items():
        values = (overrides[f"scenario!{col}{i + 2}"] for i in range(PERIODS))
        if any(not 0.0 <= value < 1.0 for value in values):
            return f"unsupported_numeric_domain:{name}"
    if any(not 0 < overrides[SCALARS[name].replace("Main!", "main!")] <= 10**7
           for name in ("age", "face", "initial", "premium_rate")):
        return "unsupported_numeric_domain:policy"
    return None


@dataclass(slots=True)
class Case:
    age: int
    term: int
    face: float
    initial: float
    rates: tuple
    premium: float
    row: dict
    previous: float = 0.0
    total_premiums: float = 0.0
    total_claims: float = 0.0
    total_net: float = 0.0
    total_pv: float = 0.0


def _start(case_id, job, layout, addresses, variable_names):
    import model

    overrides, external, input_sha, dependency_sha, contract = job
    if (external or contract.get("selected_variant") or
            contract["support_domain"].get("research_version") != VERSION):
        raise model.runtime.CalculationBlocked("period-major model layout or research version differs")
    scalars = {name: overrides[address.replace("Main!", "main!")] for name, address in SCALARS.items()}
    rates = tuple([overrides[f"scenario!{col}{i + 2}"] for i in range(PERIODS)] for col in RATES.values())
    shapes = layout["variable_shapes"]
    row = {"case_id": case_id, "schema_version": "step4.modular_model_result.v1", "status": "pass",
           "branch_hits": {}, "source_sha256": layout["source_sha256"], "targets": {},
           "execution_mode": "variable_input", "raw_inputs": overrides, "input_sha256": input_sha,
           "dependency_sha256": dependency_sha, "interface_sha256": contract["interface_sha256"],
           "support_domain_sha256": model._canonical_hash(contract["support_domain"]), "target_axes": {},
           "calculated_variables": {name: {"shape": shapes[name].copy(),
                                           "demanded_values": []} for name in variable_names},
           "cells": dict.fromkeys(addresses), "external_inputs": {}, "external_age_axis": None,
           "calculated_variable_count": len(variable_names), "calculated_value_count": len(addresses),
           "formula_count": len(addresses), "cell_count": len(addresses)}
    return Case(scalars["age"], scalars["term"], scalars["face"], scalars["initial"], rates,
                scalars["face"] * scalars["premium_rate"], row)


def _period(case, index, addresses):
    period = index + 1
    active, maturity = period <= case.term, period == case.term
    opening = (case.initial if index == 0 else case.previous) * active
    mortality = case.rates[0][index] * active
    deaths = opening * mortality
    lapses = (opening - deaths) * case.rates[1][index]
    remaining = opening - deaths - lapses
    maturities = remaining * maturity
    closing = remaining - maturities
    premiums = opening * case.premium
    claims = deaths * case.face
    net = premiums - claims
    pv = net / (1 + case.rates[2][index]) ** period
    arm = 1 if index == 0 else 2
    values = (case.age + index, mortality, opening, deaths, lapses, maturities, closing,
              premiums, claims, net, pv, int(active) + maturity, arm)
    variables, cells = case.row["calculated_variables"], case.row["cells"]
    for name, address, value in zip(PROJECTION, addresses, values, strict=True):
        cells[address] = value
        variables[name]["demanded_values"].append({"indices": [index], "value": value})
    case.row["branch_hits"][BRANCH_SITE] = case.row["branch_hits"].get(BRANCH_SITE, 0) | arm
    case.previous = closing
    case.total_premiums += premiums
    case.total_claims += claims
    case.total_net += net
    case.total_pv += pv


def _finish(case, target_addresses):
    values = {"premium_per_policy": case.premium, "total_premiums": case.total_premiums,
              "total_claims": case.total_claims, "total_net_cashflow": case.total_net,
              "final_in_force": case.previous, "total_pv": case.total_pv}
    for name in sorted(TARGETS):
        value = values[name]
        case.row["targets"][name] = value
        case.row["cells"][target_addresses[name]] = value
        case.row["calculated_variables"][name]["demanded_values"].append({"indices": [], "value": value})
    return case.row


def _chunk(items, assets, folder):
    import model

    layout = model._worker_layout(folder / "input_layout.json", assets[0]["input_layout.json"])
    addresses, names, period_addresses, targets = _mapping(layout)
    cases = [_start(case_id, job, layout, addresses, names) for case_id, job, reason in items if not reason]
    for index, current_addresses in enumerate(period_addresses):
        for case in cases:
            _period(case, index, current_addresses)
    period_rows = iter(_finish(case, targets) for case in cases)
    fallback = [job for _, job, reason in items if reason]
    fallback_rows, _, formula_reuse = model._batch_chunk(fallback, assets, True, layout) if fallback else ([], None, {})
    originals = iter(fallback_rows)
    rows = [{"case_id": case_id, **next(originals)} if reason else next(period_rows)
            for case_id, _, reason in items]
    return rows, os.getpid(), len(cases), formula_reuse


def run_experiment(requests, *, workers, stats, requirements=None):
    """Dispatch eligible synthetic cases in the existing batch path's contiguous partitions."""
    import model

    if type(workers) is not int or workers < 1:
        raise model.runtime.CalculationBlocked("batch workers must be a positive integer")
    if not isinstance(requests, list) or not requests or not isinstance(stats, dict):
        raise model.runtime.CalculationBlocked("experiment requires a nonempty request list and a stats dictionary")
    ids = set()
    for request in requests:
        if (not isinstance(request, dict) or set(request) != {"case_id", "inputs", "external_data"}
                or not isinstance(request["case_id"], str) or not request["case_id"].strip()
                or not isinstance(request["inputs"], dict) or not isinstance(request["external_data"], dict)):
            raise model.runtime.CalculationBlocked("batch request must contain case_id, inputs and external_data")
        case_id = request["case_id"]
        if case_id in ids:
            raise model.runtime.CalculationBlocked(f"duplicate batch case ID: {case_id}")
        ids.add(case_id)
    folder = Path(model.__file__).resolve().parent
    layout_bytes = (folder / "input_layout.json").read_bytes()
    layout = json.loads(layout_bytes)
    assets = model._variable_assets(folder, layout, layout_bytes)
    items = []
    reasons = Counter()
    for request in requests:
        case_id = request["case_id"]
        job = model._variable_inputs(layout, request["inputs"], request["external_data"], assets)
        reason = fallback_reason(case_id, job[0], (requirements or {}).get(case_id))
        if reason:
            reasons[reason] += 1
        items.append((case_id, job, reason))
    count = min(workers, len(items), 61)
    parts = [items[i * len(items) // count:(i + 1) * len(items) // count] for i in range(count)]
    if count == 1:
        chunks = [_chunk(parts[0], assets, folder)]
    else:
        pool = model._worker_pool(count)
        futures = [pool.submit(_chunk, part, assets, folder) for part in parts]
        chunks = [future.result() for future in futures]
    pids = sorted({pid for _, pid, _, _ in chunks})
    calculated = sum(cases for _, _, cases, _ in chunks)
    reuse = Counter()
    for _, _, _, hits in chunks:
        reuse.update(hits)
    stats.update(worker_pids=pids, workers_used=len(pids), partitions=[len(part) for part in parts],
                 period_cases=calculated, period_iterations=calculated * PERIODS,
                 period_formula_cells=calculated * PERIODS * len(PROJECTION),
                 baseline_cases=len(items) - calculated, fallback_reasons=dict(reasons),
                 formula_reuses=sum(reuse.values()), formula_reuses_by_axes=dict(reuse))
    return [row for rows, _, _, _ in chunks for row in rows]
