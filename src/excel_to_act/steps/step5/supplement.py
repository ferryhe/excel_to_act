"""Probe new input combinations alongside an exact-case generated model."""

from __future__ import annotations

from collections import defaultdict
from contextlib import closing
from functools import lru_cache
from itertools import chain, combinations, islice, product
from math import isfinite
from pathlib import Path
import re
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step3.calculation import FormulaEvaluator, _parse_reference, _Parser
from excel_to_act.steps.step3.exact_cases import _ref
from excel_to_act.steps.step5.output_scope import _replay
from excel_to_act.steps.step5.scenario_excel import capture_scenarios, compare_scenario


_INPUTS = ("IssueAge", "Sex", "BenefitTerm", "PremPayPeriod", "SumAssured")
_OUTPUTS = ("GP", "AnnuityDue", "PVFB", "PVLoading")
_FORMULA_ROLES = {"calculated_formula", "calculated_array_formula"}
_CASE_BUDGET = 8
_DEFERRED_ARGUMENTS = {"MATCH": 2, "OFFSET": 1, "INDIRECT": 1}


def _pricing_guards(source):
    # shortcut: requires Pricing's named inputs and maturity cap, extend after verifying another workbook's constraints.
    with closing(load_formula_workbook(source, read_only=True)) as book:
        maturity = book.defined_names.get("MaturityAge")
        names = [book.defined_names.get(name) for name in (*_INPUTS, *_OUTPUTS)]
        if maturity is None or any(name is None for name in names):
            return None
        refs = [_parse_reference(name.attr_text, "") for name in [*names, maturity]]
        if any(ref is None or not ref.sheet or not ref.single for ref in refs):
            return None
        cell = refs[-1]
        formula = book[cell.sheet].cell(cell.min_row, cell.min_col).value
        cap = re.fullmatch(r"=MIN\(IssueAge\+BenefitTerm,(\d+)\)", str(formula), re.I)
        if cap:
            return [ref.address for ref in refs[:len(_INPUTS)]], {
                name: ref.address for name, ref in zip(_OUTPUTS, refs[len(_INPUTS):-1], strict=True)
            }, int(cap[1])
    return None


def _pairs(values):
    return set(combinations(enumerate(values), 2))


def _independent_input_rules(source, addresses):
    def constant(value):
        try:
            return isfinite(float(value))
        except (TypeError, ValueError):
            return False

    with closing(load_workbook(source, data_only=False)) as book:
        for address in addresses:
            ref = _parse_reference(address, "")
            if ref is None or not ref.single or ref.sheet not in book.sheetnames:
                return False
            sheet = book[ref.sheet]
            cell = sheet.cell(ref.min_row, ref.min_col)
            rules = [rule for rule in sheet.data_validations.dataValidation if cell.coordinate in rule]
            if len(rules) != 1 or cell.data_type == "f":
                return False
            rule = rules[0]
            if rule.type == "list" and re.fullmatch(r'"[^"\r\n]+"', rule.formula1 or ""):
                continue
            if (rule.type not in {"whole", "decimal"} or not constant(rule.formula1)
                    or (rule.operator in {None, "between", "notBetween"} and not constant(rule.formula2))):
                return False
    return True


def _candidates(addresses, axes, approved, maturity_cap=None):
    if set(axes) != set(addresses) or not approved or any(row.keys() != axes.keys() for row in approved):
        return []
    known = [tuple(row[address] for address in addresses) for row in approved]
    domain = [set(values) for values in zip(*known, strict=True)]
    if any(values != set(axes[address]) for address, values in zip(addresses, domain, strict=True)):
        return []
    endpoints = []
    for values, base in zip(domain, known[0], strict=True):
        if (all(type(value) is str and value for value in values)
                or all(type(value) in (int, float) and isfinite(value) for value in values)):
            endpoints.append(sorted({min(values), max(values), base}))
        else:
            return []
    seen = set(known)
    if maturity_cap is None:
        return list(islice(_two_factor_rows(addresses, known[0], endpoints, seen), _CASE_BUDGET))
    if domain[1] != {"Male", "Female"} or any(type(known[0][i]) not in (int, float) for i in (0, 2, 3, 4)):
        return []
    covered = set().union(*map(_pairs, known))
    available = {sex: [] for sex in endpoints[1]}
    for row in product(*endpoints):
        age, sex, term, pay, amount = row
        if row not in seen and 0 <= age <= maturity_cap - term and 0 < pay <= term and amount > 0:
            available[sex].append((row, _pairs(row)))
    selected = []
    for _ in range(_CASE_BUDGET // 2):
        for choices in available.values():
            if choices:
                row, pairs = max(choices, key=lambda item: len(item[1] - covered))
                choices.remove((row, pairs))
                covered.update(pairs)
                selected.append(dict(zip(addresses, row, strict=True)))
    return selected


def _two_factor_rows(addresses, baseline, endpoints, seen):
    for left, right in combinations(range(len(addresses)), 2):
        for first, second in product(endpoints[left], endpoints[right]):
            if first == baseline[left] or second == baseline[right]:
                continue
            values = list(baseline)
            values[left], values[right] = first, second
            if tuple(values) not in seen:
                yield dict(zip(addresses, values, strict=True))


def _formula_cells(cells):
    return {cell["address"]: cell["value"] for cell in cells if cell["role"] in _FORMULA_ROLES}


def _supplement_targets(provenance, verified):
    declared = {item["selector"]: item.get("location") for item in provenance.values()}
    if len(declared) != len(provenance) or (verified is not None and declared.keys() - verified.keys()):
        return {}
    targets = {}
    for name, address in (verified if verified is not None else declared).items():
        ref = _parse_reference(address, "") if address else None
        if not ref or not ref.sheet or not ref.single:
            return {}
        if verified is not None and declared.get(name):
            expected = _parse_reference(declared[name], "")
            if not expected or expected.address.casefold() != ref.address.casefold():
                return {}
        targets[name] = ref.address
    return targets


@lru_cache(maxsize=32768)
def _branch_plan(formula, sheet):
    sites = {}

    def visit(node):
        kind = node[0]
        if kind == "call":
            children = node[2]
            if label := sites.get(id(children)):
                condition, *arms = map(visit, children)
                return (*condition, (label, arms if label.endswith(":if") else [(), arms[0]]))
            if node[1] in _DEFERRED_ARGUMENTS:
                arguments = list(map(visit, children))
                if any(arguments[_DEFERRED_ARGUMENTS[node[1]]:]):
                    raise ValueError(f"Historical decisions in deferred {node[1]} arguments need source replay")
                return tuple(chain.from_iterable(arguments))
        elif kind == "range":
            children = node[1:]
        elif kind in {"unary", "binary"}:
            children = node[2:]
        else:
            return ()
        return tuple(chain.from_iterable(map(visit, children)))

    plan = visit(_Parser(formula, sheet, branch_sites=sites).parse())
    return plan, sum(label.endswith(":if") for label in sites.values())


def _branches(cells, branches):
    events = defaultdict(list)
    for row in reversed(branches):
        events[row["formula_cell"]].append(row)
    observations = set()
    for cell in cells:
        address = cell["address"]
        if address not in events:
            continue
        remaining = events.pop(address)
        masks = defaultdict(int)
        value = cell.get("value")
        if isinstance(value, dict) and value.get("excel_error"):
            raise ValueError(f"Historical decisions at {address} need source replay after a formula error")
        plan, if_sites = _branch_plan(cell["formula"], cell["sheet"])
        if (any(row.get("caught_error") and row["selected_argument"] == 2 for row in remaining)
                and 0 < sum(row["function"] == "IF" for row in remaining) < if_sites
                and not any("condition_error" in row for row in remaining)):
            raise ValueError(f"Historical decisions at {address} need source replay after a caught error")
        _replay(plan, remaining, masks)
        if remaining:
            raise ValueError(f"Unmapped supplement branch event at {address}")
        observations.update((address, site, str(arm)) for site, mask in masks.items()
                            for arm in (1, 2) if mask & arm)
    if events:
        raise ValueError(f"Missing supplement branch formula at {next(iter(events))}")
    return observations


def _ranges(ranges):
    counts = defaultdict(int)
    result = set()
    for row in ranges:
        owner = row["formula_cell"]
        counts[owner] += 1
        result.add((owner, counts[owner], row["selected_range"] or ""))
    return result


def _path_digest(branches, ranges):
    return wf.hash_bytes(wf.json_bytes([sorted(branches), sorted(ranges)]))


def _approved_evidence(cases, source_sha, *, source=None, targets=None):
    requests, cells, branches, ranges, paths = [], set(), set(), set(), set()
    for case in cases:
        raw = wf.read_json(_ref(case["raw_request"], "supplement reference request")[0])
        trace = wf.read_json(_ref(case["trace"], "supplement reference trace")[0])
        if (raw["source_sha256"] != source_sha or trace["source_sha256"] != source_sha
                or trace["request_sha256"] != case["raw_request"]["sha256"]):
            raise ValueError("Approved supplement reference trace or request belongs to another source")
        inputs = {item["qualified_address"]: item["value"] for item in raw["input_overrides"]}
        requests.append(inputs)
        cells.update(_formula_cells(trace["cells"]))
        case_ranges = _ranges(trace["dynamic_ranges"])
        try:
            case_branches = _branches(trace["cells"], trace["branches"])
        except ValueError:
            if source is None or targets is None:
                raise
            request = {"case_id": trace["case_id"], "inputs": inputs, "targets": targets, "rates": {}}
            _, case_branches, _ = _evaluate(source, request, historical=trace)
        branches.update(case_branches)
        ranges.update(case_ranges)
        paths.add(_path_digest(case_branches, case_ranges))
    return requests, (cells, branches, ranges, paths)


def _branch_readback(events, *, omit_condition_errors=False):
    grouped = defaultdict(list)
    for row in events:
        if not (omit_condition_errors and "condition_error" in row):
            grouped[row["formula_cell"]].append({key: value for key, value in row.items() if key != "site"})
    return grouped


def _evaluate(source, request, *, historical=None):
    with closing(FormulaEvaluator(source, track_branch_sites=True)) as evaluator:
        for address, value in request["inputs"].items():
            ref = _parse_reference(address, "")
            cell = evaluator.workbook[ref.sheet].cell(ref.min_row, ref.min_col)
            if cell.data_type == "f" or evaluator._key(ref.sheet, ref.min_row, ref.min_col) in evaluator.array_cells:
                raise ValueError(f"Supplement input is a formula at {address}")
            cell.value = value
        target_addresses = {}
        for name, address in request["targets"].items():
            ref = _parse_reference(address, "")
            evaluator.evaluate_cell(ref.sheet, ref.min_row, ref.min_col, dependency=False)
            target_addresses[name] = evaluator._address(evaluator.sheet_names[ref.sheet.casefold()],
                                                        ref.min_row, ref.min_col)
        cells = _formula_cells(evaluator.cells.values())
        model = {**request, "cells": cells, "targets": {name: cells[address]
                 for name, address in target_addresses.items()}}
        ranges = _ranges(evaluator.dynamic_ranges)
        if historical is not None:
            old_events = historical["branches"]
            recorded_errors = any("condition_error" in row for row in old_events)
            readback = _branch_readback(evaluator.branches, omit_condition_errors=not recorded_errors)
            if (readback != _branch_readback(old_events) or cells != _formula_cells(historical["cells"])
                    or ranges != _ranges(historical["dynamic_ranges"])):
                raise ValueError(f"Historical supplement trace differs from source replay at {request['case_id']}")
        branches = {(row["formula_cell"], row["site"], str(arm))
                    for row in evaluator.branches if "condition_error" not in row
                    for arm in (1, 2) if (row["selected_argument"] or 2) & arm}
        return model, branches, ranges


def _capture_report(source, source_sha, requests, reference, progress, *, require_all_validation=False,
                    require_numeric_targets=False):
    from excel_to_act.steps.step5.workflow import _case_formula_ranges

    reference_cells, reference_branches, reference_ranges, reference_paths = reference
    results, prepared, active = [], [], set()
    for request in requests:
        result = {"case_id": request["case_id"], "inputs": request["inputs"], "status": "fail"}
        results.append(result)
        progress(f"Supplement · trace {request['case_id']}")
        try:
            model, branches, ranges = _evaluate(source, request)
        except (KeyError, ValueError) as exc:
            result["reason"] = str(exc)
            continue
        new_branches = branches - reference_branches
        result.update(active_formula_count=len(model["cells"]), candidate_new_branch_count=len(new_branches))
        active.update(model["cells"])
        prepared.append((request, result, model, new_branches, ranges - reference_ranges,
                         _path_digest(branches, ranges)))
    if not prepared:
        return {"status": "fail", "reason": "No candidate formula trace completed", "results": results}

    capture_ranges = _case_formula_ranges({"cells": [{"address": address, "role": "calculated_formula"}
                                                     for address in active]})
    confirmed_branches, confirmed_paths = set(), set()
    with TemporaryDirectory(prefix="excel-to-act-supplement-") as directory:
        folder = Path(directory)
        progress(f"Supplement · Excel {len(prepared)} × {len(requests[0]['targets'])}")
        try:
            capture_scenarios(source, [item[0] for item in prepared], capture_ranges,
                              output=folder, check_validation=True)
        except Exception as exc:
            if isinstance(exc, ImportError) or getattr(exc, "hresult", None) in {-2147221005, -2147221164}:
                return {"status": "not_run", "reason": "Microsoft Excel or pywin32 is unavailable", "results": []}
            return {"status": "fail", "reason": str(exc), "results": results}

        for request, result, model, new_branches, new_ranges, path_digest in prepared:
            path = folder / f"{request['case_id']}.json"
            try:
                native = wf.read_json(path)
                if native["validation"].keys() != request["inputs"].keys():
                    raise ValueError("Excel input validation readback is incomplete")
                if any(value is False or (require_all_validation and value is not True)
                       for value in native["validation"].values()):
                    raise ValueError("Excel rejected a candidate input combination")
                if require_numeric_targets and any(type(value) not in (int, float) or not isfinite(value)
                                                   for row in (native, model) for value in row["targets"].values()):
                    raise ValueError("A candidate output is missing or nonnumeric")
                comparison = compare_scenario(request, native, model, list(model["cells"]), source_sha256=source_sha)
            except (OSError, KeyError, ValueError) as exc:
                result["reason"] = str(exc)
                continue
            mismatches = comparison.pop("mismatches")
            result.update(status=comparison["status"], native_sha256=wf.hash_file(path),
                          engine_settings=native["engine_settings"], comparison=comparison,
                          outputs={name: {"excel": value, "python": model["targets"][name]}
                                   for name, value in native["targets"].items()},
                          mismatch_count=len(mismatches), mismatch_examples=mismatches[:4])
            if comparison["status"] == "pass":
                result.update(new_formula_count=len(model["cells"].keys() - reference_cells),
                              new_branch_count=len(new_branches), new_branch_examples=sorted(new_branches)[:4],
                              new_range_count=len(new_ranges), new_range_examples=sorted(new_ranges)[:4],
                              branch_path_sha256=path_digest, new_branch_path=path_digest not in reference_paths)
                confirmed_branches.update(new_branches)
                if result["new_branch_path"]:
                    confirmed_paths.add(path_digest)
    status = "pass" if all(result["status"] == "pass" for result in results) else "fail"
    return {"status": status, "results": results, "new_branch_count": len(confirmed_branches),
            "new_branch_path_count": len(confirmed_paths)}


def run_supplement(root: Path, layout: dict, progress=print, *, output_targets=None) -> dict:
    """Write a source-bound exploratory result independently of formal Step 6 evidence."""
    from excel_to_act.steps.step5.workflow import _stage4

    root = root.resolve()
    workflow, revision, report, bundle = _stage4(root)
    artifact = revision["artifact"]
    source_sha = workflow["source"]["workbook_sha256"]
    source = Path(workflow["source"]["step1_source_copy_path"])
    layout_path = bundle / "input_layout.json"
    if (not report["bundle"]["files"].get("input_layout.json")
            or wf.read_json(layout_path) != layout or layout.get("source_sha256") != source_sha
            or wf.hash_file(source) != source_sha):
        raise ValueError("Supplement source or layout differs from the current approved generation")
    payload = {"schema_version": "step5.supplement.v1", "scope": "exploratory",
               "source_sha256": source_sha, "stage4_artifact_sha256": artifact["json_sha256"],
               "comparison_engine": "FormulaEvaluator / Microsoft Excel", "updates_formal_support": False,
               "status": "not_run", "reason": "No supported new combinations", "results": [],
               "new_branch_count": 0, "new_branch_path_count": 0}
    contract = layout.get("variable_contract", {})
    support = contract.get("support_domain", {})
    if support.get("status") == "exact_cases" and not layout.get("external_bindings"):
        boundary = contract.get("input_boundary", {}).get("artifact", {})
        boundary_path = (root / boundary.get("json", "")).resolve()
        if (not boundary_path.is_relative_to(root) or not boundary_path.is_file()
                or wf.hash_file(boundary_path) != boundary.get("json_sha256")):
            raise ValueError("Supplement input boundary is missing or changed")
        sample = wf.read_json(boundary_path).get("sample_boundary", {})
        axes = sample.get("case_axes", {})
        targets = _supplement_targets(contract.get("output_provenance", {}), output_targets)
        if len(axes) >= 2 and targets and not sample.get("external_vectors") and support.get("cases"):
            scope = _pricing_guards(source)
            addresses, pricing_targets, maturity_cap = scope or (list(axes), None, None)
            if scope:
                allowed = all(pricing_targets.get(name, "").casefold() == address.casefold()
                              for name, address in targets.items())
            else:
                allowed = _independent_input_rules(source, addresses)
            if allowed and set(addresses) == set(axes):
                known, reference = _approved_evidence(support["cases"], source_sha, source=source, targets=targets)
                candidates = _candidates(addresses, axes, known, maturity_cap)
                requests = [{"case_id": f"supplement-{index:02}", "inputs": row, "targets": targets, "rates": {}}
                            for index, row in enumerate(candidates, 1)]
                if requests:
                    payload.pop("reason")
                    payload.update(reference_case_count=len(known), **_capture_report(
                        source, source_sha, requests, reference, progress, require_all_validation=scope is None,
                        require_numeric_targets=scope is not None))
    _, current = wf.load_workflow(root)
    latest = wf.current_revision(current, 4)
    if (latest is None or latest["artifact"] != artifact
            or current["source"]["workbook_sha256"] != source_sha
            or wf.hash_file(root / artifact["json"]) != artifact["json_sha256"]
            or wf.hash_file(source) != source_sha):
        raise ValueError("Supplement source or approved generation changed during the run")
    wf._atomic_write(root / "stage5" / "supplement.json", wf.json_bytes(payload))
    return payload
