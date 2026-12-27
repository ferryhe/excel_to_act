"""Static geometry for OFFSET calls that depend on one reviewed source selector."""

from __future__ import annotations

from dataclasses import dataclass, replace
from math import ceil, floor, isfinite
from pathlib import Path
import re
from typing import Any, Iterable

from openpyxl import load_workbook

from excel_to_act.steps.conversion_workflow import hash_file, read_json
from excel_to_act.steps.step3.calculation import CalculationBlocked, CellRange, _Parser
from excel_to_act.steps.step3.input_boundary import _address_key, _catalog_selector_domains


@dataclass(frozen=True)
class OffsetCandidate:
    call_index: int
    selector: dict[str, Any]
    anchor: CellRange
    axis: str
    fixed_offset: int
    height: int
    width: int

    def evidence(self) -> dict[str, Any]:
        return {"call_index": self.call_index, "selector_variable_id": self.selector["variable_id"],
                "selector_source_ref": self.selector["source_ref"], "anchor": self.anchor.address,
                "axis": self.axis, "fixed_offset": self.fixed_offset, "height": self.height, "width": self.width}

    def selected_range(self, value: int) -> CellRange | None:
        row = self.anchor.min_row + (value if self.axis == "row" else self.fixed_offset)
        col = self.anchor.min_col + (value if self.axis == "column" else self.fixed_offset)
        end_row, end_col = row + self.height - 1, col + self.width - 1
        if not (1 <= row <= end_row <= 1_048_576 and 1 <= col <= end_col <= 16_384):
            return None
        return CellRange(self.anchor.sheet, row, col, end_row, end_col)


def _integer_literal(tokens: list) -> int | None:
    if len(tokens) not in {1, 2} or tokens[-1].subtype != "NUMBER":
        return None
    prefix = tokens[0].value if len(tokens) == 2 else ""
    if (len(tokens) == 2 and (tokens[0].type != "OPERATOR-PREFIX" or prefix not in {"+", "-"})
            or not re.fullmatch(r"[0-9]+", tokens[-1].value)):
        return None
    try:
        return int(prefix + tokens[-1].value)
    except ValueError:
        return None


def _single_reference(node: tuple, tokens: list) -> CellRange | None:
    if (len(tokens) == 1 and node[0] == "reference" and node[1].single
            and ":" not in tokens[0].value):
        return node[1]
    return None


def _parse_offset_sites(formula: str, sheet: str) -> dict[int, tuple[list, list]]:
    try:
        parser = _Parser(formula, sheet, offset_sites={})
    except CalculationBlocked:
        return {}
    tokens = parser.tokens
    opened = []
    sites = {}
    for end, token in enumerate(tokens):
        if token.type not in {"FUNC", "PAREN", "ARRAY"}:
            continue
        if token.subtype == "OPEN":
            opened.append(end)
            continue
        if not opened:
            return {}
        start = opened.pop()
        # Two single-cell refs and three signed literals take at most 14 tokens with delimiters.
        if tokens[start].value.upper() != "OFFSET(" or end - start >= 14:
            continue
        left, right = start, end
        while (left > 0 and right + 1 < len(tokens)
               and tokens[left - 1].type == tokens[right + 1].type == "PAREN"
               and tokens[left - 1].subtype == "OPEN" and tokens[right + 1].subtype == "CLOSE"):
            left, right = left - 1, right + 1
        if ((left > 0 and tokens[left - 1].value.endswith((":", ":(")))
                or (right + 1 < len(tokens) and tokens[right + 1].value.startswith(":"))):
            continue
        # Parsing only this call preserves its proof when an enclosing expression is unsupported.
        parser.tokens, parser.position, parser.offset_sites = tokens[start:end + 1], 0, {}
        try:
            parser.parse()
        except (ValueError, RecursionError):
            continue
        if 1 in parser.offset_sites:
            sites[start + 1] = parser.offset_sites[1]
    return sites


def offset_calls(formula: str, sheet: str, sheet_names: dict[str, str],
                 domains: dict[str, dict[str, Any]]) -> dict[int, OffsetCandidate]:
    if not domains or "offset(" not in formula.casefold():
        return {}
    sites = _parse_offset_sites(formula, sheet)
    calls = {}
    for index, (args, spans) in sorted(sites.items()):
        if len(args) < 3 or len(spans) not in {3, 4, 5}:
            continue
        anchor = _single_reference(args[0], spans[0])
        if anchor is None or anchor.sheet.casefold() not in sheet_names:
            continue
        row = _single_reference(args[1], spans[1])
        column = _single_reference(args[2], spans[2])
        if (row is None) == (column is None):
            continue
        selector = row if row is not None else column
        domain = domains.get(_address_key(selector.address))
        fixed_offset = _integer_literal(spans[2 if row is not None else 1])
        height = _integer_literal(spans[3]) if len(spans) >= 4 and spans[3] else 1
        width = _integer_literal(spans[4]) if len(spans) == 5 and spans[4] else 1
        if domain is None or fixed_offset is None or height is None or width is None or min(height, width) < 1:
            continue
        calls[index] = OffsetCandidate(index, domain, replace(anchor, sheet=sheet_names[anchor.sheet.casefold()]),
                                       "row" if row is not None else "column", fixed_offset, height, width)
    return calls


def check_selector_evidence(trace: dict, reference: dict, boundary: dict) -> dict[str, dict]:
    """Check the selector assumptions against the current reviewed catalog, before use."""
    declared = trace.get("offset_selector_domains", [])
    if not declared and "offset_candidates" not in trace:
        return {}
    trace_bound = trace.get("input_boundary", {})
    source = boundary["source"]
    artifacts = boundary["input_artifacts"]
    if (any(trace_bound.get(key) != reference.get(key)
            for key in ("revision", "boundary_sha256", "artifact", "review_receipts"))
            or trace_bound.get("catalog_input_sha256") != artifacts.get("catalog_input_sha256")
            or trace_bound.get("targets_input_sha256") != artifacts.get("targets_sha256")
            or trace.get("source_sha256") != source["workbook_sha256"]
            or trace.get("binding_sha256") != source["analysis_binding_sha256"]):
        raise ValueError("OFFSET selector evidence is stale for the current confirmed input boundary. Review again.")
    current = _catalog_selector_domains(boundary)
    used = {}
    if not isinstance(declared, list) or not declared:
        raise ValueError("OFFSET candidate trace is missing its reviewed selector domains")
    for record in declared:
        address_key = _address_key(record["source_ref"])
        if (address_key in used or address_key not in current or record != current[address_key]
                or any(type(value) is not int for value in record["selector_values"])):
            raise ValueError("OFFSET selector assumptions differ from the current confirmed input boundary. Review again.")
        used[address_key] = record
    return used


def verify_offset_geometry(trace: dict, domains: dict[str, dict], sheet_names: dict[str, str]) -> None:
    expected = {}
    used = {}
    for cell in trace.get("cells", []) if domains else ():
        calls = offset_calls(cell["formula"], cell["address"].rsplit("!", 1)[0], sheet_names, domains)
        for index, call in calls.items():
            expected[cell["address"], index] = (call, cell["formula_sha256"])
            used[call.selector["variable_id"]] = call.selector
    records = trace.get("offset_candidates", [])
    declared = trace.get("offset_selector_domains", [])
    if ({record["variable_id"]: record for record in declared} != used or len(declared) != len(used)
            or len(records) != len(expected)):
        raise ValueError("OFFSET candidate trace is missing current per-call selector evidence. Trace again.")
    for record in records:
        call, formula_sha = expected.pop((record["address"], record["call_index"]), (None, None))
        if (call is None or formula_sha != record.get("formula_sha256")
                or any(record.get(key) != value for key, value in call.evidence().items())
                or any(key not in record or record[key] is not None
                       for key in ("actual_selected_ranges", "native_verified_coordinates"))):
            raise ValueError("OFFSET candidate trace differs from the parsed source call. Trace again.")
        values = call.selector["selector_values"]
        ranges, reasons = record["candidate_ranges"], record["unresolved_reasons"]
        if (record.get("geometry_status") != ("unresolved" if reasons else "known")
                or (ranges and len(ranges) != len(values)) or (not ranges and not reasons)):
            raise ValueError("OFFSET candidate trace has incomplete candidate geometry. Trace again.")
        actual_reasons = set()
        for choice, value in zip(ranges, values):
            extent = call.selected_range(value)
            if (type(choice.get("selector_value")) is not int or choice["selector_value"] != value
                    or choice.get("source_ref") != (extent.address if extent is not None else None)
                    or ((extent is None) != ("offset_out_of_bounds" in choice["unresolved_reasons"]))):
                raise ValueError("OFFSET candidate extent differs from its reviewed selector and source call. Trace again.")
            actual_reasons.update(choice["unresolved_reasons"])
        if ranges and actual_reasons != set(reasons):
            raise ValueError("OFFSET candidate trace has inconsistent unresolved reasons. Trace again.")


def _in_domain(value: Any, allowed: set[int]) -> bool:
    return type(value) in (int, float) and value in allowed


def check_selector_values(domains: dict[str, dict], observed: Iterable[tuple[str, Any]], label: str) -> None:
    allowed = {}
    for address, value in observed:
        key = _address_key(address)
        domain = domains.get(key)
        if domain is not None:
            if key not in allowed:
                allowed[key] = set(domain["selector_values"])
            if not _in_domain(value, allowed[key]):
                raise ValueError(f"{label} OFFSET selector {domain['source_ref']} is outside its reviewed integer "
                                 "domain. Review the input boundary and trace again.")


def _compatible_range(declaration: dict, allowed: set[int]) -> bool:
    policy = declaration.get("allowed_range", {})
    if declaration.get("allow_blank") or declaration.get("value_type") not in {"integer", "number"}:
        return False
    if policy.get("status") == "enum":
        choices = policy.get("values", [])
        return bool(choices) and all(_in_domain(value, allowed) for value in choices)
    if policy.get("status") != "declared" or "maximum" not in policy:
        return False
    upper = policy["maximum"]
    lower = policy.get("minimum", float("-inf"))
    exclusive = policy.get("exclusive_minimum", float("-inf"))
    if not isfinite(upper) or not isfinite(max(lower, exclusive)):
        return False
    if declaration["value_type"] == "number":
        return lower == upper and exclusive < lower and _in_domain(lower, allowed)
    start = ceil(max(lower, exclusive))
    if start == exclusive:
        start += 1
    end = floor(upper)
    return 0 < end - start + 1 == sum(start <= value <= end for value in allowed)


def check_selector_contract(domains: dict[str, dict], declarations: dict[str, dict]) -> None:
    for domain in domains.values():
        declaration = declarations.get(domain["variable_id"])
        if declaration is None or declaration.get("mutability") == "immutable":
            continue
        if (declaration.get("mutability") != "mutable"
                or not _compatible_range(declaration, set(domain["selector_values"]))):
            raise ValueError(f"Allowed domain for OFFSET selector {domain['source_ref']} is incompatible or unproved. "
                             "Review the input boundary and trace again.")


def check_saved_selector_values(domains: dict[str, dict], source: Path, source_sha256: str) -> None:
    if not domains:
        return
    if hash_file(source) != source_sha256:
        raise ValueError("OFFSET selector workbook changed before the source literal check")
    workbook = load_workbook(source, read_only=False, data_only=False, keep_vba=False)
    try:
        titles = {name.casefold(): name for name in workbook.sheetnames}
        observed = []
        for key, domain in domains.items():
            sheet, address = key.rsplit("!", 1)
            cell = workbook[titles[sheet]][address] if sheet in titles else None
            value = cell.value if cell is not None and cell.data_type == "n" else None
            observed.append((domain["source_ref"], value))
        check_selector_values(domains, observed, "Saved workbook")
    finally:
        workbook.close()
    if hash_file(source) != source_sha256:
        raise ValueError("OFFSET selector workbook changed during the source literal check")


def check_design_selector_inputs(domains: dict[str, dict], design: dict) -> None:
    if not domains:
        return
    interface = design.get("tool_interface") or {}
    declarations = {item["variable_id"]: item for item in interface.get("objects", [])}
    check_selector_contract(domains, declarations)
    check_selector_values(domains, (
        (item["source_cell"], item["source_literal"])
        for scenario in design.get("scenarios", []) for item in scenario.get("primary_inputs", {}).values()
        if isinstance(item, dict) and "source_cell" in item and "source_literal" in item
    ), "Design scenario")
    for case in (interface.get("support_domain") or {}).get("cases", []):
        reference = case["raw_request"]
        path = Path(reference["path"]).expanduser().resolve()
        if not path.is_file() or hash_file(path) != reference["sha256"]:
            raise ValueError("OFFSET selector exact-case raw request is stale")
        raw = read_json(path)
        check_selector_values(domains, ((record["qualified_address"], record["value"])
                                       for record in raw["input_overrides"]), "Exact-case request")
