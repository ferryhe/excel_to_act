"""Find comparisons and logical tests that consume a newly associated power chain."""

from collections import defaultdict
import math

from openpyxl.utils.cell import get_column_letter

from excel_to_act.references import CellRange, a1_columns, static_name_definition, static_range
from excel_to_act.steps.step3.calculation import (
    CalculationBlocked, ExcelError, UnparenthesizedPower, _parse_formula, _parse_reference, offset_reference,
)
from excel_to_act.steps.step3.operators import COMPARISONS

POWER_CONSUMER_ERROR = "unparenthesized power chain in an unverified comparison or selection"
_DYNAMIC_CALLS = {"OFFSET", "INDIRECT", "INDEX"}
_UNKNOWN = object()


def decision_operands(node, *, index_selection=False):
    kind, op = node[:2]
    if kind == "binary" and op in COMPARISONS:
        return node[2:4]
    if kind == "call":
        if op == "IF":
            return node[2][:1]
        if op in {"AND", "OR"}:
            return node[2]
        if op == "INDEX" and index_selection:
            return node[2][1:]
        from excel_to_act.steps.step4.modular_runtime import CONDITIONAL_AGGREGATES

        if op in CONDITIONAL_AGGREGATES:
            return tuple(arg for index, arg in enumerate(node[2]) if criteria_test_operand(op, index))
    return ()


def criteria_test_operand(name, index):
    """The tested ranges and criteria choose rows; separate amounts only contribute values."""
    from excel_to_act.steps.step4.modular_runtime import criteria_range_operand

    return not criteria_range_operand(name, index) or not (
        (name == "SUMIF" and index == 2) or (name in {"SUMIFS", "AVERAGEIFS"} and index == 0))


def _children(node):
    kind = node[0]
    if kind == "binary":
        return node[2:4]
    if kind == "unary":
        return node[2:3]
    if kind == "call":
        return node[2]
    if kind == "range":
        return node[1:3]
    if kind == "array":
        return tuple(item for row in node[1] for item in row)
    return ()


def power_chain_operand(operands, sheet, references, names, *, owner="", sites=None, resolved=None):
    """Follow worksheet formulas without evaluating operands or choosing an IF arm."""
    pending = [(node, sheet, owner, sites or {}) for node in reversed(operands)]
    seen = set()
    while pending:
        node, sheet, owner, sites = pending.pop()
        if isinstance(node, UnparenthesizedPower):
            return True
        kind, op = node[:2]
        if kind in {"reference", "columns"}:
            for key, formula in references(op):
                if key not in seen:
                    seen.add(key)
                    child_owner = cell_address(key).casefold()
                    pending.append((formula, op.sheet, child_owner, dynamic_sites(formula) if resolved else {}))
        elif kind == "name" and (key := (sheet.casefold(), op.casefold())) not in seen:
            seen.add(key)
            formula = names(sheet, op)
            if formula is not None:
                pending.append((formula, sheet, owner, sites))
        elif kind == "call" and op in _DYNAMIC_CALLS and resolved is not None:
            selections = resolved(owner, sheet, op, sites.get(id(node[2])), node[2])
            arguments = node[2] if op == "INDIRECT" else node[2][1:]
            pending.extend((child, sheet, owner, sites) for child in (*arguments, *selections))
        else:
            pending.extend((child, sheet, owner, sites) for child in reversed(_children(node)))
    return False


def _walk(tree):
    pending = [tree]
    while pending:
        node = pending.pop()
        yield node
        pending.extend(reversed(_children(node)))


def dynamic_sites(tree):
    """Stable call ordinals shared by parsed and lowered trees, including inactive calls."""
    return {id(node[2]): site
            for site, node in enumerate((node for node in _walk(tree)
                                         if node[0] == "call" and node[1] in _DYNAMIC_CALLS), 1)}


def _literal(node):
    if node[0] == "literal":
        return node[1]
    if node[0] == "unary" and node[1] in {"+", "-"}:
        value = _literal(node[2])
        if type(value) in {int, float}:
            return -value if node[1] == "-" else value
    return _UNKNOWN


def _static_selection(sheet, function, args):
    if function == "INDIRECT":
        if not args or (len(args) > 1 and _literal(args[1]) not in {True, 1}):
            return None
        if isinstance(text := _literal(args[0]), str):
            if area := _parse_reference(text, sheet):
                return (("reference", area),)
            if not any(char in text for char in "![]"):
                return (("name", text),)
        return None
    if not args or args[0][0] != "reference":
        return None
    base = args[0][1]
    values = tuple(_literal(arg) for arg in args[1:])
    if function == "INDEX" and len(values) in {1, 2} and _UNKNOWN not in values:
        from excel_to_act.steps.step4.modular_runtime import index_window

        selection = index_window(base.shape, values[0], values[1:], error_type=ExcelError)
        if isinstance(selection, ExcelError):
            return ()
        (row, col), (height, width), _ = selection
        return (("reference", offset_reference(base, row, col, height, width)),)
    if (function == "OFFSET" and 2 <= len(values) <= 4
            and all(type(value) in {int, float, bool} and math.isfinite(value) for value in values[:2])
            and all(value is None or type(value) in {int, float, bool} and math.isfinite(value)
                    for value in values[2:])):
        area = offset_reference(base, *(None if value is None else int(value) for value in values))
        return (("reference", area),) if area else ()
    return None


def bound_dynamic_ranges(programs, records=()):
    """Use observed call sites and bound geometry without evaluating a worksheet."""
    observed = defaultdict(list)
    sheets = {key[0] for key in programs}
    for record in records:
        if not isinstance(record, dict) or not isinstance(record.get("formula_cell"), str):
            continue
        owner = record["formula_cell"].casefold()
        function = record.get("function")
        target = record.get("selected_range")
        if function not in _DYNAMIC_CALLS or not isinstance(target, str):
            continue
        if area := static_range(target, owner.rpartition("!")[0]):
            observed[owner, function, record.get("site")].append(("reference", area))

    def selected(owner, sheet, function, site, args):
        actual = observed.get((owner, function, site), ())
        known = _static_selection(sheet, function, args)
        if known is not None:
            return (*actual, *known)
        if function == "INDEX":
            return (*actual, *args[:1])
        # A variable OFFSET stays on its base sheet. A variable INDIRECT can target other sheets.
        if function == "OFFSET" and args and args[0][0] == "reference":
            sheets_to_check = (args[0][1].sheet,)
        else:
            sheets_to_check = sheets
        candidates = (("reference", CellRange(key, 1, 1, 1_048_576, 16_384)) for key in sheets_to_check)
        return (*actual, *candidates)

    return selected


def power_consumer_cells(programs, names=None, *, index_selection=False, resolved=None):
    """Yield worksheet coordinates of unsupported consumers in bound formula trees."""
    by_sheet = defaultdict(list)
    decisions = []
    has_chain = False
    has_name = False
    for key, tree in programs.items():
        by_sheet[key[0]].append(key)
        for node in _walk(tree):
            has_chain |= isinstance(node, UnparenthesizedPower)
            has_name |= node[0] == "name"
            if operands := decision_operands(node, index_selection=index_selection):
                decisions.append((key, operands))
    if not has_chain and (names is None or not has_name):
        return

    def references(area):
        sheet = area.sheet.casefold()
        if area.single:
            key = sheet, area.min_row, area.min_col
            if key in programs:
                yield key, programs[key]
        else:
            for key in by_sheet[sheet]:
                _, row, col = key
                if area.min_row <= row <= area.max_row and area.min_col <= col <= area.max_col:
                    yield key, programs[key]

    reported = set()
    site_maps = {}
    for key, operands in decisions:
        if key in reported:
            continue
        if resolved is not None and key not in site_maps:
            site_maps[key] = dynamic_sites(programs[key])
        if power_chain_operand(operands, key[0], references, names or _no_name,
                               owner=cell_address(key).casefold(), sites=site_maps.get(key), resolved=resolved):
            reported.add(key)
            yield key


def _no_name(_sheet, _name):
    return None


def worksheet_name_tree(workbook, sheet, name):
    definition, _ = static_name_definition(workbook, sheet, name)
    text = getattr(definition, "attr_text", None)
    if not isinstance(text, str) or not text or "[" in text:
        return None
    text = text.removeprefix("=")
    reference = _parse_reference(text, sheet)
    if reference is not None:
        return "reference", reference
    if columns := a1_columns(text, sheet):
        return "columns", columns[0]
    try:
        return _parse_formula("=" + text, sheet, False)[0]
    except CalculationBlocked:
        return None


def cell_address(key, sheet_names=None):
    sheet, row, col = key
    return f"{sheet if sheet_names is None else sheet_names[sheet]}!{get_column_letter(col)}{row}"
