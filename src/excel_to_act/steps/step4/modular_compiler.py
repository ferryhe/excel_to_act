"""Compile one mapped source formula into a direct logical-variable function."""

from __future__ import annotations

import ast
from ast import literal_eval
from bisect import bisect_left, bisect_right
from functools import lru_cache, partial
from heapq import heappop, heappush
from itertools import product
import re
from dataclasses import dataclass, replace
from typing import Any, Callable, Literal

from openpyxl.utils.cell import (
    column_index_from_string,
    get_column_letter,
    quote_sheetname,
    range_boundaries,
)

from excel_to_act.references import approved_reference_geometry, if_arm_shape, static_range, traced_table_column
from excel_to_act.schemas.step3_ontology import TEXT_ARITY, ModelOntology
from excel_to_act.steps.step3.calculation import (
    CalculationBlocked, CellRange, ExcelError, _Parser, _parse_reference, stale_operator_formula,
)
from excel_to_act.steps.step3.operators import (
    ARRAY_AGGREGATES, CALLS, DATE_FUNCTIONS, ERROR_HANDLERS, array_offset_error_handler, decision_sites, lower_program,
    materializes_scalar_formula,
    reference_sumproduct, valid_call_arguments,
)
from excel_to_act.steps.step3.power_consumers import POWER_CONSUMER_ERROR, bound_dynamic_ranges, power_consumer_cells
from excel_to_act.steps.step4.modular_runtime import CONDITIONAL_AGGREGATES, criteria_range_operand, vlookup_mode


_HELPERS = {"if": "excel_if", "iferror": "excel_iferror", "ifna": "excel_ifna",
            "and": "excel_and", "or": "excel_or", "sum": "excel_sum",
            "min": "minimum", "max": "maximum", "lookup": "vlookup", "round": "excel_round"}
_CALLS = {name: _HELPERS.get(op, op) for op, name in CALLS.items()}
_FUNCTION_NAME = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")


@dataclass(frozen=True)
class SourceCell:
    variable_id: str
    indices: tuple[int, ...]
    axes: tuple[str | None, ...]
    role: str
    source_address: str | None = None
    metadata_group: str | None = None


def _origin(value: Any) -> int:
    if isinstance(value, int) and not isinstance(value, bool):
        return value
    if isinstance(value, str) and value.isalpha():
        return column_index_from_string(value.upper())
    raise CalculationBlocked(f"semantic coordinate map has an invalid origin: {value!r}")


def _indices_for_coordinate(
    mapping: dict[str, Any], row: int, col: int, shape: list[int],
    extent: CellRange,
) -> tuple[tuple[int, ...], tuple[str | None, ...]]:
    if not shape:
        return (), ()
    indices: list[int | None] = [None] * len(shape)
    axes: list[str | None] = [None] * len(shape)
    array_ref = mapping.get("array_ref")
    if isinstance(array_ref, str):
        bounds = range_boundaries(array_ref.replace("$", ""))
        if any(value is None for value in bounds):
            raise CalculationBlocked(f"semantic array index map has incomplete bounds: {array_ref}")
        array_min_col, array_min_row, _array_max_col, _array_max_row = bounds
    else:
        array_min_col, array_min_row = extent.min_col, extent.min_row
    for axis in mapping.get("axes", []):
        dimension = axis.get("dimension")
        coordinate = axis.get("source_coordinate")
        origin = axis.get("origin", 0)
        offset = axis.get("index_origin", 0)
        if (not isinstance(dimension, int) or dimension < 0 or dimension >= len(shape)
                or not isinstance(offset, int)):
            raise CalculationBlocked("semantic coordinate map has an invalid axis dimension")
        if coordinate == "row":
            value = row - _origin(origin) + offset
        elif coordinate == "column":
            value = col - _origin(origin) + offset
        elif coordinate == "array_row":
            value = row - array_min_row + offset
        elif coordinate == "array_column":
            value = col - array_min_col + offset
        else:
            raise CalculationBlocked(f"semantic coordinate map uses an unsupported source coordinate: {coordinate}")
        indices[dimension] = value
        axes[dimension] = axis.get("axis")
    for fixed in mapping.get("fixed_axes", []):
        dimension, value = fixed.get("dimension"), fixed.get("index")
        if (not isinstance(dimension, int) or dimension < 0 or dimension >= len(shape)
                or not isinstance(value, int)):
            raise CalculationBlocked("semantic fixed-axis map has an invalid dimension or index")
        indices[dimension] = value
        if fixed.get("axis"):
            axes[dimension] = fixed["axis"]
    if mapping.get("kind") == "scalar" and isinstance(mapping.get("index"), int):
        indices[0] = mapping["index"]
    if any(value is None for value in indices):
        raise CalculationBlocked("semantic coordinate map does not define every variable axis")
    result = tuple(int(value) for value in indices)
    if any(value < 0 or value >= shape[dimension] for dimension, value in enumerate(result)):
        raise CalculationBlocked(f"semantic coordinate map points outside declared shape {shape}: {result}")
    return result, tuple(axes)


def build_source_cell_index(semantic_plan: dict[str, Any]) -> dict[tuple[str, int, int], list[SourceCell]]:
    """Index declared source extents as logical variable coordinates for compilation."""
    result: dict[tuple[str, int, int], list[SourceCell]] = {}
    formula_members: dict[str, set[tuple[str, int, int]]] = {}
    formula_family_members: dict[tuple[str, str], set[tuple[str, int, int]]] = {}

    def add_formula_member(variable_id: str, family_id: str | None, address: Any,
                           *, array: bool = False) -> None:
        if not isinstance(address, str):
            kind = "array formula" if array else "formula"
            raise CalculationBlocked(f"{kind} member address is not text")
        reference = _parse_reference(address, "Main")
        if reference is None or not reference.single:
            kind = "array formula" if array else "formula"
            raise CalculationBlocked(f"{kind} member is not a qualified cell: {address}")
        key = (reference.sheet.casefold(), reference.min_row, reference.min_col)
        formula_members.setdefault(variable_id, set()).add(key)
        if isinstance(family_id, str):
            formula_family_members.setdefault((variable_id, family_id), set()).add(key)

    for mapping in semantic_plan.get("source_mappings", []):
        variable_id = mapping.get("variable_id")
        if not isinstance(variable_id, str):
            continue
        for address in mapping.get("source_members", []):
            add_formula_member(variable_id, mapping.get("source_family_id"), address)
    for array_group in semantic_plan.get("array_mappings", []):
        for instance in array_group.get("instances", []):
            variable_id = instance.get("variable_id")
            if not isinstance(variable_id, str):
                continue
            family_id = instance.get("anchor_source_family_id")
            addresses = [instance.get("anchor"), *instance.get("source_members", [])]
            for address in addresses:
                add_formula_member(variable_id, family_id, address, array=True)
    variables = semantic_plan.get("variables")
    if isinstance(variables, dict):
        variable_records = [(key, value) for key, value in variables.items()]
    elif isinstance(variables, list):
        variable_records = [(item.get("variable_id"), item) for item in variables]
    else:
        raise CalculationBlocked("semantic plan has no logical variable list")
    for variable_id, variable in variable_records:
        shape = variable.get("shape")
        if not isinstance(variable_id, str) or not isinstance(shape, list):
            raise CalculationBlocked("semantic plan has an invalid logical variable")
        variable_role = variable.get("role")
        for source_extent in variable.get("source_extents", []):
            reference = _parse_reference(source_extent.get("ref", ""), "Main")
            mapping = source_extent.get("coordinate_mapping")
            if reference is None or not isinstance(mapping, dict):
                raise CalculationBlocked(f"variable extent has an invalid coordinate map: {variable_id}")
            # Some extents are labels or descriptive evidence, not addressable values
            # (for example a header-only axis on a matrix). They intentionally map only
            # one logical axis and must not be used to invent coordinates on the others.
            mapped_dimensions = {item.get("dimension") for item in mapping.get("axes", [])}
            mapped_dimensions.update(item.get("dimension") for item in mapping.get("fixed_axes", []))
            if len(mapped_dimensions) < len(shape):
                continue
            source_family_id = mapping.get("source_family_id")
            allowed_formula_members = (
                formula_family_members.get((variable_id, source_family_id), set())
                if isinstance(source_family_id, str) else formula_members.get(variable_id, set()))
            for row in range(reference.min_row, reference.max_row + 1):
                for col in range(reference.min_col, reference.max_col + 1):
                    if (variable_role != "external" and source_extent.get("role") == "formula_output"
                            and (reference.sheet.casefold(), row, col)
                            not in allowed_formula_members):
                        # Source extents can describe a sparse family bounding box.
                        # Only exact mapped members own formula-output coordinates;
                        # gaps may be raw literals or unselected source cells.
                        continue
                    indices, axes = _indices_for_coordinate(mapping, row, col, shape, reference)
                    key = (reference.sheet.casefold(), row, col)
                    cell_role = ("external_boundary_input" if variable_role == "external"
                                 else str(source_extent.get("role", "")))
                    cell = SourceCell(variable_id, indices, axes, cell_role)
                    bucket = result.setdefault(key, [])
                    if cell not in bucket:
                        bucket.append(cell)
        initial = variable.get("initial_condition")
        seed_address = initial.get("seed_ref") if isinstance(initial, dict) else None
        if isinstance(seed_address, str):
            seed_ref = _parse_reference(seed_address, "Main")
            if seed_ref is None:
                raise CalculationBlocked(f"logical variable has an invalid seed reference: {variable_id}")
            logical_index = initial.get("logical_index", 0)
            if not isinstance(logical_index, int):
                raise CalculationBlocked(f"logical variable has an invalid seed index: {variable_id}")
            axis_names = tuple(axis.get("name") for axis in variable.get("axes", []))
            if not shape and seed_ref.single:
                indices_by_cell = {(seed_ref.min_row, seed_ref.min_col): ((), ())}
            elif len(shape) == 1 and seed_ref.single:
                indices_by_cell = {(seed_ref.min_row, seed_ref.min_col): ((logical_index,), (axis_names[0],))}
            elif (len(shape) == 2 and seed_ref.min_row == seed_ref.max_row
                  and seed_ref.max_col - seed_ref.min_col + 1 == shape[1]):
                indices_by_cell = {
                    (seed_ref.min_row, col): ((logical_index, col - seed_ref.min_col), axis_names[:2])
                    for col in range(seed_ref.min_col, seed_ref.max_col + 1)
                }
            else:
                raise CalculationBlocked(f"logical seed extent has an unsupported shape: {variable_id}")
            for (row, col), (indices, axes) in indices_by_cell.items():
                if any(index < 0 or index >= shape[dimension] for dimension, index in enumerate(indices)):
                    raise CalculationBlocked(f"logical seed index is outside declared shape: {variable_id}")
                key = (seed_ref.sheet.casefold(), row, col)
                cell = SourceCell(variable_id, indices, axes, "initial_condition")
                bucket = result.setdefault(key, [])
                if cell not in bucket:
                    bucket.append(cell)
    for item in semantic_plan.get("adapter_metadata_cells", []):
        if not isinstance(item, dict):
            raise CalculationBlocked("adapter metadata coordinate is malformed")
        address, group_id = item.get("address"), item.get("group_id")
        indices, axes = item.get("indices"), item.get("axes", [])
        reference = _parse_reference(address or "", "Main")
        if (reference is None or not reference.single or not isinstance(group_id, str)
                or not isinstance(indices, list) or not indices
                or any(not isinstance(index, int) or index < 0 for index in indices)
                or not isinstance(axes, list) or len(axes) != len(indices)
                or any(axis is not None and not isinstance(axis, str) for axis in axes)):
            raise CalculationBlocked("adapter metadata coordinate has an invalid group or logical index")
        key = (reference.sheet.casefold(), reference.min_row, reference.min_col)
        if result.get(key):
            # A catalog coordinate already owned by a model variable must keep
            # that logical binding; it is not duplicated as adapter metadata.
            continue
        cell = SourceCell(f"__adapter_metadata__.{group_id}", tuple(indices), tuple(axes),
                          "adapter_metadata", metadata_group=group_id)
        result[key] = [cell]
    return result


def _index_expression(cell: SourceCell, owner_axes: tuple[str | None, ...],
                      owner_indices: tuple[int, ...],
                      explicit_alignment: dict[int, int] | None = None) -> str:
    indices = _logical_indices(cell, owner_axes, owner_indices, explicit_alignment)
    result = [str(index) if isinstance(index, int) else _shifted_index(*index) for index in indices]
    return "(" + ", ".join(result) + ("," if len(result) == 1 else "") + ")"


def _logical_indices(cell, owner_axes, owner_indices, explicit_alignment):
    owner_dimensions = {name: dimension for dimension, name in enumerate(owner_axes) if name is not None}
    result = []
    for dimension, index in enumerate(cell.indices):
        axis = cell.axes[dimension] if dimension < len(cell.axes) else None
        owner_dimension = owner_dimensions.get(axis)
        if owner_dimension is None and explicit_alignment is not None:
            owner_dimension = explicit_alignment.get(dimension)
        if owner_dimension is None:
            result.append(index)
            continue
        delta = index - owner_indices[owner_dimension]
        result.append((owner_dimension, delta))
    return tuple(result)


def _shifted_index(dimension: int, delta: int) -> str:
    return f"i{dimension}" if delta == 0 else f"(i{dimension} {'+' if delta > 0 else '-'} {abs(delta)})"


def _mapped_text_owner(reference, indices, mapping):
    coordinates = {"row": str(reference.min_row), "column": str(reference.min_col)}
    for axis in mapping.get("index_mapping", {}).get("axes", []):
        coordinate = axis.get("source_coordinate")
        dimension = axis.get("dimension")
        if coordinate in coordinates and type(dimension) is int and 0 <= dimension < len(indices):
            position = reference.min_row if coordinate == "row" else reference.min_col
            coordinates[coordinate] = _shifted_index(dimension, position - indices[dimension])
    return f"({reference.sheet!r}, {coordinates['row']}, {coordinates['column']})"


def _resolved_source_cells(
    reference: CellRange,
    owner_variable_id: str,
    semantic_plan: dict[str, Any],
    source_index: dict[tuple[str, int, int], list[SourceCell]],
    source_literals: set[str] | None = None,
) -> list[list[SourceCell]]:
    declared_variables = semantic_plan.get("variables", [])
    variables = declared_variables if isinstance(declared_variables, dict) else {
        item["variable_id"]: item for item in declared_variables
    }
    owner = variables.get(owner_variable_id)
    if owner is None:
        raise CalculationBlocked(f"formula output variable is not declared: {owner_variable_id}")
    dependencies = {item.get("variable_id") for item in owner.get("dependencies", [])}
    dependencies.add(owner_variable_id)
    if source_literals is None:
        source_literals = {
            _address_key(address) for address in semantic_plan.get("adapter_source_literals", [])
            if isinstance(address, str)
        }
    rows: list[list[SourceCell]] = []
    for row in range(reference.min_row, reference.max_row + 1):
        cells: list[SourceCell] = []
        for col in range(reference.min_col, reference.max_col + 1):
            declared = source_index.get((reference.sheet.casefold(), row, col), [])
            # Array anchors and some bridge formulas have complete coordinate
            # declarations but no expanded dependency list in the Stage 3 plan.
            candidates = [item for item in declared if item.variable_id in dependencies] or declared
            # A source literal may initialize a derived series at the same cell.
            # When a formula refers to that boundary, the declared seed owner is
            # the derived variable's initial_condition, while the raw variable
            # remains separately bound in the input adapter.
            seed_owners = [item for item in candidates if item.role == "initial_condition"]
            if seed_owners:
                candidates = seed_owners
            owner_axes = {axis.get("name") for axis in owner.get("axes", []) if axis.get("name")}
            axis_matches = [item for item in candidates if owner_axes.intersection(item.axes)]
            if axis_matches:
                candidates = axis_matches
            unique = {(item.variable_id, item.indices, item.axes): item for item in candidates}
            if len(unique) != 1:
                if not unique:
                    address = f"{reference.sheet}!{get_column_letter(col)}{row}"
                    key = _address_key(address)
                    if key in source_literals:
                        cells.append(SourceCell("__source_values__", (), (), "source_literal", key))
                        continue
                address = f"{reference.sheet}!{get_column_letter(col)}{row}"
                reason = "not mapped" if not unique else "ambiguous"
                raise CalculationBlocked(f"active source reference is {reason} for {owner_variable_id}: {address}")
            cells.append(next(iter(unique.values())))
        rows.append(cells)
    return rows


@dataclass(frozen=True)
class _RectangleBinding:
    reference: CellRange
    first: SourceCell
    logical_shape: tuple[int, ...]
    dimensions: tuple[int, ...]

    def rows(self, source_index):
        ref = self.reference
        sheet = ref.sheet.casefold()
        return [[source_index[sheet, row, col][0] for col in range(ref.min_col, ref.max_col + 1)]
                for row in range(ref.min_row, ref.max_row + 1)]


def _source_run_starts(source_index, axis, dimension):
    """Find uninterrupted, unit-stride spans with a single binding at every cell."""
    starts = {}
    for (sheet, row, col), candidates in sorted(source_index.items()):
        if len(candidates) != 1:
            continue
        cell = candidates[0]
        if dimension >= len(cell.indices) or cell.role in {"source_literal", "adapter_metadata"}:
            continue
        key = sheet, row, col
        prior = (sheet, row - 1, col) if axis == 0 else (sheet, row, col - 1)
        start = starts.get(prior)
        if start is not None:
            previous = source_index[prior][0]
            if (cell.variable_id == previous.variable_id and cell.axes == previous.axes and cell.role == previous.role
                    and len(cell.indices) == len(previous.indices)
                    and all(index == other + (i == dimension) for i, (index, other) in
                            enumerate(zip(cell.indices, previous.indices)))):
                starts[key] = start
                continue
        starts[key] = (row, col)[axis]
    return starts


def _rectangle_binding(reference, source_index, run_starts):
    if reference.single:
        return None
    sheet = reference.sheet.casefold()
    row, col = reference.min_row, reference.min_col
    candidates = source_index.get((sheet, row, col), ())
    if len(candidates) != 1:
        return None
    first = candidates[0]
    if not first.indices or first.role in {"source_literal", "adapter_metadata"}:
        return None
    height, width = _source_shape(reference)
    dimensions = {}
    logical_shape = [1] * len(first.indices)
    for axis, size in enumerate((height, width)):
        if size == 1:
            continue
        adjacent = source_index.get((sheet, row + (axis == 0), col + (axis == 1)), ())
        if len(adjacent) != 1 or len(adjacent[0].indices) != len(first.indices):
            return None
        moved = [i for i, (start, stop) in enumerate(zip(first.indices, adjacent[0].indices)) if start != stop]
        if len(moved) != 1 or moved[0] in dimensions.values():
            return None
        dimensions[axis] = moved[0]
        logical_shape[moved[0]] = size
    # Prove the top row, then every column of the rectangle. Each run proves all intervening cells.
    if 1 in dimensions and run_starts(1, dimensions[1]).get((sheet, row, reference.max_col), col + 1) > col:
        return None
    if 0 in dimensions:
        vertical = run_starts(0, dimensions[0])
        if any(vertical.get((sheet, reference.max_row, x), row + 1) > row
               for x in range(col, reference.max_col + 1)):
            return None
    return _RectangleBinding(reference, first, tuple(logical_shape), tuple(dimensions.values()))


def _worksheet_operand(name: str, index: int, parent: bool) -> bool:
    return (name in {"OFFSET", "INDEX"} and index == 0) or (parent and name == "IF" and index > 0)


def _if_range_arm(name, index, argument):
    return name == "IF" and index > 0 and argument[0] == "reference" and not argument[1].single


def _reference_nodes(node: Any, worksheet: bool = False, geometry: bool = False) -> list[tuple[CellRange, bool]]:
    kind = node[0]
    if kind in {"reference", "columns"}:
        return [] if geometry else [(node[1], worksheet)]
    if kind == "range":
        return _reference_nodes(node[1], True) + _reference_nodes(node[2], True)
    if kind == "unary":
        return _reference_nodes(node[2])
    if kind == "binary":
        return _reference_nodes(node[2]) + _reference_nodes(node[3])
    if kind == "call":
        name = str(node[1]).upper().removeprefix("_XLFN.")
        return [reference for index, argument in enumerate(node[2])
                for reference in _reference_nodes(argument, _worksheet_operand(name, index, worksheet)
                    or _if_range_arm(name, index, argument)
                    or name == "COUNT" or name in CONDITIONAL_AGGREGATES and criteria_range_operand(name, index),
                    geometry=name in {"ROW", "ROWS"} or geometry and name == "IF" and index > 0)]
    return []


def _unsupported_nodes(node: Any) -> list[tuple[str, str]]:
    """Return external/invalid references and names requiring lazy resolution."""
    kind = node[0]
    if kind == "unsupported_reference":
        return [(kind, str(node[1]))]
    if kind == "name":
        return [(kind, str(node[1]))]
    if kind in {"range", "binary"}:
        children = node[1:] if kind == "range" else node[2:]
    elif kind == "unary":
        children = (node[2],)
    elif kind == "call":
        children = node[2]
    else:
        children = ()
    return [item for child in children for item in _unsupported_nodes(child)]


def _active_trace_reference(trace: dict[str, Any], formula_cell: str, raw_reference: str,
                            current_sheet: str) -> bool:
    """Check whether an unsupported reference has a matching active trace edge."""
    reference = _parse_reference(raw_reference, current_sheet)
    for edge in trace.get("edges", []):
        if (not isinstance(edge, dict) or not isinstance(edge.get("consumer"), str)
                or not isinstance(edge.get("prerequisite"), str)
                or edge["consumer"].casefold() != formula_cell.casefold()):
            continue
        prerequisite = edge["prerequisite"]
        if prerequisite.casefold() == raw_reference.casefold():
            return True
        cell = _parse_reference(prerequisite, current_sheet)
        if (reference is not None and cell is not None and cell.single
                and reference.sheet.casefold() == cell.sheet.casefold()
                and reference.min_row <= cell.min_row <= reference.max_row
                and reference.min_col <= cell.min_col <= reference.max_col):
            return True
    return False


def _active_trace_name(trace: dict[str, Any], name: str) -> bool:
    return any(isinstance(item, dict) and isinstance(item.get("name"), str)
               and item["name"].casefold() == name.casefold()
               for item in trace.get("names", []))


_VALUE_SLOT = re.compile(
    r"values\[(?P<quote>['\"])(?P<variable>[^'\"]+)(?P=quote)\]"
    r"|(?P<worksheet>(?:runtime\.mapped_worksheet_reference|bound_reference)\(values, )"
    r"(?P<anchor>'(?:\\.|[^'\\])*'|\"(?:\\.|[^\"\\])*\")"
)


def _parameterize_variable_ids(source: str) -> tuple[str, tuple[str, ...]]:
    """Replace variable names and dynamic reference anchors with ordered input slots."""
    variables: list[str] = []
    slots: dict[str, int] = {}

    def replace(match: re.Match[str]) -> str:
        variable = match.group("variable")
        binding = variable if variable is not None else literal_eval(match.group("anchor"))
        if binding not in slots:
            slots[binding] = len(variables)
            variables.append(binding)
        slot = f"refs[{slots[binding]}]"
        return f"values[{slot}]" if variable is not None else match.group("worksheet") + slot

    return _VALUE_SLOT.sub(replace, source), tuple(variables)


def _ast_skeleton(node: Any, reference_key=None, name_key=None, *, branch_sites=False) -> Any:
    kind = node[0]
    if kind in {"reference", "columns", "unsupported_reference"}:
        return (kind,) if reference_key is None else (kind, reference_key(node))
    if kind == "literal":
        return (kind, type(node[1]), node[1])
    if kind == "name":
        name = str(node[1]).casefold()
        return (kind, name) if name_key is None else (kind, name, name_key(name))
    visit = partial(_ast_skeleton, reference_key=reference_key, name_key=name_key, branch_sites=branch_sites)
    if kind == "array":
        return (kind, tuple(tuple(visit(item) for item in row) for row in node[1]))
    if kind == "range":
        return (kind, visit(node[1]), visit(node[2]))
    if kind == "unary":
        return (kind, node[1], visit(node[2]))
    if kind == "binary":
        return (kind, node[1], visit(node[2]), visit(node[3]))
    if kind == "call":
        return (kind, str(node[1]).casefold(), tuple(visit(arg) for arg in node[2]),
                node[3] if branch_sites and len(node) == 4 else None)
    return (kind,)


class BoundPrograms(dict):
    """Lowered expressions with their source template and workbook shared-formula origins."""

    def __init__(self):
        super().__init__()
        self.origins = {}
        self.value_types = {}


_ReferenceAlignment = dict[tuple[str, int, int, int, str, int], dict[tuple[tuple[int, ...], int], int]]
_WorksheetAlignment = dict[tuple[str, int, int], int]


def bind_ontology(model: ModelOntology, plan: dict, plan_sha256: str, *,
                  observed_formulas: set[str] | None = None) -> dict[str, tuple]:
    """Check the complete design once, before projecting any active case subset."""
    if (model.source_sha256 != plan["source"]["source_sha256"]
            or model.semantic_plan_sha256 != plan_sha256):
        raise CalculationBlocked("Ontology belongs to a different workbook or semantic plan")
    stale = stale_operator_formula(model.operator_semantics_version,
                                   ((formula.origin, formula.expression) for calc in model.calculations.values()
                                    for formula in calc.formulas))
    if stale:
        raise CalculationBlocked(f"{stale}: operator semantics changed; refresh the design ontology")
    if model.inputs.keys() | model.calculations.keys() != plan["variables"].keys():
        raise CalculationBlocked("Ontology object IDs differ from the plan")
    for key, variable in plan["variables"].items():
        if (key in model.calculations) != (variable["role"] == "derived"):
            raise CalculationBlocked(f"Ontology role differs for {key}")
        value = model.inputs[key].value if key in model.inputs else model.calculations[key].output
        if value.shape != variable["shape"]:
            raise CalculationBlocked(f"Ontology shape differs for {key}")
    expected = {_address_key(addr): (item["variable_id"], item["equation_family_id"])
                for item in plan["source_mappings"] for addr in item["source_members"]}
    if observed_formulas is not None and not observed_formulas <= expected.keys():
        raise CalculationBlocked("Observed exact-case formulas are outside the ontology")
    programs = BoundPrograms()
    for key, variable in model.inputs.items():
        programs.value_types[key] = variable.value.value_type
    for key, calc in model.calculations.items():
        programs.value_types[key] = calc.output.value_type
        for formula, sites in decision_sites(key, calc):
            fill = _parse_reference(formula.fill, "")
            if (not fill or not fill.sheet or fill.min_col != fill.max_col or fill.min_row > fill.max_row
                    or _address_key(formula.origin) != _address_key(fill.address.split(":")[0])):
                raise CalculationBlocked(f"Invalid ontology fill at {formula.origin}")
            column = get_column_letter(fill.min_col)
            for row in range(fill.min_row, fill.max_row + 1):
                address = f"{fill.sheet.casefold()}!{column}{row}"
                if expected.pop(address, None) != (key, formula.family_id):
                    raise CalculationBlocked(f"Unexpected or duplicate ontology binding at {address}")
                if observed_formulas is not None and address not in observed_formulas:
                    continue
                try:
                    programs[address] = lower_program(formula.program, row, iter(sites), keep_anchors=True)
                    programs.origins[address] = (formula.origin, formula.shared_origin)
                except CalculationBlocked as exc:
                    raise CalculationBlocked(f"{address}: {exc}") from exc
    if expected:
        raise CalculationBlocked(f"Missing ontology program at {next(iter(expected))}")
    return programs


def _infer_group_axis_alignments(
    semantic_plan: dict[str, Any],
    formula_by_address: dict[str, tuple],
    source_index: dict[tuple[str, int, int], list[SourceCell]],
    source_cells: Callable,
    common_axes: Callable,
) -> tuple[_ReferenceAlignment, _WorksheetAlignment]:
    """Infer index coupling only when translated formulas demonstrate a constant offset."""
    mappings = semantic_plan.get("source_mappings", [])
    groups: dict[tuple[str, Any], list[dict[str, Any]]] = {}
    for mapping in mappings:
        equation_id = mapping.get("equation_family_id")
        variable_id = mapping.get("variable_id")
        for address in mapping.get("source_members", []):
            formula = formula_by_address.get(_address_key(address))
            target = _parse_reference(address, "Main")
            if formula is None or target is None:
                continue
            skeleton = _ast_skeleton(formula)
            groups.setdefault((str(equation_id), skeleton), []).append({
                "address": address, "formula": formula, "target": target,
                "variable_id": variable_id,
            })

    observations: dict[tuple[str, int, int, int, str, int], list[tuple[tuple[int, ...], int]]] = {}
    alignments: _ReferenceAlignment = {}
    worksheet_axes: dict[tuple[str, int, int], set[int]] = {}
    for members in groups.values():
        metadata_tracks: dict[tuple[Any, ...], list[tuple[int, int, int]]] = {}
        worksheet_tracks: dict[tuple[Any, ...], list[tuple[str, int]]] = {}
        for member in members:
            target = member["target"]
            variable_id = member["variable_id"]
            output_candidates = [cell for cell in source_index.get(
                (target.sheet.casefold(), target.min_row, target.min_col), [])
                if cell.variable_id == variable_id]
            output_unique = {(cell.indices, cell.axes): cell for cell in output_candidates}
            if len(output_unique) != 1:
                continue
            output = next(iter(output_unique.values()))
            for occurrence, (reference, worksheet) in enumerate(_reference_nodes(member["formula"])):
                if worksheet:
                    target_coords = (target.min_row, target.min_col)
                    source_coords = (reference.min_row, reference.min_col)
                    for coordinate in (0, 1):
                        fixed = 1 - coordinate
                        for dimension, index in enumerate(output.indices):
                            track = (variable_id, occurrence, coordinate, dimension, target.sheet.casefold(),
                                     target_coords[fixed], target_coords[coordinate] - index,
                                     reference.sheet.casefold(), source_coords[fixed],
                                     source_coords[coordinate] - index, _source_shape(reference))
                            worksheet_tracks.setdefault(track, []).append((member["address"], index))
                if reference.max_row - reference.min_row + 1 == 1_048_576:
                    continue
                referenced_rows = source_cells(reference, variable_id)
                if referenced_rows is None:
                    continue
                if isinstance(referenced_rows, _RectangleBinding):
                    first = referenced_rows.first
                    axes = common_axes()
                    # Explicit alignment cannot be used when every source/owner pair shares the named axes.
                    if len(first.axes) == len(first.indices) and set(first.axes) <= axes[variable_id] & axes[first.variable_id]:
                        continue
                    referenced_rows = referenced_rows.rows(source_index)
                for row_offset, row in enumerate(referenced_rows):
                    for col_offset, cell in enumerate(row):
                        for source_dimension, source_index_value in enumerate(cell.indices):
                            marker = (variable_id, occurrence, row_offset, col_offset,
                                      cell.variable_id, source_dimension)
                            observations.setdefault(marker, []).append((output.indices, source_index_value))
                            if cell.role == "adapter_metadata" and len(output.indices) == 1:
                                track = (marker, target.sheet.casefold(), target.min_col,
                                         reference.sheet.casefold(), reference.min_col + col_offset,
                                         reference.min_row + row_offset - target.min_row)
                                metadata_tracks.setdefault(track, []).append(
                                    (target.min_row, output.indices[0], source_index_value))

        for (_variable, occurrence, coordinate, dimension, *_coordinates), points in worksheet_tracks.items():
            if len({index for _address, index in points}) > 1:
                for address, _index in points:
                    worksheet_axes.setdefault((_address_key(address), occurrence, coordinate), set()).add(dimension)

        for (marker, *_source_coordinates), points in metadata_tracks.items():
            ordered = sorted(set(points))
            for first, second in zip(ordered, ordered[1:]):
                # Both the physical cells and the logical coordinates must advance together.
                if second == tuple(coordinate + 1 for coordinate in first):
                    proved = alignments.setdefault(marker, {})
                    for _row, owner_index, source_index_value in (first, second):
                        proved[((owner_index,), source_index_value)] = 0

    for marker, pairs in observations.items():
        owner_dimension_count = len(pairs[0][0])
        choices = []
        for owner_dimension in range(owner_dimension_count):
            owner_values = [pair[0][owner_dimension] for pair in pairs]
            source_values = [pair[1] for pair in pairs]
            offsets = {source - owner for source, owner in zip(source_values, owner_values)}
            if len(set(owner_values)) > 1 and len(offsets) == 1:
                choices.append(owner_dimension)
        if len(choices) == 1:
            alignments[marker] = dict.fromkeys(pairs, choices[0])
    return alignments, {key: next(iter(axes)) for key, axes in worksheet_axes.items() if len(axes) == 1}


def _explicit_alignment(alignments, owner, occurrence, owner_indices, row, column, cell):
    if alignments is None or occurrence is None:
        return {}
    dimensions = {}
    for dimension, index in enumerate(cell.indices):
        key = (owner, occurrence, row, column, cell.variable_id, dimension)
        owner_dimension = alignments.get(key, {}).get((owner_indices, index))
        if owner_dimension is not None:
            dimensions[dimension] = owner_dimension
    return dimensions


def lower_mapped_reference(
    reference: CellRange,
    *,
    owner_variable_id: str,
    owner_indices: tuple[int, ...],
    owner_axes: tuple[str | None, ...],
    semantic_plan: dict[str, Any],
    source_index: dict[tuple[str, int, int], list[SourceCell]],
    reference_occurrence: int | None = None,
    axis_alignments: _ReferenceAlignment | None = None,
    source_literals: set[str] | None = None,
    on_logical_rank: Callable[[int], None] | None = None,
    aggregate_operand: bool = False,
    resolved_cells=None,
) -> str:
    """Lower a concrete source reference to declared named variables and logical indices."""
    rows = resolved_cells if resolved_cells is not None else _resolved_source_cells(
        reference, owner_variable_id, semantic_plan, source_index, source_literals)

    def explicit_alignment(row_index: int, col_index: int, cell: SourceCell) -> dict[int, int]:
        return _explicit_alignment(axis_alignments, owner_variable_id, reference_occurrence,
                                   owner_indices, row_index, col_index, cell)

    if isinstance(rows, _RectangleBinding):
        # Aggregates must visit worksheet cells in order when logical axes are swapped.
        if not aggregate_operand or rows.dimensions == tuple(sorted(rows.dimensions)):
            first = rows.first
            start = _index_expression(first, owner_axes, owner_indices, explicit_alignment(0, 0, first))
            if on_logical_rank is not None:
                on_logical_rank(len(first.indices))
            return (f"runtime.logical_reference(values[{first.variable_id!r}], {start}, "
                    f"{rows.logical_shape!r}, source_shape={_source_shape(reference)!r})")
        rows = rows.rows(source_index)

    variable_ids = {cell.variable_id for row in rows for cell in row}
    if len(rows) == 1 and len(rows[0]) == 1:
        cell = rows[0][0]
        if cell.role in {"source_literal", "adapter_metadata"}:
            if cell.role == "source_literal":
                expression = f"runtime.source_literal(values, {cell.source_address!r})"
            else:
                index = _index_expression(cell, owner_axes, owner_indices, explicit_alignment(0, 0, cell))
                expression = f"runtime.adapter_metadata(values, {cell.metadata_group!r}, {index})"
            return f"runtime.reference_argument({expression})" if aggregate_operand else expression
        if on_logical_rank is not None:
            on_logical_rank(len(cell.indices))
        return (f"runtime.logical_reference(values[{cell.variable_id!r}], "
                f"{_index_expression(cell, owner_axes, owner_indices, explicit_alignment(0, 0, cell))}, ())")
    if len(variable_ids) == 1:
        variable_id = next(iter(variable_ids))
        first = rows[0][0]
        same_variable_grid = all(cell.variable_id == variable_id for row in rows for cell in row)
        if same_variable_grid:
            dimensions = len(first.indices)
            starts = tuple(min(cell.indices[dim] for row in rows for cell in row)
                           for dim in range(dimensions))
            ends = tuple(max(cell.indices[dim] for row in rows for cell in row)
                         for dim in range(dimensions))
            logical_size = 1
            for start, end in zip(starts, ends):
                logical_size *= end - start + 1
            source_size = len(rows) * len(rows[0])
            # Aggregates must visit the worksheet's first error even when logical axes are swapped.
            if logical_size == source_size and (not aggregate_operand or all(
                cell.indices == logical for cell, logical in zip(
                    (cell for row in rows for cell in row),
                    product(*(range(start, end + 1) for start, end in zip(starts, ends))),
                )
            )):
                start_expr = _index_expression(first, owner_axes, owner_indices,
                                               explicit_alignment(0, 0, first))
                logical_shape = tuple(end - start + 1 for start, end in zip(starts, ends))
                shape_expr = repr(logical_shape)
                source_shape_expr = repr((len(rows), len(rows[0])))
                if first.role == "adapter_metadata":
                    if any(cell.metadata_group != first.metadata_group or cell.role != "adapter_metadata"
                           for row in rows for cell in row):
                        raise CalculationBlocked("metadata reference crosses adapter groups")
                    if on_logical_rank is not None:
                        on_logical_rank(dimensions)
                    return (f"runtime.adapter_metadata_reference(values, {first.metadata_group!r}, "
                            f"{start_expr}, {shape_expr}, source_shape={source_shape_expr})")
                if on_logical_rank is not None:
                    on_logical_rank(dimensions)
                return (f"runtime.logical_reference(values[{variable_id!r}], {start_expr}, "
                        f"{shape_expr}, source_shape={source_shape_expr})")
    matrix = [
        [((f"runtime.source_literal(values, {cell.source_address!r})")
          if cell.role == "source_literal" else
          (f"runtime.adapter_metadata(values, {cell.metadata_group!r}, "
           f"{_index_expression(cell, owner_axes, owner_indices, explicit_alignment(row_index, col_index, cell))})")
          if cell.role == "adapter_metadata" else
          (f"runtime.logical_reference(values[{cell.variable_id!r}], "
           f"{_index_expression(cell, owner_axes, owner_indices, explicit_alignment(row_index, col_index, cell))}, ())"))
         for col_index, cell in enumerate(row)]
        for row_index, row in enumerate(rows)
    ]
    return "runtime.table_view([" + ", ".join("[" + ", ".join(row) + "]" for row in matrix) + "])"


def _row_offset_column(
    reference: CellRange, variables: dict[str, Any],
    source_index: dict[tuple[str, int, int], list[SourceCell]],
) -> str | None:
    sheet, row, col = reference.sheet.casefold(), reference.min_row, reference.min_col
    anchor = source_index.get((sheet, row, col), [])
    # An exact case can reduce A1:OFFSET(A1,0,0) to one mapped scalar.
    if (len(anchor) == 1 and anchor[0].role == "formula_output" and not anchor[0].indices
            and variables[anchor[0].variable_id]["shape"] == []):
        return f"[values[{anchor[0].variable_id!r}]]"
    below = source_index.get((sheet, row + 1, col), [])
    if (len(anchor) != 1 or len(below) != 1
            or below[0].role != "formula_output" or len(below[0].indices) != 1):
        return None
    seed, series = anchor[0], below[0]
    if seed.role == "adapter_metadata":
        prefix = f"runtime.adapter_metadata(values, {seed.metadata_group!r}, {seed.indices!r})"
    elif seed.role == "raw_input" and variables[seed.variable_id]["shape"] == [] and not seed.indices:
        prefix = f"values[{seed.variable_id!r}]"
    else:
        return None
    start = series.indices[0]
    stop = variables[series.variable_id]["shape"][0]
    for index in range(start, stop):
        expected = SourceCell(series.variable_id, (index,), series.axes, series.role)
        if source_index.get((sheet, row + 1 + index - start, col)) != [expected]:
            return None
    return f"[{prefix}, *values[{series.variable_id!r}][{start}:{stop}]]"


def _compact_worksheet_axis(cells, axis):
    """Remove runs whose source and logical coordinates both advance by one."""
    fixed_axis = 1 - axis
    lines = {}
    previous = None
    for position in sorted(cells, key=lambda point: (point[fixed_axis], point[axis])):
        binding = cells[position]
        if isinstance(binding, dict) or binding[0] != "variable" or not binding[2]:
            continue
        _, variable, indices = binding
        coordinate, fixed = position[axis], position[fixed_axis]
        if previous is not None:
            old_position, old_variable, old_indices = previous
            old_coordinate = old_position[axis]
            if (coordinate == old_coordinate + 1 and fixed == old_position[fixed_axis] and variable == old_variable
                    and len(indices) == len(old_indices)):
                changed = [index for index, (old, new) in enumerate(zip(old_indices, indices)) if old != new]
                if len(changed) == 1 and indices[changed[0]] == old_indices[changed[0]] + 1:
                    dimension = changed[0]
                    runs = lines.setdefault(str(fixed), [])
                    if old_position in cells:
                        runs.append([old_coordinate, coordinate, variable, old_indices, dimension])
                        del cells[old_position]
                        del cells[position]
                    elif runs[-1][1] == old_coordinate and runs[-1][4] == dimension:
                        runs[-1][1] = coordinate
                        del cells[position]
        previous = position, variable, indices
    return lines


def _compact_worksheet_bindings(cells):
    columns = _compact_worksheet_axis(cells, 0)
    rows = _compact_worksheet_axis(cells, 1)
    return {"cells": {f"{row}:{col}": binding for (row, col), binding in cells.items()}, "columns": columns,
            **({"rows": rows} if rows else {})}


def _worksheet_bindings(source_index, source_literals, worksheet_owners, semantic_plan,
                        criteria_columns, criteria_presence):
    """Project existing coordinate bindings only for sheets used by dynamic references."""
    def binding(cell):
        if cell.role == "adapter_metadata":
            return "metadata", cell.metadata_group, cell.indices
        return "variable", cell.variable_id, cell.indices

    sheets = {sheet: {} for sheet in worksheet_owners}
    for (sheet, row, col), candidates in source_index.items():
        if sheet not in sheets:
            continue
        position = (row, col)
        if len(candidates) == 1:
            sheets[sheet][position] = binding(candidates[0])
        else:
            by_owner = {}
            for owner in sorted(worksheet_owners[sheet]):
                reference = CellRange(sheet, row, col, row, col)
                try:
                    cells = _resolved_source_cells(reference, owner, semantic_plan, source_index, source_literals)
                except CalculationBlocked:
                    continue
                by_owner[owner] = binding(cells[0][0])
            sheets[sheet][position] = by_owner
    for address in sorted(source_literals):
        sheet, _, coordinate = address.rpartition("!")
        if sheet in sheets:
            reference = _parse_reference(coordinate, sheet)
            if reference is not None:
                position = (reference.min_row, reference.min_col)
                sheets[sheet].setdefault(position, ("literal", address, ()))
    result = {}
    for sheet, cells in sheets.items():
        present = (criteria_presence or {}).get(sheet, {})
        selected = {str(col) for col in criteria_columns.get(sheet, ())} | present.keys()
        layout = _compact_worksheet_bindings(cells.copy() if selected else cells)
        if selected:
            columns = {col: set(present.get(col, ())) for col in sorted(selected)}
            for row, col in cells:
                if str(col) in columns:
                    columns[str(col)].add(row)
            layout["criteria_columns"] = {col: sorted(rows) for col, rows in columns.items()}
            layout["criteria_complete"] = selected <= present.keys()
        result[sheet] = layout
    return result


def bind_mapped_families(
    semantic_plan: dict[str, Any],
    trace: dict[str, Any] | None,
    programs: dict[str, tuple] | None = None,
    *,
    named_bindings: dict | None = None,
    record_reads: Callable | None = None,
) -> dict[str, Any]:
    """Bind reviewed formulas to source and logical coordinates before rendering."""
    variables = semantic_plan.get("variables", {})
    if isinstance(variables, list):
        variables = {item.get("variable_id"): item for item in variables}
    equations = semantic_plan.get("equation_families", {})
    if isinstance(equations, list):
        equations = {item.get("family_id"): item for item in equations}
    if not isinstance(variables, dict) or not isinstance(equations, dict):
        raise CalculationBlocked("semantic plan has invalid variable or equation-family declarations")

    source_index = build_source_cell_index(semantic_plan)
    portable = trace is None and programs is not None
    if trace is None:
        if programs is None:
            raise CalculationBlocked("A trace or bound ontology programs are required")
        trace = {"cells": []}
    trace_cells = trace.get("cells")
    if not isinstance(trace_cells, list):
        raise CalculationBlocked("active trace has no formula records")
    source_formulas = {
        _address_key(item.get("address")): item
        for item in trace_cells
        if isinstance(item, dict) and item.get("role") == "calculated_formula"
        and isinstance(item.get("formula"), str)
    }
    formula_by_address = {}
    source_addresses = {}
    for mapping in semantic_plan.get("source_mappings", []):
        for address in mapping.get("source_members", []):
            key = _address_key(address)
            source_addresses[key] = address
            if not portable and key not in source_formulas:
                raise CalculationBlocked(f"active trace formula is missing for semantic member: {address}")
            if programs is None:
                member = source_formulas[key]
                sheet = address.rsplit("!", 1)[0]
                tables = member.get("table_columns", {})

                def resolve_table(operand):
                    return traced_table_column(tables, operand, sheet)

                formula_by_address[key] = _Parser(member["formula"], sheet, keep_anchors=True,
                                                        resolve_table=resolve_table).parse()
            elif key in programs:
                formula_by_address[key] = programs[key]
            else:
                raise CalculationBlocked(f"Missing ontology program at {address}")
    if portable or any(item["formula"].count("^") >= 2 for item in source_formulas.values()):
        sources = {}
        for key, formula in formula_by_address.items():
            address = source_addresses[key]
            reference = _parse_reference(address, "Main")
            if reference is not None and reference.single:
                sources[reference.sheet.casefold(), reference.min_row, reference.min_col] = address, formula
        configured_names = {item["name"].casefold(): item.get("source_ref")
                            for item in semantic_plan.get("reference_resolution", {}).get("named_references", ())
                            if isinstance(item.get("name"), str)}

        def name_tree(sheet, name):
            name = name.casefold()
            binding = (named_bindings or {}).get(name, {})
            if binding.get("kind") in {"variable", "coordinate"}:
                variable_id = binding["variable_id"]
                indices = tuple(binding.get("indices", ()))
                references = [
                    ("reference", CellRange(table, row, col, row, col))
                    for (table, row, col), cells in source_index.items()
                    if any(cell.variable_id == variable_id and cell.indices == indices for cell in cells)
                ]
                return "array", (references,)
            source_ref = configured_names.get(name)
            reference = static_range(source_ref, sheet) if isinstance(source_ref, str) else None
            return ("reference", reference) if reference is not None else None

        source_trees = {key: tree for key, (_, tree) in sources.items()}
        resolved = bound_dynamic_ranges(source_trees, trace.get("dynamic_ranges", ()))
        unsupported = next(power_consumer_cells(source_trees, name_tree, resolved=resolved), None)
        if unsupported is not None:
            raise CalculationBlocked(f"{sources[unsupported][0]}: {POWER_CONSUMER_ERROR}")
    source_literals = {_address_key(address) for address in semantic_plan.get("adapter_source_literals", [])
                       if isinstance(address, str)}

    @lru_cache(maxsize=4)
    def run_starts(axis, dimension):
        return _source_run_starts(source_index, axis, dimension)

    @lru_cache(maxsize=1)
    def common_axes():
        axes = {}
        for cells in source_index.values():
            for cell in cells:
                axes.setdefault(cell.variable_id, set(cell.axes) - {None}).intersection_update(cell.axes)
        return axes

    @lru_cache(maxsize=None)
    def source_cells(reference, variable_id):
        rectangle = _rectangle_binding(reference, source_index, run_starts)
        if rectangle is not None:
            return rectangle
        try:
            return _resolved_source_cells(reference, variable_id, semantic_plan, source_index, source_literals)
        except CalculationBlocked:
            return None  # Lazy and geometry references can be unresolved in the active trace.

    axis_alignments, worksheet_alignments = _infer_group_axis_alignments(
        semantic_plan, formula_by_address, source_index, source_cells, common_axes)
    arrays = {_address_key(instance["anchor"]): tuple(instance["shape"])
              for group in semantic_plan.get("array_mappings", []) for instance in group.get("instances", [])}
    origins = getattr(programs, "origins", {})
    types = getattr(programs, "value_types", {})
    members, groups = {}, {}
    for mapping in semantic_plan.get("source_mappings", []):
        family, equation, owner, addresses = (mapping.get(key) for key in
            ("source_family_id", "equation_family_id", "variable_id", "source_members"))
        if (not isinstance(family, str) or not isinstance(equation, str) or not isinstance(owner, str)
                or not isinstance(addresses, list) or equation not in equations or owner not in variables):
            raise CalculationBlocked("semantic source-family mapping is incomplete")
        if not addresses:
            raise CalculationBlocked(f"source family has no formula members: {family}")
        for address in addresses:
            key = _address_key(address)
            parsed = _parse_reference(address, "Main")
            if parsed is None or not parsed.single:
                raise CalculationBlocked(f"semantic formula member is not a qualified cell: {address}")
            candidates = [cell for cell in source_index.get(
                (parsed.sheet.casefold(), parsed.min_row, parsed.min_col), []) if cell.variable_id == owner]
            unique = {(cell.indices, cell.axes): cell for cell in candidates}
            if len(unique) != 1:
                raise CalculationBlocked(f"formula output coordinate is not uniquely mapped: {address}")
            output = next(iter(unique.values()))
            formula = formula_by_address[key]
            slots, references, names = {}, {}, {}
            reference_signatures = []
            for occurrence, (reference, worksheet) in enumerate(_reference_nodes(formula)):
                rows = (None if _source_shape(reference)[0] == 1_048_576
                        else source_cells(reference, owner))
                if rows is None:
                    reference_signatures.append((worksheet, ("unresolved",)))
                    continue
                references[reference] = rows
                if worksheet:
                    dimensions = {worksheet_alignments.get((key, occurrence, axis)) for axis in (0, 1)}
                    axes = tuple(axis if dimension in dimensions else None
                                 for dimension, axis in enumerate(output.axes))
                else:
                    axes = output.axes

                def operand(row, col, cell):
                    variable = cell.variable_id
                    role = "formula_output" if cell.role == "initial_condition" else cell.role
                    identity = (slots.setdefault(variable, len(slots))
                                if not cell.indices and role == "raw_input" else variable)
                    alignment = None if worksheet else _explicit_alignment(
                        axis_alignments, owner, occurrence, output.indices, row, col, cell)
                    return (role, identity, types.get(variable, variables.get(variable, {}).get("value_type")),
                            cell.source_address, _logical_indices(cell, axes, output.indices, alignment))
                if isinstance(rows, _RectangleBinding):
                    reference_signatures.append((worksheet, rows.logical_shape, rows.dimensions, operand(0, 0, rows.first)))
                    continue
                reference_signatures.append((worksheet, tuple(
                    tuple(operand(row, col, cell) for col, cell in enumerate(cells)) for row, cells in enumerate(rows))))

            def name_key(name):
                spec = (named_bindings or {}).get(name, {})
                names[name] = spec
                return (spec.get("kind"), spec.get("variable_id"), tuple(spec.get("indices", ())),
                        spec.get("address"), spec.get("sheet"), spec.get("scope"), spec.get("start"), spec.get("stop"))

            structure = _ast_skeleton(formula, partial(_reference_pattern, owner=parsed),
                                      name_key, branch_sites=True)
            shape = arrays.get(key, ())
            single_cell_array = source_formulas.get(key, {}).get("single_cell_array") is True
            value_type = types.get(owner, variables[owner].get("value_type"))
            signature = (equation, len(output.indices), shape, single_cell_array, value_type, structure,
                         tuple(reference_signatures))
            origin, shared_origin = origins.get(key, (address, source_formulas.get(key, {}).get("shared_formula_origin")))
            members[key] = {"address": key, "origin": origin, "shared_origin": shared_origin,
                            "source_family_id": family, "equation_family_id": equation,
                            "variable_id": owner, "indices": output.indices, "axes": output.axes,
                            "value_type": value_type, "shape": shape, "single_cell_array": single_cell_array,
                            "group": groups.setdefault(signature, len(groups)),
                            "formula": formula, "source_ref": parsed, "reference_bindings": references,
                            "raw_slots": tuple(slots), "named_bindings": names}
    return {"formula_members": members, "group_signatures": tuple(groups),
            "execution_schedule": _build_execution_schedule(
                semantic_plan, trace, source_index, record_reads=partial(record_reads, members) if record_reads else None),
            "source_index": source_index, "source_literals": source_literals, "axis_alignments": axis_alignments,
            "worksheet_alignments": worksheet_alignments, "trace": trace, "variables": variables,
            "equations": equations}


_ANCHORED_ENDPOINT = re.compile(r"(\$?[A-Z]{1,3})?(\$?[0-9]+)?", re.IGNORECASE)


def _reference_pattern(node, owner):
    kind, reference = node[:2]
    if kind == "unsupported_reference":
        return reference
    sheet = reference.sheet.casefold()
    if len(node) == 2:
        # A legacy program cannot prove which axes translate.
        return (sheet, reference.min_row, reference.min_col, reference.max_row, reference.max_col)
    endpoints = node[2]
    if isinstance(endpoints, str):
        # Parser endpoints are A1 text. Lowered Operations also carry unknown axes.
        parsed = []
        for endpoint in endpoints.split(":"):
            col, row = _ANCHORED_ENDPOINT.fullmatch(endpoint).groups()
            parsed.append((
                (int(row.lstrip("$")), not row.startswith("$")) if row else None,
                (column_index_from_string(col.lstrip("$")), not col.startswith("$")) if col else None,
            ))
        endpoints = parsed

    def axis_pattern(position, origin):
        if position is None:
            return None
        coordinate, relative = position
        return (relative, coordinate - origin if relative else coordinate)

    return (sheet, _source_shape(reference), tuple(
        (axis_pattern(row, owner.min_row), axis_pattern(col, owner.min_col)) for row, col in endpoints))


def compile_mapped_families(
    semantic_plan: dict[str, Any],
    trace: dict[str, Any] | None,
    resolve_name: Callable[[str, str, str], str],
    programs: dict[str, tuple] | None = None,
    *,
    criteria_presence: dict | None = None,
    named_bindings: dict | None = None,
    legacy_calculation: bool = False,
    record_reads: Callable | None = None,
) -> dict[str, Any]:
    """Render the shared formula bindings as modular Python."""
    geometry_names = approved_reference_geometry(
        semantic_plan.get("reference_resolution", {}).get("named_references", []))

    def geometry_name_resolver(name, sheet):
        key = name.casefold()
        return geometry_names.get((sheet.casefold(), key)) or geometry_names.get(("workbook", key))

    bound = bind_mapped_families(
        semantic_plan, trace, programs, named_bindings=named_bindings,
        record_reads=partial(record_reads, geometry_name_resolver) if record_reads else None)
    source_index, source_literals = bound["source_index"], bound["source_literals"]
    variables, equations, trace = bound["variables"], bound["equations"], bound["trace"]
    axis_alignments, worksheet_alignments = bound["axis_alignments"], bound["worksheet_alignments"]
    body_to_function: dict[tuple[str, str, str], str] = {}
    functions: dict[str, str] = {}
    mapping_to_function: dict[str, str] = {}
    family_exceptions: list[dict[str, Any]] = []
    family_variants: dict[str, list[str]] = {}
    source_bindings: dict[str, list[str]] = {}
    compiled_members = 0
    unsupported_references: list[dict[str, str]] = []
    unsupported_names: list[dict[str, str]] = []
    worksheet_owners: dict[str, set[str]] = {}
    criteria_columns: dict[str, set[int]] = {}
    def singleton_lookup_name(name, sheet):
        reference = geometry_name_resolver(name, sheet)
        if reference is None or not reference.single:
            return False
        binding = (named_bindings or {}).get(name.casefold(), {})
        kind = binding.get("kind")
        if kind == "source_literal":
            return binding.get("address") == _address_key(reference.address)
        if kind not in {"variable", "coordinate"}:
            return False
        indices = tuple(binding.get("indices", ()))
        key = (reference.sheet.casefold(), reference.min_row, reference.min_col)
        return any(cell.variable_id == binding.get("variable_id") and cell.indices == indices
                   for cell in source_index.get(key, ()))

    for mapping in semantic_plan.get("source_mappings", []):
        family_id = mapping.get("source_family_id")
        equation_id = mapping.get("equation_family_id")
        variable_id = mapping.get("variable_id")
        member_addresses = mapping.get("source_members")
        equation = equations[equation_id]
        base_name = equation.get("function_name")
        if not isinstance(base_name, str) or not _FUNCTION_NAME.fullmatch(base_name):
            raise CalculationBlocked(f"semantic equation family has an invalid function name: {equation_id}")
        member_implementations = []
        for address in member_addresses:
            key = _address_key(address)
            member = bound["formula_members"][key]
            formula, parsed = member["formula"], member["source_ref"]
            index_parameters = tuple(f"i{dimension}" for dimension in range(len(member["indices"])))
            reference_counter = 0
            for node_kind, token in _unsupported_nodes(formula):
                if node_kind == "unsupported_reference":
                    unsupported_references.append({"source_family_id": family_id,
                                                   "formula_cell": key,
                                                   "reference": token})

            def reference_resolver(reference: CellRange, sheet: str, owner: str,
                                   on_logical_rank: Callable[[int], None] | None = None,
                                   *, absolute: bool = False, aggregate_operand: bool = False) -> str:
                nonlocal reference_counter
                occurrence = None if absolute else reference_counter
                if not absolute:
                    reference_counter += 1
                try:
                    return lower_mapped_reference(
                        reference, owner_variable_id=variable_id, owner_indices=member["indices"],
                        owner_axes=() if absolute else member["axes"], semantic_plan=semantic_plan, source_index=source_index,
                        reference_occurrence=occurrence, axis_alignments=axis_alignments,
                        source_literals=source_literals, on_logical_rank=on_logical_rank,
                        aggregate_operand=aggregate_operand, resolved_cells=member["reference_bindings"].get(reference),
                    )
                except CalculationBlocked as exc:
                    unsupported_references.append({"source_family_id": family_id,
                                                   "formula_cell": key,
                                                   "reference": reference.address,
                                                   "lowering_message": str(exc)})
                    return f"runtime.unsupported_reference({reference.address!r})"

            def family_name_resolver(name: str, sheet: str, owner: str) -> str:
                try:
                    return resolve_name(name, sheet, owner)
                except CalculationBlocked as exc:
                    unsupported_names.append({"source_family_id": family_id,
                                              "formula_cell": key,
                                              "name": name,
                                              "reason": str(exc)})
                    raise

            def worksheet_resolver(reference: CellRange, sheet: str, owner: str,
                                   offset: tuple[int, ...] = (), *, reference_only: bool = False,
                                   criteria: bool = False, absolute: bool = False, indexed: bool = False) -> str:
                # Keep the active-trace check and reference-occurrence bookkeeping.
                nonlocal reference_counter
                dimensions = [worksheet_alignments.get((key, reference_counter, axis)) for axis in (0, 1)]
                ranks: list[int] = []
                if absolute:
                    dimensions = [None, None]
                elif criteria or indexed:
                    reference_counter += 1
                else:
                    reference_resolver(reference, sheet, owner, ranks.append)
                source_sheet = reference.sheet.casefold()
                worksheet_owners.setdefault(source_sheet, set()).add(variable_id)
                row, col = reference.min_row, reference.min_col
                shape = _source_shape(reference)
                if offset:
                    row, col = row + offset[0], col + offset[1]
                    height, width = shape
                    shape = (offset[2] if len(offset) > 2 else height,
                             offset[3] if len(offset) > 3 else width)
                if dimensions == [None, None]:
                    anchor = repr(f"{source_sheet}!{row}:{col}")
                else:
                    coords = [str(value) if dimension is None else _shifted_index(
                        dimension, value - member["indices"][dimension])
                        for value, dimension in zip((row, col), dimensions)]
                    anchor = f"({source_sheet!r}, {', '.join(coords)})"
                rank = ranks[0] if ranks else None
                mode = ""
                if offset and 1 not in shape:
                    rank = 2
                if reference_only:
                    mode = ", scalar=False"
                elif offset:
                    mode = ", materialize=True"
                if criteria:
                    criteria_columns.setdefault(source_sheet, set()).update(
                        range(col, col + shape[1]))
                    mode = ", criteria=True"
                return (f"runtime.mapped_worksheet_reference(values, {anchor}, {shape!r}, "
                        f"{variable_id!r}, {rank!r}{mode})")

            def lookup_reference_resolver(reference: CellRange, sheet: str, owner: str) -> tuple[str, bool]:
                rows = member["reference_bindings"].get(reference)
                if isinstance(rows, _RectangleBinding) or rows is not None and all(
                        cell.role in {"raw_input", "raw_source", "source_literal", "adapter_metadata"}
                        for row in rows for cell in row):
                    expression = reference_resolver(reference, sheet, owner)
                    return (f"runtime.table_view([[{expression}]])" if reference.single else expression), False
                return worksheet_resolver(reference, sheet, owner, reference_only=True, indexed=True), rows is None

            def criteria_name_resolver(name: str, sheet: str, owner: str) -> str:
                expression = family_name_resolver(name, sheet, owner)
                binding = member["named_bindings"].get(name.casefold(), {})
                if binding.get("kind") == "criteria_columns":
                    reference = CellRange(binding["sheet"], 1, binding["start"], 1_048_576, binding["stop"])
                    return worksheet_resolver(reference, sheet, owner, criteria=True, absolute=True)
                if binding.get("criteria_verified"):
                    expression = f"runtime.lookup_name(values, {name.casefold()!r}, criteria=True)"
                return f"runtime.reference_argument({expression})"

            source = compile_formula_function(
                "compiled_formula",
                formula,
                parsed.sheet,
                address,
                reference_resolver,
                family_name_resolver,
                index_parameters=index_parameters,
                resolve_metadata_column=lambda ref: _row_offset_column(
                    ref, variables, source_index
                ),
                resolve_worksheet_reference=worksheet_resolver,
                resolve_lookup_reference=lookup_reference_resolver,
                resolve_aggregate_reference=partial(reference_resolver, aggregate_operand=True),
                resolve_criteria_name=criteria_name_resolver,
                resolve_geometry_name=geometry_name_resolver,
                singleton_lookup_name=singleton_lookup_name,
                array_formula=bool(member["shape"]) or member["single_cell_array"],
                output_shape=tuple(member["shape"])
                if member["shape"] or member["single_cell_array"]
                else None,
                legacy_calculation=legacy_calculation,
                text_owner=(
                    partial(_mapped_text_owner, parsed, member["indices"], mapping)
                    if index_parameters and not member["shape"]
                    else None
                ),
                path_owner=partial(
                    _mapped_text_owner,
                    parsed,
                    member["indices"],
                    mapping if index_parameters and not member["shape"] else {},
                ),
            )
            header, original_body = source.split("\n", 1)
            original_parameters = header[len("def compiled_formula("):-2].split(", ")[1:]
            body, binding_variables = _parameterize_variable_ids(original_body)
            signature = ", ".join(("values", "refs", *original_parameters))
            member_implementations.append((address, signature, body, binding_variables))
            compiled_members += 1
        # Reuse byte-identical Python implementations. The driver's member groups
        # and execution order have already been determined from the shared bindings.
        counts: dict[tuple[str, str], int] = {}
        for _address, signature, body, _bindings in member_implementations:
            key = (signature, body)
            counts[key] = counts.get(key, 0) + 1
        ordered_implementations = sorted(counts, key=lambda item: (-counts[item], item[0], item[1]))
        primary_signature, primary_body = ordered_implementations[0]
        family_function_names: dict[tuple[str, str], str] = {}
        for signature, body in ordered_implementations:
            body_key = (equation_id, signature, body)
            function_name = body_to_function.get(body_key)
            if function_name is None:
                siblings = sum(key[0] == equation_id for key in body_to_function)
                function_name = base_name if siblings == 0 else f"{base_name}_variant_{siblings + 1}"
                if not _FUNCTION_NAME.fullmatch(function_name):
                    raise CalculationBlocked(f"generated formula function name is invalid: {function_name}")
                body_to_function[body_key] = function_name
                functions[function_name] = f"def {function_name}({signature}):\n{body}"
            family_function_names[(signature, body)] = function_name
        primary_name = family_function_names[(primary_signature, primary_body)]
        mapping_to_function[family_id] = primary_name
        family_variants[family_id] = [family_function_names[key] for key in ordered_implementations]
        primary_bindings = next(bindings for _address, signature, body, bindings in member_implementations
                                if (signature, body) == (primary_signature, primary_body))
        source_bindings[family_id] = list(primary_bindings)
        for address, signature, body, bindings in member_implementations:
            function_name = family_function_names[(signature, body)]
            if function_name != primary_name or bindings != primary_bindings:
                family_exceptions.append({"source_family_id": family_id,
                                          "address": address, "function_name": function_name,
                                          "binding_variables": list(bindings)})

    active_references = [item for item in unsupported_references
                         if _active_trace_reference(trace, item["formula_cell"], item["reference"],
                                                    item["formula_cell"].rsplit("!", 1)[0])]
    active_names = [item for item in unsupported_names if _active_trace_name(trace, item["name"])]
    if active_references or active_names:
        examples = [f"{item['formula_cell']} -> {item['reference']}" for item in active_references[:3]]
        examples.extend(f"{item['formula_cell']} -> name {item['name']}" for item in active_names[:3])
        raise CalculationBlocked("active source trace has unsupported emitted reference/name: "
                                 + "; ".join(examples))

    return {"formula_members": bound["formula_members"], "group_signatures": bound["group_signatures"],
            "execution_schedule": bound["execution_schedule"],
            "functions": functions, "source_family_to_function": mapping_to_function,
            "worksheet_bindings": _worksheet_bindings(source_index, source_literals, worksheet_owners, semantic_plan,
                                                        criteria_columns, criteria_presence)
            if worksheet_owners else {},
            "source_family_owners": {item["source_family_id"]: item["variable_id"]
                                     for item in semantic_plan.get("source_mappings", [])},
            "source_family_bindings": source_bindings,
            "source_family_variants": family_variants, "member_function_exceptions": family_exceptions,
            "deferred_unsupported_references": unsupported_references,
            "deferred_unsupported_names": unsupported_names,
            "source_family_count": len(mapping_to_function), "compiled_member_count": compiled_members,
            "member_exception_count": len(family_exceptions), "function_count": len(functions)}


def _build_execution_schedule(
    semantic_plan: dict[str, Any], trace: dict[str, Any],
    source_index: dict[tuple[str, int, int], list[SourceCell]],
    *, record_reads: Callable | None = None,
) -> dict[str, Any]:
    """Derive same-pass formula order from the checked cell-level trace edges."""
    variables = semantic_plan.get("variables", {})
    if isinstance(variables, list):
        variables = {item.get("variable_id"): item for item in variables}
    mappings = semantic_plan.get("source_mappings", [])
    passes = semantic_plan.get("execution_plan", {}).get("passes", [])
    if not isinstance(variables, dict) or not isinstance(mappings, list) or not isinstance(passes, list):
        raise CalculationBlocked("semantic plan lacks variables, mappings, or execution passes")
    if not passes:
        return {"family_contexts": {}, "family_pass": {}, "family_rank": {},
                "family_dependencies": {}, "same_index_dependencies": {}, "lagged_family_dependencies": {},
                "lagged_edges": [], "same_pass_edge_count": 0,
                "cross_pass_edge_count": 0, "future_edge_count": 0,
                "lagged_edge_count": 0}

    family_owner: dict[str, str] = {}
    family_contexts: dict[str, dict[str, Any]] = {}
    family_pass: dict[str, str] = {}
    family_rank: dict[str, int] = {}
    pass_order = {record.get("pass_id"): record.get("order", position)
                  for position, record in enumerate(passes)}
    for pass_record in passes:
        for rank, family_id in enumerate(pass_record.get("source_family_ids", [])):
            family_pass[family_id] = pass_record["pass_id"]
            family_rank[family_id] = rank
    for mapping in mappings:
        family_id = mapping.get("source_family_id")
        variable_id = mapping.get("variable_id")
        variable = variables.get(variable_id, {})
        if not isinstance(family_id, str) or not isinstance(variable, dict):
            raise CalculationBlocked("semantic mapping has no execution-family owner")
        segments = [segment for segment in variable.get("equation_segments", [])
                    if family_id in segment.get("source_family_ids", [])]
        if len(segments) != 1:
            raise CalculationBlocked(f"family must have exactly one execution segment: {family_id}")
        segment = segments[0]
        axis_name = segment.get("index_axis")
        axes = [axis.get("name") for axis in variable.get("axes", [])]
        dimension = next((index for index, name in enumerate(axes) if name == axis_name), None)
        mapping_axes = mapping.get("index_mapping", {}).get("axes", [])
        axis_mapping = next((item for item in mapping_axes
                             if item.get("dimension") == dimension), {})
        member_sheets = {_address_key(address).split("!", 1)[0]
                         for address in mapping.get("source_members", [])}
        if segment.get("execution") != "scalar" and dimension is None:
            raise CalculationBlocked(f"execution axis {axis_name!r} is not declared: {family_id}")
        family_contexts[family_id] = {
            "variable_id": variable_id,
            "axis": axis_name if dimension is not None else None,
            "dimension": dimension,
            "source_coordinate": axis_mapping.get("source_coordinate"),
            "source_sheet": next(iter(member_sheets)) if len(member_sheets) == 1 else None,
            "role": variable.get("role"),
            "execution": segment.get("execution"),
            "start": segment.get("index_start", 0),
            "stop": segment.get("index_stop_exclusive", 1),
            "recurrence_group": segment.get("recurrence_group"),
            "snapshot": bool(segment.get("snapshot_before_update")),
        }
        for address in mapping.get("source_members", []):
            key = _address_key(address)
            previous = family_owner.setdefault(key, family_id)
            if previous != family_id:
                raise CalculationBlocked(f"formula address belongs to multiple families: {address}")

    array_families: set[str] = set()
    for array_group in semantic_plan.get("array_mappings", []):
        for instance in array_group.get("instances", []):
            family_id = instance.get("anchor_source_family_id")
            if not isinstance(family_id, str) or family_id not in family_contexts:
                raise CalculationBlocked("array instance has no mapped formula anchor family")
            array_families.add(family_id)
            for address in [instance.get("anchor"), *instance.get("source_members", [])]:
                if not isinstance(address, str):
                    continue
                key = _address_key(address)
                previous = family_owner.setdefault(key, family_id)
                if previous != family_id:
                    raise CalculationBlocked(f"array member belongs to multiple families: {address}")

    formula_members_by_row: dict[str, dict[int, list[tuple[int, str]]]] = {}
    for address in family_owner:
        reference = _parse_reference(address, "Main")
        if reference is None or not reference.single:
            continue
        formula_members_by_row.setdefault(reference.sheet.casefold(), {}).setdefault(
            reference.min_row, []).append((reference.min_col, address))
    formula_rows = {sheet: sorted(rows) for sheet, rows in formula_members_by_row.items()}
    for rows in formula_members_by_row.values():
        for members in rows.values():
            members.sort()

    def mapped_formula_members(reference_text: Any) -> list[str]:
        """Expand a finite trace range only to known mapped formula outputs."""
        reference = (reference_text if isinstance(reference_text, CellRange)
                     else _parse_reference(reference_text, "Main"))
        if reference is None or not reference.sheet:
            return []
        if reference.single:
            address = _address_key(reference.address)
            return [address] if address in family_owner else []
        if any(value is None for value in (
                reference.min_row, reference.max_row, reference.min_col, reference.max_col)):
            return []
        sheet = reference.sheet.casefold()
        rows = formula_rows.get(sheet, [])
        first = bisect_left(rows, reference.min_row)
        last = bisect_right(rows, reference.max_row)
        members_by_row = formula_members_by_row.get(sheet, {})
        return [address for row in rows[first:last]
                for column, address in members_by_row[row]
                if reference.min_col <= column <= reference.max_col]

    lookups_by_consumer: dict[str, list[dict[str, Any]]] = {}
    for lookup in trace.get("lookups", []):
        if isinstance(lookup, dict) and isinstance(lookup.get("formula_cell"), str):
            lookups_by_consumer.setdefault(lookup["formula_cell"].casefold(), []).append(lookup)

    def lookup_formula_members(consumer_address: str, reference_text: Any, *, active_only=False) -> list[str]:
        """Schedule the full approximate return column, but credit only the selected value."""
        table = _parse_reference(reference_text, "Main")
        if (table is None or any(value is None for value in (
                table.min_row, table.max_row, table.min_col, table.max_col))):
            raise CalculationBlocked(
                f"active lookup-table edge has no finite table bounds: {consumer_address} -> {reference_text}"
            )

        def same_table(record: dict[str, Any]) -> bool:
            candidate = _parse_reference(record.get("table_range"), "Main")
            return (
                candidate is not None
                and candidate.sheet.casefold() == table.sheet.casefold()
                and (candidate.min_row, candidate.max_row, candidate.min_col, candidate.max_col)
                == (table.min_row, table.max_row, table.min_col, table.max_col)
            )

        records = [record for record in lookups_by_consumer.get(consumer_address.casefold(), [])
                   if record.get("function", "").upper() == "VLOOKUP" and same_table(record)]
        if not records:
            raise CalculationBlocked(
                f"active lookup-table edge lacks a matching VLOOKUP footprint: "
                f"{consumer_address} -> {reference_text}"
            )
        member_addresses: set[str] = set()
        for record in records:
            lookup_column = record.get("lookup_column")
            return_column = record.get("return_column")
            width = table.max_col - table.min_col + 1
            if (not isinstance(lookup_column, int) or not isinstance(return_column, int)
                    or not 1 <= lookup_column <= width or not 1 <= return_column <= width):
                raise CalculationBlocked(
                    f"active VLOOKUP footprint has an invalid column at {consumer_address}"
                )
            exact = record.get("match_mode") == "exact"
            if exact or active_only:
                ref, row, column = lookup_active_bounds(record, consumer_address)
                keys = replace(ref, max_col=ref.min_col, max_row=row if exact and row is not None else ref.max_row)
                member_addresses.update(mapped_formula_members(keys))
                if row is not None:
                    member_addresses.update(mapped_formula_members(CellRange(ref.sheet, row, column, row, column)))
                continue
            for relative_column in {lookup_column, return_column}:
                column = table.min_col + relative_column - 1
                column_range = (
                    f"{quote_sheetname(table.sheet)}!{get_column_letter(column)}{table.min_row}:"
                    f"{get_column_letter(column)}{table.max_row}"
                )
                member_addresses.update(mapped_formula_members(column_range))
        return sorted(member_addresses)

    def logical_axis_index(address: str, family_id: str) -> int | None:
        context = family_contexts[family_id]
        axis_name = context.get("axis")
        if not isinstance(axis_name, str):
            return None
        key = _address_key(address)
        sheet, local = key.split("!", 1)
        col, row, _max_col, _max_row = range_boundaries(local)
        candidates = [cell for cell in source_index.get((sheet, row, col), [])
                      if cell.variable_id == context["variable_id"]]
        coordinates = {
            cell.indices[dimension]
            for cell in candidates
            for dimension, name in enumerate(cell.axes)
            if name == axis_name and dimension < len(cell.indices)
        }
        if len(coordinates) > 1:
            raise CalculationBlocked(f"formula address has ambiguous logical time coordinate: {address}")
        return next(iter(coordinates)) if coordinates else None

    def schedule_coordinate(address: str, family_id: str, *, source_row: bool) -> int | None:
        if source_row:
            parsed = _parse_reference(address, "Main")
            return parsed.min_row if parsed is not None and parsed.single else None
        return logical_axis_index(address, family_id)

    family_dependencies: dict[str, set[str]] = {family_id: set() for family_id in family_contexts}
    same_index_dependencies: dict[str, set[str]] = {family_id: set() for family_id in family_contexts}
    lagged_family_dependencies: dict[str, set[str]] = {}
    lagged_edges: list[dict[str, Any]] = []
    same_pass_edges = 0
    cross_pass_edges = 0
    future_edges: list[dict[str, Any]] = []
    row_pairs: set[tuple[str, str]] = set()
    unproven_row_pairs: set[tuple[str, str]] = set()
    for edge in trace.get("edges", []):
        if not isinstance(edge, dict):
            continue
        if edge.get("relationship") == "array_formula_anchor":
            # Followers share the anchor's generated array value; this provenance edge
            # is not a calculation dependency between two logical formula families.
            continue
        try:
            consumer_address = _address_key(edge.get("consumer"))
        except CalculationBlocked:
            continue
        consumer_family = family_owner.get(consumer_address)
        if consumer_family is None:
            continue
        lookup_edge = edge.get("relationship") == "lookup_table"
        if lookup_edge:
            prerequisite_addresses = lookup_formula_members(
                consumer_address, edge.get("prerequisite"))
        else:
            prerequisite_addresses = mapped_formula_members(edge.get("prerequisite"))
        if record_reads is not None:
            reads = (lookup_formula_members(consumer_address, edge.get("prerequisite"), active_only=True)
                     if lookup_edge else prerequisite_addresses)
            if reads:
                record_reads(consumer_address, edge, reads)
        for prerequisite_address in prerequisite_addresses:
            prerequisite_family = family_owner.get(prerequisite_address)
            if prerequisite_family is None:
                continue
            consumer_pass = family_pass.get(consumer_family)
            prerequisite_pass = family_pass.get(prerequisite_family)
            if consumer_pass is None or prerequisite_pass is None:
                raise CalculationBlocked("active formula edge references a family outside the execution plan")
            if consumer_pass != prerequisite_pass:
                if pass_order.get(prerequisite_pass, -1) > pass_order.get(consumer_pass, -1):
                    raise CalculationBlocked(
                        "execution plan places a formula before its prerequisite: "
                        f"{consumer_address} needs {prerequisite_address}"
                    )
                cross_pass_edges += 1
                continue
            if consumer_family == prerequisite_family:
                # Same-family lagged recurrences are common; only a same-index edge is a cycle.
                source_row = family_contexts[consumer_family].get("source_coordinate") == "row"
                consumer_index = schedule_coordinate(consumer_address, consumer_family, source_row=source_row)
                prerequisite_index = schedule_coordinate(prerequisite_address, prerequisite_family,
                                                        source_row=source_row)
                if consumer_index is not None and prerequisite_index is not None:
                    if prerequisite_index == consumer_index:
                        same_index_dependencies[consumer_family].add(prerequisite_family)
                        family_dependencies[consumer_family].add(prerequisite_family)
                    elif prerequisite_index < consumer_index:
                        lagged_edges.append({"consumer": consumer_address,
                                             "prerequisite": prerequisite_address,
                                             "lag": consumer_index - prerequisite_index,
                                             "family_id": consumer_family})
                    else:
                        future_edges.append({"consumer": consumer_address,
                                             "prerequisite": prerequisite_address,
                                             "family_id": consumer_family,
                                             "source_row": source_row})
                continue
            same_pass_edges += 1
            consumer_context = family_contexts[consumer_family]
            prerequisite_context = family_contexts[prerequisite_family]
            consumer_cluster = (consumer_context.get("axis"), consumer_context.get("dimension"))
            prerequisite_cluster = (prerequisite_context.get("axis"), prerequisite_context.get("dimension"))
            row_contexts = (consumer_context.get("source_coordinate") == "row"
                            and prerequisite_context.get("source_coordinate") == "row")
            same_source_rows = (row_contexts
                                and consumer_context.get("source_sheet") is not None
                                and consumer_context["source_sheet"] == prerequisite_context.get("source_sheet")
                                and isinstance(consumer_context.get("dimension"), int)
                                and consumer_context["dimension"] == prerequisite_context.get("dimension")
                                and consumer_context.get("role") == "derived"
                                and prerequisite_context.get("role") == "derived"
                                and consumer_family not in array_families
                                and prerequisite_family not in array_families)
            prerequisite_ref = _parse_reference(edge.get("prerequisite"), "Main")
            direct_cell = (edge.get("relationship") == "cell_reference"
                           and prerequisite_ref is not None and prerequisite_ref.single
                           and ":" not in edge["prerequisite"])
            pair = tuple(sorted((consumer_family, prerequisite_family)))
            if same_source_rows and direct_cell:
                row_pairs.add(pair)
            elif same_source_rows and consumer_cluster != prerequisite_cluster:
                unproven_row_pairs.add(pair)
            if (consumer_cluster != prerequisite_cluster
                    and not (same_source_rows and direct_cell)) or (
                    row_contexts and not same_source_rows):
                family_dependencies[consumer_family].add(prerequisite_family)
                continue
            source_row = row_contexts
            consumer_index = schedule_coordinate(consumer_address, consumer_family, source_row=source_row)
            prerequisite_index = schedule_coordinate(prerequisite_address, prerequisite_family,
                                                     source_row=source_row)
            if consumer_index is None or prerequisite_index is None:
                family_dependencies[consumer_family].add(prerequisite_family)
                continue
            if prerequisite_index == consumer_index:
                same_index_dependencies[consumer_family].add(prerequisite_family)
                family_dependencies[consumer_family].add(prerequisite_family)
            elif prerequisite_index < consumer_index:
                lagged_family_dependencies.setdefault(consumer_family, set()).add(prerequisite_family)
                lagged_edges.append({"consumer": consumer_address,
                                     "prerequisite": prerequisite_address,
                                     "lag": consumer_index - prerequisite_index,
                                     "family_id": consumer_family})
            else:
                future_edges.append({"consumer": consumer_address,
                                     "prerequisite": prerequisite_address,
                                     "family_id": consumer_family,
                                     "source_row": source_row})
    if future_edges:
        sample = future_edges[0]
        prefix = ("ascending source-row loop has a future-row formula prerequisite: "
                  if sample.get("source_row") else
                  "ascending logical loop has a future-index formula prerequisite: ")
        raise CalculationBlocked(f"{prefix}{sample['consumer']} needs {sample['prerequisite']}")
    row_neighbors: dict[str, set[str]] = {}
    for left, right in row_pairs:
        row_neighbors.setdefault(left, set()).add(right)
        row_neighbors.setdefault(right, set()).add(left)
    physical_row_clusters: dict[str, str] = {}
    while row_neighbors:
        component: set[str] = set()
        pending = [next(iter(row_neighbors))]
        while pending:
            family_id = pending.pop()
            if family_id not in component:
                component.add(family_id)
                pending.extend(row_neighbors.get(family_id, set()) - component)
        for family_id in component:
            row_neighbors.pop(family_id, None)
        if len({family_contexts[family_id]["axis"] for family_id in component}) > 1:
            if any(left in component and right in component for left, right in unproven_row_pairs):
                raise CalculationBlocked("physical source-row alignment has a non-cell dependency")
            sheet = family_contexts[next(iter(component))]["source_sheet"]
            cluster_id = f"{sheet}!{min(component)}"
            physical_row_clusters.update({family_id: cluster_id for family_id in component})
    return {
        "family_contexts": family_contexts,
        "family_pass": family_pass,
        "family_rank": family_rank,
        "physical_row_clusters": physical_row_clusters,
        "family_dependencies": {key: sorted(value) for key, value in family_dependencies.items()},
        "same_index_dependencies": {key: sorted(value) for key, value in same_index_dependencies.items()},
        "lagged_family_dependencies": {key: sorted(value) for key, value in lagged_family_dependencies.items()},
        "lagged_edges": lagged_edges,
        "same_pass_edge_count": same_pass_edges,
        "cross_pass_edge_count": cross_pass_edges,
        "future_edge_count": len(future_edges),
        "lagged_edge_count": len(lagged_edges),
    }


def grouped_execution(semantic_plan: dict[str, Any], compilation: dict[str, Any], *,
                      fallback_trace: dict[str, Any] | None = None) -> list[dict]:
    """Resolve loop bounds, participating members and atomic commits before rendering either language."""
    variables = semantic_plan.get("variables", {})
    if isinstance(variables, list):
        variables = {item.get("variable_id"): item for item in variables}
    mappings = semantic_plan.get("source_mappings", [])
    passes = semantic_plan.get("execution_plan", {}).get("passes", [])
    functions = compilation.get("source_family_to_function", {})
    schedule = compilation.get("execution_schedule", {})
    if (not isinstance(variables, dict) or not isinstance(mappings, list)
            or not isinstance(passes, list) or not isinstance(functions, dict)
            or not isinstance(schedule, dict)):
        raise CalculationBlocked("semantic plan has no valid source-family execution schedule")

    mappings_by_id = {item.get("source_family_id"): item for item in mappings
                      if isinstance(item, dict)}
    contexts = schedule.get("family_contexts", {})
    dependencies = schedule.get("family_dependencies", {})
    ranks = schedule.get("family_rank", {})
    same_index_dependencies = schedule.get("same_index_dependencies", {})
    lagged_dependencies = schedule.get("lagged_family_dependencies", {})
    physical_row_clusters = schedule.get("physical_row_clusters", {})
    if not all(isinstance(value, dict) for value in
               (contexts, dependencies, ranks, same_index_dependencies, lagged_dependencies)):
        raise CalculationBlocked("trace-derived family execution schedule is incomplete")

    shared_members = compilation.get("formula_members")
    source_index = build_source_cell_index(semantic_plan) if shared_members is None else {}
    exceptions = {
        (item.get("source_family_id"), _address_key(item.get("address"))): item
        for item in compilation.get("member_function_exceptions", [])
        if isinstance(item, dict)
    }
    member_calls = partial(_member_calls, mappings=mappings_by_id, contexts=contexts, functions=functions,
                           family_bindings=compilation.get("source_family_bindings", {}), exceptions=exceptions,
                           source_index=source_index, shared_members=shared_members)
    array_instances = {
        instance.get("anchor_source_family_id"): instance
        for group in semantic_plan.get("array_mappings", []) if isinstance(group, dict)
        for instance in group.get("instances", []) if isinstance(instance, dict)
    }

    emitted_schedule: dict[str, Any] = {}
    steps = []
    for pass_record in passes:
        pass_id = pass_record.get("pass_id")
        pass_families = [family_id for family_id in pass_record.get("source_family_ids", [])
                         if family_id in mappings_by_id]
        if not pass_families:
            continue
        cluster_by_family = {
            family_id: _schedule_cluster(family_id, contexts[family_id], array_instances,
                                         physical_row_clusters)
            for family_id in pass_families
        }
        prerequisites = {
            family_id: (set(dependencies.get(family_id, [])) | set(lagged_dependencies.get(family_id, [])))
            & cluster_by_family.keys()
            for family_id in pass_families
        }
        cluster_by_family = _split_scalar_bridges(cluster_by_family, contexts, prerequisites, array_instances)
        clusters: dict[tuple[Any, ...], list[str]] = {}
        for family_id in pass_families:
            clusters.setdefault(cluster_by_family[family_id], []).append(family_id)
        cluster_rank = {key: min(ranks.get(family_id, 0) for family_id in family_ids)
                        for key, family_ids in clusters.items()}
        cluster_dependencies: dict[tuple[Any, ...], set[tuple[Any, ...]]] = {
            key: set() for key in clusters
        }
        for family_id in pass_families:
            consumer_cluster = cluster_by_family[family_id]
            for prerequisite_family in prerequisites[family_id]:
                prerequisite_cluster = cluster_by_family[prerequisite_family]
                if prerequisite_cluster != consumer_cluster:
                    cluster_dependencies[consumer_cluster].add(prerequisite_cluster)
        cluster_cycle = f"same-pass execution-cluster cycle in {pass_id}"
        try:
            ordered_clusters = _topological_order(
                list(clusters), cluster_dependencies, cluster_rank, error_message=cluster_cycle,
            )
        except CalculationBlocked as exc:
            if fallback_trace is None or str(exc) != cluster_cycle:
                raise
            return _cell_ordered_steps(semantic_plan, compilation, fallback_trace, source_index)
        pass_report: list[dict[str, Any]] = []
        for cluster in ordered_clusters:
            family_ids = sorted(clusters[cluster], key=lambda item: ranks.get(item, 0))
            if cluster[0] == "axis":
                nodes, cluster_report = _plan_axis_cluster(
                    family_ids, cluster, pass_id, variables,
                    contexts, dependencies, same_index_dependencies, ranks,
                    member_calls,
                )
            else:
                family_id = family_ids[0]
                calls = member_calls(family_id)
                nodes = [{"snapshot": False, "families": [(family_id, calls)]}]
                cluster_report = {"families": family_ids, "loop_axis": None, "node_order": family_ids}
            steps.append({"pass_id": pass_id, **cluster_report, "nodes": nodes})
            pass_report.append(cluster_report)
        emitted_schedule[pass_id] = pass_report

    _validate_emitted_schedule(emitted_schedule, schedule, passes)
    compilation["emitted_schedule"] = emitted_schedule
    return steps


def render_grouped_driver(semantic_plan: dict[str, Any], compilation: dict[str, Any], *,
                          hybrid=None, period_bounds=None) -> str:
    compilation.pop("rendered_hybrid_steps", None)
    if period_bounds is None:
        steps = grouped_execution(semantic_plan, compilation)
        compilation["calculation_steps"] = steps
    else:
        steps = compilation["calculation_steps"]
    steps = _python_calculation_steps(steps, compilation)
    if hybrid is not None:
        steps = hybrid(steps, compilation)
        compilation["rendered_hybrid_steps"] = steps
    variables = semantic_plan.get("variables", {})
    if isinstance(variables, list):
        variables = {item["variable_id"]: item for item in variables}
    arrays = {instance["anchor_source_family_id"]: instance
              for group in semantic_plan.get("array_mappings", []) for instance in group["instances"]}
    lines = [
        "def run_pricing(values, family_functions):",
        "    \"\"\"Run named-variable passes with yearly prerequisites in source order.\"\"\"",
        "    def _store(variable_id, indices, value):",
        "        target = values[variable_id]",
        "        if not indices:",
        "            values[variable_id] = value",
        "        elif len(indices) == 1:",
        "            target[indices[0]] = value",
        "        elif len(indices) == 2:",
        "            target[indices[0]][indices[1]] = value",
        "        else:",
        "            raise ValueError('logical output has more than two axes')",
        "",
    ]

    last_pass = None
    python_order = {}
    for step in steps:
        if step["pass_id"] != last_pass:
            if last_pass is not None:
                lines.append("")
            last_pass = step["pass_id"]
            lines.append(f"    # Pass: {last_pass}")
        if step["loop_axis"] is not None:
            multi_axis = any(len(calls[0]["indices"]) > 1 for node in step["nodes"]
                             for _, calls in node["families"] if calls)
            first_call = next((calls[0] for node in step["nodes"]
                               for _, calls in node["families"] if calls), None)
            bound = ((period_bounds or {}).get(first_call["variable_id"])
                     if first_call is not None else None)
            body = _render_axis_cluster(step, python_order=python_order if multi_axis else None, bound=bound)
        else:
            family_id, calls = step["nodes"][0]["families"][0]
            context = compilation["execution_schedule"]["family_contexts"][family_id]
            body = _render_single_family(family_id, variables, context, calls, arrays)
        if "hybrid_group" in step:
            lines.append(f"    if '__hybrid__' not in values or not values['__hybrid__'].execute({step['hybrid_group']}, values):")
            body = ["    " + line if line else "" for line in body]
        lines.extend("    " + line if line else "" for line in body)
    compilation["python_group_order"] = python_order
    if steps:
        lines.append("")
    rendered = "\n".join(lines + ["    return values", ""])
    compile(rendered, "pricing.py", "exec")
    return rendered


def _schedule_cluster(family_id: str, context: dict[str, Any],
                      arrays: dict[str, dict[str, Any]],
                      physical_row_clusters: dict[str, str]) -> tuple[Any, ...]:
    if family_id in arrays or context.get("axis") is None:
        return ("single", family_id)
    if family_id in physical_row_clusters:
        return ("axis", "source_row", context["dimension"], physical_row_clusters[family_id])
    if context.get("source_coordinate") == "row":
        return ("axis", context["axis"], context["dimension"],
                context.get("source_sheet") or family_id)
    return ("axis", context["axis"], context["dimension"])


def _split_scalar_bridges(
    clusters: dict[str, tuple[Any, ...]], contexts: dict[str, dict[str, Any]],
    prerequisites: dict[str, set[str]], arrays: dict[str, dict[str, Any]],
) -> dict[str, tuple[Any, ...]]:
    scalars = [family_id for family_id, cluster in clusters.items()
               if cluster[0] == "single" and contexts[family_id]["axis"] is None
               and contexts[family_id]["execution"] == "scalar" and family_id not in arrays
               and contexts[family_id]["source_sheet"] is not None
               and prerequisites[family_id]]
    if not scalars:
        return clusters

    dependents: dict[str, set[str]] = {family_id: set() for family_id in clusters}
    for consumer, family_prerequisites in prerequisites.items():
        for prerequisite in family_prerequisites:
            dependents[prerequisite].add(consumer)

    # A partition must move all members of an atomic recurrence together.
    recurrence_members: dict[tuple[Any, ...], set[str]] = {}
    for family_id, cluster in clusters.items():
        context = contexts[family_id]
        if cluster[0] == "axis" and context["execution"] == "ascending_recurrence":
            recurrence_members.setdefault((cluster, context["recurrence_group"]), set()).add(family_id)
    peers = {family_id: members for members in recurrence_members.values() for family_id in members}

    def reachable(start: str, edges: dict[str, set[str]]) -> set[str]:
        seen: set[str] = set()
        pending = list(edges[start])
        while pending:
            family_id = pending.pop()
            if family_id not in seen:
                seen.add(family_id)
                pending.extend(edges[family_id] | peers.get(family_id, set()))
        return seen

    after_scalars: dict[str, list[str]] = {}
    for scalar in sorted(scalars):
        sheet = contexts[scalar]["source_sheet"]
        upstream_loops = {
            clusters[family_id] for family_id in reachable(scalar, prerequisites)
            if clusters[family_id][0] == "axis" and contexts[family_id]["source_coordinate"] == "row"
            and contexts[family_id]["source_sheet"] == sheet
        }
        for family_id in reachable(scalar, dependents):
            if clusters[family_id] in upstream_loops:
                after_scalars.setdefault(family_id, []).append(scalar)
    return {family_id: cluster[:3] + ((cluster[3:], tuple(after_scalars[family_id])),)
            if family_id in after_scalars else cluster for family_id, cluster in clusters.items()}


def _topological_order(nodes: list[Any], dependencies: dict[Any, set[Any]],
                       rank: dict[Any, int], *, priorities: dict[Any, int] | None = None,
                       error_message: str) -> list[Any]:
    remaining = {node: set(dependencies.get(node, set())) for node in nodes}
    dependents: dict[Any, set[Any]] = {node: set() for node in nodes}
    for consumer, prerequisites in remaining.items():
        for prerequisite in prerequisites:
            if prerequisite not in remaining:
                raise CalculationBlocked(f"execution dependency points outside its schedule: {prerequisite}")
            dependents[prerequisite].add(consumer)
    priorities = priorities or {}
    ordered: list[Any] = []
    ready = [node for node in nodes if not remaining[node]]
    while ready:
        ready.sort(key=lambda node: (priorities.get(node, 0), rank.get(node, 0), repr(node)))
        node = ready.pop(0)
        ordered.append(node)
        for consumer in dependents[node]:
            remaining[consumer].discard(node)
            if not remaining[consumer] and consumer not in ordered and consumer not in ready:
                ready.append(consumer)
    if len(ordered) != len(nodes):
        raise CalculationBlocked(error_message)
    return ordered


def _axis_schedule_nodes(
    family_ids: list[str], dependencies: dict[str, list[str]],
    same_index_dependencies: dict[str, list[str]], contexts: dict[str, dict[str, Any]],
    ranks: dict[str, int],
) -> tuple[list[tuple[str, Any]], dict[tuple[str, Any], list[str]]]:
    node_by_family: dict[str, tuple[str, Any]] = {}
    node_families: dict[tuple[str, Any], list[str]] = {}
    recurrence_contracts: dict[Any, tuple[Any, ...]] = {}
    for family_id in family_ids:
        context = contexts[family_id]
        if context.get("execution") == "ascending_recurrence":
            recurrence_group = context.get("recurrence_group")
            contract = (context.get("axis"), context.get("dimension"), context.get("start"),
                        context.get("stop"), context.get("snapshot"))
            previous = recurrence_contracts.setdefault(recurrence_group, contract)
            if (not recurrence_group or previous != contract or not context.get("snapshot")):
                raise CalculationBlocked(f"inconsistent recurrence contract: {recurrence_group}")
            node = ("recurrence", recurrence_group)
        else:
            node = ("family", family_id)
        node_by_family[family_id] = node
        node_families.setdefault(node, []).append(family_id)
    node_dependencies: dict[tuple[str, Any], set[tuple[str, Any]]] = {
        node: set() for node in node_families
    }
    for family_id in family_ids:
        consumer_node = node_by_family[family_id]
        for prerequisite_family in same_index_dependencies.get(family_id, []):
            if prerequisite_family not in node_by_family:
                continue
            prerequisite_node = node_by_family[prerequisite_family]
            if prerequisite_node == consumer_node:
                raise CalculationBlocked(
                    "same-year dependency inside an atomic recurrence group: "
                    f"{family_id} requires {prerequisite_family}"
                )
            node_dependencies[consumer_node].add(prerequisite_node)
    node_rank = {node: min(ranks.get(family_id, 0) for family_id in family_list)
                 for node, family_list in node_families.items()}
    recurrence_nodes = {node for node in node_families if node[0] == "recurrence"}
    ancestor_nodes: set[tuple[str, Any]] = set()
    pending = list(recurrence_nodes)
    while pending:
        node = pending.pop()
        for prerequisite in node_dependencies.get(node, set()):
            if prerequisite not in ancestor_nodes and prerequisite not in recurrence_nodes:
                ancestor_nodes.add(prerequisite)
                pending.append(prerequisite)
    priorities = {node: (0 if node in ancestor_nodes else 1 if node in recurrence_nodes else 2)
                  for node in node_families}
    order = _topological_order(
        list(node_families), node_dependencies, node_rank, priorities=priorities,
        error_message="same-index logical formula dependencies contain a cycle",
    )
    for family_list in node_families.values():
        family_list.sort(key=lambda family_id: ranks.get(family_id, 0))
    return order, node_families


def _member_calls(
    family_id: str, mappings: dict[str, dict[str, Any]], contexts: dict[str, dict[str, Any]],
    functions: dict[str, str], family_bindings: dict[str, list[str]],
    exceptions: dict[tuple[str, str], dict[str, Any]],
    source_index: dict[tuple[str, int, int], list[SourceCell]],
    shared_members=None,
) -> list[dict[str, Any]]:
    mapping = mappings.get(family_id)
    context = contexts.get(family_id)
    if (not isinstance(mapping, dict) or not isinstance(context, dict)
            or (shared_members is None and family_id not in functions)):
        raise CalculationBlocked(f"execution pass references an unmapped family: {family_id}")
    if shared_members is not None:
        return [{field: shared_members[_address_key(address)][field]
                 for field in ("address", "variable_id", "indices", "group")}
                for address in mapping.get("source_members", [])]
    variable_id = mapping.get("variable_id")
    result = []
    for member_address in mapping.get("source_members", []):
        key = _address_key(member_address)
        parsed = _parse_reference(member_address, "Main")
        if parsed is None or not parsed.single:
            raise CalculationBlocked(f"source family has a non-cell member: {member_address}")
        candidates = [cell for cell in source_index.get(
            (parsed.sheet.casefold(), parsed.min_row, parsed.min_col), [])
            if cell.variable_id == variable_id]
        unique = {(cell.indices, cell.axes): cell for cell in candidates}
        if len(unique) != 1:
            raise CalculationBlocked(f"family member has no unique logical output: {member_address}")
        indices = next(iter(unique))[0]
        override = exceptions.get((family_id, key), {})
        function_name = override.get("function_name", functions[family_id])
        bindings = override.get("binding_variables", family_bindings.get(family_id, []))
        if not isinstance(bindings, list):
            raise CalculationBlocked(f"family has invalid reference bindings: {family_id}")
        result.append({"address": key, "variable_id": variable_id, "indices": indices,
                       "function_name": function_name, "bindings": tuple(bindings)})
    return result


def _plan_axis_cluster(
    family_ids: list[str], cluster: tuple[Any, ...], pass_id: str,
    variables: dict[str, dict[str, Any]],
    contexts: dict[str, dict[str, Any]], dependencies: dict[str, list[str]],
    same_index_dependencies: dict[str, list[str]], ranks: dict[str, int],
    member_calls: Callable[[str], list[dict]],
) -> tuple[list[dict], dict[str, Any]]:
    axis_name, dimension = cluster[1], cluster[2]
    if not isinstance(axis_name, str) or not isinstance(dimension, int):
        raise CalculationBlocked(f"invalid logical execution axis in {pass_id}")
    node_order, node_families = _axis_schedule_nodes(
        family_ids, dependencies, same_index_dependencies, contexts, ranks)
    row_based = all(contexts[family_id].get("source_coordinate") == "row"
                    for family_id in family_ids)
    calls_by_family = {family_id: member_calls(family_id) for family_id in family_ids}
    if row_based:
        formula_rows = [_parse_reference(call["address"], "Main").min_row
                        for calls in calls_by_family.values() for call in calls]
        if not formula_rows:
            raise CalculationBlocked(f"logical row loop has no formula members: {axis_name}")
        row_origin = min(formula_rows)
        start, stop = 0, max(formula_rows) - row_origin + 1
    else:
        start = min(contexts[family_id]["start"] for family_id in family_ids)
        stop = max(contexts[family_id]["stop"] for family_id in family_ids)
    if not isinstance(start, int) or not isinstance(stop, int) or stop <= start:
        raise CalculationBlocked(f"logical loop has invalid bounds: {axis_name}")

    for family_id, calls in calls_by_family.items():
        context = contexts[family_id]
        variable = variables[context["variable_id"]]
        shape = variable.get("shape", [])
        if not isinstance(shape, list) or dimension >= len(shape):
            raise CalculationBlocked(f"family logical rank differs from its loop axis: {family_id}")
        for call in calls:
            point = call["indices"][dimension]
            if point < context["start"] or point >= context["stop"]:
                raise CalculationBlocked(f"family member is outside its declared segment: {call['address']}")
            if row_based:
                source_row = _parse_reference(call["address"], "Main").min_row
                call["schedule_point"] = source_row - row_origin
                call["logical_offset"] = point - call["schedule_point"]
            else:
                call["schedule_point"] = point
                call["logical_offset"] = 0

    nodes = [{"snapshot": node[0] == "recurrence",
              "families": [(family_id, calls_by_family[family_id]) for family_id in node_families[node]]}
             for node in node_order]
    family_order = [family_id for node in node_order for family_id in node_families[node]]
    return nodes, {"families": family_ids, "loop_axis": axis_name,
                   "loop_cluster_id": cluster[3] if len(cluster) > 3 else None,
                   "loop_dimension": dimension, "loop_start": start, "loop_stop": stop,
                   "node_order": [repr(node) for node in node_order],
                   "family_order": family_order}


def _python_calculation_steps(steps, compilation):
    if "formula_members" not in compilation:
        return steps
    functions = compilation["source_family_to_function"]
    bindings = compilation["source_family_bindings"]
    exceptions = {(item["source_family_id"], _address_key(item["address"])): item
                  for item in compilation["member_function_exceptions"]}

    def python_call(family, call):
        override = exceptions.get((family, call["address"]), {})
        return {**call, "function_name": override.get("function_name", functions[family]),
                "bindings": tuple(override.get("binding_variables", bindings[family]))}

    return [{**step, "nodes": [
        {**node, "families": [(family, [python_call(family, call) for call in calls])
                             for family, calls in node["families"]]}
        for node in step["nodes"]]} for step in steps]


def _render_axis_cluster(step: dict, *, python_order: dict | None = None, bound=None) -> list[str]:
    axis = _python_name(step["loop_axis"])
    start, stop, dimension = step["loop_start"], step["loop_stop"], step["loop_dimension"]
    if bound is None:
        lines = [f"for {axis} in range({start}, {stop}):"]
    else:
        owner = step["nodes"][0]["families"][0][1][0]["variable_id"]
        rule = {key: item for key, item in bound.items() if key not in {"members", "targets"}}
        lines = [f"_period_stop = {stop} if '__period_work__' not in values else "
                 f"runtime.period_stop(values, {owner!r}, {rule!r})",
                 f"for {axis} in range({start}, _period_stop):"]
    for node in step["nodes"]:
        recurrence = node["snapshot"]
        if recurrence:
            lines.append("    _pending = []")
        for _family_id, calls in node["families"]:
            point_groups: dict[tuple[Any, ...], set[int]] = {}
            group_addresses: dict[tuple[Any, ...], list[str]] = {}
            for call in calls:
                indices = call["indices"]
                fixed_indices = tuple(value for index, value in enumerate(indices) if index != dimension)
                signature = (call["function_name"], call["bindings"], fixed_indices,
                             call["logical_offset"],
                             call["variable_id"], call.get("group"))
                point_groups.setdefault(signature, set()).add(call["schedule_point"])
                if python_order is not None:
                    group_addresses.setdefault(signature, []).append(call["address"])
            for signature, points in sorted(point_groups.items(), key=lambda item: item[0][:4]):
                function_name, bindings, fixed_indices, logical_offset, variable_id, _group = signature
                if python_order is not None:
                    for address in group_addresses[signature]:
                        python_order[address] = len(python_order)
                ordered_points = sorted(points)
                contiguous = ordered_points == list(range(ordered_points[0], ordered_points[-1] + 1))
                if ordered_points == list(range(start, stop)):
                    condition = None
                elif contiguous:
                    condition = f"{ordered_points[0]} <= {axis} < {ordered_points[-1] + 1}"
                else:
                    condition = f"{axis} in {tuple(ordered_points)!r}"
                if condition:
                    lines.append(f"    if {condition}:")
                    indent = "        "
                else:
                    indent = "    "
                logical_axis_index = (axis if logical_offset == 0 else
                                      f"({axis} {'+' if logical_offset > 0 else '-'} {abs(logical_offset)})")
                indices = list(fixed_indices)
                indices.insert(dimension, logical_axis_index)
                index_args = ", ".join(str(value) for value in indices)
                call = (f"family_functions[{function_name!r}](values, {list(bindings)!r}"
                        f"{', ' + index_args if index_args else ''})")
                index_tuple = "(" + ", ".join(str(value) for value in indices) + ")"
                if len(indices) == 1:
                    index_tuple = f"({indices[0]},)"
                if recurrence:
                    lines.append(f"{indent}_pending.append(({variable_id!r}, {index_tuple}, {call}))")
                else:
                    target = f"values[{variable_id!r}]"
                    for value in indices:
                        target += f"[{value}]"
                    lines.append(f"{indent}{target} = {call}")
        if recurrence:
            lines.append("    for _variable_id, _indices, _value in _pending:")
            lines.append("        _store(_variable_id, _indices, _value)")
    if bound is not None:
        lines.extend([f"if _period_stop < {stop}:",
                      f"    values[{owner!r}][_period_stop:{stop}] = [{bound['zero']!r}] * ({stop} - _period_stop)"])
        if bound["branch_hit"] is not None:
            site, mask = bound["branch_hit"]
            lines.append(f"    runtime.record_branch_hit(values.get('__branches__'), {site!r}, {mask})")
    lines.append("")
    return lines


def _render_single_family(family_id: str, variables: dict, context: dict,
                          calls: list[dict], arrays: dict) -> list[str]:
    variable_id = context["variable_id"]
    variable = variables[variable_id]
    if family_id in arrays:
        shape = variable.get("shape", [])
        instance = arrays[family_id]
        if instance.get("variable_id") != variable_id:
            raise CalculationBlocked(f"array anchor target differs from its source mapping: {family_id}")
        anchor = _address_key(instance["anchor"])
        anchor_call = next((call for call in calls if call["address"] == anchor), None)
        if anchor_call is None:
            raise CalculationBlocked(f"array anchor missing from source family: {anchor}")
        function_name, bindings = anchor_call["function_name"], anchor_call["bindings"]
        zero_args = ", ".join("0" for _ in shape)
        call = (f"family_functions[{function_name!r}](values, {list(bindings)!r}"
                f"{', ' + zero_args if zero_args else ''})")
        return [f"values[{variable_id!r}] = {call}"]
    if context.get("execution") == "scalar":
        lines = []
        for call in calls:
            if call["indices"]:
                raise CalculationBlocked(f"scalar output has logical indices: {family_id}")
            lines.append(f"values[{variable_id!r}] = family_functions[{call['function_name']!r}]"
                         f"(values, {list(call['bindings'])!r})")
        return lines
    raise CalculationBlocked(f"non-scalar family lacks a schedulable logical axis: {family_id}")


def render_trace_driver(semantic_plan: dict[str, Any], compilation: dict[str, Any],
                        trace: dict[str, Any], *, hybrid=None) -> str:
    try:
        return render_grouped_driver(semantic_plan, compilation, hybrid=hybrid)
    except CalculationBlocked as exc:
        if (semantic_plan.get("selection_basis") != "exact_case"
                or "same-pass execution-cluster cycle" not in str(exc)):
            raise
        return render_cell_ordered_driver(semantic_plan, compilation, trace)


def _cell_ordered_steps(semantic_plan: dict[str, Any], compilation: dict[str, Any],
                        trace: dict[str, Any], source_index: dict) -> list[dict]:
    """Use checked cell dependencies when a whole-family loop has a false cycle."""
    mappings = {item["source_family_id"]: item for item in semantic_plan.get("source_mappings", [])}
    schedule = compilation["execution_schedule"]
    contexts = schedule["family_contexts"]
    functions = compilation.get("source_family_to_function", {})
    bindings = compilation.get("source_family_bindings", {})
    exceptions = {(item["source_family_id"], _address_key(item["address"])): item
                  for item in compilation.get("member_function_exceptions", [])}
    calls: dict[str, tuple[str, dict[str, Any]]] = {}
    for family_id, mapping in mappings.items():
        for call in _member_calls(family_id, mappings, contexts, functions,
                                  bindings, exceptions, source_index, compilation.get("formula_members")):
            key = _address_key(call["address"])
            if key in calls:
                raise CalculationBlocked(f"case formula has duplicate logical ownership: {key}")
            calls[key] = (family_id, call)
    formula_cells = {_address_key(cell["address"]): cell for cell in trace.get("cells", [])
                     if cell.get("role") == "calculated_formula"}
    followers = {_address_key(edge["consumer"]): _address_key(edge["prerequisite"])
                 for edge in trace.get("edges", []) if edge.get("relationship") == "array_formula_anchor"}
    expected_followers = {_address_key(cell["address"]) for cell in trace.get("cells", [])
                          if cell.get("role") == "calculated_array_formula"}
    if set(calls) != set(formula_cells) or set(followers) != expected_followers or not set(followers.values()) <= set(calls):
        raise CalculationBlocked("case cell schedule differs from mapped formula or array members")

    by_sheet: dict[str, dict[int, dict[int, str]]] = {}
    for address in set(calls) | set(followers):
        ref = _parse_reference(address, "Main")
        by_sheet.setdefault(ref.sheet.casefold(), {}).setdefault(ref.min_row, {})[ref.min_col] = address

    def referenced_cells(source_ref: str, owner: str) -> list[str]:
        ref = static_range(source_ref, owner.split("!", 1)[0])
        if ref is None:
            raise CalculationBlocked(f"case trace has an invalid formula prerequisite: {source_ref}")
        rows = by_sheet.get(ref.sheet.casefold(), {})
        occupied = rows if ref.min_row == 1 and ref.max_row == 1_048_576 else range(ref.min_row, ref.max_row + 1)
        return [address for row in occupied
                for col, address in rows.get(row, {}).items()
                if ref.min_col <= col <= ref.max_col]

    lookups: dict[str, list[dict[str, Any]]] = {}
    for item in trace.get("lookups", []):
        lookups.setdefault(_address_key(item["formula_cell"]), []).append(item)
    dependencies: dict[str, set[str]] = {address: set() for address in calls}
    for edge in trace.get("edges", []):
        consumer = _address_key(edge["consumer"])
        if consumer not in calls:
            continue
        relationship = edge.get("relationship")
        if relationship in {"cell_reference", "range_read"}:
            prerequisites = referenced_cells(edge["prerequisite"], consumer)
        elif relationship == "lookup_table":
            prerequisites = []
            for lookup in lookups.get(consumer, []):
                if lookup.get("table_range", "").casefold() != edge["prerequisite"].casefold():
                    continue
                ref, row, column = lookup_active_bounds(lookup, consumer)
                sheet_rows = by_sheet.get(ref.sheet.casefold(), {})
                for key_row in range(ref.min_row, (row if row is not None else ref.max_row) + 1):
                    key_cell = sheet_rows.get(key_row, {}).get(ref.min_col)
                    if key_cell is not None:
                        prerequisites.append(key_cell)
                if row is not None:
                    selected = sheet_rows.get(row, {}).get(column)
                    if selected is not None:
                        prerequisites.append(selected)
        else:
            continue
        for prerequisite in prerequisites:
            owner = followers.get(prerequisite, prerequisite)
            if owner in calls and owner != consumer:
                dependencies[consumer].add(owner)

    passes = semantic_plan.get("execution_plan", {}).get("passes", [])
    pass_rank = {item["pass_id"]: item["order"] for item in passes}
    family_pass = schedule["family_pass"]
    family_rank = schedule["family_rank"]
    def priority(address: str) -> tuple[int, int, str]:
        family_id = calls[address][0]
        return (pass_rank[family_pass[family_id]], family_rank[family_id], address)
    dependents: dict[str, set[str]] = {address: set() for address in calls}
    for consumer, prerequisites in dependencies.items():
        for prerequisite in prerequisites:
            dependents[prerequisite].add(consumer)
    ready: list[tuple[int, int, str]] = []
    for address, prerequisites in dependencies.items():
        if not prerequisites:
            heappush(ready, priority(address))
    order: list[str] = []
    while ready:
        _pass, _rank, address = heappop(ready)
        order.append(address)
        for consumer in dependents[address]:
            dependencies[consumer].discard(address)
            if not dependencies[consumer]:
                heappush(ready, priority(consumer))
    if len(order) != len(calls):
        raise CalculationBlocked("same-case formula cell dependency cycle")
    if any(priority(left)[0] > priority(right)[0] for left, right in zip(order, order[1:])):
        raise CalculationBlocked("case cell execution crosses an approved pass boundary")

    return [
        {"pass_id": family_pass[family_id], "loop_axis": None, "fallback": "checked cell order",
         "nodes": [{"snapshot": False, "families": [(family_id, [call])]}]}
        for family_id, call in (calls[address] for address in order)
    ]


def render_cell_ordered_driver(semantic_plan: dict[str, Any], compilation: dict[str, Any],
                               trace: dict[str, Any]) -> str:
    source_index = build_source_cell_index(semantic_plan)
    steps = _cell_ordered_steps(semantic_plan, compilation, trace, source_index)
    compilation["calculation_steps"] = steps
    steps = _python_calculation_steps(steps, compilation)
    arrays = {instance["anchor_source_family_id"]: instance
              for group in semantic_plan.get("array_mappings", [])
              for instance in group.get("instances", [])}
    lines = ["import modular_runtime as runtime", "", "def run_pricing(values, family_functions):",
             '    """Run one exact case in its checked source-cell dependency order."""']
    for step in steps:
        family_id, (call,) = step["nodes"][0]["families"][0]
        address = call["address"]
        if family_id in arrays:
            instance = arrays[family_id]
            anchor = _address_key(instance["anchor"])
            if address != anchor or instance.get("variable_id") != call["variable_id"]:
                raise CalculationBlocked("case array anchor differs from its logical owner")
            ref = _parse_reference(instance["array_ref"], anchor.split("!", 1)[0])
            if ref is None or instance.get("shape") != [ref.max_row - ref.min_row + 1,
                                                         ref.max_col - ref.min_col + 1]:
                raise CalculationBlocked("case array geometry differs from its source range")
            function_name = call["function_name"]
            args = ", ".join(str(index) for index in call["indices"])
            lines.append(f"    _array = family_functions[{function_name!r}](values, "
                         f"{list(call['bindings'])!r}{', ' + args if args else ''})")
            rows, columns = instance["shape"]
            lines.append(f"    if (not isinstance(_array, list) or len(_array) != {rows} "
                         f"or any(not isinstance(_row, list) or len(_row) != {columns} for _row in _array)):")
            lines.append("        raise runtime.CalculationBlocked('case array result differs from source geometry')")
            for member in [instance["anchor"], *instance.get("source_members", [])]:
                member_ref = _parse_reference(member, anchor.split("!", 1)[0])
                if (member_ref is None or not member_ref.single
                        or member_ref.sheet.casefold() != ref.sheet.casefold()
                        or not ref.min_row <= member_ref.min_row <= ref.max_row
                        or not ref.min_col <= member_ref.min_col <= ref.max_col):
                    raise CalculationBlocked("case array member is outside its source geometry")
                members = [item for item in source_index.get((member_ref.sheet.casefold(),
                                                               member_ref.min_row, member_ref.min_col), [])
                           if item.variable_id == call["variable_id"]]
                if len(members) != 1:
                    raise CalculationBlocked("case array member lacks unique logical ownership")
                target = f"values[{call['variable_id']!r}]"
                for index in members[0].indices:
                    target += f"[{index}]"
                lines.append(f"    {target} = _array[{member_ref.min_row - ref.min_row}]"
                             f"[{member_ref.min_col - ref.min_col}]")
            continue
        target = f"values[{call['variable_id']!r}]"
        for index in call["indices"]:
            target += f"[{index}]"
        arguments = ", ".join(str(index) for index in call["indices"])
        lines.append(f"    {target} = family_functions[{call['function_name']!r}](values, "
                     f"{list(call['bindings'])!r}{', ' + arguments if arguments else ''})")
    lines.append("    return values")
    source = "\n".join(lines) + "\n"
    compile(source, "pricing.py", "exec")
    return source


def _validate_emitted_schedule(emitted: dict[str, Any], schedule: dict[str, Any],
                               passes: list[dict[str, Any]]) -> None:
    family_pass = schedule["family_pass"]
    dependencies = schedule["family_dependencies"]
    lagged_dependencies = schedule["lagged_family_dependencies"]
    positions: dict[str, tuple[int, int]] = {}
    for pass_record in passes:
        pass_id = pass_record.get("pass_id")
        for cluster_index, cluster_report in enumerate(emitted.get(pass_id, [])):
            family_ids = cluster_report.get("family_order", cluster_report.get("families", []))
            for position, family_id in enumerate(family_ids):
                positions[family_id] = (cluster_index, position)
    for consumer_family in family_pass:
        immediate = set(dependencies.get(consumer_family, []))
        for prerequisite_family in immediate | set(lagged_dependencies.get(consumer_family, [])):
            if family_pass.get(consumer_family) != family_pass.get(prerequisite_family):
                continue
            if consumer_family not in positions or prerequisite_family not in positions:
                raise CalculationBlocked("emitted driver omitted a formula family with a prerequisite")
            consumer_cluster, consumer_position = positions[consumer_family]
            prerequisite_cluster, prerequisite_position = positions[prerequisite_family]
            if consumer_cluster == prerequisite_cluster:
                if prerequisite_family in immediate and prerequisite_position >= consumer_position:
                    raise CalculationBlocked(
                        f"emitted family order violates a source prerequisite: {consumer_family} needs {prerequisite_family}")
            elif prerequisite_cluster > consumer_cluster:
                raise CalculationBlocked(
                    f"emitted pass-cluster order violates a source prerequisite: {consumer_family} needs {prerequisite_family}")


def _render_logical_groups(grouped: dict[tuple[Any, ...], list[dict[str, Any]]]) -> list[str]:
    """Render contiguous family members as axis loops, with atomic recurrence writes."""
    blocks: dict[tuple[Any, ...], list[dict[str, Any]]] = {}
    for key, members in grouped.items():
        (pass_id, execution_kind, axis_name, dimension, _segment_start, _segment_stop,
         recurrence_group, snapshot, variable_id, function_name, bindings, fixed_indices) = key
        ordered = sorted({member["index"] for member in members})
        if not ordered:
            continue
        if execution_kind == "ascending_recurrence":
            block_key = (pass_id, execution_kind, axis_name, dimension, _segment_start, _segment_stop,
                         recurrence_group, snapshot)
            blocks.setdefault(block_key, []).append({
                "variable_id": variable_id, "function_name": function_name,
                "bindings": bindings, "fixed_indices": fixed_indices,
                "active_indices": tuple(ordered),
            })
            continue
        start = previous = ordered[0]
        ranges: list[tuple[int, int]] = []
        for index in ordered[1:]:
            if index != previous + 1:
                ranges.append((start, previous + 1))
                start = index
            previous = index
        ranges.append((start, previous + 1))
        for start, stop in ranges:
            block_key = (pass_id, execution_kind, axis_name, dimension, start, stop,
                         recurrence_group, snapshot)
            blocks.setdefault(block_key, []).append({
                "variable_id": variable_id, "function_name": function_name,
                "bindings": bindings, "fixed_indices": fixed_indices,
                "active_indices": tuple(range(start, stop)),
            })

    rendered: list[str] = []
    for block_key, statements in sorted(blocks.items(), key=lambda item: item[0]):
        (_pass_id, execution_kind, axis_name, dimension, start, stop,
         recurrence_group, snapshot) = block_key
        loop_name = _python_name(axis_name or "index")
        if execution_kind == "scalar":
            continue
        if execution_kind not in {"vectorized", "ascending_recurrence"}:
            raise CalculationBlocked(f"unsupported execution segment kind: {execution_kind}")
        if execution_kind == "ascending_recurrence" and not recurrence_group:
            raise CalculationBlocked("ascending recurrence has no declared recurrence group")
        if execution_kind == "ascending_recurrence" and not snapshot:
            raise CalculationBlocked("ascending recurrence does not declare snapshot-before-update")
        rendered.append(f"for {loop_name} in range({start}, {stop}):")
        if execution_kind == "ascending_recurrence":
            rendered.append("    _pending = []")
        for item in statements:
            indices = list(item["fixed_indices"])
            indices.insert(dimension, loop_name)
            args = ", ".join(str(index) for index in indices)
            call = (f"family_functions[{item['function_name']!r}](values, {item['bindings']!r}"
                    f"{', ' + args if args else ''})")
            indices_literal = "(" + ", ".join(str(index) for index in indices) + ")"
            if len(indices) == 1:
                indices_literal = f"({indices[0]},)"
            if execution_kind == "ascending_recurrence":
                active = item["active_indices"]
                condition = ("" if active == tuple(range(start, stop)) else
                             f"    if {loop_name} in {active!r}:\n")
                if condition:
                    rendered.append(condition.rstrip("\n"))
                    rendered.append(
                        f"        _pending.append(({item['variable_id']!r}, {indices_literal}, {call}))")
                else:
                    rendered.append(
                        f"    _pending.append(({item['variable_id']!r}, {indices_literal}, {call}))")
            else:
                target = f"values[{item['variable_id']!r}]"
                for index in indices:
                    target += f"[{index}]"
                rendered.append(f"    {target} = {call}")
        if execution_kind == "ascending_recurrence":
            rendered.append("    for _variable_id, _indices, _value in _pending:")
            rendered.append("        _store(_variable_id, _indices, _value)")
        rendered.append("")
    return rendered


def _python_name(value: str) -> str:
    normalized = re.sub(r"\W+", "_", value)
    if not normalized or normalized[0].isdigit():
        normalized = "axis_" + normalized
    return "_" + normalized.casefold()


def lookup_active_bounds(lookup, owner):
    ref = _parse_reference(lookup["table_range"], owner.split("!", 1)[0])
    row, column = lookup.get("matched_row"), lookup.get("return_column")
    if ref is None or row is not None and not isinstance(row, int) or not isinstance(column, int):
        raise CalculationBlocked("case lookup has malformed source selection")
    if (row is not None and not ref.min_row <= row <= ref.max_row
            or not 1 <= column <= ref.max_col - ref.min_col + 1):
        raise CalculationBlocked("case lookup selected a cell outside its source range")
    return ref, row, ref.min_col + column - 1


def _address_key(address: Any) -> str:
    if not isinstance(address, str) or "!" not in address:
        raise CalculationBlocked(f"source map contains an unqualified cell address: {address!r}")
    sheet, local = address.rsplit("!", 1)
    bounds = range_boundaries(local.replace("$", ""))
    if any(item is None for item in bounds) or bounds[0] != bounds[2] or bounds[1] != bounds[3]:
        raise CalculationBlocked(f"source map member is not a single cell: {address}")
    col, row, _max_col, _max_row = bounds
    return f"{sheet.casefold()}!{get_column_letter(col)}{row}"


def _array_key(sheet: str, array_ref: Any) -> tuple[str, str]:
    if not isinstance(array_ref, str) or not array_ref:
        raise CalculationBlocked("array instance is missing its source bounds")
    bounds = range_boundaries(array_ref.replace("$", ""))
    if any(item is None for item in bounds):
        raise CalculationBlocked(f"array instance has incomplete bounds: {array_ref}")
    min_col, min_row, max_col, max_row = bounds
    first = f"{get_column_letter(min_col)}{min_row}"
    last = f"{get_column_letter(max_col)}{max_row}"
    return sheet.casefold(), first if first == last else f"{first}:{last}"


def validate_family_coverage(
    semantic_plan: dict[str, Any], source_profile: dict[str, Any], trace: dict[str, Any],
) -> dict[str, int]:
    """Require the fresh source trace to match every reviewed ordinary and array member."""
    plan_source = semantic_plan.get("source", {})
    source_hash = plan_source.get("source_sha256")
    if (not isinstance(source_hash, str) or trace.get("source_sha256") != source_hash
            or source_profile.get("source_sha256") != source_hash):
        raise CalculationBlocked("semantic map, source profile, and active trace source hashes differ")

    profile_families = source_profile.get("families")
    mappings = semantic_plan.get("source_mappings")
    variables = semantic_plan.get("variables")
    equation_families = semantic_plan.get("equation_families")
    if not isinstance(profile_families, list) or not isinstance(mappings, list):
        raise CalculationBlocked("semantic plan or source profile has no family member list")
    variable_ids = ({item.get("variable_id") for item in variables}
                    if isinstance(variables, list) else set(variables or {}))
    equation_ids = ({item.get("family_id") for item in equation_families}
                    if isinstance(equation_families, list) else set(equation_families or {}))

    profiled: dict[str, set[str]] = {}
    for family in profile_families:
        family_id = family.get("family_id")
        members = family.get("source_members")
        if not isinstance(family_id, str) or family_id in profiled or not isinstance(members, list):
            raise CalculationBlocked("source profile has an invalid or duplicate family ID")
        normalized = {_address_key(address) for address in members}
        if len(normalized) != len(members) or family.get("member_count") != len(members):
            raise CalculationBlocked(f"source profile family has duplicate or inconsistent members: {family_id}")
        profiled[family_id] = normalized

    mapped: dict[str, set[str]] = {}
    mapped_members: set[str] = set()
    for item in mappings:
        family_id = item.get("source_family_id")
        members = item.get("source_members")
        if family_id not in profiled or family_id in mapped or not isinstance(members, list):
            raise CalculationBlocked(f"semantic source mapping is missing, duplicate, or unknown: {family_id}")
        normalized = {_address_key(address) for address in members}
        if (len(normalized) != len(members) or normalized != profiled[family_id]
                or item.get("member_count") != len(members)):
            raise CalculationBlocked(f"semantic source member mapping differs from its profile: {family_id}")
        if item.get("variable_id") not in variable_ids:
            raise CalculationBlocked(f"source family has an unknown target variable: {family_id}")
        if item.get("equation_family_id") not in equation_ids:
            raise CalculationBlocked(f"source family has an unknown equation family: {family_id}")
        duplicate = mapped_members & normalized
        if duplicate:
            raise CalculationBlocked("active formula member appears in multiple source mappings: "
                                      + ", ".join(sorted(duplicate)[:5]))
        mapped[family_id] = normalized
        mapped_members.update(normalized)
    if set(mapped) != set(profiled):
        raise CalculationBlocked("semantic source mappings do not cover every profiled formula family")

    cells = trace.get("cells")
    if not isinstance(cells, list):
        raise CalculationBlocked("active trace has no cell list")
    ordinary_trace: set[str] = set()
    follower_trace: dict[tuple[str, str], set[str]] = {}
    follower_records: dict[str, dict[str, Any]] = {}
    anchor_trace: dict[str, dict[str, Any]] = {}
    for cell in cells:
        role = cell.get("role")
        if role == "calculated_formula":
            address = _address_key(cell.get("address"))
            if address in ordinary_trace:
                raise CalculationBlocked(f"active trace duplicates formula member: {address}")
            ordinary_trace.add(address)
            anchor_trace[address] = cell
        elif role == "calculated_array_formula":
            address = _address_key(cell.get("address"))
            sheet = address.split("!", 1)[0]
            array_key = _array_key(sheet, cell.get("array_ref"))
            follower_trace.setdefault(array_key, set()).add(address)
            if address in follower_records:
                raise CalculationBlocked(f"active trace duplicates array follower: {address}")
            follower_records[address] = cell
    if ordinary_trace != mapped_members:
        raise CalculationBlocked(
            f"fresh trace and semantic map formula coverage differ ({len(ordinary_trace - mapped_members)} unmapped, "
            f"{len(mapped_members - ordinary_trace)} stale mapped members)")

    array_mappings = semantic_plan.get("array_mappings")
    if not isinstance(array_mappings, list):
        raise CalculationBlocked("semantic plan has no array mapping list")
    mapped_followers: dict[tuple[str, str], set[str]] = {}
    array_instances = 0
    for array_family in array_mappings:
        for instance in array_family.get("instances", []):
            array_instances += 1
            anchor = _address_key(instance.get("anchor"))
            sheet = anchor.split("!", 1)[0]
            key = _array_key(sheet, instance.get("array_ref"))
            if anchor not in anchor_trace:
                raise CalculationBlocked(f"array anchor is absent from the fresh formula trace: {anchor}")
            if anchor_trace[anchor].get("formula") != instance.get("source_formula"):
                raise CalculationBlocked(f"array anchor formula changed since semantic mapping: {anchor}")
            formula_family_id = instance.get("anchor_source_family_id")
            if formula_family_id not in mapped:
                raise CalculationBlocked(f"array anchor has no mapped formula family: {anchor}")
            members = instance.get("source_members")
            if not isinstance(members, list) or instance.get("member_count") != len(members):
                raise CalculationBlocked(f"array follower count is inconsistent at {anchor}")
            normalized = {_address_key(address) for address in members}
            if len(normalized) != len(members) or anchor in normalized:
                raise CalculationBlocked(f"array followers contain duplicate members or the anchor: {anchor}")
            min_col, min_row, max_col, max_row = range_boundaries(key[1])
            for member in normalized:
                member_sheet, local = member.split("!", 1)
                col, row, _end_col, _end_row = range_boundaries(local)
                if (member_sheet != sheet or not (min_row <= row <= max_row and min_col <= col <= max_col)):
                    raise CalculationBlocked(f"mapped array follower is outside its declared source bounds: {member}")
                record = follower_records.get(member)
                if (record is None or record.get("formula") != instance.get("source_formula")
                        or _array_key(member_sheet, record.get("array_ref")) != key):
                    raise CalculationBlocked(f"mapped array follower differs from its current anchor: {member}")
            existing = mapped_followers.setdefault(key, set())
            if existing & normalized:
                raise CalculationBlocked(f"array follower appears in multiple mappings: {anchor}")
            existing.update(normalized)
    if mapped_followers != follower_trace:
        expected_count = sum(map(len, mapped_followers.values()))
        actual_count = sum(map(len, follower_trace.values()))
        raise CalculationBlocked(f"fresh trace and semantic array-follower coverage differ ({actual_count} traced, "
                                  f"{expected_count} mapped)")

    coverage = semantic_plan.get("coverage", {})
    counts = {"ordinary_formula_count": len(ordinary_trace),
              "array_follower_count": sum(map(len, follower_trace.values())),
              "active_formula_member_count": len(ordinary_trace) + sum(map(len, follower_trace.values())),
              "source_family_count": len(profiled), "semantic_family_count": len(equation_ids),
              "array_instance_count": array_instances}
    expected_counts = {
        "ordinary_formula_count": coverage.get("ordinary_formula_members_mapped"),
        "array_follower_count": coverage.get("array_formula_followers_mapped"),
        "active_formula_member_count": coverage.get("active_formula_members_mapped"),
        "source_family_count": coverage.get("source_family_count"),
        "semantic_family_count": coverage.get("semantic_family_count"),
        "array_instance_count": coverage.get("array_instance_count"),
    }
    if any(counts[key] != expected_counts[key] for key in counts):
        raise CalculationBlocked("semantic coverage counts do not match the exact current source members")
    return counts


def _literal(value: Any) -> Any:
    if isinstance(value, ExcelError):
        return {"excel_error": value.code}
    if hasattr(value, "isoformat"):
        return {"excel_datetime": value.isoformat(), "date_only": type(value).__name__ == "date"}
    return value


def _source_shape(reference: CellRange) -> tuple[int, int]:
    return reference.max_row - reference.min_row + 1, reference.max_col - reference.min_col + 1


def _emit_node(
    node: Any,
    *,
    sheet: str,
    owner: str,
    resolve_reference: Callable[[CellRange, str, str], str],
    resolve_name: Callable[[str, str, str], str],
    resolve_worksheet_reference: Callable[..., str],
    resolve_aggregate_reference: Callable[..., str],
    resolve_lookup_reference: Callable[[CellRange, str, str], tuple[str, bool]] | None = None,
    resolve_metadata_column: Callable[[CellRange], str | None] | None = None,
    resolve_criteria_name: Callable[[str, str, str], str] | None = None,
    resolve_geometry_name: Callable[[str, str], CellRange | None] | None = None,
    aggregate_operand: str | None = None,
    logical_operand: bool = False,
    worksheet_operand: bool = False,
    criteria_operand: bool | Literal["COUNT"] = False,
    geometry_operand: str | None = None,
    index_operand: bool = False,
    defer_reference: bool = False,
    match_vector: bool = False,
    lookup_column: bool = False,
    text_owner: Callable[[], str] | None = None,
    singleton_lookup_name: Callable[[str, str], bool] | None = None,
    legacy_calculation: bool = False,
    observe_paths: bool = False,
) -> str:
    emit = partial(
        _emit_node,
        sheet=sheet,
        owner=owner,
        resolve_reference=resolve_reference,
        resolve_name=resolve_name,
        resolve_worksheet_reference=resolve_worksheet_reference,
        resolve_aggregate_reference=resolve_aggregate_reference,
        resolve_metadata_column=resolve_metadata_column,
        resolve_lookup_reference=resolve_lookup_reference,
        resolve_criteria_name=resolve_criteria_name,
        resolve_geometry_name=resolve_geometry_name,
        text_owner=text_owner,
        observe_paths=observe_paths,
        singleton_lookup_name=singleton_lookup_name,
        legacy_calculation=legacy_calculation,
    )
    kind = node[0]
    if logical_operand and (kind in {"name", "reference"} or node[:2] == ("call", "INDIRECT")):
        expression = emit(node, worksheet_operand=worksheet_operand)
        return f"runtime.logical_reference_operand({expression})"
    if geometry_operand:
        reference = None
        if kind in {"reference", "columns"}:
            reference = node[1]
        elif kind == "name" and resolve_geometry_name is not None:
            reference = resolve_geometry_name(node[1], sheet)
        if reference is not None:
            start = (reference.min_row,) if geometry_operand == "ROW" else ()
            return f"runtime.logical_reference(None, {start!r}, (), {_source_shape(reference)!r})"
    if kind == "literal":
        return f"runtime.literal({_literal(node[1])!r})"
    if kind == "array":
        rows = [", ".join(emit(item) for item in row) for row in node[1]]
        return "[" + ", ".join(f"[{row}]" for row in rows) + "]"
    if kind in {"reference", "columns"}:
        reference = node[1]
        if not isinstance(reference, CellRange):
            raise CalculationBlocked(f"invalid source reference at {owner}")
        if criteria_operand:
            return resolve_worksheet_reference(reference, sheet, owner, criteria=True)
        if kind == "columns":
            return f"runtime.unsupported_reference({reference.address!r})"
        if index_operand or defer_reference and worksheet_operand:
            return resolve_worksheet_reference(reference, sheet, owner, indexed=True)
        if worksheet_operand:
            return resolve_worksheet_reference(reference, sheet, owner)
        if aggregate_operand:
            return resolve_aggregate_reference(reference, sheet, owner)
        expression = resolve_reference(reference, sheet, owner)
        return f"runtime.lookup_column_reference({expression})" if lookup_column and reference.single else expression
    if kind == "name":
        try:
            if defer_reference and resolve_geometry_name is not None:
                reference = resolve_geometry_name(node[1], sheet)
                if reference is not None:
                    return resolve_worksheet_reference(reference, sheet, owner, absolute=True,
                                                       criteria=bool(criteria_operand))
            if criteria_operand and resolve_criteria_name is not None:
                return resolve_criteria_name(str(node[1]), sheet, owner)
            name = str(node[1])
            expression = resolve_name(name, sheet, owner)
            if index_operand:
                lookup = f"runtime.lookup_name(values, {name.casefold()!r})"
                if expression == lookup:
                    expression = f"{lookup[:-1]}, index_metrics=values.get('__operator_counts__'))"
            if lookup_column and singleton_lookup_name is not None and singleton_lookup_name(node[1], sheet):
                return f"runtime.lookup_column_reference({expression})"
            if match_vector:
                return f"runtime.reference_argument({expression}, preserve_vector=True)"
            return (f"runtime.reference_argument({expression})"
                    if aggregate_operand or criteria_operand or index_operand else expression)
        except CalculationBlocked:
            return f"runtime.unsupported_name({str(node[1])!r})"
    if kind == "unsupported_reference":
        return f"runtime.unsupported_reference({str(node[1])!r})"
    if kind == "range":
        start, end = node[1], node[2]
        if (resolve_metadata_column is not None and start[0] == "reference" and start[1].single
                and end[0] == "call" and str(end[1]).upper() == "OFFSET" and len(end[2]) == 3
                and end[2][0][:2] == start[:2] and end[2][2] == ("literal", 0)):
            column = resolve_metadata_column(start[1])
            if column is not None:
                # Keep the reference positions used by index alignment for the row argument.
                anchor = resolve_worksheet_reference(start[1], sheet, owner)
                resolve_reference(start[1], sheet, owner)
                rows = emit(end[2][1])
                return f"runtime.range_to_row_offset(lambda: {column}, lambda: {rows}, lambda: {anchor})"
        left = emit(start, worksheet_operand=True)
        right = emit(end, worksheet_operand=True)
        return f"runtime.range_between(lambda: {left}, lambda: {right})"
    if kind == "unary":
        expression = emit(node[2], aggregate_operand=aggregate_operand, match_vector=match_vector)
        helper = "aggregate_unary" if aggregate_operand else "unary"
        options = ", legacy_coercion=True" if legacy_calculation and not aggregate_operand else ""
        if not legacy_calculation and aggregate_operand == "SUMPRODUCT":
            options = ", preserve_blank=True"
        return f"runtime.{helper}({node[1]!r}, lambda: {expression}{options})"
    if kind == "binary":
        left = emit(node[2], aggregate_operand=aggregate_operand, match_vector=match_vector)
        right = emit(node[3], aggregate_operand=aggregate_operand, match_vector=match_vector)
        helper = "aggregate_binary" if aggregate_operand else "binary"
        options = ""
        if node[1] in {"+", "-"}:
            options = ", epoch=values.get('__criteria_epoch__')"
        elif aggregate_operand and node[1] in {"=", "<>", "<", ">", "<=", ">="}:
            options = ", epoch=values.get('__criteria_epoch__')"
            if aggregate_operand == "SUMPRODUCT":
                options += ", compare_singletons=True"
        if legacy_calculation and node[1] == "&":
            options += ", legacy_concat=True"
        if legacy_calculation and not aggregate_operand:
            options += ", legacy_coercion=True"
        return f"runtime.{helper}({node[1]!r}, lambda: {left}, lambda: {right}{options})"
    if kind == "call":
        name = str(node[1]).upper()
        if name.startswith("_XLFN."):
            name = name.removeprefix("_XLFN.")
        specification = _CALLS.get(name)
        if specification is None:
            raise CalculationBlocked(f"active function is not supported at {owner}: {name}")
        helper = specification
        args = node[2]
        if name in CONDITIONAL_AGGREGATES:
            if not valid_call_arguments(name, len(args)):
                return "runtime.literal({'excel_error': '#VALUE!'})"
            operands = [emit(arg, criteria_operand=criteria_range_operand(name, i),
                             defer_reference=name == "SUMIF" and i == 2)
                        for i, arg in enumerate(args)]
            call_args = ", ".join(f"lambda: {arg}" for arg in operands)
            return f"runtime.conditional_aggregate({name!r}, {call_args}, epoch=values.get('__criteria_epoch__'))"
        if not valid_call_arguments(name, len(args)):
            raise CalculationBlocked(f"invalid active {name} argument count at {owner}")
        if name == "ROW" and not args:
            anchor = _parse_reference(owner, sheet)
            if not anchor:
                raise CalculationBlocked(f"ROW needs an owner coordinate at {owner}")
            return f"runtime.literal({anchor.min_row})"
        if name == "COUNT":
            operands = ", ".join(f"lambda: {emit(arg, criteria_operand='COUNT')}" for arg in args)
            return f"runtime.count({operands}, epoch=values.get('__criteria_epoch__'))"
        if ((geometry_operand or aggregate_operand or criteria_operand == "COUNT")
                and name == "INDIRECT" and args[0][0] == "literal"
                and isinstance(args[0][1], str) and (reference := _parse_reference(args[0][1], sheet)) is not None):
            if geometry_operand:
                return emit(("reference", reference), geometry_operand=geometry_operand)
            # The literal coordinate does not shift with the owning formula.
            if criteria_operand == "COUNT":
                return resolve_worksheet_reference(reference, sheet, owner, criteria=True, absolute=True)
            return resolve_aggregate_reference(reference, sheet, owner, absolute=True)
        if (name == "OFFSET" and args[0][0] == "reference"
                and all(arg[0] == "literal"
                        and (type(arg[1]) is int or (type(arg[1]) is float and arg[1].is_integer()))
                        for arg in args[1:])
                and all(arg[1] > 0 for arg in args[3:])):
            # A literal displacement identifies one worksheet rectangle before any values are read.
            selected = resolve_worksheet_reference(
                args[0][1],
                sheet,
                owner,
                tuple(int(arg[1]) for arg in args[1:]),
                reference_only=worksheet_operand or defer_reference,
                indexed=defer_reference,
                **({"criteria": True} if criteria_operand else {}),
            )
            if observe_paths:
                return (
                    f"(runtime.observe_offset(lambda: {selected}, **path) if path else {selected})"
                )
            return selected
        if not legacy_calculation and (product_plan := reference_sumproduct(name, args)):
            refs, pairs = product_plan
            operands = ", ".join(f"lambda: {resolve_aggregate_reference(ref, sheet, owner)}" for ref in refs)
            return f"runtime.reference_sumproduct({pairs!r}, {operands})"
        error_handler = name in ERROR_HANDLERS
        lookup_reference = (resolve_lookup_reference is not None and name == "VLOOKUP" and len(args) == 4
                            and args[1][0] == "reference" and _source_shape(args[1][1])[0] < 1_048_576
                            and (args[3][0] != "literal" or vlookup_mode(None, None, None, args[3][1]) is False))
        emitted = [
            resolve_lookup_reference(arg[1], sheet, owner) if lookup_reference and i == 1 else
            emit(arg, logical_operand=name in {"AND", "OR"} or (logical_operand and name == "IF" and i > 0),
                 lookup_column=name == "VLOOKUP" and i == 2 or lookup_column and name == "IF" and i > 0,
                 worksheet_operand=name in {"ROW", "ROWS"} or _worksheet_operand(name, i, worksheet_operand or criteria_operand),
                 criteria_operand=criteria_operand if name == "IF" and i > 0 else False,
                 geometry_operand=(name if name in {"ROW", "ROWS"} else geometry_operand if name == "IF" and i > 0 else None),
                 index_operand=(name == "INDEX" and i == 0) or (index_operand and name == "IF" and i > 0)
                               or _if_range_arm(name, i, arg),
                 defer_reference=(name == "IF" and i > 0 and bool(aggregate_operand))
                                  or (name == "OFFSET" and i == 0 and defer_reference),
                 match_vector=name == "MATCH" and i == 1 or match_vector and (
                     error_handler or name == "IF" and i > 0),
                 aggregate_operand=(name if name in ARRAY_AGGREGATES or (name, i) in {("INDEX", 0), ("MATCH", 1)}
                                    or name in {"SMALL", "LARGE", "IRR", "XIRR"} and i == 0
                                    or name == "XIRR" and i == 1
                                    else aggregate_operand if error_handler or name in {"TRANSPOSE", "ISNUMBER"}
                                    or name == "MATCH" and i == 0 or name == "IF" else None))
            for i, arg in enumerate(args)
        ]
        if name == "IF" and len(emitted) == 2:
            emitted.append("runtime.literal(False)")
        sparse_lookup = False
        if lookup_reference:
            emitted[1], sparse_lookup = emitted[1]
        elif name == "VLOOKUP":
            kind, table = args[1][:2]
            if (kind == "reference" and table.single
                    or kind == "name" and singleton_lookup_name is not None and singleton_lookup_name(table, sheet)):
                emitted[1] = f"runtime.table_view([[{emitted[1]}]])"
        if name == "INDIRECT":
            lookup = "runtime.lookup_name(values, target)"
            if match_vector:
                lookup = f"runtime.reference_argument({lookup}, preserve_vector=True)"
            elif aggregate_operand:
                lookup = f"runtime.reference_argument({lookup})"
            path_arg = ", **path" if observe_paths else ""
            return f"runtime.indirect(lambda: {emitted[0]}, lambda target: {lookup}{path_arg})"
        if name == "OFFSET":
            call_args = ", ".join("None" if i >= 3 and args[i] == ("literal", None) else f"lambda: {arg}"
                                  for i, arg in enumerate(emitted))
            if worksheet_operand or criteria_operand or defer_reference:
                call_args += ", materialize=False"
            if criteria_operand:
                call_args += ", criteria=True"
            if observe_paths:
                call_args += ", **path"
            return f"runtime.offset({call_args})"
        call_args = ", ".join(f"lambda: {arg}" for arg in emitted)
        if sparse_lookup:
            call_args += ", sparse_table=True"
        if name in {"SMALL", "LARGE"}:
            return f"runtime.rank({name!r}, {call_args})"
        if name in {"IRR", "XIRR"}:
            if name == "IRR" and len(emitted) == 2:
                return f"runtime.return_rate(lambda: {emitted[0]}, guess=lambda: {emitted[1]})"
            return f"runtime.return_rate({call_args})"
        if name == "ROW" and aggregate_operand:
            call_args += ", array=True"
        if name == "IF":
            shape = if_arm_shape(args[1:], sheet, resolve_geometry_name)
            if shape != (1, 1):
                call_args += f", arm_shape={shape!r}"
        if len(node) == 4:
            call_args += f", hits=values.get('__branches__'), site={node[3]!r}"
        if observe_paths and name in {"IF", "IFERROR", "IFNA", "INDEX", "MATCH", "VLOOKUP"}:
            call_args += ", **path"
        if name == "INDEX" and match_vector:
            call_args += ", keep_vector=True"
        if name in DATE_FUNCTIONS:
            return f"runtime.date_function({name!r}, {call_args}, epoch=values.get('__criteria_epoch__'))"
        if name.lower() in TEXT_ARITY:
            location = text_owner() if text_owner is not None else repr(owner)
            return (f"runtime.text_function({name!r}, {call_args}, "
                    f"version=values.get('__text_compatibility_version__', 1), owner={location})")
        if name == "MATCH":
            call_args += ", epoch=values.get('__criteria_epoch__')"
        if aggregate_operand == "array_formula" and array_offset_error_handler(name, args):
            return f"runtime.array_error_range({name!r}, {call_args})"
        if (error_handler and criteria_operand == "COUNT" and args[0][0] == "reference"
                and not args[0][1].single and _source_shape(args[0][1])[0] != 1_048_576):
            return f"runtime.count_error_range({name!r}, {call_args})"
        if error_handler and match_vector:
            call_args += ", match_vector=True"
        elif (error_handler and (aggregate_operand or criteria_operand == "COUNT" or lookup_column)
              or aggregate_operand and name == "TRANSPOSE"):
            call_args += ", aggregate_operand=True"
            if error_handler and not legacy_calculation and aggregate_operand == "SUMPRODUCT":
                call_args += ", preserve_blank=True"
        if legacy_calculation and name in {"SUM", "SUMPRODUCT"}:
            call_args += ", legacy=True"
        if name in {"INDEX", "ROUND"}:
            call_args += ", metrics=values.get('__operator_counts__')"
        return f"runtime.{helper}({call_args})"
    raise CalculationBlocked(f"formula node is not supported at {owner}: {kind}")


def _returns_index_or_offset(node):
    if node[0] != "call":
        return False
    name = node[1].removeprefix("_XLFN.")
    if name in {"INDEX", "OFFSET"}:
        return True
    if name == "IF":
        return any(_returns_index_or_offset(arm) for arm in node[2][1:])
    return name in {"IFERROR", "IFNA"} and any(_returns_index_or_offset(arm) for arm in node[2])


class _ObserveLogicalReads(ast.NodeTransformer):
    def visit_Call(self, node):
        self.generic_visit(node)
        if (
            isinstance(node.func, ast.Attribute)
            and node.func.attr == "logical_reference"
            and isinstance(node.func.value, ast.Name)
            and node.func.value.id == "runtime"
            and node.args
            and isinstance(slot := node.args[0], ast.Subscript)
            and isinstance(slot.value, ast.Name)
            and slot.value.id == "values"
        ):
            node.func = ast.Name(id="bound_reference", ctx=ast.Load())
            node.args[:1] = [slot.value, slot.slice]
        return node


def compile_formula_function(
    function_name: str,
    formula: str | tuple,
    sheet: str,
    owner: str,
    resolve_reference: Callable[[CellRange, str, str], str],
    resolve_name: Callable[[str, str, str], str],
    index_parameters: tuple[str, ...] = (),
    *,
    resolve_metadata_column: Callable[[CellRange], str | None] | None = None,
    resolve_worksheet_reference: Callable[..., str] | None = None,
    resolve_aggregate_reference: Callable[..., str] | None = None,
    resolve_criteria_name: Callable[[str, str, str], str] | None = None,
    resolve_geometry_name: Callable[[str, str], CellRange | None] | None = None,
    array_formula: bool = False,
    output_shape: tuple[int, ...] | None = None,
    text_owner: Callable[[], str] | None = None,
    singleton_lookup_name: Callable[[str, str], bool] | None = None,
    resolve_lookup_reference: Callable[[CellRange, str, str], tuple[str, bool]] | None = None,
    legacy_calculation: bool = False,
    path_owner: Callable[[], str] | None = None,
) -> str:
    """Return Python source for a direct formula expression over named variables.

    The callbacks lower ordinary references to logical variable/index access.
    Dynamic references also retain the worksheet coordinates used to check OFFSET bounds.
    """
    if not _FUNCTION_NAME.fullmatch(function_name):
        raise ValueError(f"invalid generated function name: {function_name!r}")
    if any(not _FUNCTION_NAME.fullmatch(name) for name in index_parameters):
        raise ValueError("generated index parameter is not a Python identifier")

    def direct_worksheet_reference(reference, sheet, owner, offset=(), *,
                                   reference_only=False, criteria=False, indexed=False, absolute=False):
        base = resolve_reference(reference, sheet, owner)
        start = (reference.min_row, reference.min_col)
        bound = (f"runtime.worksheet_reference(lambda: {base}, {reference.sheet.casefold()!r}, "
                 f"{start!r}, {_source_shape(reference)!r})")
        if offset:
            args = ", ".join(f"lambda: {value!r}" for value in offset)
            if reference_only or criteria:
                args += ", materialize=False"
            return f"runtime.offset(lambda: {bound}, {args})"
        return bound

    def direct_aggregate_reference(reference, sheet, owner, *, absolute=False):
        expression = resolve_reference(reference, sheet, owner)
        shape = "" if reference.single else f", {_source_shape(reference)!r}"
        return f"runtime.reference_argument({expression}{shape})"

    node = _Parser(formula, sheet).parse() if isinstance(formula, str) else formula
    expression = _emit_node(
        node,
        sheet=sheet,
        owner=owner,
        resolve_reference=resolve_reference,
        resolve_name=resolve_name,
        resolve_worksheet_reference=resolve_worksheet_reference or direct_worksheet_reference,
        resolve_aggregate_reference=resolve_aggregate_reference or direct_aggregate_reference,
        resolve_lookup_reference=resolve_lookup_reference,
        resolve_metadata_column=resolve_metadata_column,
        resolve_criteria_name=resolve_criteria_name,
        resolve_geometry_name=resolve_geometry_name,
        singleton_lookup_name=singleton_lookup_name,
        aggregate_operand="array_formula" if array_formula else None,
        text_owner=text_owner,
        legacy_calculation=legacy_calculation,
        observe_paths=path_owner is not None,
    )

    def scalar_name(name):
        reference = resolve_geometry_name(name, sheet) if resolve_geometry_name is not None else None
        return reference is not None and reference.single

    if (node[:2] == ("call", "IF") or not legacy_calculation
            and not array_formula and materializes_scalar_formula(node, scalar_name)):
        expression = f"runtime.if_result({expression})"
    parameters = ", ".join(("values", *index_parameters))
    # A worksheet formula returns values, even when its selected branch is a
    # single-cell reference. Keep range references intact as lists for the
    # small array operations this runtime supports.
    if output_shape is not None:
        rows, columns = output_shape or (1, 1)
        result = f"runtime.fit_array({expression}, {rows}, {columns})"
        if not output_shape:
            result += "[0][0]"
    elif _returns_index_or_offset(node):
        options = ", array_formula=True" if array_formula else ""
        result = f"runtime.formula_result({expression}{options})"
    else:
        result = f"runtime.reference_value({expression})"
    path_setup = ""
    if "**path" in expression and path_owner is not None:
        path_setup = (
            "    observed = values.get('__execution_paths__')\n"
            f"    path = {{}} if observed is None else {{'path': observed.setdefault({path_owner()}, [])}}\n"
        )
    observe_if = "runtime.excel_if(" in expression
    observe_error_handler = any(
        f"runtime.{function}(" in expression
        for function in ("excel_iferror", "excel_ifna", "array_error_range", "count_error_range")
    )
    if path_setup and (observe_if or observe_error_handler or "runtime.vlookup(" in expression):
        observed = ast.unparse(_ObserveLogicalReads().visit(ast.parse(result, mode="eval")))
        if observed != ast.unparse(ast.parse(result, mode="eval")):
            result = observed
            path_setup += (
                "    bound_reference = getattr(runtime, 'bound_reference', None) or "
                "(lambda values, key, *args, **options: runtime.logical_reference(values[key], *args, **options))\n"
            )
        if observe_if:
            path_setup += "    capture = runtime.begin_source_reads() if path else None\n"
            body = (
                f"    try:\n        return {result}\n    finally:\n"
                "        if capture is not None:\n"
                "            runtime.finish_source_reads(path['path'], 'SOURCE_READS', capture)\n"
            )
            return f"def {function_name}({parameters}):\n{path_setup}{body}"
    return f"def {function_name}({parameters}):\n{path_setup}    return {result}\n"
