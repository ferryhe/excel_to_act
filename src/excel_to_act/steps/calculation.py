"""Classify Step 4 scheduling candidates from the saved Step 3 evidence."""

from collections import Counter
from math import prod

from openpyxl.utils import get_column_letter

from .step3.input_boundary import _reference_bounds


def _bounds(ref):
    bounds = _reference_bounds(ref)
    if bounds:
        left, top, right, bottom, sheet = bounds
        if 1 <= left <= right <= 16384 and 1 <= top <= bottom <= 1048576:
            return left, top, right, bottom, sheet.casefold()
    return None


def _program_nodes(program):
    yield program
    for arg in program.get("args", ()):
        yield from _program_nodes(arg)
    if program["op"] == "array":
        for row in program.get("rows", ()):
            yield from row


def _area_at(node, row):
    def position(cell):
        return cell["row"] + (row if cell["relative"] else 0)

    a, b = node["args"]
    if a["sheet"].casefold() != b["sheet"].casefold():
        return None
    sheet = a["sheet"].casefold()
    return _bounds(f"{sheet}!{a['column']}{position(a)}:{b['column']}{position(b)}")


def _own_reads(nodes, source, first, last):
    """Find direct reads of the output, using physical rows without inferring a time axis."""
    col, top, _, bottom, sheet = source
    earlier = False
    for node in nodes:
        op = node["op"]
        if op == "area":
            areas = [_area_at(node, row) for row in (first, last)]
            if any(area is None for area in areas):
                return None
            a, b = areas
            if (a[4] == sheet and a[0] <= col <= a[2] and
                    min(a[1], b[1]) <= bottom and max(a[3], b[3]) >= top):
                return None
        if (op not in {"cell", "previous"} or node["sheet"].casefold() != sheet
                or node["column"] != get_column_letter(col)):
            continue
        relative = op == "previous" or node["relative"]
        row = -1 if op == "previous" else node["row"]
        if relative:
            if first + row <= bottom and last + row >= top:
                if row >= 0:
                    return None
                earlier = True
        elif top <= row <= bottom:
            if row >= first:
                return None
            earlier = True
    return earlier


def _infer(calculation, analysis, risks):
    """Identify a source-level shape or order without changing formula evaluation."""
    def review(reason):
        risks.append(reason)
        return "review", [], None

    output = calculation.get("output", {})
    shape = output.get("shape")
    sources = output.get("sources") or ()
    formulas = calculation.get("formulas") or ()
    if shape is None or len(sources) != 1 or not formulas:
        return review("A single source extent and formula templates are required.")
    extent = _bounds(sources[0])
    if not extent:
        return review("The source extent is not a supported cell range.")
    left, top, right, bottom, sheet = extent
    rows, cols = bottom - top + 1, right - left + 1
    if shape not in ([], [rows * cols], [rows, cols]) or prod(shape) != rows * cols:
        return review("The source extent does not match the declared shape.")
    group = analysis.get("group") or ()
    if len(group) > 1:
        return review("A cycle spans multiple objects and needs its full schedule checked.")

    runs = []
    for template in formulas:
        origin = _bounds(template["origin"])
        fill = _bounds(template["fill"])
        if (not origin or not fill or origin != (fill[0], fill[1], fill[0], fill[1], fill[4])
                or fill[4] != sheet):
            return review("A formula template has an unverified origin or fill.")
        runs.append((fill, template["program"]))
    nodes = [n for _, program in runs for n in _program_nodes(program)]
    ops = {n["op"] for n in nodes}
    if "unsupported" in ops:
        return review("A formula has an unsupported operator.")
    if ops & {"if", "iferror", "ifna", "and", "or"}:
        risks.append("Verify Excel condition and error behavior before changing evaluation.")
    if "name" in ops:
        risks.append("Resolve Excel name bindings before changing how dependencies are evaluated.")
    if ops & {"indirect", "offset", "range"}:
        risks.append("Verify runtime reference targets before changing evaluation order.")

    if len(shape) == 2 and len(runs) == 1:
        fill, program = runs[0]
        if (fill == (left, top, left, top, sheet) and program["op"] == "transpose"
                and program["args"][0]["op"] == "area" and not group):
            source = _area_at(program["args"][0], top)
            if source and (source[2] - source[0] + 1, source[3] - source[1] + 1) == (rows, cols):
                if (source[4] != sheet or source[2] < left or source[0] > right
                        or source[3] < top or source[1] > bottom):
                    return ("transpose", [f"A single TRANSPOSE produces the declared {rows} × {cols} block."],
                            "transpose_block")
    if cols != 1 or len(shape) > 1:
        return review("The matrix formulas are not a verified single transposed block.")

    next_row = top
    earlier = False
    for fill, program in sorted(runs, key=lambda item: item[0][1]):
        if fill[:3] != (left, next_row, left) or fill[3] > bottom:
            return review("Formula fills do not cover the source exactly once.")
        reads = _own_reads(_program_nodes(program), extent, fill[1], fill[3])
        if reads is None:
            return review("A formula can read its own current or later output, or an overlapping range.")
        earlier |= reads
        next_row = fill[3] + 1
    if next_row != bottom + 1:
        return review("Formula fills do not cover the source exactly once.")

    evidence = [f"{len(runs)} formula template(s) cover {sources[0]}."]
    if earlier:
        return ("row_recurrence", evidence + ["Direct reads of this object use earlier source rows."],
                "ordered_row_evaluation")
    if group:
        return review("The observed self-dependency has no proven earlier-row read.")
    if any(n["op"] in {"sum", "sumproduct", "min", "max"}
           and any(a["op"] in {"area", "range"} for a in n["args"]) for n in nodes):
        return ("reduction", evidence + ["An Excel reduction consumes a range."],
                "preserve_excel_range_reduction")
    if ops & {"lookup", "match"}:
        return ("lookup", evidence + ["A formula program contains a lookup or match operator."],
                "reuse_stable_lookup_inputs")
    if ops & {"transpose", "indirect", "offset", "range", "area"}:
        return review("The output shape or dependencies of a range-valued formula need review.")
    if shape:
        optimization = "batch_source_rows" if rows > 1 and "name" not in ops else None
        return "row_map", evidence + ["Formula templates apply along the declared source rows."], optimization
    return "scalar", evidence + ["One formula produces one declared cell."], None


def classify_calculations(design: dict) -> dict:
    """Return scheduling evidence separately from implementation and numerical verification."""
    analysis = (design.get("object_analysis") or {}).get("objects", {})
    calculations = (design.get("ontology") or {}).get("calculations", {})
    keys = calculations.keys() | {key for key, item in analysis.items()
                                  if item.get("source_role") == "derived"}
    objects = {}
    for key in sorted(keys):
        item = analysis.get(key, {})
        calculation = calculations.get(key, {})
        previous = item.get("execution") or calculation.get("execution") or "review"
        risks = list(dict.fromkeys([*item.get("issues", ()), *calculation.get("review", ())]))
        if previous != "review":
            method, evidence, optimization = previous, ["Retained the Step 3 method."], None
        else:
            if not item:
                risks.append("Step 3 object dependency evidence is unavailable.")
            elif item.get("observed_cases") == 0:
                risks.append("No checked case observed this object.")
            method, evidence, optimization = _infer(calculation, item, risks)
        objects[key] = {
            "method": method,
            "previous_method": previous,
            "evidence": evidence,
            "risks": risks,
            "optimization": optimization,
            "optimization_ready": False,
        }
    methods = Counter(row["method"] for row in objects.values())
    previous = sum(row["previous_method"] != "review" for row in objects.values())
    classified = len(objects) - methods["review"]
    return {
        "total": len(objects),
        "previously_classified": previous,
        "classified": classified,
        "newly_classified": classified - previous,
        "methods": dict(sorted(methods.items())),
        "objects": objects,
    }
