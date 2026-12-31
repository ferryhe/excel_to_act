"""Infer P/S/T candidates from the bound Step 3 design and workbook."""

from collections import Counter, defaultdict
from functools import lru_cache
from hashlib import file_digest
from pathlib import Path
import re
from xml.etree.ElementTree import ParseError, fromstring
from zipfile import BadZipFile, ZipFile

from openpyxl.utils.cell import column_index_from_string, get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from .calculation import _area_at, _bounds
from .calculation_scope import _REDUCTIONS, build_scope_evidence
from .step3.objects import _axes
from .step3.workflow import _scc


_POLICY_FIELDS = {
    "issueage", "ageatissue", "insuredage", "insuredissueage", "policyholderage",
    "sex", "gender", "insuredsex", "insuredgender", "benefitterm", "policyterm",
    "coverageperiod", "coverageterm", "prempayperiod",
    "premiumpayperiod", "premiumpaymentperiod", "premiumterm", "sumassured",
    "suminsured", "faceamount", "policyid",
}
_PERIOD_LABELS = {
    "poly", "policyyear", "policyyr", "policyperiod", "projectionyear",
    "projectionperiod", "policymonth", "projectionmonth", "保单年度", "投影期",
}
_INDEX_LABELS = {"age", "agelast", "agelastbirthday", "年龄"}
_PROFILE_AXES = {"fixed", "P", "S", "PS", "T", "PT", "ST", "PST"}
_UNMAPPED_READ = "A formula reference can read unmapped or ambiguous coordinates."


def _label(value):
    return re.sub(r"[\W_]", "", value.casefold()) if isinstance(value, str) else ""


def _bound_source(design, binding, sheet_limits):
    """Read names and labeled raw period sequences; ignore caches and formula values."""
    path = design.get("source", {}).get("step1_source_copy_path")
    expected = binding.get("source_sha256")
    if not path or not expected or not sheet_limits:
        return {}, {}, False
    try:
        with Path(path).open("rb") as stream:
            if file_digest(stream, "sha256").hexdigest() != expected:
                return {}, {}, False
            stream.seek(0)
            book = load_formula_workbook(stream, read_only=True, keep_links=False,
                                         row_limit=min(10000, max(row for _, row in sheet_limits.values())))
            try:
                names = {"": {k.casefold(): v.attr_text for k, v in book.defined_names.items()}}
                clocks = {}
                for sheet in book.worksheets:
                    key = sheet.title.casefold()
                    names[key] = {k.casefold(): v.attr_text for k, v in sheet.defined_names.items()}
                    if key in sheet_limits:
                        col, row = sheet_limits[key]
                        clocks[key] = _labeled_grids(sheet, min(col, 128), min(row, 10000))
                return names, clocks, True
            finally:
                book.close()
    except (OSError, BadZipFile, InvalidFileException, ValueError, KeyError, ParseError):
        return {}, {}, False


def _closed_input_contract(design, binding, extents):
    ontology = design.get("ontology") or {}
    interface = (design.get("design") or {}).get("tool_interface") or {}
    domain = interface.get("support_domain") or {}
    expected = binding.get("source_sha256")
    scope = ontology.get("scope")
    if (not expected or ontology.get("source_sha256") != expected or ontology.get("review") != []
            or scope not in {"exact_cases", "fixed_trace"} or domain.get("status") != scope
            or "objects" not in interface):
        return False
    declared = {item["variable_id"]: item.get("mutability") for item in interface["objects"]}
    inputs = ontology.get("inputs", {})
    external = domain.get("external_policy", {})
    if set(declared) != {item.get("boundary_id") for item in inputs.values()} or external.keys() - declared:
        return False
    for key, item in inputs.items():
        identity = item["boundary_id"]
        mode = {"mutable": "request", "immutable": "fixed_source"}.get(declared[identity])
        if mode is None or item.get("binding") != ("direct_external" if identity in external else mode):
            return False
        if not extents[key] or len(extents[key]) != len(item.get("value", {}).get("sources", ())):
            return False
    return all(_area_size(area) <= 100_000 for regions in extents.values() for area in regions)


def _verified_blank_cells(design, binding, missing):
    source = design.get("source", {}).get("step1_source_copy_path")
    if not source or not missing:
        return set()
    targets = defaultdict(set)
    for sheet, col, row in missing:
        # shortcut: scan the bounded projection region, expand only with evidence for larger sheets.
        if col <= 128 and row <= 10000:
            targets[sheet].add((col, row))
    if not targets:
        return set()
    try:
        with Path(source).open("rb") as stream:
            if file_digest(stream, "sha256").hexdigest() != binding["source_sha256"]:
                return set()
            with ZipFile(stream) as package:
                types = fromstring(package.read("[Content_Types].xml"))
                # Spill ranges and tables can populate cells beyond the stored values.
                populated = (".sheetMetadata+xml", ".table+xml", ".queryTable+xml")
                if any(part.get("ContentType", "").endswith(populated) for part in types):
                    return set()
            stream.seek(0)
            book = load_formula_workbook(stream, read_only=True, keep_links=False,
                                         row_limit=max(row for cells in targets.values() for _, row in cells))
            try:
                blanks = set()
                for sheet in book.worksheets:
                    key = sheet.title.casefold()
                    if not (cells := targets.get(key)):
                        continue
                    max_col = max(col for col, _ in cells)
                    max_row = max(row for _, row in cells)
                    for row in sheet.iter_rows(max_col=max_col, max_row=max_row):
                        for cell in row:
                            value = cell.value
                            if value is None and cell.data_type == "n":
                                continue
                            cells.discard((cell.column, cell.row))
                            if isinstance(value, (ArrayFormula, DataTableFormula)):
                                area = _bounds(f"{sheet.title}!{value.ref}")
                                if area is None:
                                    cells.clear()
                                else:
                                    left, top, right, bottom, _ = area
                                    cells.difference_update({(col, i) for col, i in cells
                                                             if left <= col <= right and top <= i <= bottom})
                    blanks.update((key, col, row) for col, row in cells)
                return blanks
            finally:
                book.close()
    except (OSError, BadZipFile, InvalidFileException, ValueError, KeyError, ParseError):
        return set()


def _labeled_grids(sheet, max_col, max_row):
    # shortcut: scan the bounded projection region, use explicit time origins for larger grids.
    runs = []
    pending = {}
    for row, values in enumerate(sheet.iter_rows(max_col=max_col, max_row=max_row, values_only=True), 1):
        for col, value in enumerate(values, 1):
            if col in pending:
                header, first, last, number, edge, axis = pending[col]
                if type(value) is int and (value == number + 1 if first else (
                        value in {0, 1} if axis == "T" else 0 <= value <= 120)):
                    pending[col] = header, first or row, row, value, edge, axis
                    continue
                if not first and axis == "index" and row - header < 6:
                    continue
                if first and last - first >= 2:
                    runs.append((col, header, first, last, edge, axis))
                del pending[col]
            label = _label(value)
            if label in _PERIOD_LABELS | _INDEX_LABELS:
                edge = col
                for heading in values[col:]:
                    if not isinstance(heading, str) or not heading.strip() or heading.startswith("="):
                        break
                    if _label(heading) in _PERIOD_LABELS | _INDEX_LABELS:
                        break
                    edge += 1
                pending[col] = row, 0, 0, None, edge, "T" if label in _PERIOD_LABELS else "index"
    runs.extend((col, header, first, last, edge, axis)
                for col, (header, first, last, _, edge, axis) in pending.items()
                if first and last - first >= 2)
    return runs


def _has_input_period_axis(value, source):
    return bool(value.get("shape")) and (
        source.get("time_origin") is not None
        or any(_label(axis.get("name")) in _PERIOD_LABELS | {"time", "projectiontime"}
               for axis in value.get("axes", ()))
    )


def _declared_input_axes(value, explicit):
    if explicit and set(explicit) <= {"P", "S", "PS"}:
        return set("".join(explicit)), "Combined dimensions from the declared Step 3 profiles."
    axis_names = {_label(axis.get("name")) for axis in value.get("axes", ())}
    if "scenario" in axis_names and axis_names & {"policy", "modelpoint"}:
        return {"P", "S"}, "The input declares both policy and scenario axes."
    if "scenario" in axis_names:
        return {"S"}, "The input declares a scenario axis."
    if axis_names & {"policy", "modelpoint"}:
        return {"P"}, "The input declares a policy axis."
    return set(), None


def _input_axes(item, declared, source):
    value = item.get("value", {})
    binding = item.get("binding")
    risks = []
    dimensions, basis = declared
    if binding == "fixed_source":
        return _axes(dimensions & {"T"}), ["The ontology binds this input to the workbook version."], risks
    if binding not in {"request", "direct_external"}:
        return "review", [], ["The input boundary is unclassified."]
    if basis:
        return _axes(dimensions), [basis], risks
    if binding == "request" and not value.get("shape") and (
            _label(value.get("name")) in _POLICY_FIELDS or _label(source.get("name")) in _POLICY_FIELDS):
        return "P", ["The request supplies a recognized policy field."], risks
    return "review", [], ["The variable input has no declared policy or scenario dimension."]


def _cells(area):
    left, top, right, bottom, sheet = area
    return {(sheet, col, row) for col in range(left, right + 1) for row in range(top, bottom + 1)}


def _area_size(area):
    return (area[2] - area[0] + 1) * (area[3] - area[1] + 1)


def _extents(value):
    return [area for ref in value.get("sources", ()) if (area := _bounds(ref)) is not None]


def _grid_candidate(extents, clocks, refs):
    if len(extents) != 1:
        return None
    left, top, right, bottom, sheet = extents[0]
    if left != right or top == bottom:
        return None
    candidates = []
    for col, header, first, last, edge, axis in clocks.get(sheet, ()):
        if not first <= top <= bottom <= last:
            continue
        coordinate = f"{sheet}!{get_column_letter(col)}{header}"
        label = "projection-period" if axis == "T" else "age-index"
        if _covers(refs.get((sheet, col), ()), top, bottom):
            candidates.append((axis, f"A labeled {label} grid at {coordinate} aligns to the fills."))
        elif col < left <= edge:
            candidates.append((axis, f"The source column shares the labeled {label} header at {coordinate}."))
    if len({axis for axis, _ in candidates}) == 1:
        return candidates[0]
    return None


def _covers(runs, top, bottom):
    last = top - 1
    for first, end in sorted(runs):
        if first > last + 1:
            return False
        last = max(last, end)
    return last >= bottom


def _point(node, row):
    if node["op"] == "previous":
        return row - 1
    return row + node["row"] if node["relative"] else node["row"]


def _sumif_reference(node, row):
    if node["op"] == "area":
        if area := _area_at(node, row):
            return (*area[:4], node["args"][0]["sheet"].casefold())
    elif node["op"] in {"cell", "previous"}:
        col = column_index_from_string(node["column"])
        position = _point(node, row)
        if col <= 16_384 and 1 <= position <= 1_048_576:
            return col, position, col, position, node["sheet"].casefold()
    return None


def _sumif_amounts(condition, amounts, fill):
    _, top, _, bottom, sheet = fill
    tests = [_sumif_reference(condition, row) for row in (top, bottom)]
    anchors = [_sumif_reference(amounts, row) for row in (top, bottom)]
    if any(area is None for area in (*tests, *anchors)):
        return None
    shapes = [(area[3] - area[1] + 1, area[2] - area[0] + 1) for area in tests]
    # shortcut: one stable criteria shape across the fill, extend when a varying shape can be bounded.
    if shapes[0] != shapes[1]:
        return None
    height, width = shapes[0]
    col, start, _, _, target = anchors[0]
    last = anchors[1][1]
    # The worksheet range starts at the amount anchor and takes the criteria shape.
    first_end, last_end = (min(row + height - 1, 1_048_576) for row in (start, last))
    offsets = ((min(start - top, last - bottom), max(first_end - top, last_end - bottom))
               if sheet == target else None)
    return (col, start, min(col + width - 1, 16_384), last_end, target), offsets


def _formula_reads(node, fill, names, refs, risks, reductions=None, sumifs=None, *, effective_sumif=False):
    op = node["op"]
    if reductions is not None and op in _REDUCTIONS:
        reductions = (*reductions, id(node))
    if op == "sumif" and len(node["args"]) == 3:
        if sumifs is not None:
            sumifs.add(id(node))
        if effective_sumif:
            condition, criterion, amounts = node["args"]
            if effective := _sumif_amounts(condition, amounts, fill):
                for arg in (condition, criterion):
                    yield from _formula_reads(arg, fill, names, refs, risks, reductions, effective_sumif=True)
                area, timing = effective
                yield area, timing, reductions, {"op": "area"}
                return
            risks.add("A SUMIF amount range has no verified reference and criteria shape.")
    _, top, _, bottom, sheet = fill
    if op in {"cell", "previous"}:
        col = column_index_from_string(node["column"])
        target = node["sheet"].casefold()
        first, last = _point(node, top), _point(node, bottom)
        if op == "cell" and node["relative"] and node["row"] == 0:
            refs[target, col].append((first, last))
        shifts = (first - top, last - bottom)
        offsets = (min(shifts), max(shifts)) if target == sheet else None
        yield (col, first, col, last, target), offsets, reductions, node
        return
    if op == "area":
        a, b = node["args"]
        if a["sheet"].casefold() == b["sheet"].casefold():
            target = a["sheet"].casefold()
            lcol, rcol = sorted(column_index_from_string(n["column"]) for n in (a, b))
            if all(n["relative"] and n["row"] == 0 for n in (a, b)):
                for col in range(lcol, rcol + 1):
                    refs[target, col].append((top, bottom))
            first = min(_point(n, top) for n in (a, b))
            last = max(_point(n, bottom) for n in (a, b))
            shifts = [_point(n, row) - row for n in (a, b) for row in (top, bottom)]
            offsets = (min(shifts), max(shifts)) if target == sheet else None
            yield (lcol, first, rcol, last, target), offsets, reductions, node
        else:
            risks.add("A range crosses worksheets.")
        return
    if op == "name" or (op == "indirect" and node["args"][0]["op"] == "literal"):
        value = node["value"] if op == "name" else node["args"][0]["value"]
        if isinstance(value, str):
            name = value.casefold()
            reference = names.get(sheet, {}).get(name, names.get("", {}).get(name, ""))
            if op == "indirect" and not reference:
                reference = value if "!" in value else f"{sheet}!{value}"
            area = _bounds(reference)
            if area:
                offsets = (area[1] - bottom, area[3] - top) if area[4] == sheet else None
                yield area, offsets, reductions, node
                return
        risks.add("An Excel name or literal reference has no verified binding.")
        return
    if op in {"indirect", "offset", "range"}:
        risks.add("A computed reference can select coordinates outside the observed reads.")
    if op == "unsupported":
        risks.add("An unsupported formula can introduce unresolved dependencies.")
    for arg in node.get("args", ()):
        yield from _formula_reads(arg, fill, names, refs, risks, reductions, sumifs, effective_sumif=effective_sumif)


def _coverage(calculation, extents, reads, risks):
    remaining = set().union(*(_cells(area) for area in extents))
    if not remaining or not calculation.get("formulas"):
        risks.add("Formula templates are unavailable for the complete source extent.")
        return
    for template in calculation["formulas"]:
        fill = _bounds(template["fill"])
        origin = _bounds(template["origin"])
        if not fill or (fill[0], fill[1], fill[0], fill[1], fill[4]) != origin:
            risks.add("A formula fill or origin is invalid.")
            continue
        left, top, _, _, sheet = fill
        program = template["program"]
        if (len(calculation["formulas"]) == 1 and program["op"] == "transpose"
                and program["args"][0]["op"] == "area" and len(extents) == 1 and origin == fill):
            a, b = program["args"][0]["args"]
            start = column_index_from_string(a["column"])
            end = column_index_from_string(b["column"])
            height = abs(_point(b, top) - _point(a, top)) + 1
            width = abs(end - start) + 1
            fill_extent = (left, top, left + height - 1, top + width - 1, sheet)
        else:
            fill_extent = fill
        if _area_size(fill_extent) > len(remaining):
            risks.add("Formula fills do not cover the source exactly once.")
            continue
        positions = _cells(fill_extent)
        if not positions <= remaining:
            risks.add("Formula fills do not cover the source exactly once.")
        remaining.difference_update(positions)
        reads.append((program, fill))
    if remaining:
        risks.add("Formula fills do not cover the source exactly once.")


def _observed_axes(objects, analysis, inputs, values, time, indexed):
    observed = {key for key, item in objects.items() if item["observed_cases"] > 0}
    risks = defaultdict(set)
    graphs = {}
    uncertain_shape = set()
    for key in observed:
        item = analysis[key]
        graphs[key] = {dep["id"] for dep in item.get("dependencies", ())}
        lineage = set(item.get("input_lineage", ()))
        if ("input_lineage" not in item or graphs[key] - (observed | inputs.keys()) or lineage - inputs.keys()
                or any(issue in item.get("issues", ()) for issue in (
                    "unresolved reference", "unmapped source read", "no traced dependencies",
                    "unresolved source coordinates"))):
            risks[key].add("The checked traces contain a read without a closed object binding.")
        if any(inputs[dep] == "review" for dep in lineage & inputs.keys()):
            risks[key].add("A traced input's policy or scenario dimension is unresolved.")
        if values.get(key, {}).get("kind") == "projection_series" and key not in time | indexed:
            uncertain_shape.add(key)
    blocked = {key for key, notes in risks.items() if notes}
    changed = True
    while changed:
        changed = False
        for key, deps in graphs.items():
            if key not in blocked and blocked.intersection(deps):
                risks[key].add("A traced upstream object has unresolved dimensions or bindings.")
                blocked.add(key)
                changed = True
    for key in observed:
        known = {"T"} if key in time else set()
        for dep in analysis[key].get("input_lineage", ()):
            known.update(set(inputs.get(dep, "")) & {"P", "S"})
        if key in uncertain_shape:
            risks[key].add("The observed source rows have no verified projection or index alignment.")
        objects[key].update(observed_axes="review" if key in blocked | uncertain_shape else _axes(known),
                            observed_known_axes=_axes(known) if known else None,
                            observed_axis_risks=sorted(risks[key]))


def propagate_variation(graph, varying, risks):
    """Close P/S dependencies and unresolved reads across the same bound graph."""
    blocked = {key for key, reasons in risks.items() if reasons}
    for key in graph:
        varying.setdefault(key, set())
    changed = True
    while changed:
        changed = False
        for key, deps in graph.items():
            prior = len(varying[key]), key in blocked
            for dep in deps & varying.keys():
                varying[key].update(varying[dep])
            if key not in blocked and blocked.intersection(deps):
                blocked.add(key)
                risks.setdefault(key, set()).add(
                    "An upstream object's dimensions or dependencies are unresolved.")
            changed |= prior != (len(varying[key]), key in blocked)
    return blocked


def reuse_candidate(axis):
    return axis != "review" and not {"P", "S"} <= set(axis)


def annotate_axes(design, binding, objects):
    """Add conservative axis evidence; never authorize execution or caching."""
    ontology = design.get("ontology") or {}
    inputs = ontology.get("inputs", {})
    calculations = ontology.get("calculations", {})
    analysis = (design.get("object_analysis") or {}).get("objects", {})
    profiles = (design.get("design") or {}).get("object_model", {}).get("profiles", {})
    values = {key: item.get("value", {}) for key, item in inputs.items()}
    values.update({key: item.get("output", {}) for key, item in calculations.items()})
    extents = {key: _extents(value) for key, value in values.items()}
    owners = {}
    ambiguous = set()
    for key, regions in extents.items():
        for area in regions:
            if _area_size(area) > 100_000:
                continue
            for cell in _cells(area):
                if owners.setdefault(cell, key) != key:
                    ambiguous.add(cell)
    sheet_limits = {}
    for key in calculations:
        for _, _, col, row, sheet in extents[key]:
            prior_col, prior_row = sheet_limits.get(sheet, (0, 0))
            sheet_limits[sheet] = max(col, prior_col), max(row, prior_row)
    names, clocks, verified_source = _bound_source(design, binding, sheet_limits)
    check_blanks = _closed_input_contract(design, binding, extents)
    scope = {} if ontology.get("schema_version") == "step3.ontology.v2" else None

    @lru_cache(maxsize=8192)
    def dependencies(area):
        left, top, right, bottom, _ = area
        if (not 1 <= left <= right <= 16384 or not 1 <= top <= bottom <= 1048576
                or _area_size(area) > 100_000):
            return set(), True, set()
        cells = _cells(area)
        unowned = cells - owners.keys()
        return ({owners[cell] for cell in cells - unowned},
                bool(ambiguous.intersection(cells) or (unowned and not check_blanks)),
                unowned if check_blanks else set())

    axes, confirmed_inputs = {}, {}
    evidence = defaultdict(list)
    local_risks = defaultdict(set)
    for key, item in inputs.items():
        value = item.get("value", {})
        source = analysis.get(key, {})
        explicit = [profile.get(key) for profile in profiles.values()]
        dimensions, basis = _declared_input_axes(value, explicit)
        if _has_input_period_axis(value, source):
            dimensions.add("T")
        axes[key], evidence[key], risks = _input_axes(item, (dimensions, basis), source)
        if scope is not None:
            confirmed_inputs[key] = dimensions
        local_risks[key].update(risks)

    graph = {}
    offsets = defaultdict(dict)
    refs = defaultdict(lambda: defaultdict(list))
    time = set()
    indexed = set()
    unowned_reads = defaultdict(set)
    scoped_sumif_graph, scoped_sumif_risks = {}, {}
    scoped_sumif_unowned = defaultdict(set)
    for key in objects:
        calculation = calculations.get(key, {})
        observed = analysis.get(key, {})
        risks = local_risks[key]
        declared = {dep["id"] for dep in observed.get("dependencies", ())}
        declared.update(dep["ref"] for dep in calculation.get("inputs", ()))
        graph[key] = declared
        regions = extents.get(key, [])
        if any(_area_size(area) > 100_000 for area in regions):
            risks.add("The source extent exceeds the checked coordinate limit.")
            continue
        reads = []
        _coverage(calculation, regions, reads, risks)
        sumifs = None
        if scope is not None:
            scope[key] = []
            scope_deps = declared.copy()
            scope_notes = risks.copy()
            sumifs = set()
        for program, fill in reads:
            resolved = []
            if scope is not None:
                scope[key].append((program, fill, resolved))
            tracked = () if scope is not None else None
            for area, timing, reductions, node in _formula_reads(program, fill, names, refs[key], risks,
                                                                 tracked, sumifs):
                deps, unmapped, unowned = dependencies(area)
                if scope is not None:
                    resolved.append((area, timing, deps, reductions, node))
                declared.update(deps)
                if unmapped:
                    risks.add(_UNMAPPED_READ)
                if unowned:
                    unowned_reads[key].update(unowned)
                shift = timing[1] if timing is not None else None
                for dep in deps & objects.keys():
                    previous = offsets[key].get(dep, shift)
                    offsets[key][dep] = None if previous is None or shift is None else max(previous, shift)
        if sumifs:
            # Expanded reads belong only to the optional scope report.
            scope[key] = []
            scoped_sumif_graph[key], scoped_sumif_risks[key] = scope_deps, scope_notes
            scoped_refs = defaultdict(list)
            for program, fill in reads:
                effective_reads = []
                scope[key].append((program, fill, effective_reads))
                for area, timing, reductions, node in _formula_reads(
                        program, fill, names, scoped_refs, scope_notes, (), effective_sumif=True):
                    deps, unmapped, unowned = dependencies(area)
                    effective_reads.append((area, timing, deps, reductions, node))
                    scope_deps.update(deps)
                    if unmapped:
                        scope_notes.add(_UNMAPPED_READ)
                    if unowned:
                        scoped_sumif_unowned[key].update(unowned)
        if declared:
            evidence[key].append("Uses declared and statically resolved formula dependencies, including guards.")
        if calculation.get("index_axis") or observed.get("index_axis"):
            indexed.add(key)
            evidence[key].append("An index axis is declared for the source rows.")
        elif calculation.get("time_origin") is not None or observed.get("time_origin") is not None:
            time.add(key)
            evidence[key].append("Step 3 declares the projection time origin.")
        elif grid := _grid_candidate(regions, clocks, refs[key]):
            axis, reason = grid
            (time if axis == "T" else indexed).add(key)
            evidence[key].append(reason)

    blanks = _verified_blank_cells(design, binding, set().union(*unowned_reads.values()))
    for key, positions in unowned_reads.items():
        if positions <= blanks:
            evidence[key].append("Unowned reads are blank in the verified workbook and outside the declared inputs.")
        else:
            local_risks[key].add(_UNMAPPED_READ)
    for key, positions in scoped_sumif_unowned.items():
        if not positions <= blanks:
            scoped_sumif_risks[key].add(_UNMAPPED_READ)

    changed = True
    while changed:
        changed = False
        for key, regions in extents.items():
            if key not in graph or key in time or key in indexed or len(regions) != 1:
                continue
            left, top, right, bottom, sheet = regions[0]
            if left != right or top == bottom:
                continue
            aligned = set()
            for dep in graph[key] & (time | indexed):
                if len(extents[dep]) != 1:
                    continue
                col, start, _, end, source_sheet = extents[dep][0]
                if (sheet == source_sheet and start <= top <= bottom <= end
                        and _covers(refs[key].get((sheet, col), ()), top, bottom)):
                    aligned.add("T" if dep in time else "index")
            if aligned == {"T"}:
                time.add(key)
                evidence[key].append("Same-row formula reads align with a checked projection series.")
                changed = True
            elif aligned == {"index"}:
                indexed.add(key)
                evidence[key].append("Same-row formula reads align with a checked table index.")
                changed = True

    uncertain_shape = set()
    for key, deps in graph.items():
        if deps - values.keys():
            local_risks[key].add("The dependency graph refers to an unknown object.")
        if values.get(key, {}).get("kind") == "projection_series" and key not in time | indexed:
            uncertain_shape.add(key)
    open_reads = ({key for key in graph if scoped_sumif_risks.get(key, local_risks.get(key))}
                  if scope is not None else set())
    calculated = {key: deps & graph.keys() for key, deps in graph.items()}
    for group in _scc(sorted(calculated), calculated):
        if len(group) == 1 and group[0] not in calculated[group[0]]:
            continue
        internal = {key: calculated[key] & set(group) for key in group}
        zero = {key: {dep for dep in deps if offsets[key].get(dep) == 0} for key, deps in internal.items()}
        ordered = all(offsets[key].get(dep) is not None and offsets[key][dep] <= 0
                      for key, deps in internal.items() for dep in deps)
        ordered = ordered and all(len(part) == 1 and part[0] not in zero[part[0]]
                                  for part in _scc(group, zero))
        for key in group:
            if ordered:
                evidence[key].append("Feedback requires ordered evaluation along source rows.")
            else:
                local_risks[key].add("Feedback ordering is unresolved.")

    # Propagate path variation independently of output time shape. This also covers checked cycles.
    varying = {key: set(axis) & {"P", "S"} for key, axis in axes.items()}
    scope_risks = {k: sorted(v) for k, v in local_risks.items() if v} if scope is not None else {}
    blocked = propagate_variation(graph, varying, local_risks)

    for key, item in objects.items():
        if key in uncertain_shape:
            local_risks[key].add("Physical source rows have no verified projection-time alignment.")
        axis = "review" if key in blocked | uncertain_shape else _axes(varying[key] | ({"T"} if key in time else set()))
        item.update(axes=axis, axis_evidence=evidence[key], axis_risks=sorted(local_risks[key]),
                    reuse_candidate=reuse_candidate(axis))
    if (design.get("object_analysis") or {}).get("basis") == "observed_union":
        _observed_axes(objects, analysis, axes, values, time, indexed)
    details = None
    if scope is not None:
        scope_risks.update({key: sorted(notes) for key, notes in scoped_sumif_risks.items()})
        scope_graph = graph | scoped_sumif_graph if scoped_sumif_graph else graph
        details = build_scope_evidence(design, binding, objects, extents, scope_graph,
                                       scope, scope_risks, open_reads, time, indexed, confirmed_inputs,
                                       verified_source, check_blanks)
    return dict(Counter(axes.values())), {
        key: dict(axes=axis, axis_evidence=evidence[key], axis_risks=sorted(local_risks[key]))
        for key, axis in axes.items() if axis != "fixed"
    }, details


def previously_classified_axes(design, objects):
    analysis = (design.get("object_analysis") or {}).get("objects", {})
    profiles = (design.get("design") or {}).get("object_model", {}).get("profiles", {})
    return sum(any(axis in _PROFILE_AXES for name, axis in analysis.get(key, {}).get("variation_axes", {}).items()
                   if name in profiles or (name == "conservative" and axis in {"fixed", "T"}))
               for key in objects)
