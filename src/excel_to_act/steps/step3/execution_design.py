"""Validate a proposed object schedule against the saved design's dependency evidence."""

from collections import Counter, defaultdict
import json
from pathlib import Path

from excel_to_act.schemas.step3_ontology import Calculation, ModelOntology
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.calculation import _program_nodes
from excel_to_act.steps.step3.calculation import CalculationBlocked, _parse_reference
from excel_to_act.steps.step3.operators import lower_program
from excel_to_act.steps.step3.workflow import _scc
from excel_to_act.steps.step4.modular_compiler import (
    _address_key, _build_execution_schedule, _reference_nodes, _schedule_cluster, _topological_order,
    bind_ontology, build_source_cell_index,
)


_UNPROVEN_READS = {"name", "unsupported", "range", "offset", "indirect", "lookup", "match", "index"}


def _ordered(dependencies, label):
    nodes = sorted(dependencies)
    try:
        return _topological_order(nodes, dependencies, {}, error_message=label)
    except CalculationBlocked as exc:
        cycles = [group for group in _scc(nodes, dependencies)
                  if len(group) > 1 or group[0] in dependencies[group[0]]]
        raise ValueError(f"{label}: " + "; ".join(", ".join(group) for group in cycles)) from exc


def execution_context(report):
    ontology = report.get("ontology") or {}
    if ontology.get("schema_version") != "step3.ontology.v2" or not ontology["calculations"]:
        raise ValueError("The execution plan needs a saved v2 ontology with calculations.")
    objects = {}
    for key, item in ontology["calculations"].items():
        objects[key] = {"name": item["output"]["name"], "method": item["execution"],
                        "prerequisites": [dict(dep) for dep in item["inputs"]], "review": item["review"]}

    design = report["design"]
    base = report["analysis"]["artifacts"]["semantic_plan"]
    cases = (design.get("tool_interface") or {}).get("support_domain", {}).get("cases", [])
    declarations = []
    named_offsets = defaultdict(set)
    row_offsets = defaultdict(set)
    schedule_issues = []
    uncertain = set()
    adjacency = {key: {dep["ref"] for dep in row["prerequisites"] if dep["ref"] in objects}
                 for key, row in objects.items()}
    coupled = [group for group in _scc(sorted(objects), adjacency) if len(group) > 1 and any(
        dep["ref"] in group and not dep["offsets"] for key in group for dep in objects[key]["prerequisites"]
    )]
    seen = set()
    for reference in [base, *(case["plan"] for case in cases)]:
        path = Path(reference["path"])
        if path in seen:
            continue
        seen.add(path)
        content = path.read_bytes()
        if workflow.hash_bytes(content) != reference["sha256"]:
            raise ValueError("The execution plan's semantic source changed. Refresh the design.")
        plan = json.loads(content)
        groups = defaultdict(set)
        for key, variable in plan["variables"].items():
            if key not in objects:
                continue
            for segment in variable.get("equation_segments", []):
                if segment["execution"] == "ascending_recurrence":
                    spec = (segment["recurrence_group"], segment["index_axis"], segment["index_start"],
                            segment["index_stop_exclusive"], segment["snapshot_before_update"])
                    groups[spec].add(key)
        for (name, axis, start, stop, snapshot), members in sorted(groups.items()):
            declaration = {"group": name, "objects": sorted(members), "axis": axis,
                           "start": start, "stop_exclusive": stop, "snapshot_before_update": snapshot}
            if declaration not in declarations:
                declarations.append(declaration)
        _named_recurrence_offsets(plan, groups, ontology["calculations"], named_offsets, uncertain)
        if coupled:
            _row_recurrence_offsets(plan, path.parent, reference["sha256"], ontology, coupled,
                                    row_offsets, schedule_issues)
    for key, row in objects.items():
        for dep in row["prerequisites"]:
            pair = (key, dep["ref"])
            if pair in named_offsets:
                dep["offsets"] = sorted(set(dep["offsets"]) | named_offsets[pair])
                if 0 in named_offsets[pair]:
                    dep["snapshot_same_row"] = True
            if pair in row_offsets:
                dep["offsets"] = sorted(set(dep["offsets"]) | row_offsets[pair])
            if pair in uncertain:
                dep["offsets_complete"] = False
    return {"objects": objects, "inputs": sorted(ontology["inputs"]), "outputs": {
                key: output["refs"] for key, output in ontology["outputs"].items()},
            "dependency_basis": ontology["dependency_basis"], "review": ontology["review"],
            "declared_recurrences": declarations, "schedule_issues": schedule_issues}


def _named_recurrence_offsets(plan, groups, calculations, offsets, uncertain):
    """Resolve direct named-axis reads through the compiler's checked coordinate map."""
    recurrence = defaultdict(dict)
    for (_, axis, start, stop, snapshot), members in groups.items():
        if not snapshot:
            continue
        for key in members:
            peers = {dep["ref"] for dep in calculations[key]["inputs"]
                     if dep["ref"] in members and (not dep["offsets"] or 0 in dep["offsets"])}
            if peers:
                recurrence[key].setdefault((axis, start, stop), set()).update(peers)
    if not recurrence:
        return
    source_index = build_source_cell_index(plan)

    def logical_index(coordinate, key, axis):
        indices = {index for cell in source_index.get(coordinate, ()) if cell.variable_id == key
                   for name, index in zip(cell.axes, cell.indices, strict=True) if name == axis}
        return next(iter(indices)) if len(indices) == 1 else None

    for key, regions in recurrence.items():
        formulas = Calculation.model_validate(calculations[key]).formulas
        for formula in formulas:
            fill = _parse_reference(formula.fill, "")
            if not fill or not fill.sheet or fill.min_col != fill.max_col:
                raise ValueError(f"{key} has an invalid recurrence formula fill: {formula.fill}")
            unknown = any(node["op"] in _UNPROVEN_READS for node in _program_nodes(formula.program.model_dump()))
            for row in range(fill.min_row, fill.max_row + 1):
                consumer = (fill.sheet.casefold(), row, fill.min_col)
                for (axis, start, stop), peers in regions.items():
                    current = logical_index(consumer, key, axis)
                    if current is None or not start <= current < stop:
                        continue
                    if unknown:
                        uncertain.update((key, peer) for peer in peers)
                    try:
                        references = _reference_nodes(lower_program(formula.program, row))
                    except CalculationBlocked:
                        uncertain.update((key, peer) for peer in peers)
                        continue
                    for ref, worksheet in references:
                        if worksheet or not ref.single:
                            uncertain.update((key, peer) for peer in peers)
                            continue
                        coordinate = (ref.sheet.casefold(), ref.min_row, ref.min_col)
                        for peer in peers:
                            previous = logical_index(coordinate, peer, axis)
                            if previous is not None:
                                offsets[key, peer].add(previous - current)


def _row_recurrence_offsets(plan, directory, digest, ontology, groups, offsets, issues):
    """Use the same logical or physical row clusters as the compiler for ordinary loops."""
    vectorized = {key for key, var in plan["variables"].items()
                  if any(segment["execution"] == "vectorized" and segment.get("index_axis")
                         for segment in var.get("equation_segments", []))}
    peers = {key: set(group) - {key} for group in groups if set(group) <= vectorized for key in group}
    if not peers:
        return
    evidence = plan.get("evidence", {})
    reference = evidence.get("active_trace") or evidence.get("source_candidate_trace")
    if reference:
        content = (directory / reference["path"]).read_bytes()
        if workflow.hash_bytes(content) != reference["sha256"]:
            raise ValueError("The execution plan's dependency trace changed. Refresh the design.")
        trace = json.loads(content)
    else:
        # Older checked plans can bind direct cell reads from complete ontology programs.
        trace = _direct_schedule_trace(plan, digest, ontology, peers)
        if trace is None:
            return
    try:
        schedule = _build_execution_schedule(plan, trace, build_source_cell_index(plan))
    except CalculationBlocked as exc:
        issues.append(f"{', '.join(sorted(peers))}: {exc}")
        return
    clusters = schedule.get("physical_row_clusters", {})
    contexts = schedule["family_contexts"]
    arrays = {instance["anchor_source_family_id"] for group in plan.get("array_mappings", [])
              for instance in group.get("instances", [])}
    members = {_address_key(cell): m["source_family_id"] for m in plan["source_mappings"]
               for cell in m["source_members"]}
    seen = [(consumer, prerequisite, 0) for consumer, prerequisites in schedule["same_index_dependencies"].items()
            for prerequisite in prerequisites]
    seen.extend((edge["family_id"], members.get(edge["prerequisite"]), -edge["lag"])
                for edge in schedule["lagged_edges"])
    for consumer, prerequisite, offset in seen:
        if prerequisite not in contexts:
            continue
        source, dependency = contexts[consumer], contexts[prerequisite]
        left, right = source["variable_id"], dependency["variable_id"]
        if (right in peers.get(left, ()) and source["execution"] == dependency["execution"] == "vectorized"
                and _schedule_cluster(consumer, source, arrays, clusters)
                == _schedule_cluster(prerequisite, dependency, arrays, clusters)):
            offsets[left, right].add(offset)


def _direct_schedule_trace(plan, digest, ontology, peers):
    for key in peers:
        if any(node["op"] in _UNPROVEN_READS for formula in ontology["calculations"][key]["formulas"]
               for node in _program_nodes(formula["program"])):
            return None
    try:
        programs = bind_ontology(ModelOntology.model_validate(ontology), plan, digest)
    except CalculationBlocked:
        return None
    edges = []
    for mapping in plan["source_mappings"]:
        if mapping["variable_id"] in peers:
            for source in mapping["source_members"]:
                for ref, worksheet in _reference_nodes(programs[_address_key(source)]):
                    if not ref.single or worksheet:
                        return None
                    edges.append({"consumer": source, "prerequisite": ref.address, "relationship": "cell_reference"})
    return {"edges": edges}


def _constraints(context):
    if context.get("schedule_issues"):
        raise ValueError("; ".join(context["schedule_issues"]))
    objects = context["objects"]
    for consumer, row in objects.items():
        for dep in row["prerequisites"]:
            if dep.get("snapshot_same_row"):
                raise ValueError(f"{consumer} requires {dep['ref']} in the same row inside an atomic snapshot "
                                 f"recurrence (observed row offsets {dep['offsets']}).")
    edges = [(key, dep["ref"], dep["offsets"], dep.get("offsets_complete", True)) for key, row in objects.items()
             for dep in row["prerequisites"] if dep["ref"] in objects]
    adjacency = {key: set() for key in objects}
    for consumer, prerequisite, *_ in edges:
        adjacency[consumer].add(prerequisite)
    for group in context["declared_recurrences"]:
        first, *rest = group["objects"]
        for key in rest:
            adjacency[first].add(key)
            adjacency[key].add(first)
    declared = {key for group in context["declared_recurrences"] for key in group["objects"]}
    groups = _scc(sorted(objects), adjacency)
    recurrence = [group for group in groups
                  if len(group) > 1 or group[0] in adjacency[group[0]] or group[0] in declared]
    owner = {key: group[0] for group in groups for key in group}
    entry_dependencies = {group[0]: set() for group in groups}
    row_dependencies = {key: set() for key in objects}
    for consumer, prerequisite, offsets, complete in edges:
        if owner[consumer] != owner[prerequisite]:
            entry_dependencies[owner[consumer]].add(owner[prerequisite])
        else:
            if not complete or not offsets or max(offsets) > 0:
                raise ValueError(f"{consumer} requires {prerequisite} within a recurrence with "
                                 f"unknown or forward row offsets {offsets}.")
            if 0 in offsets:
                row_dependencies[consumer].add(prerequisite)
    entries = _ordered(entry_dependencies, "Cyclic recurrence dependencies")
    row_order = _ordered(row_dependencies, "Same-row recurrence cycle")
    by_entry = defaultdict(list)
    for key in row_order:
        by_entry[owner[key]].append(key)
    valid_order = [key for entry in entries for key in by_entry[entry]]
    return edges, recurrence, owner, valid_order


def execution_settings(context):
    _, _, _, order = _constraints(context)
    return {"order": order, "partitions": [{"id": "main", "device": "cpu", "objects": order}]}


def validate_execution_plan(context, settings):
    expected = context["objects"]
    if not isinstance(settings, dict) or settings.keys() != {"order", "partitions"}:
        raise ValueError("Provide an execution order and partitions.")

    def check_objects(ids, label):
        if not isinstance(ids, list) or not all(isinstance(key, str) for key in ids):
            raise ValueError(f"{label} must list calculation object IDs.")
        counts = Counter(ids)
        problems = []
        if expected.keys() - counts.keys():
            problems.append(f"missing {', '.join(sorted(expected.keys() - counts.keys()))}")
        if counts.keys() - expected.keys():
            problems.append(f"unknown {', '.join(sorted(counts.keys() - expected.keys()))}")
        if any(count > 1 for count in counts.values()):
            problems.append("repeated " + ", ".join(sorted(key for key in counts if counts[key] > 1)))
        if problems:
            raise ValueError(f"{label}: " + "; ".join(problems))

    order, partitions = settings["order"], settings["partitions"]
    check_objects(order, "Execution order")
    membership = {}
    for_partition = []
    if not isinstance(partitions, list) or not partitions:
        raise ValueError("Add at least one partition.")
    dependencies = {}
    for part in partitions:
        if not isinstance(part, dict) or part.keys() != {"id", "device", "objects"}:
            raise ValueError("Each partition needs an ID, CPU/GPU intent and calculation objects.")
        name, device, members = part["id"], part["device"], part["objects"]
        if not isinstance(name, str) or not name.strip() or name != name.strip() or name in dependencies:
            raise ValueError(f"Partition ID must be nonempty and unique: {name!r}.")
        if device not in ("cpu", "gpu"):
            raise ValueError(f"Partition {name} must use CPU or GPU intent.")
        if not isinstance(members, list) or not members or not all(isinstance(key, str) for key in members):
            raise ValueError(f"Partition {name} must list at least one calculation object ID.")
        dependencies[name] = set()
        for_partition.extend(members)
        membership.update(dict.fromkeys(members, name))
    check_objects(for_partition, "Partition membership")

    edges, recurrence, owner, _ = _constraints(context)
    rank = {key: index for index, key in enumerate(order)}
    recurrence_order = []
    for group in recurrence:
        ordered = sorted(group, key=rank.__getitem__)
        if len({membership[key] for key in group}) > 1:
            raise ValueError("An ordered recurrence must stay in one partition: " + ", ".join(ordered))
        if rank[ordered[-1]] - rank[ordered[0]] + 1 != len(ordered):
            raise ValueError("An ordered recurrence must stay together in the execution order: " + ", ".join(ordered))
        recurrence_order.append({"objects": ordered, "partition": membership[ordered[0]], "row_order": "ascending"})
    cross_partition = []
    for consumer, prerequisite, offsets, _ in edges:
        if (owner[consumer] != owner[prerequisite] or 0 in offsets) and rank[prerequisite] >= rank[consumer]:
            raise ValueError(f"{consumer} must follow {prerequisite} (prerequisite row offsets {offsets}).")
        before, after = membership[prerequisite], membership[consumer]
        if before != after:
            dependencies[after].add(before)
            cross_partition.append({"prerequisite": prerequisite, "consumer": consumer, "offsets": offsets,
                                    "from_partition": before, "to_partition": after})
    try:
        partition_order = _ordered(dependencies, "Partition dependencies contain a cycle")
    except ValueError as exc:
        links = ", ".join(f"{edge['prerequisite']} → {edge['consumer']}" for edge in cross_partition)
        raise ValueError(f"{exc}. Cross-partition object dependencies: {links}") from exc
    waves = {}
    for part in partition_order:
        waves[part] = 1 + max((waves[key] for key in dependencies[part]), default=0)
    boundaries = [{**part, "objects": sorted(part["objects"], key=rank.__getitem__),
                   "prerequisite_partitions": sorted(dependencies[part["id"]]), "wave": waves[part["id"]]}
                  for part in partitions]
    return {"schema_version": "step3.execution_plan.v1", "backend_status": "planning_only",
            **context, "order": order, "partitions": boundaries, "recurrences": recurrence_order,
            "cross_partition_dependencies": cross_partition}


def execution_markdown(plan):
    lines = ["## Execution plan / 执行计划", "",
             "Dependency basis: " + plan["dependency_basis"] + ". CPU/GPU selections record planning intent.", "",
             "Order: " + " → ".join(f"`{key}`" for key in plan["order"]), ""]
    for part in plan["partitions"]:
        dependencies = ", ".join(part["prerequisite_partitions"]) or "—"
        lines.append(f"- **{part['id']}** · {part['device'].upper()} · wave {part['wave']} · "
                     f"prerequisite partitions: {dependencies} · {', '.join(part['objects'])}")
    for recurrence in plan["recurrences"]:
        lines.append(f"- Ascending row recurrence in {recurrence['partition']}: "
                     + " → ".join(recurrence["objects"]))
    for declaration in plan["declared_recurrences"]:
        lines.append(f"- Compiler recurrence {declaration['group']} · {declaration['axis']} "
                     f"[{declaration['start']}, {declaration['stop_exclusive']}) · "
                     f"snapshot before update: {declaration['snapshot_before_update']} · "
                     + ", ".join(declaration["objects"]))
    membership = {key: part["id"] for part in plan["partitions"] for key in part["objects"]}
    for consumer in plan["order"]:
        for dep in plan["objects"][consumer]["prerequisites"]:
            prerequisite = dep["ref"]
            offsets = ", ".join(map(str, dep["offsets"]))
            if not offsets or dep.get("offsets_complete") is False:
                offsets = f"{offsets}, unknown" if offsets else "unknown"
            crossing = " · cross-partition" if prerequisite in membership and (
                membership[prerequisite] != membership[consumer]) else ""
            lines.append(f"- {prerequisite} → {consumer} · row offsets {offsets}{crossing}")
    return lines + [""]
