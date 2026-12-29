"""Business objects and conservative P/S/T scheduling candidates for Stage 3."""

from __future__ import annotations

from collections import Counter, defaultdict
from functools import lru_cache
from typing import Any

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils import get_column_letter

from .input_boundary import _expand_reference, _reference_bounds
from .workflow import _scc


def _axes(axes: set[str]) -> str:
    return "".join(axis for axis in "PST" if axis in axes) or "fixed"


def _profiles(spec, variables):
    inputs = {key for key, var in variables.items() if var["role"] != "derived"}
    profiles = spec.get("profiles", {"conservative": dict.fromkeys(inputs, "PS")})
    if not isinstance(profiles, dict) or not profiles:
        raise ValueError("object_model needs at least one axis profile")
    for name, assignments in profiles.items():
        if (not isinstance(name, str) or not name.strip() or not isinstance(assignments, dict)
                or set(assignments) != inputs):
            raise ValueError(f"object_model profile {name} must classify every input exactly once")
        for key, axes in assignments.items():
            if axes not in ("fixed", "P", "S", "PS"):
                raise ValueError(f"invalid P/S input axes for {key} in {name}")
    return profiles


def _members(plan):
    result = defaultdict(list)
    for mapping in plan["source_mappings"]:
        result[mapping["variable_id"]].extend(mapping["source_members"])
    for key, var in plan["variables"].items():
        if key not in result:
            for extent in var["source_extents"]:
                result[key].extend(_expand_reference(extent["ref"]) or [])
    return result


class ObjectAnalysis:
    """Read one verified trace at a time. Never inspect calculation values."""

    def __init__(self, plan, design):
        self._targets = design["targets"]
        self.variables = plan["variables"].copy()
        self.mappings = list(plan["source_mappings"])
        self.extra_formulas = {}
        spec = design.get("object_model", {})
        if not isinstance(spec, dict) or set(spec) - {"profiles", "objects", "branch_exclusions", "exception_tests"}:
            raise ValueError("object_model accepts only profiles, objects, branch_exclusions and exception_tests")
        self.profiles = _profiles(spec, self.variables)
        mutable = {item["variable_id"] for item in (design.get("tool_interface") or {}).get("objects", [])
                   if item.get("mutability") == "mutable"}
        for name, assignments in self.profiles.items():
            for key, axes in assignments.items():
                if axes == "fixed" and (key in mutable or self.variables[key]["role"] == "external"):
                    raise ValueError(f"variable input {key} cannot be fixed in profile {name}")
        self.labels = spec.get("objects", {})
        if not isinstance(self.labels, dict) or self.labels.keys() - self.variables.keys():
            raise ValueError("object_model contains unknown object IDs")
        self.members = _members(plan)
        self.owner = {}
        self.time = {}
        self.index = {}
        self.issues = defaultdict(set)
        self.modules = {m["variable_id"]: m["module_id"] for m in plan["source_mappings"]}
        self.targets = defaultdict(set)
        self.edges = defaultdict(lambda: defaultdict(set))
        self.samples = {}
        self.active = Counter()
        self.traces = 0
        self.observed = set()
        self.formula_count = 0
        self.metadata = set()
        self.lookup = set()
        self.multi_period = set()
        for key, var in self.variables.items():
            label = self.labels.get(key, {})
            allowed = {"label", "module", "coverage", "unit", "time_origin", "index_axis",
                       "business_formula", "definition"}
            if not isinstance(label, dict) or set(label) - allowed:
                raise ValueError(f"invalid object_model annotation for {key}")
            if var["role"] != "derived" and "business_formula" in label:
                raise ValueError(f"input {key} cannot own a calculation formula")
            for field, value in label.items():
                if field != "time_origin" and (not isinstance(value, str) or not value.strip()):
                    raise ValueError(f"invalid {field} for {key}")
            if "time_origin" in label:
                origin = label["time_origin"]
                if (type(origin) is not int or origin < 1 or len(var["shape"]) != 1
                        or "index_axis" in label):
                    raise ValueError(f"invalid or conflicting time_origin for {key}")
                self.time[key] = origin
            elif "index_axis" in label and not var["shape"]:
                raise ValueError(f"index_axis requires a non-scalar object for {key}")
            elif var["kind"] == "projection_series" and "index_axis" not in label:
                self.issues[key].add("unconfirmed row axis")
            if not self.members[key]:
                self.issues[key].add("unresolved source coordinates")
            for address in self.members[key]:
                address = address.replace("$", "").casefold()
                if self.owner.setdefault(address, key) != key:
                    raise ValueError(f"ambiguous object ownership at {address}")
                if key in self.time or "index_axis" in label:
                    bounds = _reference_bounds(address)
                    if bounds is None:
                        raise ValueError(f"invalid row coordinate for {key}")
                    self.index[address] = bounds[1] - self.time.get(key, 1)
        for target in design["targets"]:
            for ref in target.get("start_cells", []):
                for cell in _expand_reference(ref) or []:
                    key = self.owner.get(cell.casefold())
                    if key:
                        self.targets[key].add(target["target_id"])
        self._resolved = lru_cache(maxsize=32768)(self._resolve)

    def _resolve(self, ref):
        cells = _expand_reference(ref)
        if cells is None:
            return ()
        return tuple(cell.casefold() for cell in cells)

    def _link(self, consumer, ref, *, static=False):
        key = self.owner.get(consumer)
        if key is None:
            return
        sources = self._resolved(ref)
        if not sources:
            self.issues[key].add("unresolved reference")
        if len(sources) > 1 and any(self.owner.get(cell) in self.time for cell in sources):
            self.multi_period.add(key)
        for cell in sources:
            dep = self.owner.get(cell)
            if dep is None:
                if static or cell not in self.metadata:
                    self.issues[key].add("unmapped source read")
                continue
            offsets = self.edges[key][dep]
            if (key in self.time and dep in self.time) or (key == dep and cell in self.index):
                shift = self.index[cell] - self.index[consumer]
                offsets.add(shift)
                self.samples.setdefault((key, dep, shift), (consumer, cell))

    def _extend_families(self, trace, case_plan):
        # A variable-size range may expose only its first row in the static candidate trace.
        # Grow a single existing object only when the checked case proves a strict superset.
        additions = {c["address"].casefold(): c for c in trace["cells"]
                     if c["role"] == "calculated_formula" and c["address"].casefold() not in self.owner}
        if not additions:
            return
        for mapping in case_plan["source_mappings"]:
            members = mapping["source_members"]
            addresses = {a.casefold() for a in members}
            new = addresses & additions.keys()
            if not new:
                continue
            owners = {self.owner[a] for a in addresses if a in self.owner}
            if len(owners) != 1:
                continue
            key, = owners
            prior = [(i, m) for i, m in enumerate(self.mappings) if m["variable_id"] == key]
            if len(prior) != 1:
                continue
            index, old = prior[0]
            var = case_plan["variables"][mapping["variable_id"]]
            if (var["role"] != "derived" or var["shape"] != [len(members)]
                    or mapping["index_mapping"]["kind"] != "row_ordinal"
                    or not {a.casefold() for a in self.members[key]} < addresses
                    or any(not old.get(k) or old[k] != mapping.get(k)
                           for k in ("source_family_id", "source_formula_fingerprint", "module_id"))):
                continue
            self.mappings[index] = {**mapping, "variable_id": key}
            self.variables[key] = {**var, "variable_id": key}
            self.members[key] = members
            for address in new:
                self.owner[address] = key
                self.extra_formulas[address] = additions[address]["formula"]
                if key in self.time or "index_axis" in self.labels.get(key, {}):
                    self.index[address] = _reference_bounds(address)[1] - self.time.get(key, 1)
            if var["kind"] == "projection_series" and key not in self.time and "index_axis" not in self.labels.get(key, {}):
                self.issues[key].add("unconfirmed row axis")

    def observe(self, trace, overrides=(), *, case_plan=None):
        if case_plan is not None:
            self._extend_families(trace, case_plan)
        for item in overrides:
            address = item["qualified_address"].casefold()
            key = self.owner.get(address)
            if key is None or any(profile.get(key) in (None, "fixed") for profile in self.profiles.values()):
                raise ValueError(f"unclassified or fixed case override at {address}")
        self.traces += 1
        active = set()
        for cell in trace["cells"]:
            address = cell["address"].casefold()
            key = self.owner.get(address)
            if cell["role"] == "calculated_formula":
                self.formula_count += 1
                if key is None or self.variables[key]["role"] != "derived":
                    raise ValueError(f"active formula outside the object map at {address}")
                self.observed.add(address)
            elif key is None and cell["role"] == "source_value":
                self.metadata.add(address)
            if key:
                active.add(key)
        self.active.update(active)
        if not trace.get("edges"):
            for key in active:
                if self.variables[key]["role"] == "derived":
                    self.issues[key].add("no traced dependencies")
        # A VLOOKUP reads its keys and selected return cell. Other columns can
        # include feedback or unrelated scenario inputs.
        selections = set()
        for item in trace.get("lookups", []):
            if item["function"] != "VLOOKUP":
                continue
            consumer = item["formula_cell"].casefold()
            table = item["table_range"]
            selections.add((consumer, table))
            left, top, right, bottom, sheet = _reference_bounds(table)
            col = left + item["return_column"] - 1
            row = item["matched_row"]
            if not left <= col <= right or (row is not None and not top <= row <= bottom):
                raise ValueError(f"invalid lookup selection at {consumer}")
            self.lookup.add(self.owner.get(consumer))
            letter = get_column_letter(left)
            last_key = row if item.get("match_mode") == "exact" and row is not None else bottom
            self._link(consumer, f"{sheet}!{letter}{top}:{letter}{last_key}")
            if row is not None:
                self._link(consumer, f"{sheet}!{get_column_letter(col)}{row}")
        for edge in trace["edges"]:
            consumer = edge["consumer"].casefold()
            ref = edge["prerequisite"]
            if edge["relationship"] == "lookup_table" and (consumer, ref) in selections:
                continue
            self._link(consumer, ref)

    def _static(self, trace):
        for cell in trace.get("cells", []):
            address = cell["address"].casefold()
            key = self.owner.get(address)
            if key is None or self.variables[key]["role"] != "derived" or not cell.get("formula"):
                continue
            self.observed.add(address)
            try:
                tokens = Tokenizer(cell["formula"]).items
            except (TokenizerError, IndexError, ValueError):
                self.issues[key].add("unparsed formula")
                continue
            for token in tokens:
                if token.type == "FUNC" and token.value.upper() in {"INDIRECT(", "OFFSET("}:
                    self.issues[key].add("unresolved dynamic reference")
                if token.subtype == "RANGE":
                    ref = token.value if "!" in token.value else f"{cell['sheet']}!{token.value}"
                    self._link(address, ref, static=True)
        for key, var in self.variables.items():
            for item in var["dependencies"]:
                dep = item["variable_id"]
                if dep in self.variables:
                    self.edges[key].setdefault(dep, set())
                else:
                    self.issues[key].add("unresolved declared dependency")

    def _groups(self):
        adjacency = {k: set(self.edges[k]) for k in self.variables}
        groups = {}
        for group in _scc(sorted(adjacency), adjacency):
            if len(group) == 1 and group[0] not in adjacency[group[0]]:
                continue
            # Removing lagged edges must leave an acyclic within-period graph.
            same = {k: set() for k in group}
            valid = True
            for key in group:
                for dep in adjacency[key].intersection(same):
                    offsets = self.edges[key][dep]
                    if not offsets or max(offsets) > 0:
                        valid = False
                    if 0 in offsets:
                        same[key].add(dep)
            if any(len(c) > 1 or c[0] in same[c[0]] for c in _scc(group, same)):
                valid = False
            for key in group:
                groups[key] = group
                if not valid:
                    self.issues[key].add("unresolved cycle or forward dependency")
        return groups

    def finish(self, static_trace):
        if not self.traces:
            self._static(static_trace)
        for key, var in self.variables.items():
            if var["role"] == "derived" and any(
                    a.replace("$", "").casefold() not in self.observed for a in self.members[key]):
                self.issues[key].add("incomplete formula coverage")
        groups = self._groups()
        # Propagate input lineage, including selectors, through coupled states.
        lineage = {k: ({k} if v["role"] != "derived" else set()) for k, v in self.variables.items()}
        blocked = {k for k, issues in self.issues.items() if issues}
        changed = True
        while changed:
            changed = False
            for key, deps in self.edges.items():
                before = len(lineage[key])
                for dep in deps:
                    lineage[key].update(lineage[dep])
                if len(lineage[key]) != before:
                    changed = True
                if key not in blocked and blocked.intersection(deps):
                    blocked.add(key)
                    changed = True
        objects = {}
        for key, var in sorted(self.variables.items()):
            label = self.labels.get(key, {})
            role = "input" if var["role"] != "derived" else "calculation"
            if key in self.targets:
                role = "result"
            deps = self.edges[key]
            if key in blocked:
                method = "review"
            elif var["role"] != "derived":
                method = "input"
            elif key in groups:
                method = "table_recurrence" if key not in self.time else (
                    "self_recurrence" if len(groups[key]) == 1 else "state_recurrence")
            elif key in self.time:
                method = "period_shift" if any(s != 0 for offsets in deps.values() for s in offsets) else "period_map"
            elif var["shape"]:
                method = "table_map"
            else:
                method = "time_reduction" if key in self.multi_period else (
                    "period_slice" if self.time.keys() & deps.keys() else "scalar")
            schedule = {}
            for name, assignments in self.profiles.items():
                axes = {"T"} if key in self.time else set()
                for dep in lineage[key]:
                    if assignments[dep] != "fixed":
                        axes.update(assignments[dep])
                schedule[name] = "review" if key in blocked else _axes(axes)
            dependencies = []
            for dep, offsets in sorted(deps.items()):
                dependencies.append({"id": dep, "offsets": sorted(offsets),
                                     "examples": [self.samples[key, dep, i] for i in sorted(offsets)]})
            objects[key] = {
                "role": role, "source_role": var["role"], "name": var.get("logical_name") or key,
                "module": label.get("module", self.modules.get(key, "inputs")),
                "coverage": label.get("coverage"), "unit": label.get("unit"),
                "kind": var["kind"], "shape": var["shape"], "axes": var["axes"],
                "time_origin": self.time.get(key), "index_axis": label.get("index_axis"),
                "sources": [e["ref"] for e in var["source_extents"]],
                "targets": sorted(self.targets[key]), "error_policy": var["error_policy"],
                "initial_condition": var["initial_condition"],
                "dependencies": dependencies, "input_lineage": sorted(lineage[key]),
                "execution": method, "variation_axes": schedule, "group": groups.get(key),
                "time_vector_candidate": method == "period_map",
                "uses_lookup": key in self.lookup, "observed_cases": self.active[key],
                "issues": sorted(self.issues[key] or ({"unresolved upstream"} if key in blocked else set())),
            }
        reusable = {}
        for name in self.profiles:
            selected = [o["variation_axes"][name] for o in objects.values()
                        if o["source_role"] == "derived" and o["execution"] != "review"]
            reusable[name] = {"across_scenarios": sum("S" not in axes for axes in selected),
                              "across_policies": sum("P" not in axes for axes in selected),
                              "classified_derived": len(selected)}
        return {
            "schema_version": "step3.object_analysis.v1",
            "basis": "observed_union" if self.traces else "static",
            "trace_count": self.traces, "observed_formula_reads": self.formula_count,
            "unique_formula_positions": len(self.observed), "metadata_positions": len(self.metadata),
            "unmapped_targets": sorted({t["target_id"] for t in self._targets} -
                                       set().union(*self.targets.values())),
            "execution_authorized": False, "objects": objects, "reuse_candidates": reusable,
            "roles": dict(Counter(v["role"] for v in objects.values())),
            "methods": dict(Counter(v["execution"] for v in objects.values())),
            "profiles": {n: dict(Counter(v["variation_axes"][n] for v in objects.values()))
                         for n in self.profiles},
        }


def object_markdown(report: dict[str, Any]) -> list[str]:
    lines = ["", "## Model objects and P/S/T dependency analysis", ""]
    if not report:
        return lines + ["No semantic variable map was submitted. Object scheduling remains unassessed."]
    lines.extend([
        f"Basis {report['basis']} across {report['trace_count']} traces. "
        f"Mapped {report['unique_formula_positions']} formula positions.",
        "P denotes policy, S scenario and T projection time. A missing P or S suggests reuse only "
        "within the declared profile and the same version, keys, conditions and calendar. "
        "T describes the output axis. A reduction can depend on many periods without retaining T.",
        "Scheduling candidates require review. Unseen branches and numerical equivalence remain unverified.",
        "A period map can run across time after its prerequisites are ready. Keep state groups and "
        "self-references ordered. A shift reads a completed series. Table rows have their own axis.",
        "", "Roles — " + ", ".join(f"{k} {v}" for k, v in sorted(report["roles"].items())),
        "", "Methods — " + ", ".join(f"{k} {v}" for k, v in sorted(report["methods"].items())), "",
        "Reuse counts include derived results and exclude inputs and unresolved objects.", "",
        "| Profile | Across scenarios | Across policies | Classified derived | All object axes |",
        "| --- | ---: | ---: | ---: | --- |",
    ])
    for name, counts in report["profiles"].items():
        reuse = report["reuse_candidates"][name]
        axes = ", ".join(f"{k} {v}" for k, v in sorted(counts.items()))
        lines.append(f"| {name} | {reuse['across_scenarios']} | {reuse['across_policies']} | "
                     f"{reuse['classified_derived']} | {axes} |")
    if report["unmapped_targets"]:
        lines.append(f"- Unmapped targets requiring review — {report['unmapped_targets']}")
    lines.extend(["", "| Object | Role | Module | Method | P/S/T by profile | Issues |",
                  "| --- | --- | --- | --- | --- | --- |"])
    for key, row in report["objects"].items():
        axes = ", ".join(f"{k}={v}" for k, v in row["variation_axes"].items())
        fields = (key, row["role"], row["module"], row["execution"], axes, ", ".join(row["issues"]))
        lines.append("| " + " | ".join(f.replace("|", r"\|").replace("\n", " ") for f in fields) + " |")
    return lines
