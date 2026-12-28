"""Independent branch obligations for an exhaustive, finite set of output traces."""

from collections import defaultdict

from openpyxl.utils import get_column_letter

from excel_to_act.schemas.step3_ontology import ModelOntology
from excel_to_act.steps.step3.calculation import _parse_reference
from excel_to_act.steps.step3.operators import decision_sites


def _decisions(node, labels):
    # Site IDs are assigned in preorder. Evaluation consumes the condition first.
    label = next(labels) if node.op in ("if", "iferror", "ifna") else None
    children = [_decisions(child, labels) for child in getattr(node, "args", ())]
    if not label:
        return tuple(event for subtree in children for event in subtree)
    return (*children[0], (label, children[1:] if node.op == "if" else [(), children[1]]))


def _replay(plan, events, masks, *, cell_error=False):
    # A single IF can propagate its failed condition without emitting a historical event.
    if cell_error and not events and len(plan) == 1 and plan[0][0].endswith(":if"):
        return
    for label, choices in plan:
        op = label.rsplit(":", 1)[1]
        event = events.pop() if events else None
        if not event or event["function"].lower() != op:
            raise ValueError(f"Missing or inconsistent workbook decision at {label}. Rebuild the source trace for ambiguous historical errors.")
        arm = event["selected_argument"]
        if arm is None and op == "if" and event.get("condition_error"):
            continue
        if arm is None and op == "if" and len(choices) == 1:
            arm = 2
        if op == "if" and event.get("array_condition") is True and type(arm) is int and arm == 3:
            masks[label] |= arm
            for choice in choices:
                _replay(choice, events, masks)
            continue
        if type(arm) is not int or arm not in (1, 2):
            raise ValueError(f"Invalid branch at {label}")
        masks[label] |= arm
        if arm <= len(choices):
            _replay(choices[arm-1], events, masks)


class OutputScope:
    def __init__(self, design, contract, targets):
        from .workflow import _address_key

        model = ModelOntology.model_validate(design["ontology"])
        domain = contract["support_domain"]
        if any(out.shape or len(out.start_cells) != 1 for out in model.outputs.values()):
            raise ValueError("Output scope needs a single root per scalar output")
        self.targets = {out.selector: out.start_cells[0] for out in model.outputs.values()}
        for provenance in contract["output_provenance"].values():
            name = provenance["selector"]
            if name not in self.targets or (provenance.get("location") and
                    _address_key(provenance["location"]) != _address_key(self.targets[name])):
                raise ValueError("Contract and ontology output roots differ")
        if (domain["status"] != "exact_cases" or not self.targets or set(self.targets) != set(targets)
                or model.schema_version != "step3.ontology.v2"):
            raise ValueError("Output-scoped acceptance requires an exact-case ontology and every approved output")
        self.roots = {_address_key(loc) for loc in self.targets.values()}
        self.total = len(model.calculations)
        self.programs = {}
        for key, calc in model.calculations.items():
            for formula, labels in decision_sites(key, calc):
                ref = _parse_reference(formula.fill, "")
                if not ref or ref.min_col != ref.max_col:
                    raise ValueError(f"Unsupported calculation fill {formula.fill}")
                prefix = f"{ref.sheet.casefold()}!{get_column_letter(ref.min_col)}"
                plan = _decisions(formula.program, iter(labels)) if labels else ()
                for row in range(ref.min_row, ref.max_row + 1):
                    addr = prefix + str(row)
                    if addr in self.programs:
                        raise ValueError(f"Ambiguous calculation at {addr}")
                    self.programs[addr] = key, plan
        self.formulas = set()
        self.expected = defaultdict(int)
        self.cases = {}

    def check_case(self, trace, hits):
        from .workflow import _active_dependency_graph, _address_key

        cells = {_address_key(x["address"]): x for x in trace["cells"]}
        graph = _active_dependency_graph(trace, cells)
        queue = list(self.roots)
        seen = set()
        while queue:
            cell = queue.pop()
            if cell not in seen:
                seen.add(cell)
                queue.extend(graph[cell])
        formulas = {addr for addr in seen if cells[addr]["role"] in ("calculated_formula", "calculated_array_formula")}
        for addr in formulas - self.programs.keys():
            if cells[addr]["role"] == "calculated_array_formula" and len(graph[addr]) == 1:
                anchor = next(iter(graph[addr]))
                if anchor in self.programs and anchor in formulas:
                    self.programs[addr] = self.programs[anchor][0], ()
        if not formulas or not formulas <= self.programs.keys():
            raise ValueError("Output trace contains missing or unmapped calculations")
        events = defaultdict(list)
        for event in trace["branches"]:
            addr = _address_key(event["formula_cell"])
            if addr in seen:
                events[addr].append(event)
        masks = defaultdict(int)
        for addr in formulas:
            it = list(reversed(events.pop(addr, ())))
            value = cells[addr].get("value")
            _replay(self.programs[addr][1], it, masks,
                    cell_error=isinstance(value, dict) and bool(value.get("excel_error")))
            if it:
                raise ValueError(f"Unmapped workbook branch at {addr}")
        if events or hits != masks:
            delta = sorted(k for k in set(masks) | set(hits or {}) if masks.get(k) != (hits or {}).get(k))
            raise ValueError(f"{trace['case_id']}: source and generated branch outcomes differ at {delta[:5]}")
        self.formulas.update(formulas)
        for key, mask in masks.items():
            self.expected[key] |= mask
        self.cases[trace["case_id"]] = {"formulas": len(formulas), "sites": len(masks),
                                       "outcomes": sum(x.bit_count() for x in masks.values())}

    def summary(self, coverage):
        expected = sum(x.bit_count() for x in self.expected.values())
        if expected != coverage["covered"] or len(self.cases) != coverage["case_count"]:
            raise ValueError("Incomplete output-scope verification")
        keys = sorted({self.programs[addr][0] for addr in self.formulas})
        return dict(schema_version="step5.output_scope.v1", targets=self.targets, cases=self.cases,
                    calculation_count=len(keys), calculations=keys, ontology_calculations=self.total,
                    formula_addresses=len(self.formulas), active_sites=len(self.expected),
                    catalog_sites=coverage["sites"], required_outcomes=expected,
                    observed_outcomes=coverage["covered"], verified_fallbacks=len(coverage["exception_verified"]),
                    unobserved_outcomes=coverage["outcomes"] - coverage["covered"])


def load_scope(root, contract, targets):
    from excel_to_act.steps.conversion_workflow import hash_file, read_json

    reference = contract["design"]["artifact"]
    path = (root / reference["json"]).resolve()
    if not path.is_relative_to(root.resolve()) or hash_file(path) != reference["json_sha256"]:
        raise ValueError("The design for output-scoped acceptance changed")
    return OutputScope(read_json(path), contract, targets)


def supplemental_summary(extra, source_sha, stage4_sha):
    if (extra.get("schema_version") != "step5.supplement.v1" or extra.get("scope") != "exploratory"
            or extra.get("updates_formal_support") is not False or extra.get("source_sha256") != source_sha
            or extra.get("stage4_artifact_sha256") != stage4_sha):
        raise ValueError("Supplemental evidence is not bound to this source and model")
    rows = extra["results"]
    matched = sum(row.get("status") == "pass" for row in rows)
    if not ((extra["status"] == "not_run" and not rows)
            or (extra["status"] == "pass" and rows and matched == len(rows))):
        raise ValueError("Supplemental Excel checks failed. Inspect stage5/supplement.json before review.")
    return dict(status=extra["status"], cases=len(rows), matched=matched,
                new_branches=extra.get("new_branch_count", 0))


def scope_markdown(scope):
    extra = scope["supplement"]
    return "\n".join(["", "## Output-scoped acceptance", "",
        "Approved outputs: " + ", ".join(f"{name} ({addr})" for name, addr in scope["targets"].items()),
        f"Calculations in the finite dependency traces: {scope['calculation_count']} / {scope['ontology_calculations']}.",
        f"Distinct formula addresses: {scope['formula_addresses']}. "
        f"Executed decision sites: {scope['active_sites']} / {scope['catalog_sites']}.",
        f"Per-case source decisions reproduced by the model: {scope['observed_outcomes']} / "
        f"{scope['required_outcomes']} distinct outcomes. Separate fault tests: {scope['verified_fallbacks']}.",
        f"The remaining {scope['unobserved_outcomes']} outcomes were not observed in ordinary cases. "
        "This does not establish that they are unreachable for other inputs.",
        f"Additional workbook probes: {extra['status']}, {extra['matched']} / {extra['cases']} matched. "
        "Formula interpretation and Excel checks outside the matrix do not expand package support.", ""])
