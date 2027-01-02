"""Read-only advice for the existing approved Python batch trial."""

from collections import defaultdict
import json
from os import process_cpu_count
from pathlib import Path
import re
import sys

from excel_to_act.references import a1_reference

from . import calculation_batch, calculation_plan, conversion_workflow as workflow
from .step4.execution_plan import constraint_digest
from .step4.resource_budget import memory_budget, memory_snapshot
from .step4.selection import Candidate, SelectionRequest, select_execution
from .step5 import workflow as validation
from .step5.variations import _values


SCHEMA = "step5.recommend_execution.v1"
_MAX_BYTES = 2**64 - 1
_SHA256 = r"^[a-f0-9]{64}$"
REQUEST_EXPLAIN_EXAMPLE = {
    "request_set": "approved",
    "purpose": "explain",
    "detail": "full",
    "engine": "auto",
    "memory_bytes": None,
}
REQUEST_TRIAL_EXAMPLE = {
    "request_set": "approved",
    "purpose": "trial",
    "detail": "full",
    "engine": "python",
    "workers": 2,
    "memory_bytes": 1073741824,
}
EXECUTION_REQUEST_SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "properties": {
        "schema_version": {"const": SCHEMA, "default": SCHEMA},
        "request_set": {
            "anyOf": [{"const": "approved"}, {"type": "string", "pattern": _SHA256}],
            "default": "approved",
            "description": "The complete current approved matrix or its digest.",
        },
        "purpose": {
            "type": "string",
            "enum": ["explain", "trial", "research"],
            "default": "explain",
            "description": "Explain options or prepare an existing, separately confirmed trial. Research uses a separate entry point.",
        },
        "detail": {"type": "string", "enum": ["full", "summary"], "default": "full"},
        "engine": {
            "type": "string",
            "enum": ["auto", "python", "gpu", "formualizer"],
            "default": "auto",
            "description": "Use gpu only when the user requires it. Formualizer is the explicit comparison.",
        },
        "workers": {
            "type": "integer",
            "minimum": 1,
            "maximum": _MAX_BYTES,
            "default": 1,
            "description": "Formal Python trial worker count, from 1 to 4.",
        },
        "memory_bytes": {
            "type": ["integer", "null"],
            "minimum": 0,
            "maximum": _MAX_BYTES,
            "default": None,
            "description": "User ceiling in bytes. Use null or omit for automatic.",
        },
        "changes": {
            "type": "array",
            "maxItems": 128,
            "uniqueItems": True,
            "default": [],
            "items": {"type": "string", "minLength": 1, "maxLength": 128},
            "description": "Registered input names or qualified cells for one existing approved combination.",
        },
        "manifest": {
            "anyOf": [{"type": "string", "pattern": _SHA256}, {"type": "null"}],
            "default": None,
            "description": "Optional exact manifest from workflow_status.",
        },
    },
    "if": {"required": ["purpose"], "properties": {"purpose": {"const": "research"}}},
    "else": {"properties": {"workers": {"maximum": 4}}},
    "examples": [REQUEST_EXPLAIN_EXAMPLE, REQUEST_TRIAL_EXAMPLE],
}
PYTHON = "python.cpu.full"
REASONS = {
    "invalid_request": (
        "Use the registered request fields and values.",
        "请使用已登记的请求字段和值。",
    ),
    "stale": (
        "Refresh the workflow, plan and approved model before asking again.",
        "请更新工作流、计划和已批准模型后再查询。",
    ),
    "permission_denied": (
        "Current project or model authorization is required.",
        "需要当前项目或模型的授权。",
    ),
    "no_evidence": (
        "Current evidence does not establish an approved execution option.",
        "当前证据不足以确认可执行方案。",
    ),
    "request_set_mismatch": (
        "The reference does not match the complete approved matrix.",
        "引用与完整的已批准矩阵不符。",
    ),
    "unapproved_combination": (
        "Return to Step 3 to approve the new input combination.",
        "请返回第 3 步审批新的输入组合。",
    ),
    "budget": (
        "The current resource budget cannot admit this trial.",
        "当前资源预算不足以开展本次试算。",
    ),
    "no_device": (
        "This workflow has no eligible verified GPU route or device.",
        "此工作流没有已验证可用的 GPU 路径或设备。",
    ),
    "explicit_comparison": (
        "Use the existing explicit Formualizer comparison action.",
        "请使用现有的显式 Formualizer 对照操作。",
    ),
    "detail_unavailable": (
        "The comparison does not provide full cell evidence.",
        "此对照无法提供完整单元格证据。",
    ),
    "run_failed": (
        "The guarded trial failed and no new result was saved.",
        "受限试算失败，未保存新结果。",
    ),
    "research_only": (
        "Use the separately authorized research entry point and its verified package.",
        "请使用单独授权的研究入口及其已验证包。",
    ),
    "offline": (
        "Open the live project to check current evidence and resources.",
        "请打开在线项目核对当前证据和资源。",
    ),
    "estimated": (
        "The approved Python trial preserves full cell evidence. The guarded run can still fail.",
        "已批准的 Python 试算保留完整单元格证据。受限运行仍可能失败。",
    ),
}


def unavailable(code, **fields):
    en, zh = REASONS[code]
    return {
        "schema_version": SCHEMA,
        "status": "blocked",
        "reason_code": code,
        "reason": en,
        "reason_zh": zh,
        "request": None,
        "binding": None,
        "evidence_time": None,
        "request_count": None,
        "reuse": None,
        "resource": None,
        "decision": None,
        "action": None,
        "options": [],
        "limits": {
            "scope": "engineering_trial",
            "evidence": "full_cells_in_original_order",
            "acceptance": "separate_excel_reconciliation",
            "resources": "live_revalidation_required",
        },
        "unverified": ["runtime_peak", "speedup", "excel_reconciliation"],
        **fields,
    }


def _digest(value):
    return isinstance(value, str) and re.fullmatch(_SHA256, value) is not None


def _change_key(value):
    if not isinstance(value, str) or not 1 <= len(value) <= 128 or not value.isprintable():
        return None
    if not value.strip() or value.startswith("=") or any(char in value for char in "\\/*?[]"):
        return None
    if "!" not in value:
        return value
    parsed = a1_reference(value, "")
    if parsed and parsed[0].sheet and parsed[0].single:
        return parsed[0].address.casefold()
    return None


def _request(value):
    properties = EXECUTION_REQUEST_SCHEMA["properties"]
    request = {name: field["default"] for name, field in properties.items()}
    if not isinstance(value, dict) or value.keys() - request.keys():
        raise ValueError("unexpected request fields")
    request.update(value)
    limit, workers, changes = request["memory_bytes"], request["workers"], request["changes"]
    if (
        request["schema_version"] != SCHEMA
        or (request["request_set"] != "approved" and not _digest(request["request_set"]))
        or request["purpose"] not in properties["purpose"]["enum"]
        or request["detail"] not in properties["detail"]["enum"]
        or request["engine"] not in properties["engine"]["enum"]
        or (request["manifest"] is not None and not _digest(request["manifest"]))
        or type(workers) is not int
        or not 1 <= workers <= _MAX_BYTES
        or (
            request["purpose"] != "research"
            and workers > EXECUTION_REQUEST_SCHEMA["else"]["properties"]["workers"]["maximum"]
        )
        or (limit is not None and (type(limit) is not int or not 0 <= limit <= _MAX_BYTES))
        or not isinstance(changes, list)
        or len(changes) > properties["changes"]["maxItems"]
        or any(_change_key(name) is None for name in changes)
        or len({_change_key(name) for name in changes}) != len(changes)
    ):
        raise ValueError("invalid request field")
    return {**request, "changes": sorted(changes)}


def _reuse_basis(root, revision, order, plan, requests, contract, changes):
    reuse = {
        "grouping": order["suggestion"],
        "candidate_counts": order["evidence"]["candidate_counts"],
        "changed_axes": {},
        "held_axes": [],
        "held_inputs": [],
        "status": "plan_only",
    }
    if not changes:
        return reuse, True
    values = [(_values(case["inputs"]), _values(case["external_data"])) for case in requests]
    base_inputs, base_vectors = values[0]
    matrix_keys = base_inputs.keys() | base_vectors.keys()
    design_path = root / revision["artifact"]["json"]
    saved = design_path.read_bytes()
    if workflow.hash_bytes(saved) != revision["artifact"]["json_sha256"]:
        raise ValueError("changed design")
    design = json.loads(saved)
    inputs = (design.get("ontology") or {}).get("inputs", {})
    by_boundary = {
        item["boundary_id"]: key for key, item in inputs.items() if item.get("boundary_id")
    }
    interface = (design.get("design") or {}).get("tool_interface") or {}
    logical_names = {
        item["variable_id"]: item.get("logical_name") for item in interface.get("objects", [])
    }
    raw = contract.get("mutable", {})
    variables = {name: raw.get(name, {}).get("variable_id", name) for name in matrix_keys}
    aliases = defaultdict(set)
    for name, variable in variables.items():
        ontology_key = by_boundary.get(variable)
        ontology_name = inputs.get(ontology_key, {}).get("value", {}).get("name")
        for alias in (name, variable, ontology_key, logical_names.get(variable), ontology_name):
            if (key := _change_key(alias)) is not None:
                aliases[key].add(name)
    requested = set()
    for change in changes:
        matched = aliases.get(_change_key(change), ())
        if len(matched) != 1:
            return reuse, False
        requested.update(matched)
    if len(requested) != len(changes):
        return reuse, False

    matching = []
    for inputs, vectors in values:
        changed = {name for name in inputs if inputs[name] != base_inputs.get(name)}
        vector_changes = {name for name in vectors if vectors[name] != base_vectors.get(name)}
        affected = changed | vector_changes
        drivers = (
            affected
            if contract.get("external_source_mode") == "rate_file"
            else changed or vector_changes
        )
        if drivers == requested:
            matching.append(affected)
    if not matching:
        return reuse, False
    affected = set().union(*matching)
    reuse["held_inputs"] = sorted(matrix_keys - affected)

    for name in sorted(affected):
        key = by_boundary.get(variables[name], name)
        axis = plan["input_axes"].get(key, {})
        value = axis.get("axes")
        reuse["changed_axes"][name] = (
            value
            if value in ("P", "S", "T", "PS", "PT", "ST", "PST")
            and axis.get("axis_evidence")
            and not axis.get("axis_risks")
            else None
        )
    axes = list(reuse["changed_axes"].values())
    if all(axes):
        reuse["held_axes"] = [
            axis for axis in ("P", "S") if all(axis not in value for value in axes)
        ]
    reuse["status"] = "confirmed_axes" if all(axes) else "input_axes_unverified"
    return reuse, True


def _resources(request, serialized, snapshot):
    workers = request["workers"]
    cpus = process_cpu_count()
    # Spawn uses at most one coordinating interpreter, one resource tracker and the selected workers.
    processes = workers + 2 if workers > 1 else 1
    scope = {
        "win32": "trial_tree_private_commit",
        "linux": "sum_of_trial_process_address_space",
    }.get(sys.platform)
    # Reserve the observed coordinator-sized interpreter and serialized inputs for each process.
    minimum = ((snapshot["accounted_bytes"] or 0) + serialized) * processes
    env = memory_budget(snapshot, minimum_bytes=minimum)
    effective = memory_budget(snapshot, memory_bytes=request["memory_bytes"], minimum_bytes=minimum)
    return {
        "requested_memory_bytes": request["memory_bytes"],
        "memory_source": "automatic" if request["memory_bytes"] is None else "explicit",
        "unit": "bytes",
        "available_cpus": cpus,
        "processes_at_most": processes,
        "guard_scope": scope,
        "environment": env,
        "effective": effective,
        "serialized_input_bytes": serialized,
        "launch_bytes": effective["additional_bytes"],
        "estimated_peak_bytes": None,
    }


def _authorize(authorize, stamp):
    if authorize:
        try:
            authorize(stamp)
        except PermissionError:
            return "permission_denied"
        except ValueError:
            return "stale"
    return None


def _checked_execution(root, value, authorize=None):
    """Return public advice and, locally only, the exact material for an authorized execution."""
    try:
        request = _request(value)
    except ValueError:
        return unavailable("invalid_request"), None
    root = root.expanduser().resolve()
    manifest_path = root / workflow.MANIFEST_NAME
    fields = {"request": request}

    def blocked(code):
        return unavailable(code, **fields), None

    try:
        stamp = workflow.hash_file(manifest_path)
    except OSError:
        return blocked("no_evidence")
    if code := _authorize(authorize, stamp):
        return blocked(code)
    if request["manifest"] not in (None, stamp):
        return blocked("stale")
    if request["purpose"] == "research":
        return blocked("research_only")
    try:
        root, manifest = workflow.load_workflow(root)
        if workflow.workflow_origin(manifest) != "native":
            return blocked("permission_denied")
        payloads = {"json": b""}
        state = calculation_plan.plan_status(root, manifest, "unverified", payloads=payloads)
        if state["status"] != "pass":
            return blocked("stale" if state["status"] == "stale" else "no_evidence")
        pointer = manifest["calculation_plan"]
        plan = json.loads(payloads["json"])
        order = calculation_plan.batch_order_from_plan(state, pointer, plan)
        if not order["available"]:
            return blocked("stale" if order["reason_code"] == "stale" else "no_evidence")
        if workflow.current_revision(manifest, 4) is None:
            return blocked("no_evidence")
        try:
            checked_manifest, revision, report, bundle = validation._stage4(root)
        except (OSError, ValueError, TypeError, KeyError):
            model_state = workflow.stage_status(root, manifest, 4)["status"]
            return blocked(
                "permission_denied"
                if model_state in ("awaiting_confirmation", "rejected")
                else "stale"
            )
        if checked_manifest != manifest or report.get("calculation_plan") != pointer:
            return blocked("stale")
        try:
            contract = validation._exact_case_contract(bundle)
        except ValueError:
            return blocked("no_evidence")
        cases = contract["support_domain"]["cases"]
        if len(cases) < 2:
            return blocked("no_evidence")
        requests = calculation_batch._requests(bundle, contract=contract)
        request_bytes = workflow.json_bytes(requests)
        request_digest = workflow.hash_bytes(request_bytes)
        generation = revision["artifact"]["json_sha256"]
        binding = {
            "manifest": stamp,
            "source": manifest["source"]["workbook_sha256"],
            "design": pointer["binding"]["design_sha256"],
            "plan": pointer["artifact"]["json_sha256"],
            "package": constraint_digest(report["bundle"]["files"]),
            "generation": generation,
            "request_set": request_digest,
        }
        evidence_time = max(
            (
                item["recorded_at"]
                for item in revision["decisions"]
                if item.get("decision") == "approve" and item.get("recorded_at")
            ),
            default=None,
        )
        fields.update(binding=binding, request_count=len(requests), evidence_time=evidence_time)
        if request["request_set"] not in ("approved", request_digest):
            return blocked("request_set_mismatch")
        reuse, known = _reuse_basis(
            root,
            workflow.current_revision(manifest, 3),
            order,
            plan,
            requests,
            contract,
            request["changes"],
        )
        fields["reuse"] = reuse
        if workflow.hash_file(manifest_path) != stamp:
            return unavailable("stale", request=request), None
        if code := _authorize(authorize, stamp):
            return unavailable(code, request=request), None
        if not known:
            return blocked("unapproved_combination")
        fields["options"] = [
            {"id": PYTHON, "detail": "full", "scope": "formal_trial"},
            {
                "id": "formualizer",
                "detail": "summary",
                "scope": "explicit_comparison",
                "reason_code": "detail_unavailable"
                if request["detail"] == "full"
                else "explicit_comparison",
            },
            {
                "id": "research_cuda",
                "detail": "finite_numeric",
                "scope": "research",
                "reason_code": "detail_unavailable"
                if request["detail"] == "full"
                else "research_only",
            },
        ]
        if request["engine"] == "formualizer":
            return blocked(fields["options"][1]["reason_code"])

        serialized = len(request_bytes) + (bundle / "input_layout.json").stat().st_size
        resources = _resources(request, serialized, memory_snapshot())
        fields["resource"] = resources
        effective = resources["effective"]
        mode = {"auto": "auto", "python": "cpu", "gpu": "require-device"}[request["engine"]]
        can_guard = resources["guard_scope"] is not None and resources["available_cpus"] is not None
        resource = effective if can_guard else None
        if can_guard and request["workers"] > resources["available_cpus"]:
            resource = {**effective, "reason": "cpu_budget"}
        candidate = Candidate(
            PYTHON,
            binding["package"],
            "cpu",
            "full",
            "original",
            {"workers": request["workers"]},
            generation,
            resource,
        )
        task = SelectionRequest(
            request_digest,
            binding,
            "approved_exact_cases",
            {"detail": "full", "order": "original"},
            "typical_session",
            1,
            "prebuilt",
            "cold",
            mode,
            None,
            {"cpu_workers": request["workers"], "memory_bytes": request["memory_bytes"]},
            {"request_count": len(requests), "estimated_peak_bytes": None},
        )
        decision = fields["decision"] = select_execution(task, (candidate,), incumbent=PYTHON)
        if mode == "require-device":
            return blocked("no_device")
        if decision["status"] != "suggested":
            return blocked(
                "no_evidence"
                if not can_guard or effective["reason"] == "measurement_unavailable"
                else "budget"
            )
        action = None
        if request["purpose"] == "trial":
            action = {
                "id": constraint_digest(
                    {
                        "policy": SCHEMA,
                        "binding": binding,
                        "request": request,
                        "strategy": PYTHON,
                        "scope": resources["guard_scope"],
                    }
                ),
                "plan": binding["plan"],
                "request": request,
            }
        result = unavailable("estimated", **fields, action=action)
        return {**result, "status": "suggested"}, (
            root,
            manifest,
            revision,
            report,
            bundle,
            request_bytes,
        )
    except (OSError, KeyError, TypeError, ValueError):
        return unavailable("stale", request=request), None


def recommend_execution(root: Path, request: dict, *, authorize=None) -> dict:
    """Recommend from saved approved evidence. No execution, compilation, measurement run or writes."""
    return _checked_execution(root, request, authorize)[0]


def prepare_trial(root, recommendation, workers):
    if (
        not isinstance(recommendation, dict)
        or set(recommendation) != {"id", "plan", "request"}
        or not _digest(recommendation["id"])
        or not _digest(recommendation["plan"])
        or not isinstance(recommendation["request"], dict)
    ):
        raise calculation_batch.BatchTrialBlocked(unavailable("invalid_request"))
    advice, checked = _checked_execution(root, recommendation["request"])
    if advice["status"] == "blocked":
        raise calculation_batch.BatchTrialBlocked(advice)
    if advice["action"] is None:
        raise calculation_batch.BatchTrialBlocked(unavailable("permission_denied"))
    if recommendation != advice["action"] or workers != advice["request"]["workers"]:
        raise calculation_batch.BatchTrialBlocked(unavailable("stale"))
    root = checked[0]
    request = advice["request"]
    manifest_path = root / workflow.MANIFEST_NAME

    def run(folder, source, count):
        if workflow.hash_file(manifest_path) != advice["binding"]["manifest"]:
            raise calculation_batch.BatchTrialBlocked(unavailable("stale"))
        phase = {**request, "workers": max(1, count)}
        resources = _resources(
            phase, advice["resource"]["serialized_input_bytes"], memory_snapshot()
        )
        effective = resources["effective"]
        launch = resources["launch_bytes"]
        processes = resources["processes_at_most"]
        if resources["available_cpus"] is None or effective["reason"] == "measurement_unavailable":
            raise calculation_batch.BatchTrialBlocked(
                unavailable("no_evidence", resource=resources)
            )
        if effective["reason"] != "admitted" or phase["workers"] > resources["available_cpus"]:
            raise calculation_batch.BatchTrialBlocked(unavailable("budget", resource=resources))
        try:
            result = calculation_batch._invoke(
                folder, source, count, guard=(launch, phase["workers"], processes)
            )
        except calculation_batch.TrialGuardUnavailable as exc:
            raise calculation_batch.BatchTrialBlocked(
                unavailable("no_evidence", resource=resources)
            ) from exc
        except (OSError, ValueError) as exc:
            raise calculation_batch.BatchTrialBlocked(
                unavailable("run_failed", resource=resources)
            ) from exc
        return {**result, "revalidated_resource": resources}

    return checked, advice, run


def trial_receipt(advice, reference, batch):
    return {
        "schema_version": calculation_batch.TRIAL_EXECUTION_SCHEMA,
        "recommendation": advice["action"]["id"],
        "binding": advice["binding"],
        "actual_strategy": PYTHON,
        "actual_workers": batch["stats"]["workers_used"],
        "evidence": "full_cells_in_original_order_against_serial",
        "count": len(batch["hashes"]),
        "fallback": None,
        "requested_memory_bytes": advice["request"]["memory_bytes"],
        "revalidated_resource": {
            "serial": reference["revalidated_resource"],
            "batch": batch["revalidated_resource"],
        },
        "actual_resource": {
            "serial": reference["guard"],
            "batch": batch["guard"],
            "tree_peak_bytes": None,
        },
    }
