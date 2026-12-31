"""Automatic fourth step. Existing review IDs stay stable across native workflows."""

from collections import Counter
import json
from pathlib import Path

from . import conversion_workflow as workflow
from .calculation import classify_calculations
from .calculation_axes import annotate_axes, previously_classified_axes
from .step3.calculation import OPERATOR_SEMANTICS_VERSION
from .step3.operators import stale_operator_ontology
from .step3.tools.interface import _artifact_path


_LEGACY_REFRESH = "Calculation plan has older classification evidence. Run workflow calculate before generation."
_STALE = "Calculation plan is stale. Run workflow calculate before generation."


def _optimization(objects):
    """Generation options only. A candidate does not authorize sharing an unchecked value."""
    return {"reuse_batch_assets": True, "deduplicate_modules": True,
            "index_stable_lookups": any(row["uses_lookup"] for row in objects.values()),
            "reuse_scenario_values": False, "reuse_shared_formulas": True,
            "reuse_identical_requests": True, "compact_formula_families": True,
            "share_identical_modules": True,
            "reuse_axes": {k: row["axes"] for k, row in objects.items() if row["reuse_candidate"]}}


def _binding(manifest, revision):
    return {"source_sha256": manifest["source"]["workbook_sha256"],
            "design_revision": revision["revision"],
            "design_sha256": revision["artifact"]["json_sha256"],
            "design_md_sha256": revision["artifact"]["md_sha256"]}


def build_plan(design: dict, binding: dict) -> dict:
    result = classify_calculations(design)
    objects = result.pop("objects")
    analysis = (design.get("object_analysis") or {}).get("objects", {})
    ontology = design.get("ontology") or {}
    calculations = ontology.get("calculations", {})
    families = set()
    for key, item in objects.items():
        source = analysis.get(key, {})
        formulas = calculations.get(key, {}).get("formulas", [])
        families.update(f["family_id"] for f in formulas if f.get("family_id"))
        item.update(name=source.get("name", key), sources=source.get("sources", []),
                    uses_lookup=item["method"] == "lookup" or bool(source.get("uses_lookup")),
                    observed_cases=source.get("observed_cases", 0))
    observed = [item for item in objects.values() if item["observed_cases"] > 0]
    result["observed"] = len(observed)
    result["observed_classified"] = sum(row["method"] != "review" for row in observed)
    result["ready"] = sum(row["previous_method"] != "review" and not row["risks"] for row in observed)
    input_counts, input_axes, scope = annotate_axes(design, binding, objects)
    axes = Counter(row["axes"] for row in objects.values())
    observed_axes = Counter(row["observed_axes"] for row in observed if "observed_axes" in row)
    optimization = _optimization(objects)
    candidates = Counter(row["optimization"] for row in objects.values() if row["optimization"])
    result.update(axes=dict(sorted(axes.items())), input_axes=dict(sorted(input_counts.items())),
                  axes_classified=len(objects) - axes["review"],
                  axes_observed_classified=sum(row["axes"] != "review" for row in observed),
                  axes_previously_classified=previously_classified_axes(design, objects),
                  observed_path_axes=dict(sorted(observed_axes.items())),
                  observed_path_axes_classified=sum(count for axis, count in observed_axes.items()
                                                    if axis != "review"),
                  reuse_candidates=len(optimization["reuse_axes"]),
                  formula_families=len(families),
                  formula_templates=sum(len(c.get("formulas", [])) for c in calculations.values()),
                  optimization_candidates=dict(sorted(candidates.items())),
                  classified_ontology=ontology.get("schema_version") == "step3.ontology.v2")
    if ontology.get("operator_semantics_version") == OPERATOR_SEMANTICS_VERSION:
        result["operator_semantics_version"] = OPERATOR_SEMANTICS_VERSION
    return {"schema_version": "calculation.plan.v2", "binding": binding,
            "summary": result, "objects": objects, "input_axes": input_axes,
            "optimization": optimization, **({"scope_evidence": scope} if scope is not None else {})}


def classified_ontology(ontology: dict, plan: dict) -> dict:
    """A new revision of the graph. The original formula programs and declared profiles stay intact."""
    calculations = ontology["calculations"]
    if (ontology["schema_version"] != "step3.ontology.v2"
            or ontology["source_sha256"] != plan["binding"]["source_sha256"]
            or calculations.keys() != plan["objects"].keys()):
        raise ValueError("The classification does not match the approved ontology.")
    return {**ontology, "schema_version": "step4.ontology.v1",
            "design_sha256": plan["binding"]["design_sha256"],
            "calculations": {key: {**calc, "classification": plan["objects"][key]}
                             for key, calc in calculations.items()}}


def plan_markdown(plan):
    counts = plan["summary"]
    lines = ["# Calculation classification and optimization candidates · 计算分类与优化建议", "",
             f"Design SHA-256 `{plan['binding']['design_sha256']}`", "",
             f"Structure / 结构识别  {counts['previously_classified']} → {counts['classified']} / {counts['total']}",
             f"Classified among observed objects / 实际触发的对象中已识别  {counts['observed_classified']} / {counts['observed']}"]
    if "axes" in counts:
        lines += [
            f"P/S/T classification / 维度识别  {counts['axes_previously_classified']} → "
            f"{counts['axes_classified']} / {counts['total']}",
            f"Axes classified among observed objects / 实际触发的对象中已识别维度  "
            f"{counts['axes_observed_classified']} / {counts['observed']}",
            "Calculation axes / 计算对象维度  " + " · ".join(f"{k} {v}" for k, v in counts["axes"].items()),
            "Input axes / 输入维度  " + " · ".join(f"{k} {v}" for k, v in counts["input_axes"].items()),
            f"Cross-request reuse candidates / 跨请求复用候选  {counts['reuse_candidates']}",
            "",
            "P = policy / 保单 · S = scenario / 情景 · T = projection period / 投影期",
            "Reuse requires independently verified runtime dependencies and values.",
            "复用以运行时核验的依赖及其值为依据。",
        ]
        if counts.get("observed_path_axes"):
            lines += [
                f"Checked path dimensions / 已测路径维度  {counts['observed_path_axes_classified']} / {counts['observed']}",
                "Checked paths / 已测路径  " + " · ".join(f"{k} {v}" for k, v in counts["observed_path_axes"].items()),
                "Checked path dimensions describe the tested requests. 已测路径维度仅适用于已核验的请求。",
            ]
    lines += ["", "## Candidates for Step 5 / 第 5 步的优化建议", "",
              f"Formula families / 公式族  {counts['formula_families']} · "
              f"Templates / 公式模板  {counts['formula_templates']}",
              "Step 5 generates code. Measure performance separately. 第 5 步生成代码，提速需另行实测。"]
    lines.extend(f"- `{key}` · {count}" for key, count in counts["optimization_candidates"].items())
    if counts["classified_ontology"]:
        lines.append("- [Classified ontology / 分类后的本体](classified_ontology.json)")
    lines += ["", "Source order is preserved. 沿用已核验的计算顺序。", "",
              "## Objects / 对象", ""]
    for key, item in sorted(plan["objects"].items(), key=lambda pair: pair[1]["method"] != "review"):
        address = ", ".join(item["sources"]) or key
        notes = " · ".join([*(item["risks"] or item["evidence"]),
                            *item.get("axis_evidence", ()), *item.get("axis_risks", ())])
        axes = f" · `{item['axes']}`" if "axes" in item else ""
        candidate = f" · `{item['optimization']}`" if item["optimization"] else ""
        lines.append(f"- `{item['method']}`{axes}{candidate} · {item['name']} · `{address}` · {notes}")
        if "observed_axes" in item:
            known = (f" · Known dimensions / 已确认维度 `{item['observed_known_axes']}`"
                     if item["observed_axes"] == "review" and item["observed_known_axes"] else "")
            risks = " · ".join(item["observed_axis_risks"])
            lines.append(f"  - Checked paths / 已测路径 `{item['observed_axes']}`{known}"
                         + (f" · {risks}" if risks else ""))
    if plan.get("input_axes"):
        lines += ["", "## Variable inputs / 可变输入", ""]
        for key, item in plan["input_axes"].items():
            notes = " · ".join([*item["axis_evidence"], *item["axis_risks"]])
            lines.append(f"- `{item['axes']}` · `{key}` · {notes}")
    if scope := plan.get("scope_evidence"):
        lines += ["", "## Reuse and period bounds / 复用与期间边界", "",
                  f"Evidence / 证据 `{scope['schema_version']}` · `{scope['basis']}`",
                  "Keep complete cell, branch and error evidence. 保留完整的单元格、分支和错误证据。"]
        for name in ("target_only", "full_detail"):
            row = scope["path"][name]
            end = row["last_required_upper_bound"]
            notes = ", ".join(row["reasons"])
            lines.append(f"- Path / 路径 `{name}` · `{row['status']}` · "
                         f"period / 期间 {end if end is not None else '?'}" + (f" · {notes}" if notes else ""))
        for name, row in scope["outputs"].items():
            cutoff = row["target_only"]
            bound = cutoff["last_required_upper_bound"]
            notes = ", ".join(cutoff["reasons"])
            lines.append(f"- Output / 输出 `{name}` · `{cutoff['status']}` · "
                         f"period / 期间 {bound if bound is not None else '?'}" + (f" · {notes}" if notes else ""))
        for key, item in plan["objects"].items():
            reuse = item["scope_evidence"]["reuse"]
            if reuse["status"] == "candidate":
                equal = ", ".join(reuse["requires_equal"]) or "—"
                tables = ", ".join(reuse["fixed_sources"]) or "—"
                lines.append(f"- Object / 对象 `{key}` · equal inputs / 相同输入 {equal} · "
                             f"fixed sources / 固定来源 {tables}")
                for segment in reuse["lookup_segments"]:
                    interval = segment["periods"]
                    lines.append(f"  - Key / 键 `{segment['key']}` · "
                                 f"[{interval['start']}, {interval['end']}]")
            else:
                lines.append(f"- Object / 对象 `{key}` · keep / 保留 · " + ", ".join(reuse["reasons"]))
    return "\n".join(lines) + "\n"


def plan_status(root: Path, manifest: dict, design_status=None, *, payloads=None) -> dict:
    """Check the current plan and return any requested artifact bytes in payloads."""
    pointer = manifest.get("calculation_plan")
    state = {"stage": 0, "revision": None, "status": "missing", "reasons": []}
    if not pointer:
        return state
    revision = workflow.current_revision(manifest, 3)
    try:
        if not revision or pointer["binding"] != _binding(manifest, revision):
            raise ValueError("Calculation plan belongs to an earlier design.")
        if design_status not in (None, "approved", "simulated_approved", "unverified"):
            raise ValueError("Calculation plan requires a current approved design.")
        if design_status == "unverified" and (
                workflow.upstream_revision_changes(manifest, revision)
                or any(stage <= 3 for stage, _, _ in workflow._rejection_receipts(manifest))
                or any(workflow.routed_rejections(manifest, 3, revision))):
            raise ValueError("Calculation plan requires a revised design.")
        artifact = pointer["artifact"]
        for kind in artifact_kinds(pointer):
            path = _artifact_path(root, artifact[kind])
            if not path.is_file():
                raise ValueError("Calculation plan file is missing or changed.")
            check_operator_version = (kind == "ontology"
                                      and pointer["summary"].get("operator_semantics_version") != OPERATOR_SEMANTICS_VERSION)
            requested = payloads is not None and kind in payloads
            if check_operator_version or requested:
                content = path.read_bytes()
                if workflow.hash_bytes(content) != artifact[kind + "_sha256"]:
                    raise ValueError("Calculation plan file is missing or changed.")
                if requested:
                    payloads[kind] = content
                if check_operator_version and (address := stale_operator_ontology(json.loads(content))):
                    raise ValueError(f"{address}: operator semantics changed; refresh the calculation plan.")
            elif workflow.hash_file(path) != artifact[kind + "_sha256"]:
                raise ValueError("Calculation plan file is missing or changed.")
        if is_legacy(pointer["summary"]) and not workflow.current_revision(manifest, 4):
            raise ValueError(_LEGACY_REFRESH)
        state.update(status="pass", revision=pointer["revision"], summary=pointer["summary"])
    except (OSError, KeyError, TypeError, ValueError) as exc:
        state.update(status="stale", reasons=[str(exc)])
    return state


_DIRECTIONAL_AXES = ("P", "PT", "S", "ST")
_ORDER_RULE = (
    "Compare P/PT and S/ST reuse-candidate object counts for independent requests with comparable policy "
    "and scenario variation. The larger group determines the outer axis. Keep the input order on ties "
    "or when there is no directional evidence or no evidence for both independent axes."
)
_ORDER_LIMITS = (
    "Confirmed input axes describe structural opportunities. Check repeated policy or scenario values "
    "and variation of the other axis in the actual batch before applying the suggestion.",
    "Object counts are unweighted and do not measure runtime or predict a speedup. "
    "Reuse requires independently verified runtime dependencies and matching values.",
    "Use the suggestion only to group independent requests. Keep each request's dependencies and time recurrence.",
)
_ORDER_STALE = "Step 4 evidence is missing, changed, or bound to a different revision."
_ORDER_UNSUPPORTED = "The saved plan lacks supported Step 4 reuse and input-axis evidence."


def _order_unavailable(code, reason):
    return {"schema_version": "calculation.batch_order.v1", "status": "blocked", "available": False,
            "suggestion": None, "outer": None, "inner": None, "reason_code": code, "reason": reason,
            "evidence": None, "rule": _ORDER_RULE, "limits": list(_ORDER_LIMITS)}


def batch_order_upstream_current(root, manifest, design=None, *, stages=None, boundary=None):
    """Check the saved upstream evidence that binds the design for the recommendation."""
    digests = {}

    def digest(path):
        if path not in digests:
            digests[path] = workflow.hash_file(path)
        return digests[path]

    def verified(revision, view):
        artifact = revision["artifact"]
        if stages is None:
            return all(digest(_artifact_path(root, artifact[kind])) == artifact[f"{kind}_sha256"]
                       for kind in ("json", "md"))
        if (view is None or view["status"] == "stale" or view["revision"] != revision["revision"]
                or view["jsonSha256"] != artifact["json_sha256"] or view["mdSha256"] != artifact["md_sha256"]):
            return False
        for kind in ("json", "md"):
            digests[Path(view[f"{kind}Path"])] = artifact[f"{kind}_sha256"]
        return True

    try:
        revision = workflow.current_revision(manifest, 3)
        revisions = [revision]
        if stages is not None and not verified(revision, stages[2]):
            return False
        if design is None:
            artifact = revision["artifact"]
            design_path = _artifact_path(root, artifact["json"])
            content = design_path.read_bytes()
            digests[design_path] = workflow.hash_bytes(content)
            if (digests[design_path] != artifact["json_sha256"]
                    or digest(_artifact_path(root, artifact["md"])) != artifact["md_sha256"]):
                return False
            design = json.loads(content)
            if not isinstance(design, dict):
                return False
        parents = set(revision.get("input_stages", {}))
        reference = design.get("input_boundary_reference")
        files = revision.get("input_files", {})
        boundary_keys = {"json": "confirmed_input_boundary_json", "md": "confirmed_input_boundary_markdown"}
        boundary_bound = any(key in files for key in boundary_keys.values())
        if manifest.get("input_boundary_required") or reference is not None or boundary_bound:
            pointer = manifest.get("input_boundary")
            archived = workflow._input_boundary_revision(manifest)
            if (not archived or not isinstance(reference, dict)
                    or any(reference.get(key) != pointer.get(key)
                           for key in ("revision", "boundary_sha256", "artifact"))
                    or (boundary_bound and any(files.get(key, {}).get("sha256") != archived["artifact"][f"{kind}_sha256"]
                                               for kind, key in boundary_keys.items()))
                    or workflow.upstream_revision_changes(manifest, archived)
                    or not verified(archived, boundary)):
                return False
            parents.update(archived.get("input_stages", {}))
            revisions.append(archived)
        for number in (2, 1):
            if str(number) in parents:
                upstream = workflow.current_revision(manifest, number)
                if (not upstream or workflow.upstream_revision_changes(manifest, upstream)
                        or not verified(upstream, stages[number - 1] if stages is not None else None)):
                    return False
                parents.update(upstream.get("input_stages", {}))
                revisions.append(upstream)
        if stages is not None and stages[2]["status"] != "unverified":
            return True
        source_paths = {Path(manifest["source"][key]) for key in ("workbook_path", "step1_source_copy_path")
                        if manifest["source"].get(key)}
        workbook_suffixes = (".xlsx", ".xlsm")

        def workbook_input(key, path):
            return (key in ("source_workbook", "step1_source_copy") or path in source_paths
                    or path.suffix.lower() in workbook_suffixes
                    or (key.startswith("step1:source_evidence/") and key.lower().endswith(workbook_suffixes)))

        return not any(workflow._revision_input_staleness(item, digest=digest, skip=workbook_input)
                       for item in revisions)
    except (OSError, ValueError, KeyError, TypeError):
        return False


def batch_order_from_plan(state, pointer, plan, *, check_upstream=None):
    """Interpret a current plan whose saved artifact bytes have already been verified."""
    if state["status"] != "pass":
        if _LEGACY_REFRESH in state.get("reasons", ()):
            return _order_unavailable("unsupported", _ORDER_UNSUPPORTED)
        if state["status"] == "missing":
            return _order_unavailable("missing", "No saved Step 4 calculation plan is available.")
        return _order_unavailable("stale", _ORDER_STALE)
    optimization = plan.get("optimization")
    if (plan.get("schema_version") != "calculation.plan.v2" or is_legacy(state["summary"])
            or not isinstance(plan.get("input_axes"), dict)
            or not isinstance(plan.get("objects"), dict) or not isinstance(optimization, dict)
            or not isinstance(optimization.get("reuse_axes"), dict)):
        return _order_unavailable("unsupported", _ORDER_UNSUPPORTED)
    if plan.get("binding") != pointer["binding"] or plan.get("summary") != pointer["summary"]:
        return _order_unavailable("stale", "The saved classification does not match the current calculation plan record.")

    candidates = Counter()
    for key, axis in optimization["reuse_axes"].items():
        if axis not in _DIRECTIONAL_AXES:
            continue
        row = plan["objects"].get(key)
        if not isinstance(row, dict) or row.get("axes") != axis or row.get("reuse_candidate") is not True:
            return _order_unavailable("stale", "The saved reuse candidates do not match the classified objects.")
        if row.get("method") not in (None, "review", "unclassified"):
            candidates[axis] += 1
    if check_upstream is not None and not check_upstream():
        return _order_unavailable("stale", _ORDER_STALE)
    inputs = Counter(row["axes"] for row in plan["input_axes"].values()
                     if isinstance(row, dict) and row.get("axes") in _DIRECTIONAL_AXES
                     and row.get("axis_evidence") and not row.get("axis_risks"))
    policy, scenario = candidates["P"] + candidates["PT"], candidates["S"] + candidates["ST"]
    comparable = bool((inputs["P"] or inputs["PT"]) and (inputs["S"] or inputs["ST"]))
    outer = inner = None
    suggestion = "keep_order"
    if not policy and not scenario:
        code, reason = "no_directional_candidates", "No validated P/PT or S/ST reuse candidates."
    elif not comparable:
        code, reason = "no_comparable_variation", "Independent policy and scenario input axes are not both confirmed."
    elif policy == scenario:
        code, reason = "tie", "The P/PT and S/ST reuse-candidate counts are equal."
    elif policy > scenario:
        code, reason = "policy_candidates", "The plan has more P/PT than S/ST reuse candidates."
        suggestion, outer, inner = "policy_first", "policy", "scenario"
    else:
        code, reason = "scenario_candidates", "The plan has more S/ST than P/PT reuse candidates."
        suggestion, outer, inner = "scenario_first", "scenario", "policy"
    return {"schema_version": "calculation.batch_order.v1", "status": "pass", "available": True,
            "suggestion": suggestion, "outer": outer, "inner": inner, "reason_code": code, "reason": reason,
            "evidence": {"binding": pointer["binding"], "plan_revision": pointer["revision"],
                         "plan_sha256": pointer["artifact"]["json_sha256"],
                         "candidate_counts": {axis: candidates[axis] for axis in _DIRECTIONAL_AXES},
                         "confirmed_input_counts": {axis: inputs[axis] for axis in _DIRECTIONAL_AXES},
                         "comparable_structural_variation": comparable},
            "rule": _ORDER_RULE, "limits": list(_ORDER_LIMITS)}


def recommend_batch_order(root: Path, *, authorize=None) -> dict:
    """Read the recommended order from current, saved Step 4 evidence."""
    root = root.expanduser().resolve()
    manifest_path = root / workflow.MANIFEST_NAME
    try:
        stamp = workflow.hash_file(manifest_path)
    except OSError as exc:
        return _order_unavailable("invalid_workflow", str(exc))
    if authorize:
        authorize(stamp)
    try:
        _, manifest = workflow.load_workflow(root)
        if workflow.workflow_origin(manifest) != "native":
            result = _order_unavailable("unsupported", "This workflow has no native Step 4 calculation plan.")
        else:
            payloads = {"json": b""}
            state = plan_status(root, manifest, "unverified", payloads=payloads)
            plan = {}
            if state["status"] == "pass":
                plan = json.loads(payloads["json"])
                if not isinstance(plan, dict):
                    raise ValueError("Calculation plan must be a JSON object.")
            result = batch_order_from_plan(
                state, manifest.get("calculation_plan"), plan,
                check_upstream=lambda: batch_order_upstream_current(root, manifest))
    except (OSError, ValueError, KeyError, TypeError):
        result = _order_unavailable("stale", _ORDER_STALE)
    try:
        current = workflow.hash_file(manifest_path)
    except OSError:
        current = None
    if authorize:
        authorize(current)
    return result if current == stamp else _order_unavailable("stale", _ORDER_STALE)


def artifact_kinds(pointer):
    return ("json", "md", "ontology") if pointer["summary"].get("classified_ontology") else ("json", "md")


def is_legacy(summary):
    return "axes" not in summary or "classified_ontology" not in summary


def design_plan(manifest, revision, design):
    workflow._require_upstream_writable(manifest)
    return build_plan(design, _binding(manifest, revision))


def _plan_payloads(plan, ontology):
    payloads = {"json": workflow.json_bytes(plan), "md": plan_markdown(plan).encode("utf-8")}
    if plan["summary"]["classified_ontology"]:
        payloads["ontology"] = workflow.json_bytes(classified_ontology(ontology, plan))
    return payloads


def _matches_saved_payloads(pointer, payloads):
    return all(pointer["artifact"].get(k + "_sha256") == workflow.hash_bytes(data)
               for k, data in payloads.items())


def _model_uses_saved_plan(manifest, pointer):
    revision = workflow.current_revision(manifest, 4) or {}
    inputs = revision.get("input_files", {})
    return all(kind in pointer["artifact"] and inputs.get("calculation_plan_" + kind, {}).get("sha256")
               == pointer["artifact"][kind + "_sha256"] for kind in artifact_kinds(pointer))


def save_plan(root, manifest, plan, ontology=None, *, refresh=False):
    """Publish only after standalone planning or a successful generation preflight."""
    binding = plan["binding"]
    payloads = _plan_payloads(plan, ontology)
    pointer = manifest.get("calculation_plan") or {}
    if pointer.get("binding") == binding:
        same = _matches_saved_payloads(pointer, payloads)
        if not same and "scope_evidence" in plan and _model_uses_saved_plan(manifest, pointer):
            # An optional reporting upgrade must not stale a model bound to a valid pre-scope plan.
            earlier = {k: v for k, v in plan.items() if k != "scope_evidence"}
            earlier["objects"] = {key: {k: v for k, v in row.items() if k != "scope_evidence"}
                                  for key, row in plan["objects"].items()}
            same = _matches_saved_payloads(pointer, _plan_payloads(earlier, ontology))
        if (same and pointer["summary"] == plan["summary"]
                and plan_status(root, manifest)["status"] == "pass"):
            with workflow._manifest_commit_lock(root):
                if workflow.load_workflow(root)[1] != manifest:
                    raise ValueError("Workflow changed during calculation planning.")
                return pointer
        if not refresh and is_legacy(pointer["summary"]):
            raise ValueError(_LEGACY_REFRESH)
        if not refresh:
            raise ValueError(_STALE)
    number = pointer.get("revision", 0) + 1
    while True:
        directory = root / "calculation" / f"revision-{number:04d}"
        try:
            directory.mkdir(parents=True, exist_ok=False)
            break
        except FileExistsError:
            # A previous attempt may have stopped before publishing the manifest.
            number += 1
    artifact = {}
    for ext, data in payloads.items():
        target = directory / ("classified_ontology.json" if ext == "ontology" else f"calculation_plan.{ext}")
        workflow._atomic_write(target, data)
        artifact[ext] = str(target.relative_to(root))
        artifact[ext + "_sha256"] = workflow.hash_bytes(data)
    pointer = {"revision": number, "binding": binding, "artifact": artifact, "summary": plan["summary"]}
    history = manifest.get("calculation_plan_history", [])
    if manifest.get("calculation_plan"):
        history = [*history, manifest["calculation_plan"]]
    with workflow._manifest_commit_lock(root):
        if workflow.load_workflow(root)[1] != manifest:
            raise ValueError("Workflow changed during calculation planning.")
        workflow._write_manifest(root, {**manifest, "calculation_plan": pointer,
                                        **({"calculation_plan_history": history} if history else {})})
    return pointer


def for_generation(root, manifest, revision, design):
    """Consume the exact Step 4 result. Direct CLI generation can prepare a missing plan."""
    pointer = manifest.get("calculation_plan") or {}
    if pointer.get("binding") != _binding(manifest, revision):
        return design_plan(manifest, revision, design), None
    if is_legacy(pointer.get("summary", {})):
        raise ValueError(_LEGACY_REFRESH)
    if plan_status(root, manifest)["status"] != "pass":
        raise ValueError(_STALE)
    artifact = pointer["artifact"]
    plan = workflow.read_json(_artifact_path(root, artifact["json"]))
    if (plan.get("schema_version") != "calculation.plan.v2" or plan.get("binding") != pointer["binding"]
            or plan.get("summary") != pointer["summary"]):
        raise ValueError(_STALE)
    if plan["summary"]["classified_ontology"]:
        model = workflow.read_json(_artifact_path(root, artifact["ontology"]))
        if model != classified_ontology(design["ontology"], plan):
            raise ValueError("Classified ontology differs from the current design or plan.")
        classes = {key: row["classification"] for key, row in model["calculations"].items()}
        plan = {**plan, "optimization": _optimization(classes)}
    return plan, pointer


def calculate(root: Path) -> dict:
    root = root.resolve()
    manifest, revision = workflow.require_stage_approved(root, 3)
    design = workflow.read_json(_artifact_path(root, revision["artifact"]["json"]))
    pointer = save_plan(root, manifest, design_plan(manifest, revision, design), design.get("ontology"), refresh=True)
    return {"status": "pass", "step": 4, **pointer}


def ordered_steps(stages, calculation):
    """Expose the display order without changing the seven persisted approval IDs."""
    rows = [*stages[:3], calculation, *stages[3:]] if calculation else stages
    return [{"step": number, "approval_stage": row["stage"] or None,
             "status": row["status"], "revision": row.get("revision"),
             **({"name": "calculation", "summary": row.get("summary")} if not row["stage"] else {})}
            for number, row in enumerate(rows, 1)]
