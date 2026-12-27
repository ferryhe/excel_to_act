"""Automatic fourth step. Existing review IDs stay stable across native workflows."""

from collections import Counter
from pathlib import Path

from . import conversion_workflow as workflow
from .calculation import classify_calculations
from .calculation_axes import annotate_axes, previously_classified_axes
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
    input_counts, input_axes = annotate_axes(design, binding, objects)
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
    return {"schema_version": "calculation.plan.v2", "binding": binding,
            "summary": result, "objects": objects, "input_axes": input_axes,
            "optimization": optimization}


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
    return "\n".join(lines) + "\n"


def plan_status(root: Path, manifest: dict, design_status=None) -> dict:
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
            if not path.is_file() or workflow.hash_file(path) != artifact[kind + "_sha256"]:
                raise ValueError("Calculation plan file is missing or changed.")
        if is_legacy(pointer["summary"]) and not workflow.current_revision(manifest, 4):
            raise ValueError(_LEGACY_REFRESH)
        state.update(status="pass", revision=pointer["revision"], summary=pointer["summary"])
    except (OSError, KeyError, TypeError, ValueError) as exc:
        state.update(status="stale", reasons=[str(exc)])
    return state


def artifact_kinds(pointer):
    return ("json", "md", "ontology") if pointer["summary"].get("classified_ontology") else ("json", "md")


def is_legacy(summary):
    return "axes" not in summary or "classified_ontology" not in summary


def design_plan(manifest, revision, design):
    workflow._require_upstream_writable(manifest)
    return build_plan(design, _binding(manifest, revision))


def save_plan(root, manifest, plan, ontology=None, *, refresh=False):
    """Publish only after standalone planning or a successful generation preflight."""
    binding = plan["binding"]
    payloads = {"json": workflow.json_bytes(plan), "md": plan_markdown(plan).encode("utf-8")}
    if plan["summary"]["classified_ontology"]:
        payloads["ontology"] = workflow.json_bytes(classified_ontology(ontology, plan))
    pointer = manifest.get("calculation_plan") or {}
    if pointer.get("binding") == binding:
        if (plan_status(root, manifest)["status"] == "pass"
                and pointer["summary"] == plan["summary"]
                and all(pointer["artifact"][k + "_sha256"] == workflow.hash_bytes(data)
                        for k, data in payloads.items())):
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
