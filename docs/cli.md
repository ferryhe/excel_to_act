# CLI guide for the eight-step conversion workflow

Start a native workflow with `step1 report --run FINAL_RUN_DIR --out WORKFLOW_DIR`. Each review stage produces a JSON artifact and a Markdown handoff for Agent review followed by an explicit human decision by default. An eligible native production stage can use [delegated approval](#delegated-review) with explicit user authorization. `workflow attach` requires a parent `workflow.json` with `schema_version: conversion.workflow.v1`, stage keys `1`–`6`, and `mode: production`. Its source, artifacts, and Stage 1–5 approvals must be current. Attach that evidence to a separate root:

```powershell
excel-to-act workflow attach --parent PARENT_DIR --out NEW_DIR --comparison COMPARISON.json --comparison-sha256 APPROVED_SHA256
excel-to-act workflow status --workflow NEW_DIR
```

Supply `APPROVED_SHA256` from a separate comparison approval or verification record, independently of the file being attached. The attached root pins the exact parent manifest and comparison identity. Its inherited Stages 1–5 are read-only; its own Stages 6–7 require separate reviews.

Review the exact current JSON/Markdown pair as Agent first. Record a human decision only after an explicit user response. The Step 3 input catalog has its own review pair before the final design. TypeSafe delegation and live TypeSafe review commands are disabled. Do not create a receipt from an assumption, another report's approval, or a synthetic test.

Use a new workflow directory for a new conversion. The workflow manifest binds source files, stage reports, report revisions, and decisions. When an upstream report or input changes, later approvals become stale and must be reviewed again. `workflow status` shows the next permitted stage.

## 1. Review the source checkpoint

Complete and finalize Step 1 using the existing `step1` workflow. Start the eight-step workflow from the completed source run. It has seven review stages and an automatic calculation plan at Step 4.

```powershell
excel-to-act step1 report --run FINAL_RUN_DIR --out WORKFLOW_DIR
excel-to-act workflow status --workflow WORKFLOW_DIR
```

Read `stage1/revision-N/import_checkpoint.json` and `import_checkpoint.md`. The report binds every file in the promotion ledger, `promotion.json`, the original workbook, and the preserved source copy. It shows measured quality, opaque parts, and extraction limits. It does not change or re-finalize the Step 1 run.

After review, record the Agent decision. Record the human decision only after the user explicitly approves or rejects the displayed checkpoint:

```powershell
excel-to-act workflow confirm --workflow WORKFLOW_DIR --stage 1 --reviewer agent --decision approve --message "Checked the source identity, complete promotion ledger, measured quality, and stated limits."
excel-to-act workflow confirm --workflow WORKFLOW_DIR --stage 1 --reviewer human --decision approve --message "<explicit user response>"
```

### Delegated review

Use only after verifying the user's explicit instruction to delegate approval of a particular native production run. Keep the original instruction in a local authorization JSON file. This file records the instruction and scope. It cannot authenticate the speaker. The CLI accepts this role after independent Agent approval for each eligible report. The user can still reject a report.

Use `schema_version` equal to `workflow.delegated_approval.authorization.v1`, `authorized_by` equal to `human`, the absolute `workflow` directory, `workflow_created_at` from the manifest, and `source_id`, `run_id` and `source_sha256` from the workbook source. Copy `source.workbook_sha256` into `source_sha256`. Include the exact `user_instruction`, a time-zone-aware ISO 8601 `authorized_at`, and `stages` listing only permitted internal stage numbers from 4 through 7 (displayed steps 5–8). Bind each of `design` and `model` to its own current `revision`, `json_sha256` and `md_sha256`. Keep the file unchanged and available alongside the workflow.

```powershell
excel-to-act workflow confirm --workflow WORKFLOW_DIR --stage 4 --reviewer delegate --decision approve --evidence AUTHORIZATION.json --message "<specific checks and scope of this decision>"
```

## 2. Review the saved index checkpoint

After Stage 1 is approved, use the promoted source handoff to build the index. `STEP1_ROOT` is the output directory passed to `step1 convert`. `FINAL_RUN_DIR` is the promoted directory under that root. If a current index already exists, start with validation.

```powershell
excel-to-act step2 index --handoff "FINAL_RUN_DIR/handoff.json" --step1-root STEP1_ROOT --out INDEX_DIR
$index = Get-Content -Raw -Encoding UTF8 "INDEX_DIR/index.json" | ConvertFrom-Json
$index.entries | Select-Object source_id, run_id, source_path, ready_for_next_step
excel-to-act step2 validate --index "INDEX_DIR/index.json" --step1-root STEP1_ROOT
```

Use `INDEX_DIR/index.json` for `INDEX_JSON` below. Select the `SOURCE_ID` whose run matches the reviewed source. For a single eligible source, you can omit `--source-id`.

```powershell
excel-to-act step2 report --index INDEX_JSON --step1-root STEP1_ROOT --workflow WORKFLOW_DIR --source-id SOURCE_ID
```

The command runs the saved-index validator and records its source identity and reference checks. It does not rebuild the index or mutate Step 1/2 artifacts. Review `stage2/revision-N/index_checkpoint.json/.md`, then record separate Agent and human decisions with `--stage 2`. Stage 3 remains blocked until both decisions approve the current checkpoint.

## 3. Explore and report the design

After Stage 2 is approved, prepare a source-bound analysis and run the static workflow:

```powershell
$analysis = "output/conversion/analysis"
excel-to-act step3 tools
excel-to-act step3 prepare --index INDEX_JSON --step1-root STEP1_ROOT --out $analysis --source-id SOURCE_ID --workflow WORKFLOW_DIR
excel-to-act step3 fields --analysis $analysis
excel-to-act step3 dependencies --analysis $analysis
excel-to-act step3 plan --analysis $analysis
excel-to-act step3 check --analysis $analysis
```

Keep `--workflow` on both `prepare` calls. A standalone analysis cannot submit a catalog or a design to a reviewed workflow. For a first saved-scenario model, choose a workbook-defined scalar formula name and record its formula cell in `start_cells`. An address or region can be explored here, but the current generator needs named logical outputs.

Use bounded queries and traces to record source facts and paths. Replace these selectors with the selected source's actual cells, fields, names or module identifiers.

```powershell
excel-to-act step3 query --analysis $analysis --target "Sheet1!A1" --out "output/conversion/packets/source-cell"
excel-to-act step3 query --analysis $analysis --target "Output!B2:B4" --offset 0 --limit 100
excel-to-act step3 query --analysis $analysis --target "RESULT_NAME"
excel-to-act step3 query --analysis $analysis --target "vba:MODULE" --out "output/conversion/packets/module"
excel-to-act step3 trace --analysis $analysis --target "RESULT_NAME" --direction upstream --max-depth 4 --max-fields 100
```

Before final semantic design, prepare an ordered target file and an Agent-authored `step3.input_boundary.input.v1` catalog. The catalog groups source scalars, vectors, and sparse tables, and separately accounts for axis metadata, source labels, constants, and unresolved retained coordinates. Use exact source ranges and coordinates; a sparse table must carry an explicit coordinate map. Do not infer that physical rows are business records or that adjacent columns share semantics. This phase describes the selected saved source only: `scenario.overrides` must be `{}`, and selectors are text metadata, not numeric values. Source, scenario, target, and catalog objects use closed documented field sets. Catalog `value_source_policy` keeps formula caches prohibited, names only the formula-mode source, and cannot claim formula-derived values are available now; future-source and binding declarations are non-empty text lists using the declared policy values. Object-form open questions require non-empty text `question_id` and `question`; any supplied source-record question reference must cite a declared question. Axis provenance descriptions and source header labels are text metadata. Unknown fields or wrong-typed payloads such as `sample_rates`, structured availability flags, `rates`, and numeric selector arrays are rejected before an artifact is appended. Source header labels remain verbatim in their documented metadata field. Formula-derived external values require a later, separately approved value-capture design; formula caches are never inputs.

To draft the catalog, supply the ordered target file for this analysis. The [runnable example](../tests/test_saved_scenario_cli.py) shows how to bind that file to the source, run and saved scenario.

```powershell
excel-to-act step3 draft-catalog --analysis $analysis --targets TARGETS.json --out "output/conversion/input-draft"
```

Inspect `input-draft/input_catalog.json` alongside `input-draft/draft_review.json`. Separate true inputs from labels, constants, axis keys and calculated external data. Check dynamic references and any unresolved items against the source. Correct the draft in a separate file and use that reviewed file for `INPUT_CATALOG.json`. Drafting leaves the workflow unchanged.

```powershell
excel-to-act step3 input-catalog --analysis $analysis --workflow WORKFLOW_DIR --targets TARGETS.json --catalog INPUT_CATALOG.json
excel-to-act workflow status --workflow WORKFLOW_DIR
```

`input-catalog` may run without topology evidence. In that mode the result is a source-candidate catalog: target reachability, formula closure, dynamic branches, lookup-selected inputs, and input coverage remain unknown. A trace unbound to the current targets may be cited as a lead, but it does not prove the current boundary. Empty source cells omitted from stored fields must remain distinct from business inputs; blank-read behavior stays open if a formula trace shows a consumer. Review the exact `input_boundary.json/.md` pair and record both the Agent decision and the human's explicit response. A recommendation cannot supply either decision. Approval confirms the proposed catalog only and leaves Stage 3 next; it does not approve the final semantic design or release Step 4.

For a first-use workbook, preserve the accepted catalog's original `analysis.json` unchanged. Prepare a fresh continuation analysis using the same source, scope, fields, dependencies, and structural plan, then produce a source-only candidate trace and profile. This avoids changing the analysis file whose hash is bound by the catalog receipt:

```powershell
excel-to-act step3 prepare --index INDEX_JSON --step1-root STEP1_ROOT --out "output/conversion/analysis-continuation" --source-id SOURCE_ID --workflow WORKFLOW_DIR
$continuation = "output/conversion/analysis-continuation"
excel-to-act step3 fields --analysis $continuation
excel-to-act step3 dependencies --analysis $continuation
excel-to-act step3 plan --analysis $continuation
excel-to-act step3 source-trace --analysis $continuation --workflow WORKFLOW_DIR --out "output/conversion/candidate-trace"
excel-to-act step3 profile --analysis $continuation --source-trace "output/conversion/candidate-trace/source_candidate_trace.json" --out "output/conversion/source-profile"
```

`step3 source-trace` requires a currently confirmed input catalog and exact target list. It reads canonical Step 1 formula text and structure only. It unions statically readable conditional arms, stops at formula-derived external input extents, and reports raw catalog coordinates as reached, not reached in the known graph, or unresolved/possibly reached. Lookups do not identify a selected row or return value. Dynamic, broken, unsupported, excluded, and capped references remain explicit unknowns. The report is a source-candidate trace, not a Step 4 active trace; its candidate closure and active coverage remain unknown. It never reads formula caches, evaluates formulas, or calls Excel.

Catalog authors can add `"selector_values": [0, 1]` to a `source_raw` scalar bound to one source cell. Supply a nonempty list of distinct JSON integers. The Step 3 input-boundary report displays the list for review. Once confirmed, `OFFSET(C10,0,B10)` can trace `C10` and `D10` and their prerequisites when `B10` has that domain. The anchor and selector must be direct single-cell A1 references, exactly one offset axis must use the selector, and the other offset and supplied sizes must be integer literals. Sizes must be positive and default to one cell when omitted. Bounds, clipping and expansion limits can leave some candidate ranges unresolved.

The trace records each candidate extent, its reviewed selector and its formula call position. Runtime selection and native Excel verification need per-request evidence. Changes to the enumeration require a new boundary review and trace. Design, generation and exploratory compilation check applicable allowed domains and selector values against the reviewed list. A candidate trace supplies no new approved requests or calculation reuse.

An Agent-authored finite coordinate fence can be supplied with `--model-scope INPUT.json`:

```powershell
excel-to-act step3 source-trace --analysis $continuation --workflow WORKFLOW_DIR --model-scope MODEL_SCOPE_JSON --out "output/conversion/scoped-candidate-trace"
```

The `gp.source_model_scope.input.v1` input copies the current candidate trace's `source`, `scenario`, `targets`, `analysis`, and `input_boundary` bindings. It also declares a hash-bound unscoped `full_candidate_trace`, finite `allowed_regions` with rationales, and separate `proposed_formula_starts` with rationales. The validator checks every target start and confirmed formula-derived external cut lies inside the fence; proposed starts must be current formula cells inside the fence and may not duplicate target starts. Whole-row/whole-column and larger finite reads are clipped to allowed regions before expansion. Each omitted rectangle is retained as a deduplicated frontier with its referring formula address/hash, original reference text, excluded region, and coordinate count. Candidate scope is labeled `scope_bounded_static_candidate_design`; omitted paths stay unknown and are not reported as unused.

`step3 profile --source-trace` writes `source_candidate_family_profile.json` and groups source formula candidates by syntax. A semantic map for this route must declare `selection_basis: static_candidate`, cite the candidate profile and trace, and represent every formula-derived external cut as role `external` with the exact confirmed `boundary_variable_id`, dimensions, and extents. These variables have no values and are not mapped as local formulas. For a scoped candidate trace, the semantic plan/check and Stage 3 report bind the scope file by path and SHA and preserve its scope label and frontier counts. Static plan/check coverage describes only the candidate set; it does not establish active closure or make Step 4 ready. A later Step 4 discovery must re-evaluate the approved target against current source formulas and prove the active subset before generation.

For a workbook that already has a current source-bound Step 4 trace, retain the existing active-selection profile route:

```powershell
excel-to-act step3 profile --analysis $analysis --trace ACTIVE_TRACE_JSON --out "output/conversion/active-profile"
```

Supply exactly one of `--trace`, `--source-trace`, or `--case-manifest` with `--case-id`. The active route profiles ordinary formulas in the supplied active trace; the candidate route profiles formulas reached from the confirmed input-catalog targets without requiring Step 4 history. Neither route reads trace values or formula caches, evaluates formulas, or infers business meanings. The finite-case route is described below.

`--target` accepts an exact name, finite cell/range, field ID, or canonical `vba:MODULE`. Use `--sheet` to resolve an unqualified address or local name. Query returns only stored cells; it does not fabricate blanks. A local name keeps its scope context for evidence replay. VBA queries return the canonical static inventory record; they do not execute VBA or infer worksheet ownership.

`query` pages default to 100 records and cap at 500. `trace` defaults to depth 4 and 100 fields and caps at 500 visited fields and 500 edge/boundary records. Frontier, unknown, excluded, and truncated boundaries remain explicit. An empty static frontier does not prove that `INDIRECT`, `OFFSET`, lookup-selected ranges, or conditional branches are closed; inspect the original formulas and record unresolved dynamic behavior.

`step3 profile --trace` writes `source_family_profile.json`; `step3 profile --source-trace` writes `source_candidate_family_profile.json`. Both compare formula text against the current canonical inventory and group translated syntax. Candidate arrays retain physical shape and follower evidence but still require explicit semantic shape mappings. Source-candidate counts must not be reported as active or numerically verified counts.

The optional `step3.model_spec.input.v1` draft has seven sections: `field_roles`, `logical_axes`, `calculation_groups`, `outputs`, `macro_workflow`, `open_questions`, and `validation_plan`. Use `fact`, `inferred`, and `pending` statuses. `details` can preserve structured targets, paths, axes, shapes, options, and implementation notes. `step3 check --spec INPUT.json` replays evidence selectors and validates exact source facts and references; it does not validate business meaning or numerical semantics.

For the first-use route, continue in `$continuation`. Once you have the confirmed input catalog, source trace and candidate profile, generate an editable `step3.semantic_map.input.v1` draft.

```powershell
excel-to-act step3 draft-semantic-map --analysis $continuation --source-trace "output/conversion/candidate-trace/source_candidate_trace.json" --profile "output/conversion/source-profile/source_candidate_family_profile.json" --out "output/conversion/map-draft"
```

Inspect `map-draft/semantic_map.json` and `map-draft/draft_review.json`. Review the logical names, axes, dependencies, arrays and execution order. Resolve open items and supply the reviewed copy as `SEMANTIC_MAP.json`. A successful draft command only records that the draft was written. Run both semantic checks before preparing the final design.

```powershell
excel-to-act step3 plan --analysis $continuation --semantic-map SEMANTIC_MAP.json
excel-to-act step3 check --analysis $continuation --semantic-plan "$continuation/semantic_plan.json"
```

Create an Agent-authored `step3.analysis_design.input.v1` file using the Step 3 agent contract. State targets and result ordering, source/scenario binding, conditions and paths, scope, known coverage, unresolved branches, implementation options and a validation plan. Set `semantic_mapping_required` to `true`. Bind the continuation's current `analysis`, `fields`, `dependencies`, `plan` and `validation` hashes in `analysis.artifacts`. Include `semantic_plan` and `semantic_check` with their JSON and Markdown paths and hashes. Use the confirmed scenario ID and digest, an empty `input_overrides` list and the exact primary input coordinates.

```powershell
excel-to-act step3 report --analysis $continuation --design DESIGN_INPUT_JSON --workflow WORKFLOW_DIR
```

For designs with a checked semantic plan, this command also writes the model ontology and P/S/T dependency analysis in the existing JSON and Markdown pair. The `ontology` section defines inputs, calculation arguments, exact formula templates and public outputs. Supply `object_model.profiles` and `object_model.objects` as described in the [object analysis contract](design/model_objects_and_execution.md). Use `--preview-out NEW_DIR` on the same command to check a proposal while keeping the current workflow and approvals unchanged. Only a regular workflow revision can be reviewed and approved.

Read the resulting `analysis_design.json/.md`, record Agent review, and wait for the human's explicit decision. For each `scenario.primary_inputs` entry that explicitly supplies both `source_cell` and `source_literal`, `step3 report` checks the qualified physical cell in the hash-bound Step 1 workbook copy with formulas visible. The cell must exist, contain no formula, and exactly match the declared literal. Partial assertions, missing cells, formula cells, and mismatches block the report before it appends a revision; diagnostics identify the scenario, selector, address, expected value, and actual value. The report records matched assertions under `scenario_source_validation`; it does not infer values or add undeclared guards. These static analysis and report commands do not calculate formulas, invoke native Excel, or read formula caches as runtime results. The separate `produce-exact-cases` route below calculates source traces from previously captured native evidence.

The design may include an optional `tool_execution_ledger` with text-only `tool`, `command`, `purpose`, `outputs`, and `status` fields. The report displays those records; it never executes listed commands. An optional `external_value_capture_plan` can describe the later phase, ranges, method, binding, and validation. It must say current values are unavailable and formula caches are prohibited. Step 3 records the prerequisite without capturing or including numeric values.

After the final design and input boundary have current approval, export the versioned interface:

```powershell
excel-to-act step3 interface --workflow WORKFLOW_DIR
```

Optional per-input declarations belong in the accepted design's `tool_interface.objects`, keyed by boundary `variable_id`. State `mutability` as `mutable`, `immutable`, or `unknown`; supply `value_type`, `required`, `default_policy`, `allowed_range`, `units`, and `unit_basis` only when supported by reviewed evidence. Default policy may be `unknown` or `none`; literal numeric defaults need later approved value capture. Missing facts are emitted as unknown and block runtime readiness. Boundary objects determine membership; explicitly mutable objects are included regardless of their business label. Parameter keys use the boundary `logical_name`; source addresses appear only in `source_provenance`. Export creates a manifest-listed derived artifact and Markdown report without adding a Step 3 revision or approval. CLI and workflow status say “interface generated” only while the registered artifact is current; they do not claim parameterized computation, Excel equivalence, or production readiness. The input boundary still requires Agent and actual human approval of its exact JSON/Markdown pair.

### Finite-case preparation

For an `exact_cases` design, prepare the complete request set after the input boundary is confirmed and before submitting the final design. The validation route requires every approved request. Each case needs its own raw request, public request (`inputs` and same-request `external_data`), and previously captured native Excel oracle. Use the current source's approved files and SHA-256 values; neither another request's capture nor a saved-scenario result can stand in for them.

In `sample_boundary`, the default `case_selection` is `cartesian`. Choose `listed` to require the exact hashed requests instead of expanding a Cartesian product. Every declared axis choice must appear. This allows several direct vector changes at the same scalar settings. Record the full union of source values, tables, vector positions and axes used by the requests. An input boundary that misses a selected column must be expanded and reviewed before regeneration.

Use `external_source_mode: rate_file` in the sample for direct inputs. The Step 3 native evidence must include both the raw overrides and the supplied rates, with the original formulas and post-rebuild literal readbacks. Supply the matching Step 4 rate file. During Step 5 the standalone runner and native Excel receive each request's own vectors. The default `native_excel` mode retains native formula-derived evidence.

Supply a `step3.exact_cases.manifest.v1` JSON with a `cases` array. Each entry has exactly `case_id`, `raw_request`, `public_request`, and `native_oracle`; each file reference has `path` and `sha256`. The complete set must match the confirmed boundary's request hashes and case axes. Then seal and trace it:

```powershell
excel-to-act step3 produce-exact-cases --workflow WORKFLOW_DIR --cases CASE_MANIFEST.json --out NEW_CASES_DIR
```

The returned `artifact` is `NEW_CASES_DIR/exact_cases.json`. This command checks the existing native FullRebuild evidence and raw/public input readback, seals the formula-derived external cuts, and calculates a source formula trace for each request. It does not call Excel, use formula caches, or record a workflow decision. Use `step3 agent` for the source-bound case and semantic-map contracts.

For each case, create a distinct profile and Agent-authored semantic map, then plan and check it:

```powershell
excel-to-act step3 profile --analysis ANALYSIS_DIR --case-manifest NEW_CASES_DIR/exact_cases.json --case-id CASE_ID --out NEW_PROFILE_DIR
excel-to-act step3 plan --analysis ANALYSIS_DIR --semantic-map CASE_SEMANTIC_MAP.json --case-out NEW_PLAN_DIR
excel-to-act step3 check --analysis ANALYSIS_DIR --case-plan NEW_PLAN_DIR/semantic_plan.json
```

The semantic map must declare `selection_basis: exact_case` and bind this case's ID, manifest, trace, and profile by path and SHA-256. Add each case's checked profile and plan references alongside its request, producer, and trace references in the final design's `tool_interface.support_domain.cases`, then submit `step3 report` and obtain the normal final-design reviews. A profile or plan from the saved scenario cannot cover another request. After the current design is approved and its interface is exported, continue through Step 4 and the exact-case Step 5 route below.

Bind each requested scalar workbook name to its source cell and logical variable in every case’s `reference_resolution.named_references`. A trace that starts at the result cell may never read the result name. Check the workbook definition for that mapping.

### Portable operator definitions

Use this migration path for an existing, checked exact-case base with scalar fields and directly supplied vectors. Export checks the workbook, reviewed mappings and case identities. It reads source literals in formula mode. The optional [Pricing extension](../examples/pricing-extension.json) explicitly selects extra names, lookup columns, source ranges and their dependencies.

```powershell
excel-to-act step3 export-ontology --workflow WORKFLOW_DIR --domain examples/pricing-domain.json --ontology PREVIEW_DIR/analysis_design.json --extension examples/pricing-extension.json --out Pricing.json
excel-to-act step4 compile-ontology --ontology Pricing.json --out new-model
python new-model/model.py
```

Only the first command needs the original evidence and workbook. The second needs the installed compiler and one portable JSON. The generated model runs with standard Python. Both commands use new destinations and preserve workflow revisions. The portable document contains the actual input data, including the direct vectors. Treat it as model data. A changed document must be regenerated with a matching content digest. The original request digests describe the base. Extended scenarios need their own comparison.

For operator-based models, inspect `manifest.json` under `execution_plan` for the mandatory slot count, resolved labels and expression cache sizes. In `input_layout.json`, `required_order` indexes the calls that are always needed. Conditional cells and selected lookup rows are evaluated on demand. See [the portable Python plan](design/model_objects_and_execution.md#current-portable-python-plan).

## Calculation classification and optimization candidates

Native Studio step 4 runs `excel-to-act workflow calculate --workflow DIR` after design approval. It writes a versioned `calculation_plan.json` and Markdown summary. A v2 design also produces `classified_ontology.json` with schema `step4.ontology.v1`. Read `calculations[id].classification` for the method, dimensions, candidate, evidence and risks. The original formulas, profiles and result bindings remain unchanged. Use `workflow status` fields `steps` and `next_step` for display order. The numbered command sections below keep their original approval IDs. Native Studio steps 5–8 correspond to CLI groups `step4`–`step7`. Attached workflows retain their original numbering. Direct generation creates a missing plan automatically and blocks if its saved contents have changed.

The plan counts formula structures separately from policy (P), scenario (S) and period (T) dependencies. A fixed calculation has none of these dependencies. PT can vary across policies and periods. Review unresolved objects before broadening the design. A classification based on observed paths applies only to those paths. Neither a label nor equal output values prove that a calculation can be reused.

### Batch order recommendation

After Step 4 classification, open **Batch request order** in live Studio or a new offline snapshot. The command and Python API read the same recommendation from the saved Step 4 plan. For a configured project MCP server, call the read-only `recommend_batch_order` tool with `{}`.

```text
excel-to-act workflow recommend-order --workflow DIR
```

```python
from pathlib import Path
from excel_to_act.steps.calculation_plan import recommend_batch_order

recommendation = recommend_batch_order(Path("DIR"))
```

Each eligible object counts once. P/PT candidates favor a policy outer loop and scenario inner loop so consecutive requests may reuse policy-dependent work. S/ST candidates favor the reverse. The comparison uses the verified reuse candidate list and excludes objects whose method still requires review. Fixed and T candidates are independent of either grouping. PS, PST and uncertain axes provide no directional vote. Path observations from specific cases do not authorize reuse. The larger candidate group wins when the plan confirms independent P/PT and S/ST input axes. Joint PS input axes alone do not show independent variation. A tie, no directional candidates, or insufficient independent axes yields `keep_order`.

The following excerpt uses the aggregate 10,000-policy distribution as a synthetic example. The example adds one confirmed independent input for each axis and treats the directional classes as eligible candidates, so P/PT has 731 objects and S/ST has 3. T 240, PS 25 and PST 2,633 do not enter the comparison.

```json
{
  "schema_version": "calculation.batch_order.v1",
  "status": "pass",
  "available": true,
  "suggestion": "policy_first",
  "outer": "policy",
  "inner": "scenario",
  "reason_code": "policy_candidates",
  "evidence": {
    "candidate_counts": {"P": 7, "PT": 724, "S": 3, "ST": 0},
    "confirmed_input_counts": {"P": 1, "PT": 0, "S": 1, "ST": 0},
    "comparable_structural_variation": true
  }
}
```

The full response includes the plan revision, hashes, reason, rule and limits. A missing, stale or unsupported plan returns `status: "blocked"`, `available: false` and a null suggestion. The CLI exits with code 1 in that case and code 0 for a usable plan, including `keep_order`. The query verifies the saved Step 4 plan, the current design and its upstream report pairs, and their recorded non-workbook inputs. It runs without opening Excel, scanning raw workbook files or writing workflow state.

Confirmed input axes show structural opportunities. Check that outer-axis values repeat with different inner-axis values in your actual batch before using the suggestion. Counts give each candidate the same weight. Measure performance separately and verify the actual dependencies and matching values before reusing calculations. This advice concerns independent requests and preserves the dependency and recurrence order inside each request. The workflow continues to execute and return results in its existing order.

After approval of the generated exact-case model, run `excel-to-act workflow batch --workflow DIR --workers 2` or use the Step 5 CPU trial in Studio. Choose 1–4 processes. The trial compares all approved cases, including their active cells and branch hits, against independent serial calls. The optional local summary is tied to the model and plan. It leaves approvals unchanged. Step 6 still validates each case separately against native Excel.

Run an optional Formualizer numerical batch over the same approved exact-case matrix.

```powershell
uv pip install --only-binary=:all: formualizer==0.18.0
uv run --no-sync excel-to-act workflow batch --workflow DIR --engine formualizer
```

The Python API is `excel_to_act.steps.formualizer_batch.run_formualizer_batch(Path("DIR"))`. It needs the bound workbook, the approved Step 4 generation and its exact-case evidence. The wheel calculates the approved output cells after applying each case's inputs and captured values. It reuses the loaded workbook when the edits can be applied without carrying values from a previous case. Each native result must agree in type and value with the approved Python trace for that case. A missing wheel, unsupported result or difference returns the approved Python value and lists the fallback by source cell. The CLI exits with code 1 when it reports a fallback or blocks on stale evidence. Timings include total workflow time and time spent probing, loading, editing and reading the native workbook.

The Rust batch is read-only. Python discovery supplies the active formula and branch evidence used by standalone generation. The normal execution and native Excel reconciliation gates still apply.

Generated modular bundles with a variable contract expose `model.run_batch(requests, include_cells=True, workers=1, stats=None)`. Supply an ordered list of objects with unique `case_id`, `inputs` and `external_data`. Pass an empty dictionary for `stats` to inspect workers used, whole-request hits and formula hits by axis. Reuse is local to a batch and checked against the actual formula and its inputs. Processes handle independent requests and return results in order. Preserve the main guard (`if __name__ == "__main__":`) for multiprocessing. Benchmark the first call and subsequent calls separately because starting workers and returning detailed cells can outweigh the savings.

## 4. Generate standalone Python

For each workflow, use its current confirmed input boundary and accepted semantic design. Approvals bind the exact design and bundle; changed evidence requires fresh reviews. Read source-specific parameters and manual checks from the current workflow's bound evidence, not from reusable defaults.

After the Stage 3 report has both current approvals, check the confirmed catalog, static candidate trace and semantic plan. All three must agree on the external inputs. **Skip capture when there are none.** A model-scope file is optional for a full candidate trace. If a scope was used, keep its exact file and digest.

For declared external vectors, use the source approved in the design. All vectors must share one declared key axis. If the design uses a native calculation, run the following command on Windows with Excel.

```powershell
excel-to-act step4 capture-external --workflow WORKFLOW_DIR
```

If the design takes rates directly from a supplied file, run this command instead. Set the design's `external_value_capture_plan.permitted_origins` to `["user_rate_file"]` when this is the only accepted source.

```powershell
excel-to-act step4 capture-external --workflow WORKFLOW_DIR --rate-file rates.json
```

Use `schema_version` `step4.rate_inputs.v1`. Copy `source_sha256` from the workbook identity and `scenario_sha256` from the approved scenario. Set `age_keys` to the ordered key vector. In `values`, use each confirmed external variable ID once and supply its complete vector of finite numbers in key order. Do not include formula text, cached formulas or derived totals. Import checks the file and preserves the reference values without starting Excel.

After importing or capturing the vectors, or directly for a model without external vectors, run the following commands.

```powershell
excel-to-act step4 tools
excel-to-act step4 discover --workflow WORKFLOW_DIR
excel-to-act step4 plan --workflow WORKFLOW_DIR --implementation IMPLEMENTATION_INPUT.json
excel-to-act step4 generate --workflow WORKFLOW_DIR
```

Prepare `IMPLEMENTATION_INPUT.json` after discovery. Use `schema_version` `step4.active_implementation.v1` and these three sections.

| Section | What to supply |
| --- | --- |
| `binding` | `source_sha256`, `stage3_revision`, `stage3_artifact_sha256`, `semantic_plan_sha256`, `semantic_check_sha256`, `candidate_trace_sha256`, `source_profile_sha256`, `active_trace_sha256` and `external_capture_sha256`. Use the capture JSON file's SHA-256 when required and JSON `null` otherwise. |
| `reference_resolution` | Copy the approved variable extents into `cell_ranges` with variable ID, source reference, role and coordinate mapping. Bind `named_references` to the actual names and destinations in the active trace. |
| `execution_plan` | Order `passes` by the reviewed modules. Assign each reviewed source family exactly once and include its output variable in that pass. |

Step 4 generates modular bundles only. Discovery uses the source formulas and raw literals without calling Excel or reading formula caches. Unsupported active formulas, cycles, unresolved references and unbound inputs block generation. Return to Step 3 for scope or mapping changes. After a new discovery, refresh the implementation binding and repeat preflight. Normally omit `--trace` so generation uses the latest passing discovery bound by that preflight.

For a numerical comparison of the approved saved scenario, optionally install the pinned binary wheel and run the read-only preview.

```powershell
uv pip install --only-binary=:all: formualizer==0.18.0
uv run --no-sync excel-to-act step4 discover --workflow WORKFLOW_DIR --formualizer-preview
```

The preview checks Python's active path first and compares both engines on the same workbook, resolved target cells and captured external values. It reports the source and approved design hashes, the capture hash if applicable, the engine and version, and any fallback to Python. An exit code of 0 means the target values agree. Differences, fallback, and Python discovery blockers return 1. Use regular discovery to save Python trace evidence for generation.

Review `generation_report.json/.md`, the manifest-listed bundle files and the isolated smoke result. The generated entry point runs with the Python standard library and bundled files, without the workbook or project package. Step 5 starts after the two Stage 4 decisions and independently checks numerical agreement.

### Exploring new input combinations

Use `generalize` after approval of a modular Step 4 exact-case model with required scalar inputs, directly supplied rate vectors and ordinary mapped formulas. The command checks the workflow, source and linked plans, then runs the saved defaults before publishing to a **new directory outside the workflow**. It does not change the formal bundle or advance any review. Existing Step 5 approvals apply only to their recorded model and cases.

```powershell
excel-to-act generalize --workflow WORKFLOW_DIR --domain examples/pricing-domain.json --out output/pricing-explore
python output/pricing-explore/model.py --changes examples/pricing-changes.json --out output/result.json
```

For an engineering comparison with a new operator definition on the same checked plan, supply a Step 3 report or its standalone ontology JSON.

```powershell
excel-to-act generalize --workflow WORKFLOW_DIR --ontology PREVIEW_DIR/analysis_design.json --domain examples/pricing-domain.json --out output/pricing-operators
```

The compiler uses the v2 operator programs directly. It checks the input, target and case bindings against the approved base bundle and records a canonical ontology digest in the exploratory manifest. Changes to a valid program affect the exploratory model. Review the original formulas and compare results before relying on it. Check `deferred_bindings` for names and references that would stop a request if selected. Regular `step4 plan` and `step4 generate` automatically use the approved v2 design without an override.

### Standalone Ruby for approved scalar cases

With the project installed and a current approved v2 design, CPU execution plan and generated exact-case bundle, run:

```bash
excel-to-act step4 generate-ruby --workflow WORKFLOW_DIR --out ruby-model
ruby ruby-model/model.rb ruby-model/requests/0.json
```

Choose a new output directory outside the workflow. The generator reads the shared plan, bound operator programs, target bindings and frozen requests. Ruby 3.2 runs the generated source and copied request without the workbook or Python. The response contains `case_id` and `targets`. Numbers, booleans, strings, blanks and `{"excel_error":"#DIV/0!"}` remain distinct in JSON. A request with different values must match another bundled case. To add values, approve the new exact case and regenerate.

The subset covers scalar arithmetic and comparisons, concatenation, lazy `IF`, `IFERROR` and `IFNA`, bounded `SUM`, and `SUMPRODUCT` of scalar values and bounded direct rectangles. A direct reference selected by `IF` retains its reference semantics when passed to `SUM`. Scalar arithmetic supports decimal and grouped numbers, dollar amounts and percentages written as text. Ruby generates approved exact-case CPU requests with bounded references and the listed operations. This is the project's own Ruby writer. `excel_to_code` appears separately in the historical benchmark.

The [example domain](../examples/pricing-domain.json) is bound to one workbook SHA-256. It expands specified numeric fields and preserves the selectors from the input contract. The five added ranges provide 43 numeric literals in the loading table for payment periods 4, 6, 19, 25 and 35. Extra cells must be unmapped entries in a known table. Formulas and blanks are rejected. The compiler merges the name mappings and compiles the static formula set once. Each request resolves only the branches and table cells reached by the requested outputs. A missing mapping or active cycle stops the calculation.

For this Pricing model, issue age is 0–105 and coverage is 1–105 years. Their sum must be at most 106. The payment period must fit within coverage and be one of 1–10, 15, 19, 20, 25, 30, 35 or 40 years. The sum assured is a positive integer. Supply interest as a decimal greater than −1. These limits describe the calculation interface. Product eligibility requires a separate review.

The generated directory runs offline with Python 3.13 or 3.14 and its standard library. From inside that directory, use the Python entry point for repeated calls.

```python
from model import calculate, make_request, run_model

parameters = {"IssueAge": 37, "BenefitTerm": 27, "PremPayPeriod": 4,
              "Sex": "Female", "CIIncTabF": "CI_2017_F"}
print(calculate(parameters))
rates = make_request()["external_data"]["female_ci"]["values"]
rates[37] *= 1.10
request = make_request(parameters, {"female_ci": rates})
result = run_model(**request)
print(result["targets"], result["formula_count"])
```

* With no arguments, `model.py` runs the saved defaults. `--changes` accepts a JSON object with optional `parameters` and `rates` dictionaries. Omitted values come from the package on each call. Each replacement vector contains 106 numbers ordered by age 0–105. The model uses them directly. The selected tables determine which rates affect a result.
* `--inputs` accepts the complete JSON returned by `make_request`, including the scalar digest, rate versions and ordered axes. Regenerate the request after a scalar change. `--out` writes all four targets, active cells and actual inputs. A successful calculation carries the scope `exploratory`.
* `input_layout.json` lists the available scalar choices and rate keys under `variable_contract`. The example is specific to this workbook. Array formulas, metadata seeds, missing lookups and previously unmapped product options require additional source analysis.

### Batch calculations

Rebuild the exploratory directory with the current generator for batch support. The [example batch](../examples/pricing-batch.json) is a nonempty JSON list. Each row has a unique, nonempty string `case_id` and either optional `parameters` and `rates` changes, or the complete `inputs` and `external_data` from `make_request`. A row with just an ID uses the saved defaults. Every row starts from the same verified snapshot with fresh formula slots and lookup indexes. A validation or calculation error stops the batch before writing results.

```powershell
python output/pricing-explore/model.py --batch examples/pricing-batch.json --out output/summary.json
python output/pricing-explore/model.py --batch examples/pricing-batch.json --workers 2 --include-cells --out output/details.json
```

The default uses one process. Multiple processes split the cases into contiguous groups and return results in input order. Each process loads the model assets once. Starting processes and transferring full results has a cost, especially for small batches. Benchmark representative inputs before choosing a worker count. On Windows, use a main guard in scripts calling `run_batch` with multiple workers.

```python
import json
from pathlib import Path
from model import run_batch

if __name__ == "__main__":
    rows = json.loads(Path("cases.json").read_bytes())
    results = run_batch(rows, workers=4, include_cells=True)
    for row in results:
        print(row["case_id"], row["targets"]["GP"], row["formula_count"])
```

Summary results retain the case ID, status, scope, source and input hashes, targets and active formula count. Full results also include `cells`, `raw_inputs` and `external_inputs`. Use full results for reconciliation. See the [performance skill](../.agents/skills/excel-model-performance/SKILL.md) for the measurement and comparison scripts.

## 5. Validate the generated code and reconcile with Excel

Run the generated code without the workbook or project package, then capture a new native Excel baseline and reconcile both results. Choose the saved-scenario or exact-case route from the current accepted support domain.

### Saved-scenario validation

For a saved model generated with a direct rate file, the default run uses the imported rates. To test a different parameter set, keep the same source, scenario, keys and identifiers. Change only the numbers under `values` in a separate copy.

```powershell
python "$BUNDLE/model.py" --rates changed-rates.json --out changed-result.json
```

Python callers can also pass the decoded file to `run_model(rates=...)`. The baseline comparison covers the original rates. A different rate vector is a separate run and needs its own evidence before claiming Excel agreement. Use the dedicated `--inputs` route only for models with a variable-input contract.

Use the approved bundle's planned targets and comparison ranges by default. Pass the `validation` path returned by `validate` and the `artifact` path returned by `oracle` to `reconcile`. If you override `--target` or `--range`, include every required selector of that kind. A partial capture can leave the comparison incomplete.

```powershell
excel-to-act step5 validate --workflow WORKFLOW_DIR
excel-to-act step5 oracle --workflow WORKFLOW_DIR
excel-to-act step5 reconcile --workflow WORKFLOW_DIR --validation VALIDATION_JSON --oracle EXCEL_ORACLE_JSON --abs-tol 1e-12 --rel-tol 1e-12
```

`step5 validate` compiles and runs the standalone bundle in an isolated temporary directory. `step5 oracle` requires Windows with Microsoft Excel. It disables macros and events, reads the saved primary inputs from a private copy, performs a full rebuild, captures names and ranges, then closes without saving. The current modular bundle lists its primary inputs by worksheet and cell in `input_layout.json` under `scenario_guard.source_values`.

Check `compared.primary_inputs` against `required_primary_inputs`, then compare the required and matched targets, active formula identities, values, errors and any external vectors and keys. A saved comparison in a native workflow covers only the baseline. The ledger reports `variation_required` until the formal variation matrix is complete. Do not approve an earlier single-run report.

When the results differ, inspect `first_divergence` in the JSON and the corresponding section of the Markdown report. The diagnostic considers the full mismatch set before limiting the displayed examples. It uses the recorded dependencies to look upstream of a differing output. A located difference is a starting point for debugging. Other independent differences can remain. An `unresolved` result means the evidence does not establish a first differing calculation. A clean comparison has `first_divergence: null`. The diagnostic does not change tolerances or acceptance.

### Exact-case validation

For new acceptance, generate a bundle containing the Step 3 conditional catalog. Step 5 counts observed IF true/false, IFERROR normal/fallback and IFNA normal/fallback outcomes from the verified result of each approved request. Multiple periods of one case can select both outcomes. Missing evidence blocks acceptance. Add cases where possible. For an unreachable IF outcome, the design may declare `object_model.branch_exclusions` as a map from an exact site and arm, such as `annual_amount:1:if/true`, to a nonempty explanation. Review these individually. Finalization rejects an exception once a case exercises it. A previously accepted legacy report remains readable.

For an unobserved IFERROR or IFNA fallback, declare a dedicated test in the Step 3 design. A portable extension accepts the same `exception_tests` map at its top level. Each test needs a normal control case in the model. IFNA tests require `#N/A`. The compiler derives the target address and original formula from the site. The following example applies only when that specific Pricing rule has been reviewed.

```json
{
  "object_model": {
    "exception_tests": {
      "other_cost_11:1:iferror/fallback": {
        "reason": "Check cost handling when the input cost is unavailable.",
        "case_id": "saved",
        "forced_cell": "Premium!BQ11",
        "forced_value": {"excel_error": "#N/A"},
        "expected": ""
      }
    }
  }
}
```

With a complete bound plan the conditional report includes `reachability`. Its `guard_conflicts` identify opposing caller predicates, `unobserved_error_handlers` list remaining fallback arms and `unknown` lists other missing outcomes. The denominator after removing conflicts still includes untested error paths. No diagnostic is a waiver. A recorded hit contradicting a proof stops verification.

The first entry in the approved `tool_interface.support_domain.cases` is the reference request. Include at least one single-input change and, when several independent inputs vary, a simultaneous change. A vector is one logical input. Repeated values or changed metadata alone do not establish a new test. A change in a same-request calculated vector does not turn a single primary change into a combined test.

For boundary and random samples, include the specific requests in the approved set. Record their IDs under `support_domain.variation_groups`, for example `{"boundary":["max_term"],"random":["random_01"],"seed":20261215}`. These groups describe the approved sample design. The runner uses the sealed requests without resampling. Each grouped case must be a distinct non-baseline request.

```powershell
excel-to-act step5 run-variations --workflow WORKFLOW_DIR
```

This runs the whole approved matrix with the approved tolerances. A failure reports the stage, current case when known, and available evidence. The aggregate lists changed inputs, inputs tested only in combinations, active formula counts and additional source and vector positions. Investigate incomplete inputs in Step 3 and missing formula implementations in Step 4. Preserve earlier decisions. Only review the passing aggregate.

Step 6 verifies the coverage against the approved requests and receipts. If a historical native `exact_cases` report lacks `variation_coverage`, regenerate and review the Step 5 aggregate before delivery. Keep the original report and its decisions unchanged.

For manual case diagnosis or resuming from individual receipts, use the following commands. For the current `exact_cases` contract, use the same sealed `exact_cases.json` that the approved Stage 3 design binds. Each public request must match its own trace, source, external data, and approved support domain. Run isolated validation with `--inputs`, then capture Excel with `--validation` pointing to that exact validation file, then reconcile those two outputs. The example uses `1e-12` absolute and relative tolerances; use the exact tolerances recorded in the approved support domain.

```powershell
$cases = (Get-Content -LiteralPath "EXACT_CASES.json" -Raw | ConvertFrom-Json).cases
$caseReports = @()
foreach ($case in $cases) {
    $validation = excel-to-act step5 validate --workflow WORKFLOW_DIR --inputs $case.public_request.path | ConvertFrom-Json
    if ($LASTEXITCODE -ne 0) { throw "Validation failed: $($case.case_id)" }
    $oracle = excel-to-act step5 oracle --workflow WORKFLOW_DIR --validation $validation.validation | ConvertFrom-Json
    if ($LASTEXITCODE -ne 0) { throw "Native capture failed: $($case.case_id)" }
    $comparison = excel-to-act step5 reconcile --workflow WORKFLOW_DIR --validation $validation.validation --oracle $oracle.artifact --abs-tol 1e-12 --rel-tol 1e-12 | ConvertFrom-Json
    if ($LASTEXITCODE -ne 0) { throw "Reconciliation failed: $($case.case_id)" }
    $caseReports += @("--case-report", $comparison.artifact)
}
excel-to-act step5 finalize-cases --workflow WORKFLOW_DIR @caseReports --exception-report FAULT.json
```

For a finite scalar-output design, use the same fault checks as Studio on either route.

```powershell
excel-to-act step5 run-variations --workflow WORKFLOW_DIR --output-scope
# To resume from existing case receipts, use this command instead.
excel-to-act step5 finalize-cases --workflow WORKFLOW_DIR @caseReports --output-scope
```

With `--output-scope` and no `--exception-report`, both commands reuse matching fault evidence and run missing declared `#N/A` tests for `IFERROR` and `IFNA` in a private Excel copy and isolated Python model. Resuming can therefore require Excel. Keep the receipts with the workflow for delivery.

For other declared faults or manual verification, repeat `--exception-report FILE` once per declared arm. An explicit list must be complete. Neither command fills gaps in that list or replaces invalid evidence. Without `--output-scope`, the CLI still requires explicit receipts for all declared tests. Run each injection in a private copy with macros and external links disabled and in the corresponding generated Python calculation. Keep the ordinary control results intact.

Each JSON report supplies `arm`, `case_id`, `source_sha256`, `bundle_manifest_sha256` (the SHA-256 of the generated manifest file), `cell`, `original_formula`, `forced_cell`, `forced_value`, and `control` with the two ordinary cell values keyed by qualified address. Record the isolated Python `branch_hits` mask of 2 for that site, `excel` and `python` equal to the declared expected result, `match: true` and `included_in_coverage: false`. Missing, duplicate, stale or unrelated probes block acceptance. A dedicated test resolves its gap without changing measured counts. Step 5 records the absolute path and file digest for each arm, even for matching filenames. Step 6 rereads those files and repeats the checks against the current package and reconciled controls.

For scalar outputs and a finite v2 ontology, add `--output-scope` to `step5 run-variations` or `step5 finalize-cases` to use Studio's acceptance policy. The command retains the full ontology and checks every approved request. It follows source dependencies backward from every output and independently reconstructs the branch outcomes. Only exact agreement with the generated decisions and successful active fault tests allow the report. See `output_scope` for the finite denominator and `branch_coverage` for the entire catalog. Unobserved arms remain outside the evidence for this list. Omit the flag for the original full-catalog requirement.

Where input rules are known, the command also runs up to eight new combinations against native Excel and the source interpreter. The separately recorded `supplemental_evidence` does not expand the generated package domain. A failed probe blocks this run. A skipped probe reports its reason. Expanding the supported inputs requires a new design and generated model.

The returned `validation` from `validate` names the execution evidence file; `oracle.artifact` names the matching Excel capture; `reconcile.artifact` names that case's `case_report.json`. Each case receipt records only that request and does not advance Stage 5. `finalize-cases` requires one distinct current passing receipt per approved case and rechecks their source, request, trace, package, native result, and tolerance bindings. It writes one formal `validation_report.json/.md` pair for Agent review followed by actual-human approval by default. A native production workflow with explicit user authorization for this stage can use [delegated approval](#delegated-review). Saved-scenario evidence, fewer cases, or a successful report command cannot replace those decisions. After the formal checkpoint is approved, a native `exact_cases` workflow passes that report directly to Step 6.

Each reconciliation covers only its declared scenario, targets, formulas, and ranges. The workflow is not a general Excel compiler or an all-configuration model; a pass must not be described as broader than the evidence actually compared. Feedback solving or GPU execution requires separate implementation and evidence.

## 6. Package and internally deliver the approved tool

A bundle that only runs the saved scenario reaches standalone Python and numerical verification in Steps 4–5. The current internal delivery path additionally needs a variable-input contract and an exact request covered by the comparison. Do not submit a single saved-scenario report as a delivery comparison.

- **Native `exact_cases` workflow.** After approval, use the current Step 5 `validation_report.json` from `finalize-cases` as `COMPARISON.json` for `step6 candidate`. Skip `bind-comparison`.
- **Attached workflow.** Use the comparison pinned at attachment.
- **Previously approved native workflows with a separate comparison.** Bind the separately verified 32-case `issue45.public_matrix_comparison.v2` file after Step 5 approval. Obtain `APPROVED_SHA256` from the independent verification record described at the start of this guide. Only this route uses the following command.

```powershell
excel-to-act workflow bind-comparison --workflow WORKFLOW_DIR --comparison COMPARISON.json --comparison-sha256 APPROVED_SHA256
```

Then create a candidate for a request covered by that comparison. Use the same workflow directory throughout.

```powershell
excel-to-act step6 tools
excel-to-act step6 candidate --workflow NEW_DIR --version VERSION --request REQUEST.json --comparison COMPARISON.json
excel-to-act workflow status --workflow NEW_DIR
```

Review the exact package JSON/Markdown pair and package ledger. Record Agent approval and then explicit human approval by default with `workflow confirm --workflow NEW_DIR --stage 6 --reviewer agent|human --decision approve --message TEXT` (one reviewer per call). A native production workflow with explicit user authorization for this stage can use [delegated approval](#delegated-review). Smoke success or file presence is not acceptance. After current acceptance, run `excel-to-act step6 deliver --workflow NEW_DIR`. It copies the same package, executes its entry, checks the readback and records a separate effective internal delivery. `step6 revoke --workflow NEW_DIR --reason TEXT` makes it inactive while preserving package files and review records. This command provides internal delivery.

## 7. Create the final report

After current Step 6 acceptance and exact delivery/readback, run `excel-to-act step7 report --workflow NEW_DIR`. The report presents the accepted source, design, validation, provenance, and delivered package record. `step7 skill` and `step7 template` expose its packaged resources. Review the report pair with the Agent first, then obtain explicit human approval by default. A native production workflow with explicit user authorization for this stage can use [delegated approval](#delegated-review).

## Revisions and rejection

Use `excel-to-act workflow status --workflow NEW_DIR` to inspect stage freshness, decisions, effective delivery and the next allowed action. Reject a new package or report with its required return stage, for example:

```powershell
excel-to-act workflow reject --workflow NEW_DIR --stage 7 --reviewer agent --return-to 6 --message "The internal delivery evidence needs correction."
```

The rejected revision remains in history. A rejection routed backward invalidates the downstream path until a revised return-stage report is produced and approved. A changed source, input file, JSON report, Markdown report, or upstream revision also invalidates later approvals. Preserve old evidence; do not overwrite an accepted report or reuse its receipts for a replacement.
