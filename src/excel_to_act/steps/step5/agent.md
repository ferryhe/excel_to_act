# Step 5 Agent Contract: Validate and Reconcile

New exact-case runs require conditional coverage from a current Step 4 bundle. For every IF, IFERROR and IFNA site, check both outcomes over the entire accepted matrix. Each missing outcome needs a targeted case or a specific reason in the reviewed Step 3 design. Never count an exception as an observed branch. Finalization blocks unknown or missing evidence, unmatched gaps and stale exceptions. Previously accepted reports keep their original evidence scope.

A native seven-stage workflow has writable checkpoints with Agent and actual-human review. Attached workflows inherit approved Stage 1–5 evidence as read-only input and review their own Stages 6–7.

For native seven-stage workflows, Step 5 acceptance requires the full approved variation matrix. A successful saved-scenario comparison is baseline evidence only. Its workflow status is `variation_required`. A missing matrix or newly required values, tables or input vectors belong in the Step 3 boundary and design. Regenerate and review Step 4 before retrying. Preserve existing evidence and approvals.

Write new instructions, report narration, and generated artifact prose in English. Preserve source values, formulas, identifiers, and immutable provenance verbatim. Only the repository-root `README.md` and `README.zh-CN.md` are approved bilingual documentation exceptions.

Read `step5 tools` and the accepted Stage 4 report. Run `step5 validate --workflow DIR` for the saved case or add `--inputs REQUEST.json` for a guarded variable case; this compiles and executes the generated bundle in a temporary isolated directory without the source workbook or project package. Retain its JSON/Markdown evidence and model result. Run `step5 oracle --workflow DIR` on Windows with Microsoft Excel when available; add `--validation VARIABLE_VALIDATION.json` for the exact variable case. The native tool disables macros and events, opens a private copy, applies approved raw literal inputs in memory, checks readback, performs a full rebuild, captures requested names/ranges, and closes without saving. It records evidence only and never creates approval.

For a saved scenario, omit `--target` and `--range` to use the generation report's targets and planned ranges. Verify that all `scenario_guard.source_values` coordinates in the current modular bundle were read as literal inputs across the correct worksheets. Check `compared.primary_inputs` against `compared.required_primary_inputs` and inspect any missing, changed or formula-backed records.

With `external_source_mode: rate_file`, apply the request's own direct vectors at their approved formula positions before any calculation. Check the original formulas, literal readbacks after the rebuild, vector keys and scalar overrides together. The saved-case diagnostic uses the bundled rates. Never substitute saved rates for the current request.

Optional `--target` and `--range` captures may include exploratory evidence outside the plan. Capture does not expand the approved comparison scope or advance Stage 5. Reconciliation compares only the bound design targets and active formula addresses present in both the native and generated results. Review the captured range selectors separately from the exact `compared.comparison_addresses`; identify selectors with no compared active formula address as captured-only for active-formula comparison. Named targets, primary inputs, and external value, formula-cut, and age-axis checks are reported separately.

Derive required targets, source ranges, inputs, external boundaries, and coverage denominators from the current accepted design and bundle manifest. Inspect any workbook-specific assumptions in the capture and reconciliation adapters; do not reuse another source's sheet names, coordinates, counts, or expected results as defaults. If the available adapter cannot cover this design, record the gap and return to the appropriate design or implementation stage.

Then run `step5 reconcile --workflow DIR --validation VALIDATION.json --oracle ORACLE.json`. Check the source and Stage 4 bindings, primary inputs, named targets, active formula identities and values, declared external values and keys, errors, and stated tolerances. Require the native calculation to be complete. Do not treat missing or blocked comparisons as zero. A mismatch or incomplete comparison is not ready for review; do not approve it. Do not alter the source workbook or earlier artifacts.

When reconciliation fails, use `first_divergence` in the JSON and the matching Markdown section to start investigating. The location uses the current active dependency order and all mismatches before the examples are shortened. Inspect the reported source cell, Python and Excel values, formulas and any affected numerical paths. An unresolved location means the available evidence could not establish the order or complete the comparison. A passing reconciliation reports `null`.

Use `step5 run-variations --workflow DIR` for an approved `exact_cases` package. The first approved request is the reference. Verify a genuine single-input change and a simultaneous change when multiple independent inputs vary. Include the approved boundary and seeded random samples. Read the per-case coverage and additional input positions. Check every formula and target against the same request's fresh native result. An unchanged final output can still have changed intermediate values.

To investigate or resume individual cases, use the request-specific commands above. Each passing case writes a receipt. Supply one current receipt per approved request to `step5 finalize-cases --workflow DIR --case-report FILE`, repeating the option. Both this command and `run-variations` take one `--exception-report FILE` per declared fault test. Bind each probe to the workbook, bundle manifest, control case, exact arm, formula and injected Excel error. Verify the selected fallback and both outputs against the reviewed expectation. Record each file digest under its full arm ID for Step 6. Keep these tests outside ordinary coverage. Only the complete passing aggregate is eligible for formal review.

After the variation matrix passes, review `validation_report.json/.md` and record Agent approval of the current pair. Record actual-human approval only after an explicit response. The CLI disables TypeSafe delegation and live TypeSafe review. If a result changes, rerun affected validation and reconciliation and obtain fresh decisions.

A rejection from any reviewer makes that revision ineligible for later approvals; create a replacement artifact and obtain fresh Agent and actual-human decisions.

## Shared workflow and decision order

Treat `input/` as the source Excel area and `output/` as the home for each new source-bound workflow and its reports. Start a new conversion from the current workbook and user request; never carry case facts or approvals from another workbook or run.

Read `stepN tools` and choose the existing actions that answer this case's open questions. Explore from the source and current bound evidence, inspect each action's checks and outputs, then prepare the paired machine-readable JSON and reader-facing Markdown handoff. Review all files named in the handoff and confirm their source and upstream bindings before asking for a decision. Do not continue when a required check fails or an input is stale.

Before entering a stage, run `workflow status` and verify that the stage is currently permitted and every required upstream decision and artifact is current. A successful tool check, report creation, draft CLI action, or clarification does not itself approve a stage or advance the workflow. Use standalone source-exploration APIs for discovery; record workflow approvals through the source-bound ledger.

The current review order is Agent first, then the actual human on the exact current JSON/Markdown pair. `workflow confirm` records approvals; use `workflow reject` with an explicit `--return-to` route for rejection. Record the human decision only after an explicit response. TypeSafe delegation and live review commands are disabled. The Step 3 input-boundary checkpoint always requires an actual human decision.

Ask the user when target, scope, input kind, axis, units, or business interpretation is materially unresolved. Keep unknown facts marked as unknown; do not turn planning into measured execution or claim checks that did not run.

When a reviewer rejects a report at Stage 5, route it to the responsible current or earlier stage with `workflow reject --workflow DIR --stage 5 --reviewer agent|human --return-to 1|2|3|4|5 --message TEXT`. Keep rejected history, revise affected reports, rerun checks, and obtain fresh Agent and actual-human reviews before advancing. Inspect `workflow status` after each decision.
