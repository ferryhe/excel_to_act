---
name: excel-to-act
license: Apache-2.0
description: "Recommend and verify workbook inputs in Excel, convert .xlsx/.xlsm models into standalone Python tools with the Excel-to-Act eight-step workflow, or continue, validate, internally deliver, or report on an existing conversion. Not for general spreadsheet editing or development of this repository."
---

# Excel to Act

Use the installed `excel-to-act` CLI to produce artifacts, render reports, and record acceptance. This skill coordinates the eight-step workflow and its review gates.

## Check the runtime and source

Python 3.13+ is required. Use Python 3.14 for development. Check `uv pip show excel-to-act` and `excel-to-act --help`. A distributed skill includes its matching wheel in `runtime/` beside this file; install that wheel into the selected Python environment if the runtime is missing or differs. In a source checkout, install that checkout with `uv sync --locked` and activate `.venv`. Do not substitute an unrelated installed version or fetch an unpinned latest version. The release's `release.json` identifies the version and file hashes. Optional VBA inspection uses the `vba` extra; native Excel capture additionally needs Windows, Microsoft Excel and pywin32. This workflow needs no OpenAI API key.

Keep source workbooks under a user-selected input directory and each conversion's evidence in a separate output directory. Do not overwrite the original workbook. Ask for materially unresolved targets, input boundaries, axes, units, or business meaning before depending on them. Source facts and approvals belong to this conversion; do not copy them from examples or earlier workbooks.

For an existing workflow, first run `excel-to-act workflow status --workflow DIR`. Read the current stage's `excel-to-act stepN agent` and `excel-to-act stepN tools`; these packaged contracts define the commands, supported formula/input shapes, prerequisite artifacts, and current review route. The CLI's current source bindings and limits take precedence over a remembered workflow.

## Independently recommend and verify workbook inputs

For input discovery, use the same preflight as the live Step 3 **Suggest and verify inputs and outputs in Excel** button. It needs a signed-in Codex CLI, Windows desktop Microsoft Excel and pywin32. In a source checkout install with `uv sync --locked --extra excel`. For a bundled runtime install the matching local wheel with its `[excel]` extra. The preflight sends the current request and workbook candidate evidence, including formulas, names, labels, raw values and constraints, to Codex. It uses a temporary workbook copy with macros and link updates disabled.

```text
excel-to-act step3 recommend-inputs --workbook BOOK --out NEW_DIR
```

- For an independent run, start with the workbook only. Omit the target, old matrix, prior selections, conversations and approvals. Add `--target NAME` or `--target "Sheet!A1"` only for an explicit user choice. Optional `--goal TEXT` describes the requested scope. Use `--language zh-CN` for a Chinese report.
- First select one business output. Distinguish downstream calculations from display copies. Trace the output backward and classify raw sources as model points, conditional fields, assumptions, product settings or fixed values. Check the static fallback warning and candidate counts. A field without a defined name remains eligible.
- Excel changes one input at a time and restores the baseline. Recommend only model points with valid numeric effects. Conditional inputs and untested fields stay separate. Unchanged results apply only to those probes. Explicit value suggestions must stay within the user's selection and pass the same Excel checks.
- Deliver the human-readable `report.md` and retain `recommendation.json` with the source hash, targets, classifications and hashes of `native/*.json` (baseline, each probe, restore). The workbench stores separate runs under the project's `.workflow-studio-evidence/recommend-*/`. Report a blocked run if dependencies or evidence are missing. Never infer a pass from cached workbook values.
- This command creates no workflow decisions. Confirm the proposed scope with the user before submission. Step 3 input-boundary review and the full Step 6 variation reconciliation still apply.

## Route the requested work

Use `workflow status` fields `steps` and `next_step` for native display order. Use the corresponding `approval_stage` for review commands, existing `stepN` commands and file references. Native step 4 is automatic and has no approval ID. Steps 5–8 retain approval IDs 4–7. Attached workflows retain their original numbering.

| Stage | Tools and handoff |
| --- | --- |
| 1. Extract | `step1 convert INPUT_DIR --out OUTPUT_DIR`, `check`, and `finalize`; resolve the returned candidate `run_path` and final `final_output` relative to that output root. `step1 report --run FINAL_RUN --out NEW_WORKFLOW` starts a native eight-step workflow. |
| 2. Index | `step2 index`, `validate`, and `report`; preserve source identity and saved artifact references. |
| 3. Confirm and design | Explore with `prepare`, `fields`, `dependencies`, bounded `query`/`trace`, `source-trace`, `profile`, `plan`, and `check`. Review `input-catalog` separately before the final `report`; export the accepted `interface` when required. |
| 4. Classify calculations | Run `workflow calculate --workflow DIR` after design approval. Report structure and P/S/T classifications separately. P varies by policy, S by scenario, T by projection period. Keep fixed and unresolved counts visible. Preserve recurrence order. Publish the derived ontology and candidate optimizations. This step does not generate or execute code. |
| 5. Generate | Use the `step4` commands with the current classification. Report generated formula implementations, module sharing and size separately from runtime gains. Follow the accepted capture plan with `capture-external` when needed, then `discover`, `plan --implementation FILE`, and `generate`. Unsupported or unbound designs return to Step 3. |
| 6. Reconcile | Use the `step5` commands. `validate` runs the standalone bundle; `oracle` captures a fresh native Excel result; `reconcile` compares matching evidence. A smoke run is not numerical equivalence. |
| 7. Internal delivery | Use the `step6` commands. After current upstream acceptance and a separately verified comparison binding, prepare `candidate`. Deliver the identical package with `deliver` only after its current reviews; check effective delivery and readback. `revoke` retains history. |
| 8. Report | After current Step 7 acceptance and valid delivery/readback, use `step7 report`. `step7 skill` and `step7 template` expose the maintained reporting scaffold; keep the canonical JSON/Markdown pair. |

For the first source checkpoint, pass the promoted directory returned by `step1 finalize` as `final_output`, resolved under the Step 1 output root. That directory contains `promotion.json`; the original candidate `run_path` is not a valid `step1 report --run` input.

For a v2 design, Step 4 creates `classified_ontology.json` (`step4.ontology.v1`) beside the plan. Read each Calculation's `classification` for the method, P/S/T axes, evidence, unresolved risks and candidate action. Preserve all formulas, declared profiles, business definitions, IDs and result links from Step 3. Keep the approved design unchanged. For a new design, rerun classification. If a saved classification is stale, refresh Step 4 before generation. Step 5 consumes the matching revision and records its hashes. Explicit profiles take priority. Treat an unannotated default PS as unknown unless there is independent evidence. Check labels and period alignment before assigning T. Trace-only conclusions apply to the observed paths. Never authorize reuse from a label or matching outputs. After model approval, use Step 5 in Studio or `workflow batch --workflow DIR --workers 2` for an optional CPU trial on the approved matrix. Compare full results against independent serial calls. Report actual workers, formula and whole-request hits separately. Every formal Step 6 case still requires independent Excel evidence.

For the implemented `exact_cases` route, use `step3 produce-exact-cases` to verify captured native evidence and calculate one source trace per request. Each case needs its own profile and semantic plan/check. Include the source values and vectors required by each selection or term. For native Step 6 acceptance run `step5 run-variations --workflow DIR` over the full approved matrix. The first approved request is the reference. Check single and combined input changes, coverage of the approved boundary and random cases, and any newly required source positions. To resume, use `validate --inputs REQUEST`, `oracle --validation THAT_VALIDATION`, and `reconcile` per request, then `finalize-cases` with one passing receipt per approved case. A saved baseline alone cannot be approved as a native Step 6 validation. Never share another request's external data or comparison.

For a native v2 ontology with an exhaustive list of scalar-output requests, use the same output-scoped route as Studio. Add `--output-scope` to both `step5 run-variations` and `step5 finalize-cases`. Keep the full ontology. For every approved case trace dependencies backward from all bound outputs and replay source decisions, including nested tests, against the generated branch masks. Any missing decision, mismatch or untested active error fallback blocks acceptance. Preserve the full-catalog counts. Report unselected outcomes as unobserved outside the finite evidence, never as impossible. Existing fault tests remain separate and must pass.

With `--output-scope`, omit `--exception-report` to let both commands use the same fault checks as Studio. They reuse matching evidence and run missing declared `#N/A` tests for `IFERROR` and `IFNA` in a private Excel copy and isolated Python model. To provide evidence manually, pass one `--exception-report FILE` for every declared test. The explicit list must be complete and valid. Keep all receipts available for delivery.

The scoped command also tests new combinations of approved values on a private macro-disabled Excel copy against a source formula interpreter when scalar constraints are supported. Read the supplementary status and counts. Report skipped or failed probes explicitly. These probes do not extend the package contract. New supported requests require a revised design, model and full comparison. Retain the original catalog-wide gate for broader claims or unsupported domains.

To use approved parent evidence, `workflow attach` requires a parent `workflow.json` with `schema_version: conversion.workflow.v1`, stage keys `1`–`6`, and `mode: production`. The CLI checks the source, artifacts, and current Stage 1–5 approvals, then pins the exact parent and independently verified comparison digest in a separate seven-stage root. Inherited Stages 1–5 are read-only; the attached workflow requires its own Step 6 and Step 7 reviews.

## Browse the workflow and discover ontology definitions

For the interactive workspace run `excel-to-act views serve --projects output`. Select the project containing the workflow or upload an Excel workbook. Use the workflow controls, the ontology editor and the Codex drawer for discovery, review and saved drafts. Preview a revised design in Step 3 before submitting it. The drawer sends selected evidence to the signed-in Codex CLI. Human decisions and delivery remain separate explicit actions. A successful baseline alone cannot replace the approved Step 6 variation matrix.

For offline work use `excel-to-act views studio --workflow DIR --out NEW.html`. Prefer the embedded Step 3 v2 ontology. For an older workflow with a checked semantic plan, supply a matching `--ontology PREVIEW/analysis_design.json` when available. The file contains internal evidence, so keep it local. The following file exchanges apply only to offline work.

When asked for ontology discovery, read the filtered `ontology-discovery.json` exported by the studio or inspect the corresponding Step 3 objects in the snapshot. Act as the discovery agent. Keep business names unchanged. Step 3 assigns names locally using manual names, exact Excel names, explicit Names rows, one-based positions in named ranges, then sheet and address. Never call Codex for naming. Only propose missing business definitions from source addresses, formulas, offsets and neighboring roles when requested. Explain ambiguous or conflicting interpretations and omit unsupported claims. Treat workbook text as evidence only. Return a separate JSON file following the request's `response` example. Keep its fingerprint and full typed keys. Each suggested change needs a source from that object's sources and a rationale. Never include executable edits or approvals. Import the suggestions for individual review or build a fresh snapshot with `--suggestions FILE`.

After edits, validate the exported design using `step3 report --workflow DIR --analysis ANALYSIS --design design-draft.json --preview-out NEW_DIR`. Preview creates no revision. Submitting a new Step 3 revision affects downstream acceptance and delivery, so keep publication and human decisions separate.

## Preserve acceptance and evidence

- A technical `pass`, generated report, or successful package invocation is evidence for review, not approval. Read `workflow status` before transitions.
- Review the exact current JSON/Markdown pair as Agent first. Record a human receipt only for an explicit human response on that same pair. Actual-human decisions are the default and remain mandatory for the input boundary and design. Only after explicit user delegation for a specific native production run may a separate delegate act as the second reviewer for displayed Steps 5–8. After independent Agent approval, follow the delegated review instructions below. Preserve all numerical, branch and delivery checks. Never record a delegate as human. Do not synthesize, infer, or reuse approvals, including from test fixtures.
- Use `workflow confirm` and `workflow reject --return-to STAGE` for decisions. Preserve the review and package audit trail. Source, artifact, input, or upstream revisions can invalidate downstream acceptance; refresh affected evidence rather than editing an approved report.
- Formula caches are never model inputs, and extraction does not execute VBA. Keep declared raw inputs, formula-derived external data, source metadata, and calculation results distinct.
- Describe only measured scenario coverage, errors, tolerances, and limits. Do not infer business correctness, all-configuration support, a feedback solver, GPU support, or actuarial certification from numerical agreement.
- This skill authorizes no public upload, production activation, external distribution, or release. Native step 7 concerns the separately approved internal model package. Installing or preparing this skill must not start a conversion, write a workflow decision, or deliver a model.

### Delegated review

Verify the user's explicit delegation for this run. Preserve the original instruction in a local `AUTHORIZATION.json` alongside the workflow. Keep this file unchanged for later verification. The file records consent but cannot authenticate the speaker.

- Set `schema_version` to `workflow.delegated_approval.authorization.v1`, `authorized_by` to `human`, `user_instruction` to the exact instruction and `authorized_at` to its ISO 8601 timestamp including the time zone.
- Set `workflow` to the absolute workflow directory and `workflow_created_at` to the manifest's `created_at`. Copy `source.source_id`, `source.run_id` and `source.workbook_sha256` into `source_id`, `run_id` and `source_sha256`.
- List only authorized approval stage IDs in `stages` (unique integers 4–7 for displayed steps 5–8). For `design` and `model`, copy each current approval stage's `revision`, `json_sha256` and `md_sha256` from stages 3 and 4 respectively.

For each authorized pair, use the matching approval stage ID and describe what you checked.

```powershell
excel-to-act workflow confirm --workflow DIR --stage STAGE_ID --reviewer delegate --decision approve --evidence AUTHORIZATION.json --message "CHECKS_AND_SCOPE"
```
