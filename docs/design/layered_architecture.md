# Current architecture and evidence boundaries

The native workflow displays eight steps. Seven stages have review IDs. Between design and generation, Step 4 classifies calculations and records optimization candidates automatically. The table below uses the stable review IDs, so stages 4–7 appear as steps 5–8 in Studio. An attached workflow pins approved Stage 1–5 evidence from a production `conversion.workflow.v1` parent as read-only input and reviews its own Stages 6–7. Each stage's `agent.md` defines the Agent contract and `tools/` provides the catalog used by `excel-to-act stepN tools`.

Implementation paths in the tables are relative to `src/excel_to_act/` unless they begin with another repository path.

## Review stages and automatic planning

| Review ID | Main implementation | Inputs and outputs | Boundary |
| --- | --- | --- | --- |
| 1 · Extract and preserve | `steps/step1/workflow.py`, `source_scan.py`, `checkpoint.py` | Workbook files become source facts, inventories, preserved package parts, quality checks and a source handoff/checkpoint consumed by Step 2. | Records source content and measured extraction limits. It does not assign business meaning, recalculate formulas, or run macros. |
| 2 · Index and read | `steps/step2/workflow.py`, `prepare.py`, `query.py`, `trace.py`, `checkpoint.py`; `views/` and `graph/` | A checked Step 1 handoff becomes a source-bound index and reading bundle. Query and trace return bounded evidence packets consumed by Step 3. | Performs deterministic navigation and supported static reference tracing, not semantic interpretation or runtime verification. |
| 3 · Analyze and design | `steps/step3/workflow.py`, `input_boundary.py`, `exploration.py`, `calculation.py`, `design.py`, `semantic.py`, `profiling.py` | Uses the requested results and accepted upstream evidence to describe targets, input boundaries, source paths, variables, equations, modules, and execution order. The accepted design and catalog feed Step 4. | Produces design and static analysis evidence; it does not calculate formulas or establish numerical equivalence. Input-boundary confirmation remains a distinct human decision. |
| Automatic · Plan calculations | `steps/calculation_plan.py`, `calculation.py`, `calculation_axes.py` | Classifies calculations by formula structure and policy, scenario and time dependencies. Adds classifications to a derived ontology bound to the approved design. | Generation checks the plan. Runtime reuse and CPU trials require separate evidence. |
| 4 · Generate | `steps/step4/discovery.py`, `implementation.py`, `generator.py`, `modular_bundle.py` | Consumes the accepted design and catalog, checks current semantic and implementation coverage, and emits a modular standalone Python bundle with source maps and generation evidence for Step 5. No per-cell generation path is available. | A bounded bundle smoke check proves that the generated package runs in isolation. It is not a native Excel comparison; supported formula and adapter limits remain source-specific. |
| 5 · Validate and reconcile | `steps/step5/workflow.py` and `steps/step5/native_excel_oracle.ps1` | Validates the generated bundle, captures a fresh native Excel result when available, and compares declared outputs and supported evidence against the current design. Its reports feed Step 6. | Standalone execution, native calculation, and comparison are separate evidence. Only recorded comparison scope supports a reconciliation claim; the commands do not record approval. |
| 6 · Internal delivery | `steps/seven_stage.py` and `steps/step6/tools/catalog.py` | Stages the exact approved Step 4 bundle and writes a review pair bound to its version, internal permission, interface, dependencies, assets, smoke, and matching comparison. After current Agent and human approval, copies the same package and records actual entry readback. | Each package requires its own acceptance. Smoke alone is not acceptance; failed or stale delivery has no effective pointer. |
| 7 · Final report | `steps/step7/workflow.py` and the Step 7 report skill/template | Consumes approved Stage 1–6 evidence and exact delivery/readback, and presents results, provenance, coverage, limits, and run instructions. | Report generation creates a review pair; it does not approve the report or activate production. |

## Cross-stage services

- `interfaces/cli.py` connects user commands to the stage workflows. Each `steps/stepN/tools/` package supplies its current tool catalog, and each stage's `agent.md` describes how to use it.
- `steps/conversion_workflow.py` stores stage revisions, upstream freshness, review decisions, and return routes in the source-bound workflow. A successful command or report does not itself approve a stage.
- `schemas/` defines shared artifact contracts. `store/` and stage-local writers persist evidence and provenance. Human report renderers present evidence; they do not create new formula or comparison results.
- Data moves from preserved source facts to indexed evidence, reviewed design, generated code, validation results, and the final handoff. A downstream interpretation does not alter its source evidence.

The standalone `excel-to-act inspect` path provides exploratory analysis and optional numerical checks. Workflow acceptance is recorded separately in the source-bound ledger.

## Evidence distinctions

Source formulas and saved caches are distinct facts. Static references do not prove runtime behavior. Step 3 design is planning evidence; Step 4 smoke evidence is generated-code execution; Step 5 native capture and reconciliation are separate, source- and target-bound evidence. A passed technical check is not formal acceptance, and a tested scenario does not certify every configuration or workbook feature.
