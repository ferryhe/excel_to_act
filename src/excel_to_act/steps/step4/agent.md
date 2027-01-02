# Step 4 Agent Contract: Generate the Approved Python Model

For a single fixed saved input with no manual partitions, external capture or variable contract, `step4 generate --workflow DIR --hybrid` adds optional CPU/CUDA placement. It uses the same approved design, discovery, implementation preflight and current calculation plan. The generation smoke runs the CPU entry point. Review this exact revision before isolated hybrid validation.

The native workflow has eight displayed steps and seven review stages. This generator is displayed as Step 5. Attached workflows inherit approved Stage 1–5 evidence as read-only input and review their own Stages 6–7.

Inspect the Step 4 plan from `workflow calculate --workflow DIR` for the current approved design. Review the policy, scenario and projection-period axes, unresolved objects and reuse candidates separately. Check `classified_ontology.json` for v2 designs. Preserve the source programs and recurrence order. Report emitted implementations, shared modules and source bytes separately from measured speed. Do not reclassify a valid revision during generation. After the generated model is approved, `workflow batch --workflow DIR --workers 2` can verify full batch results against serial calls. Keep the independent Excel comparison in displayed Step 6.

Step 4 emits code for the source-bound design accepted at Stage 3 and runs a bounded standalone smoke check. It does not compare results with Excel. It requires both current Stage 3 confirmations under the active workflow's review policy.

Write new instructions, report narration, and generated artifact prose in English. Preserve source values, formulas, identifiers, and immutable provenance verbatim. Only the repository-root `README.md` and `README.zh-CN.md` are approved bilingual documentation exceptions.

This contract is workbook-independent. Obtain all targets, inputs, dimensions, selectors, external boundaries, and equations from the accepted design and confirmed catalog. Do not reuse another workbook's source coordinates, parameter values, vector counts, or approvals. Inspect the tool and adapter capabilities for this design; missing support is a blocker, not permission to assume another model's layout.

Read `step4 tools` and the accepted Stage 3 design report. Confirm that each requested output has a workbook-defined name and a matching logical variable. A bare address used during static exploration does not provide that name.

Use `step4 generate-ruby --workflow DIR --out NEW_DIR` to write standalone Ruby for an approved scalar CPU exact-case bundle. The program accepts the bound JSON requests. It supports scalar arithmetic, comparisons, concatenation, lazy IF, IFERROR and IFNA, bounded SUM, and SUMPRODUCT of scalars and bounded direct rectangles.

1. Check the confirmed catalog, static candidate trace and semantic plan together. If they agree that there are no formula-derived external inputs, proceed directly to discovery. For declared external vectors, first run `step4 capture-external --workflow DIR`. If the design selects a supplied rate file, add `--rate-file RATES.json`. A missing required capture blocks discovery.
2. Run `step4 discover --workflow DIR` to build a fresh active trace from formulas and raw literals. Discovery neither calls Excel nor reads formula caches. Preserve the exact model-scope evidence if the design used a scope file.
3. Bind the current discovery in `step4.active_implementation.v1`. Set `binding.external_capture_sha256` to the capture file digest when required and JSON `null` when no capture was used. Run `step4 plan --workflow DIR --implementation INPUT.json`.

The preflight rechecks the source, current Stage 3/capture/trace bindings, exact equation-family coverage, named references, metadata slots, and execution schedule. It compiles the projected functions and driver in memory and writes `implementation_plan.json/.md`; it does not run the model or advance Stage 4. Only after this preflight passes, run `step4 generate --workflow DIR`. Generation consumes the current preflight and its bound discovery. Normally omit `--trace` to use that trace. If explicitly supplied, `--trace TRACE.json` must be the exact latest passing Stage 4 discovery trace bound by the current implementation preflight; Stage 3 traces and older discovery revisions are rejected. The command rechecks the source workbook, trace, formulas, and stage bindings before writing a new Stage 4 revision. An accepted design without its current semantic plan/check or implementation preflight is blocked; return to Step 3 to finish the modular design, then run `step4 plan`. It compiles the generated files and runs a bounded standalone smoke in a temporary folder without the workbook or project package; this is code-generation evidence, not a native comparison.

Review `generation_report.json/.md` and every file named in `model_manifest.json`, including `model.py`, `pricing.py`, `formula_families.py`, `modular_runtime.py`, the separate input ledgers, and the source map where required. Confirm that formulas are emitted as executable Python, the bundle imports only the Python standard library and its bundled runtime, and raw input values were reread from the unchanged workbook. Formula cells must not appear among raw inputs; saved formula-cache values must never be emitted as constants. Unsupported active formulas, cycles, external references, and unbound inputs must remain blockers.

## Recommend an execution method

Start with workflow status. Use the current Step 4 order recommendation and
formula capability summary when needed. In project MCP, call
`recommend_execution` with `{"request": {...}}`. In Python, call
`excel_to_act.steps.calculation_execution.recommend_execution(root, request)`.
The CLI takes the same request object as JSON.

```text
workflow recommend-execution --workflow DIR --request '{"request_set":"approved","purpose":"explain","detail":"full","engine":"auto"}'
```

The query uses schema `step5.recommend_execution.v1`. `request_set` is
`approved` for the complete current matrix or its exact returned SHA-256.
Optional `manifest` pins the version from workflow status. Set `purpose`
to `explain` or `trial`. `detail` accepts `full` or `summary`. The approved
Python trial always retains cell evidence in original order. `engine` may
be `auto`, `python`, `gpu` or `formualizer`. Set `workers` to 1–4 for a
formal Python trial. Omit `memory_bytes` or use JSON null for automatic
headroom. Set a nonnegative integer byte count for an explicit limit.
`changes` accepts registered input names or qualified scalar coordinates
for an approved combination. It focuses the explanation on that change
against the baseline. Trial execution still uses every approved request.
Return to Step 3 to add an unapproved combination. Input values, arbitrary
code and external request files are outside this request contract.

Explain the user's request, options, evidence and limitations. Report
structural reuse as a candidate, and distinguish existing approvals and
available headroom from observed execution. A new limit, a withdrawn limit
or a changed detail requirement needs another query. The query starts no
model, compilation, device experiment or approval. A project MCP
authorization covers queries only. Studio's exported HTML reports evidence
available at export and requires the live project to check current
conditions. The isolated CUDA work uses a separate grant and the existing
[explicit research entry point](../../../../tools/research/issue165/selection.md).
An explicitly chosen Formualizer comparison follows its existing command
and supports one worker.

Only after an explicit run request and under the existing project approval
and confirmation rules, pass the whole returned `action` to the authorized
Python trial. It contains the recommendation ID, plan digest and original
request. For example, for an action computed with two workers:

```text
workflow batch --workflow DIR --engine python --workers 2 --recommendation 'ACTION_JSON'
```

Studio uses the existing calculation-batch confirmation. A Step 5
conversation preview supplies the worker count and the action as a JSON
string. The controlled execution rechecks the current plan, approval, model
files, complete matrix, resource limits and strategy before running.
A stale recommendation, lost approval or unsatisfied limit blocks work.
Retry with freshly queried evidence. The ordinary manual command and its
existing comparison options are also available without a recommendation.

The resource decision reports the original byte limit, the environment,
the effective common budget and its limiting scopes. The measured caller
footprint and serialized input and layout sizes provide a conservative
startup reservation per process. Windows uses a private-commit ceiling
for the isolated trial process tree. Linux splits an address-space ceiling
across the known trial processes and resource tracker. The two measures
differ and neither is a reported tree peak. Model startup and execution
can still fail under these ceilings. The receipt identifies the strategy
used, comparison counts, pre-execution budget and guard applied. Current
Excel equivalence remains the separate Step 6 validation. See the
[public examples](../../../../tools/research/issue162/README.md) for a
request, a refusal and an actual trial receipt excerpt.

## Modular-model acceptance

For step3.ontology.v2 use the reviewed operator programs for preflight and generation, including each exact-case projection. Confirm that every selected member resolves to one program. Review lookup modes, prior-period seeds, fractional discount timing, aggregation endpoints and names on unselected branches. A legacy report may use the original text compiler. Never replace a missing v2 program with an Excel string.

Review the logical variables and equation families as well as execution. Scalars must remain distinct from time-projection series and age/category tables. A projection variable's initialization, recurrence segments, time lags, and source exceptions belong to one named variable. Emit compact functions, category operations, ordered recurrence loops, and root reductions. Function definitions must follow unique equation families rather than the number of spreadsheet cells.

Keep Excel coordinates in a separate source map and reconciliation adapter. Model equations should use logical variable names and indices. Formula-derived values remain calculations; neither a source cache nor an earlier model result becomes raw input. An unmatched required family blocks modular generation.

The modular emitter keeps business input variables, accepted external vectors, and adapter metadata in separate ledgers. Source coordinates remain in the adapter and source map. Model functions use logical variables and indices. A derived variable may start from accepted axis metadata when the semantic plan declares `source_role: accepted_axis_metadata`. The seed is hash-bound and initialized into its declared logical index. Ordinary source-backed initial conditions remain in the raw ledger. Stage 4 binds the catalog-declared external vectors and shared key axis from an approved macro-disabled Excel rebuild or a supplied rate file. The upstream formulas stay outside the generated model. The input ledger uses no formula caches or earlier model results. For a directly supplied file, use schema `step4.rate_inputs.v1` with `source_sha256`, `scenario_sha256`, ordered `age_keys`, and a `values` object keyed by the approved external variable IDs. Each vector must contain one finite number per age key. When the approved design lists permitted origins, the tool enforces them before acquiring data.

The no-argument entry retains the saved Step 3 guards, including every declared raw input coordinate. A saved-scenario bundle using a supplied rate file also accepts `model.py --rates RATES.json` or `run_model(rates=...)` with the same schema. Direct rate overrides record their own input hash. The Stage 4 smoke covers the bound defaults. A separate `model.py --inputs REQUEST.json` route requires a complete Step 3 interface and an approved fixed-trace support domain. It validates logical input values, axes, ranges, source bindings, same-request external values, and bundle files before calculation. The request contains `inputs` and `external_data`. A different source or unsupported trace requires a reviewed design and bindings.

Do not alter the source workbook or earlier stage artifacts. The smoke does not prove Excel equivalence; Stage 5 separately validates the generated code and a fresh native Excel result. Review the exact Stage 4 report pair and bundle, then record Agent approval with `workflow confirm --workflow DIR --stage 4 --reviewer agent --decision approve --message TEXT`. The second reviewer is an actual human by default. Record human approval only after an explicit response. With explicit user authorization for this native production workflow and Stage 4, use `workflow confirm --workflow DIR --stage 4 --reviewer delegate --decision approve --evidence AUTHORIZATION.json --message TEXT`. Stage 5 requires both current approvals.

A rejection from any reviewer makes that revision ineligible for later approvals. Create a replacement artifact and obtain both approvals again.

## Shared workflow and decision order

Treat `input/` as the source Excel area and `output/` as the home for each new source-bound workflow and its reports. Start a new conversion from the current workbook and user request; never carry case facts or approvals from another workbook or run.

Read `stepN tools` and choose the existing actions that answer this case's open questions. Explore from the source and current bound evidence, inspect each action's checks and outputs, then prepare the paired machine-readable JSON and reader-facing Markdown handoff. Review all files named in the handoff and confirm their source and upstream bindings before asking for a decision. Do not continue when a required check fails or an input is stale.

Before entering a stage, run `workflow status` and verify that the stage is currently permitted and every required upstream decision and artifact is current. A successful tool check, report creation, draft CLI action, or clarification does not itself approve a stage or advance the workflow. Use standalone source-exploration APIs for discovery; record workflow approvals through the source-bound ledger.

Review the exact current JSON/Markdown pair with the Agent first, then obtain the second approval. `workflow confirm` records approvals. Use `workflow reject` with an explicit `--return-to` route for rejection. TypeSafe delegation and live review commands are disabled. The Step 3 input-boundary checkpoint always requires an actual human decision.

Ask the user when target, scope, input kind, axis, units, or business interpretation is materially unresolved. Keep unknown facts marked as unknown; do not turn planning into measured execution or claim checks that did not run.

When a reviewer rejects a report at Stage 4, route it to the responsible current or earlier stage with `workflow reject --workflow DIR --stage 4 --reviewer agent|human --return-to 1|2|3|4 --message TEXT`. Keep rejected history, revise affected reports, rerun checks, and obtain both approvals again before advancing. Inspect `workflow status` after each decision.
