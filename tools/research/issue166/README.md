# Issue 166 research trials

These tools exercise one temporary Python expression in a saved scenario. Run them from the
checkout with its installed Python. Use a reviewed, source-bound modular bundle with one
unshared scalar formula family at the proposed cell. Attached, hybrid, external-capture and
variable-interface packages are outside this trial. Test input changes and restoration in
separately pinned saved-scenario cases. Use the formal approved variation matrix for delivery.

## Run a development case

```sh
python -m tools.research.issue166.trial --request request.json --scratch SCRATCH --out NEW-RECEIPT.json
```

The request has an absolute `workflow` path, an `authorization` file reference and
`arm` (`A`, `B` or `C`). A file reference contains an absolute `path` and its
`sha256`. The authorizing verifier supplies the file and expected digest.

| Authorization field | Required value |
| --- | --- |
| `schema_version` | `issue166.authorization.v1` |
| `audience` | `development` for approved development material, `verifier` for held-out observations |
| `disposition` | `candidate_expression`. Other dispositions route to design, shared parsing or normal generation |
| `address` | One pre-authorized qualified formula-cell address |
| `report` | Current saved-scenario `step5 reconcile` report reference |
| `reference` | Independent-reference file reference |
| `inject` | `true` only for an explicitly simulated workflow with a registered fault |
| `injection_sha256` | Development-only. Required when `inject` is `true`. SHA-256 of `conversion_workflow.json_bytes` of the authorized expression |
| `budget` | `rounds` 1–2, `seconds` 1–120, `memory_bytes` at most 1,610,612,736, `paid_calls` 0 |

An independent reference uses schema `issue166.independent_reference.v1`. Its `binding`
pins `source`, `design`, `trace` and `scenario` SHA-256 digests. State reference
availability with `status` equal to `complete`, `missing` or `conflict`. For a
complete reference include typed `cells` and `targets` covering every active formula
and approved target. Trial values must meet the recorded tolerance against both sources.
Include independently checked `paths` in the Step 5 observation
format. Include business quantities at the point they are established. For example,
check both survivor lapse and ending in-force when ending in-force can hide an error in
lapse. Capture inputs and reference values before running a trial.

A synthetic request may include a pre-registered `injection` expression. Arm A locates
the first supported development difference. Arm B tries the frozen outer-operator rule.
Arm C starts from the same A and runs the same rule before considering a structured
`proposal`. An original pass, ambiguous location, missing input or observation,
reference disagreement or unsuitable mapping stops the trial. Candidate results include
the attempted and selected product digests. Temporary runs use a controlled subprocess
and discard generated bundles on exit. Windows caps the job's private commit. The
Linux implementation uses a cgroup when available and otherwise separates the two
address-space limits.

A proposal repeats the diagnostic `address`, `outputs`, `dependencies` and exact
`bindings` and includes `original`, `candidate`, `rationale`, `counterexample`
and `falsification`. Only compiler nodes are accepted. `{"op":"source"}` selects the
approved expression. `{"op":"operand","path":[0]}` selects a child of that expression
using zero-based indexes. A binary arithmetic or comparison operator takes two
`args`. `{"op":"unit"}` is the structural constant 1. The `with_args` operation
uses an approved IF, INDEX or other supported call at `path` and substitutes checked
`args` of the same arity. Arbitrary functions, references, literals, code and paths
are outside this contract.

## Freeze and score the verifier's experiment

Keep the private workbooks, references, outputs and score inputs in the verifier's
workspace. Freeze the source clusters, case order, input changes, costs and observation
criteria before any repair. Keep near duplicates on one side of the split. Record a
common rule, diagnosis, proposal method and budget for B and C. Freeze products and
fallback using `experiment.stage_arms` and `experiment.seal`. Run sealed products in
the registered random arm order, in separate temporary directories. A keeps the
original, B falls back to A, and C falls back to B. A C proposal must have a different
artifact from both the original and the rule. When C has no distinct proposal, use the
registered fallback. Decide fallback on the development set before looking at held-out
outcomes.

A verifier request can replay an already frozen overlay. The independently hash-pinned
authorization includes a replay object with the exact arm, overlay_sha256 and
injection_sha256. Compute the two digests from conversion_workflow.json_bytes of
the frozen expressions. Use null for an absent expression. The request carries the
actual expressions that the verifier authorized. The tool checks those pins before
reading workflow evidence.
No proposal callback runs in verifier mode. Program requests
travel over a pipe, model stdout and stderr are discarded, and the exported trial
receipt contains only binding digests and outcome counts. This is an application
boundary on a shared host. Keep any general-purpose proposer outside the verification
environment.

The experiment registration is a synthetic study with a `registration_sha256`,
`source_limit`, absolute `scoring_directory`, and `rows` keyed by anonymous `id`
with a `cluster`, registered random `order`, and optional `split` or preregistered
`weight`. The frozen `policy` specifies hashes of the `converter`, `rules`,
`projection` and `offline_proposer`, the full verifier budget, and the fallback string
`B-to-A,C-to-B`. The scorer expects verifier outcomes indexed by arm and phase for each
workbook. Each record contains the sealed artifact digest, status, major-error flag
and measured phase cost in seconds. A copied observation within one arm can have zero
incremental phase cost. A later zero-cost or unmeasured phase for an already measured
product in the same arm must use that arm's latest measured status and major-error
flag for the product. Use null for an unmeasured phase and supply all three measured
arm totals with costs. Separate measured executions keep their own outcomes, including
across arms that run the same product. The final decision for signoff and comparison
keeps any major error or original-correct regression observed on that arm's selected
product, including when a later measured run passes. Count a workbook as passing only when every preregistered case, business
invariant, material amount, typed error, branch and lookup observation passes. Measure
arm costs in seconds, including failed attempts and fallback. A recorded whole-arm
total above its registered cap gives a timeout in paired scoring. The report retains
the raw phase outcomes and measured elapsed cost. Keep lack of reference, conflict,
refusal, timeout, abandonment and missing runtime results distinct. Proposal regressions
count explicit regressions and observed silent errors on originally passing workbooks.
The report counts major errors separately.

```sh
python -m tools.research.issue166.experiment --registration REG.json --seal SEAL.json --results PRIVATE.json --out REGISTERED-SCORE
python -m tools.research.issue166.experiment --registration REG.json --seal SEAL.json --invalidate --out REGISTERED-SCORE
```

Use `experiment.read_score` to read the current result. Invalidation takes priority
over an old score and requires a newly registered study with unseen sources. The
small synthetic experiment reports paired counts and finite-sample bounds for C versus B
and C versus A. The weighted net estimate uses only the eligible complete pairs, and
reports their combined weight separately from reference gaps and unpaired rows. The
synthetic results support no estimate for the missing pairs or the production population.

The original ten-expression experiment is independent of this protocol. Replay its
saved answer with `tools/research/actuarial-series/repair.py` and use fresh desktop
Excel full calculation for native figures. Label saved responses, live model calls,
worksheet observations and independent business arithmetic separately.
