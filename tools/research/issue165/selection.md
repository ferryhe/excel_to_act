# Step 5 research selection contract

`excel_to_act.steps.step4.selection` provides deterministic advice for a
checked plan and the current package. `tools.research.issue165.selection`
connects the policy to explicit native experiments. Formal generation,
native `auto`, fixed-input hybrid, Ruby and external comparison entry points
keep their existing defaults. Formualizer and lifelib remain comparisons.

## Generation

Call `generation_selection(workflow_dir, targets=[...], workflow=...,
backends=..., evidence=..., permitted_dependencies=..., selector=..., bounds=...)`.
Supply workbook-qualified scalar targets. The call revalidates the current
implementation preflight and approved target coordinates and reads the
source-bound formula capability report. The modular Python preflight also
covers operations supplied through approved external cuts. Finite Rust
advice shares the formal Rust trial's checks for CPU intent, external
producers and scalar output shapes. The approved contract needs an exact-case
interface with scalar outputs and no same-request external producers.
Research selector advice
requires a bound integer input domain. CUDA requires explicit dependency
permission. The decision binds the source and plan. A subsequent build
establishes the actual partition, files and variants.

## Native research

Use a freshly generated bundle and its compilation receipt. The trusted
research setup pins the binary digest and the ledger of independently
reconciled variants. Keep the original reconciliations with the ledger. Its
entries bind the exact ordered requests, reference rows, package, variant
and actual execution. The request supplies a mode and hard limits. The
trusted setup supplies the verified artifacts. An advice document does
not authorize a launch.

This example uses the [public loan fixtures](../issue153/README.md) prepared
in `research-run/fixtures`. Use `selector.exe` on Windows.

~~~python
from pathlib import Path
from tools.research.issue153.protocol import file_sha, json_line
from tools.research.issue165.generate import generate
from tools.research.issue165.replay import compile_bundle, read_json
from tools.research.issue165.selection import (
    NativePackage, ResearchSelection, VERIFICATION, verify_candidate,
)

root = Path("research-run")
fixtures = root / "fixtures"
contract = read_json(fixtures / "manifest.json")["C"]["contract"]
source, requests = fixtures / "C/source.xlsx", fixtures / "C/requests.jsonl"
references = {"independent": fixtures / "C/reference.jsonl"}
bundle, binary = root / "bundle", root / "selector"
generate(source, bundle, contract["selector"], contract["targets"], 1, 5)
build = compile_bundle(bundle, binary, "rustc")
package = NativePackage(
    source, bundle, binary, expected_binary=build["binary_sha256"], contract=contract,
)
limits = {"cpu_workers": 1, "memory_bytes": None, "temp_bytes": 8 * 1024**2}
spec = {"mode": "cpu", "variant": "full", "options": {}}
verified = verify_candidate(
    package, spec, requests, references, root / "verify-cpu", constraints=limits,
)
ledger = root / "verified.json"
with ledger.open("xb") as stream:
    stream.write(json_line({
        "schema_version": VERIFICATION,
        "evidence_kind": "independent_reconciliation",
        "incumbent": package.candidate(spec).id,
        "variants": [verified],
    }))
selector = ResearchSelection(package, ledger, file_sha(ledger))
outcome = selector.run(requests, references, root / "selected", constraints=limits)
~~~

`mode` accepts `cpu`, `auto` and `require-device`. A concrete variant ID
is also a hard constraint. `cpu_workers` caps host workers. `device_ordinal`
restricts GPU eligibility, and `device_bytes` caps device working allocation.
The native preflight shares the runner's work-set, schedule and memory-budget
rules. It can observe the requested CUDA device in an explicit experiment.
CPU work and unqualified automatic GPU alternatives need no CUDA initialization.
The optional temporary limit covers the complete research session. It
includes all retained request spools, outputs, native and reconciliation
receipts, staged files and any retained fallback attempt. The preflight
reserves space for all batches. The native runner receives a per-attempt
allowance derived from remaining session space and disk availability.
Budget checks also cover the exact receipt bytes before publication.
The standalone native entry point retains its existing per-attempt budget.

`ResearchSelection.observe(..., variant=...)` captures native preflight for
one explicitly authorised and independently verified variant. It returns an
observation, the measured environment and CPU affinity. It runs no formula
calculations. A run also includes the native observations it used in its
decision. Trusted research setup pins approved saved observation digests in
`ResearchSelection(..., observation_digests=...)`. Keep the pinned digests
separate from untrusted request fields.

`ResearchSelection.suggest(..., observations=...)` starts no selector and
writes no files. It checks each saved observation against its pinned digest,
package, effective variant options, ordered requests and independent
references, session start and length, original limits and captured
environment. Missing or mismatched observations leave the working set
unknown. Supply the same checked inputs and observations to replay a
decision. `batches` covers the first batch and subsequent batches in one
native process. Input validation reads the requests before launch. A
warm-input calibration requires the matching cache starting condition.

For the cumulative objective, pass `workloads={"short": short, "long": long}`
and `frequencies={"short": 20, "long": 10}` to `suggest` or `run`. Each
`Workload` supplies its own request file, independent references, limits,
batch count and pinned preflight observations. Use that class's captured
environment and CPU affinity. Register and verify the same-package variants
for each class, and provide its independently frozen calibration. The
aggregate weights the complete-session means across classes. A concrete
decision still needs applicable evidence for the current request. The
native guard uses only the current class's conditions.

## Versioned records

[Example decisions](selection-example.json) use artificial digests and
synthetic observations.

| Field | Meaning |
| --- | --- |
| `schema_version` | `step5.selection_decision.v1` |
| `stage`, `status` | Generation or runtime, with a suggested or blocked decision |
| `task`, `task_digest` | Source, plan, package and binary where applicable, ordered requests, evidence, output contract, objective, build and cache starting conditions, number of batches, original limits and task features |
| `basis`, `unknown` | Policy and resource rule versions, with unavailable task features recorded as `null` |
| `candidates` | Stable variant IDs, exact modes, layouts and options, eligibility, rejection reasons and whole-session cost evidence |
| `resource` | Host memory scopes, CPU and device limits, work window, original session storage cap, derived per-attempt allowance and required storage |
| `selected`, `fallback` | Suggested variant and any permitted same-package preflight fallback |

Reasons include `stale_or_missing_plan`, `unapproved_targets`,
`unapproved_selector_domain`, `dependency_not_permitted`, `mode_conflict`,
`variant_not_in_current_package`, `different_package`, `unverified_variant`,
`device_ordinal_conflict`, `device_identity_changed`, `device_unavailable`,
`device_budget`, `temporary_budget`, `measurement_unavailable`,
`minimum_working_set_exceeds_budget`, and `working_set_unknown`.
Unavailable or inapplicable comparisons preserve the qualified incumbent.
A qualified CPU alternative may serve when it is the only eligible CPU
route in the package.

`step5.selection_execution.v1` records the advice, live decision, actual
variant, fallback, failure phase, process wall time and native receipts.
The native receipts report actual cache hits, workers, device contribution,
transfers and resource peaks. The session receipt reports retained file bytes
and the largest observed footprint across execution and reconciliation.
Temporary byte estimates remain in the decision. Calculation, transfer, kernel, validation
and write failures are reported as failures. A calibrated pre-work rejection
may retry the unchanged eligible CPU route in a separate fallback directory.
Explicit native research runs reconcile every returned row against the
independent references.

## Comparison scope

`cpu_calibration` replays frozen physical CPU pairs. `physical_calibration`
uses #179 `study.qualify`, including its whole-pair exclusions, replacements
and distinct required controls. Typical-session selection uses medians
of whole-session wall times. Cumulative selection weights average
whole-session wall times by the specified business frequencies. Equal or
incomparable costs retain the incumbent. The current package, output
contract, request set, environment, math implementation, schedule and
resource ranges must match. Native preflight and execution use the same
cache sizing. The calibration binds layout, device capacity, workers, block
rows and in-flight windows jointly. Both arms of the complete accepted
cohort must support the matching schedule. Applicability never builds a
new cohort from a post-hoc subset. The native process checks the observed
resource ranges again before work and as it runs. A single observed value
establishes a point. The frozen arm includes the math provider measured
during capture. Older records without that provider and measurements that
reuse the same workload profile or sessions across frequency classes are
ineligible for ranking. The historical #179 temporary limit is per attempt.
Compare it with the live derived per-attempt allowance and actual native
receipts. The caller's aggregate session cap remains a separate field. The #179 Windows engineering results lack independent B confirmation.
WSL2 did not clear the fastest CPU engineering margin. Native physical
Linux remains unverified. These engineering records do not qualify
automatic CUDA selection.
