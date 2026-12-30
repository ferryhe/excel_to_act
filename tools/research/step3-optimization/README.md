# Actuarial calculation optimization in Step 3

**English** · [中文](README.zh-CN.md) | Research proposal · 2026-12-28 · [Repository baseline 1179aef](https://github.com/ferryhe/excel_to_act/commit/1179aef0649f833f08f3318e345c53eaed013a36)

> **Update, 30 December 2026.** The [four companion papers and consolidated recommendations](../actuarial-series/README.md) (in Chinese) update the sequence in section 6. The original design, literature and experiments below retain their 28 December baseline.

**Add four independently accessible MCP analysis modules after design submission in Step 3 and before independent review.** The actuary discusses options with the coding agent on the right. The center shows a predefined count table, schedule, device map or program manifest. Each change starts with a diff. After confirmation, Studio saves a revision for review.

The first native GPU experiment should run policies or policy–scenario pairs in parallel while preserving the actuarial order within each path. A host without a suitable GPU can still complete all four analyses and obtain a Rust CPU plan with explicit limitations. This document proposes a design and experiments. The four new tools, views and native CUDA backend have yet to be implemented.

## 1. Integration with the current workflow

[Studio](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/docs/studio.md) has eight steps and seven approval IDs. Step 3 retains human confirmation of the input boundary. A submitted native design with a v2 ontology supports ordering and partitions. The [execution validator](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/steps/step3/execution_design.py) requires each object exactly once, contiguous recurrence groups within one partition, valid same-row precedence and acyclic partition dependencies. Device labels in `step3.execution_plan.v1` express intent, with status `planning_only`.

```mermaid
flowchart TD
  A["Step 3 · Submitted design"] --> B["Agent and read-only MCP"]
  B --> C["Counts"]
  B --> D["Schedule"]
  B --> E["Placement"]
  B --> F["Programs"]
  C --> G["Center · Proposal diff"]
  D --> G
  E --> G
  F --> G
  G --> H{"User decision"}
  H -->|Revise| B
  H -->|Discard| I["Keep current revision"]
  H -->|Confirm submission| J["Studio validates and saves revision"]
  J --> K["Independent review and human approval"]
  K -->|Approved| L["Step 4 classification"]
  L --> M["Step 5 generation and trials · Step 6 reconciliation"]
```

**Avoid a circular dependency.** Step 3 uses the current ontology, formulas, row offsets and submitted scenarios for provisional analysis. Reuse the pure parts of [axis analysis](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/steps/calculation_axes.py), preserve `review` and unknown dependencies, and leave the formal classification record untouched. After approval, [Step 4](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/steps/calculation_plan.py) computes the authoritative classification independently. If it contradicts proposed reuse or ordering, suspend the affected acceleration path, identify the objects and evidence, and return to Step 3 for revision. Preserve the regular Python workflow, legacy projects and seven approval IDs.

The current Studio Rust trial covers a restricted CPU formula subset. The existing [GPU trial](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/docs/gpu-trial-measurement.md) uses PyTorch Jiterator for selected scalar formulas and keeps recurrences on the CPU. Research benchmarks #90 and #94 are separate purpose-built experiments. None establishes readiness of a native CUDA life projection generator.

## 2. Four MCP modules and center views

Give each module independent input validation, analysis, versioned results, a predefined bilingual template and tests. They can share one project-bound MCP server. Any module can open directly, computing read-only prerequisite previews on demand or listing missing evidence. Names below are proposals.

| Module and proposed tool | Question and evidence | Predefined center view | Changes available in conversation |
|---|---|---|---|
| Frequency `analyze_frequency` | Which axes change the result? Inspect input provenance, domains and consumers. | `frequency` shows original, proposed and observed counts, reuse keys and exceptions per object. | Disable reuse, filter preview scenarios or request measurement. |
| Order `analyze_schedule` | What can run concurrently? Read prerequisites, row offsets, seeds and portfolio feedback. | `schedule` shows waves, recurrence groups, time direction and mandatory waits. | Choose a time strategy, regroup or inspect rejected reorderings. |
| Device `analyze_placement` | Which partitions fit the target? Read capabilities, workload, output and budgets. | `placement` compares current and proposed targets, constraints, transfer bytes and missing measurements. | Pin CPU, cap device memory, nominate GPU groups or specify fallback. |
| Program `analyze_program` | How should code be generated? Check operators, types, interfaces and toolchains. | `program` lists Rust functions, CUDA kernels, buffers, build targets, precision and missing evidence. | Choose implementation, thread mapping, candidate block sizes and detail level. |

Keep the eight-step navigator on the left and a **Show in center** action in chat on the right. Reuse Studio tabs, preserve selected objects and allow pinned CPU and hybrid comparisons. All four views share object IDs. Selecting opening in-force should connect its count, recurrence group, device partition and kernel. Ordinary questions leave the view unchanged.

### Example interaction and revision controls

| Actuary in chat | Agent and Studio response |
|---|---|
| “Show premiums recomputed for every scenario.” | Separate the contractual premium per policy from collected premiums. For a time-invariant unit premium, use P or PS depending on scenario sensitivity. Check PT or PST for receipts driven by in-force at each date. |
| “On GPU hosts, move only survival and cash flows. Keep rate matching in Rust.” | Open placement. If that would split a recurrence, show the smallest legal group and affected objects for the user to choose. |
| “Use four CPU cores, disable GPU and keep annual policy results.” | Replan for CPU. Show partition and buffer changes, stale evidence and unsupported items. Preserve prior trials. |
| “I agree with this plan.” | Show a confirmation action tied to the exact diff, project, revision, impact and submission scope. Studio writes only after explicit confirmation. Accepting a discussion draft alone does not submit it. |

[Current MCP](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/interfaces/mcp_server.py) chat queries require opt-in and remain read-only. Reuse `workflow_status`, `search_ontology`, `trace_dependencies` and `read_scenarios`. Extend the `display_artifact` view allowlist and let Studio choose a template from structured results. The agent only returns constrained proposals and view IDs. Keep arbitrary HTML, commands, approvals and hardware probing outside the model’s authority.

The proposed response fragment below represents a CPU-only preview. A `null` measurement is unknown.

```json
{
  "schema": "optimization.preview.v1",
  "binding": {
    "project": "demo", "manifest": "<manifest-hash>", "designRevision": 7,
    "designDigest": "<report-pair>", "boundaryRevision": 2,
    "scenarioSource": "submitted", "scenarioRevision": 7,
    "draftVersion": 4, "profileDigest": "<target-profile>", "outputDigest": "<scope>"
  },
  "view": "placement",
  "objectIds": ["opening", "deaths", "lapses", "closing"],
  "requested": "cpu_only", "candidate": "rust_cpu",
  "actual": null, "observedMs": null, "status": "planning_only",
  "reasons": ["USER_PIN_CPU", "ORDERED_RECURRENCE"],
  "requires": ["operator_coverage", "reconciliation"]
}
```

Each module also records analyzer version, upstream digests, parameters, evidence links and estimation basis. Use submitted scenarios or explicitly labeled drafts without mixing their evidence. A conversational edit yields a new diff. Frequency changes invalidate affected order, placement and program results. A device change rechecks eligibility and programs while preserving valid business dependencies.

**Formal scope.** Scenario filters and output granularity change the research preview only. Drafts cannot supply formal evidence. Changes to official scenarios, input boundaries or deliverable fields must return to the corresponding boundary and design process for submission, review and approval. A smaller test set cannot establish coverage of the original scope.

### Persistence and invalidation

Reuse [Studio open / preview / confirm](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/views/studio_design.py). The current settings validator accepts only `order` and `partitions`, with `id`, `device` and `objects` in each partition. Project legal ordering and CPU/GPU intent into those fields. A separate proposed `optimization.plan.v1` would hold reuse, target constraints, kernel mappings, numeric rules and allowed alternatives, bound by digest to the design report pair. Keep extension fields outside v1.

The existing service rejects unchanged execution settings. A change only to worker count, reuse or kernel choice requires extending change detection and preview verification to cover the extension digest and workload binding, then saving both artifacts atomically. Such edits remain discussion-only until supported. Recheck revision, authorization, input boundary and preview proof on confirmation. Conflicts require a fresh preview. Identical retries must not create duplicate revisions. Review the new design again and retain older classification, generation, reconciliation and delivery records with their applicability marked.

## 3. Frequency and ordering are distinct decisions

Let P count policies, S scenarios and T projection periods. For #94 at 10,000 × 3 × 240, the table shows dense logical positions per formula. Each example assumes the stated dependencies. Actual evaluations require counters.

| Axes | Positions | Treatment |
|---|---:|---|
| fixed | 1 | Python loads fixed rules and validates once per version. |
| P | 10,000 | Rust matches rates and rounds the monthly unit premium once per policy for reuse across scenarios. |
| S | 3 | Prepare stress multipliers once per scenario. |
| T | 240 | Prepare the shared discount and inflation curves in #94 once on CPU. |
| PS | 30,000 | Initial state or final PV per path. Final PV requires aggregation over time. |
| PT | 2,400,000 | Compute elapsed months from starting duration and period to avoid a table read. |
| ST | 720 | When rates vary by scenario, prepare each curve once. |
| PST | 7,200,000 | Carry state forward for deaths, lapses and cash flows. |

**Reuse conditions.** Static axes are candidates. Share only with matching model, effective inputs and table versions, scenario coverage, units, timing, rounding and Excel error semantics. In #94, group identical lapse and mortality shocks separately when preparing monthly rates. Disable reuse across uncertain dynamic references, uncovered branches, volatile formulas and unresolved feedback. Show logical positions, distinct keys, observed evaluations, hits, fallbacks and allocated bytes. Label missing observations as unmeasured.

**Ordering conditions.** Independent nodes in the same wave may run together. Check seeds and row offsets before traversing a recurrence in the required direction. Portfolio dividend feedback requires policy cash flows, a reduction per scenario and an updated common assumption before the next period. Same-period feedback requires a separately defined solver. The current ascending-order validator cannot establish reverse or implicit feedback schedules.

## 4. Setting the Rust and native CUDA scope

Use the execution host, distinguishing the editor, Studio server and future deployment target. An authorized Studio action records CPU resources, GPU availability, driver, free memory, compiler or precompiled artifacts and FP64 checks. MCP reads the dated, versioned profile. A declared remote target supports planning only.

| Condition | Proposed placement | Preflight |
|---|---|---|
| Optional GPU absent, disabled or unknown | Python orchestrates. Use Rust CPU where supported. Identify Python reference paths or blockers elsewhere. | No CUDA installation required. Never report GPU success. |
| Required GPU absent, disabled or unknown | Retain GPU intent and block execution. | List missing evidence. Never silently switch to Rust. |
| GPU present, infrequent or small workload | Compare Rust and GPU cold paths first. | Include initialization and full outputs. Avoid a fixed policy-count cutoff. |
| Resident process, large independent batches | Rust prepares shared inputs. C++/CUDA performs projection and aggregation together. | Reconcile first, then compare full elapsed time and peaks for identical outputs. |
| Insufficient memory or device loss | For memory pressure on a working device, try approved tiles first. If infeasible, use a verified CPU alternative only when allowed. | Block required-GPU jobs if no valid GPU execution remains. Discard partial batches and record actual device, cause and rerun scope. |

Pin objects, worker limits, memory budget, permitted devices and output mode. Hard user constraints precede optimization preferences. Keep coupled recurrences intact. Revalidate capability and trial applicability on hardware changes. Return to preview for alternatives outside the accepted envelope. On numerical mismatch, preserve the first discrepancy and stop acceptance. A CPU rerun cannot erase a failed GPU comparison.

### Center view example · Two plans for the same model

Consider #94 with the recurrence group for opening in-force selected. All four views use the same revision. This illustrative comparison allows four CPU workers on both hosts and assumes no native kernel measurements.

| View | CPU only | GPU available, hybrid allowed |
|---|---|---|
| Counts | 10,000 monthly unit premiums and 30,000 paths. | Same logical counts. Moving the partition should not multiply the work. |
| Schedule | Rust chunks with sequential months per path. | Parallel policies and scenarios. Each thread applies death before lapse each month. |
| Placement | Rates and projections on CPU, no device transfers. | Rust prepares rates. The entire recurrence group goes to GPU. Estimated return is 6.24 MB in the original layout. |
| Program | Rust FP64 chunk function with four workers. | Native FP64 path kernel, initially 128 threads per block. Mark build and reconciliation pending. |

### Code generation and thread mapping

The proposed call chain is `Python → PyO3 → Rust → C ABI → native C++/CUDA`. Python retains an independent reference. Rust manages types, contiguous arrays, tiling and CPU projections. Build an optional CUDA library with nvcc. Its batch interface specifies buffer ownership, dimensions, strides, FP64, synchronization, error status and deallocation. Step 3 emits a program plan only. Source, build records and reproducible trials belong to later generation.

| Native CUDA design | Scope and constraints |
|---|---|
| One thread per policy | Reuse policy inputs across a few scenarios. Iterate over scenarios and months inside each thread. |
| One thread per P × S path | First benchmark. Process active months in order. Write annual totals at year-end and for a final partial year, then return PVs. |
| One or more kernels per period | Reduce and update shared state on device for portfolio feedback. Test CUDA Graphs for repeated launch overhead. |
| Cooperative time processing | Parallelize independent dates directly. Test CUB scans for composable linear transitions. Per-period rounding or dynamic lapse requires separate justification. |

Test columnar policy inputs, grouping by remaining term, fused kernels and rolling accumulation. For adjacent policies, write annual results as `[scenario][year][policy]`. For adjacent scenarios, consider `[period][scenario]` curve storage. Measure sorting, restoration, register spills and transfers. Benchmark policy detail and portfolio summaries separately.

## 5. Measurements, estimates and independent checks

### 5.1 Repository measurements

The 400-case period-by-period CPU prototype in [#71](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue71_cpu/README.md) reduced median warm time by 35.00%. Peak process-tree working set rose 15.96%, exceeding that experiment’s 10% budget. The team discontinued the prototype. Set a separate budget for the new trials.

Warm medians per batch on Windows and an RTX 5080. Both experiments used three cold starts, one first call in a retained process and five warm recomputations. Host values are median warm peaks in Rust / GPU order.

| Model | PyO3 two cores, ms | PyTorch CUDA + CPU, ms | Host MiB |
|---|---:|---:|---:|
| [#90](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue90/report.md) · 10,000 × 4 × 120 | 627 | 1,715 | 133.9 / 965.0 |
| #90 · 100,000 × 4 × 120 | 5,997 | 16,432 | 976.9 / 1,602.5 |
| [#94](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue94/report.md) · 10,000 × 3 × 240 | 8.562 | 5.883 | 64.789 / 933.375 |

For 10,000 policies in #90, the [hybrid path](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue88/gpu_batch.py) returns mortality and discount denominators by period. Host recurrence costs about 1,124 ms and device computation about 19 ms. In #94 the [tensor implementation](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue94/project.py) computes survival, cash flows and aggregates on device. Its 750,000 business values plus IDs require 6.24 MB of downloads. Peak allocated device memory was 646.913 MiB. The [Rust implementation](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue94/projection.rs) spent about 1.850 ms copying results. These different workloads and algorithms cannot establish a language speed ratio.

In #94, cold starts took 562.907 ms on two Rust cores and 1,970.241 ms on GPU. Retained-process first calls took 8.804 and 230.124 ms. Using `first + (N − 1) × warm` with [unrounded medians](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue94/measurements.json) predicts GPU crossover around batch 527 or 84 respectively. These are alternative starting points. Long runs have not verified the estimates. Refit them for native C++/CUDA.

### 5.2 Work estimates for #90

Under the [generator](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue90/workload90.py), zero-based policy p has term `12 + (7p mod 109)`. The 10,000-policy four-scenario batch has 4,800,000 dense path-periods. Retaining the maturity period and skipping later periods leaves 2,639,540, a 45.01% reduction. This requires no relevant subsequent cash flows, errors or detail obligations. Four sets of 120 discount denominators need just 480 entries while preserving exponentiation and division order. Returning six FP64 targets alone would require 1.92 MB versus 76.8 MB of intermediate downloads.

Keep four scenarios adjacent per policy. Within each chunk of 2,000 cases, group 32 paths and pad the last group with zeros. Divide active periods by the sum of `32 × longest term` across groups. The original order gives 64.06%, rising to 97.47% after sorting by term within each chunk. This estimates useful loop positions. It measures neither GPU occupancy nor speedup, and uses a different denominator from 45.01%.

### 5.3 Independent CPU numerical experiment

With Python 3.12, NumPy 2.3.5 and FP64, reconstruct 10,000 policies and four scenarios from Rates!B2:C6 of the [fixture](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tests/fixtures/excel_parity/term_life.xlsx), the [formulas](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue71_cpu/design.py) and the generator above. A scalar per-case reference and a period-wise vector reference agreed on all 240,000 outputs. Use [the comparison rule](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue88/reconcile.py) `math.isclose` with relative and absolute tolerances of 1e-12. These independent CPU results do not rerun native Excel, the generated package, CUB or GPU.

| Variant | Total net cash flow mismatches | PV mismatches | Total mismatched values |
|---|---:|---:|---:|
| Sort by term, stop after maturity, restore order | 0 | 0 | 0 |
| Sequential product of period survival factors | 1,889 | 1,991 | 3,880 |
| Tree prefix product | 1,883 | 1,991 | 3,874 |
| Unit face amount and count scaling | 2,000 | 2,000 | 4,000 |

For predetermined mortality q and lapse l, multiply the initial count by the exclusive prefix product of `(1 − q)(1 − l)` to get opening in-force. The tree test pads 120 factors with eight ones, then uses an up-sweep and down-sweep. Cash flows still accumulate in time order. For the scaling test, project unit face and initial count by age and scenario, look up cumulative amounts at term and multiply by face times count.

The tree mismatches came from 1,991 paths at issue age 39 and scenario index 0. Mortality and premium rates both equal 1.8%. Large amounts cancel in real arithmetic, exposing rounding residuals after reordering multiplication and subtraction. For affine steps `F(x) = ax + b`, successive transformations compose as `(a₂a₁, a₂b₁ + b₂)`. Associativity in real arithmetic permits a tree scan but does not guarantee floating-point agreement. Preserve the original recurrence first. This finding leaves #94’s independent reconciliation intact.

## 6. Experiments and acceptance

**Revised sequence, 30 December.** Freeze the supported scope, error taxonomy and independent checks first. Reuse the kernel from #149 under one Rust host and measure CPU and CUDA with separate build, fresh-process and resident timings. Retain four read-only analyses. Show missing evidence until paired runs on the same machine, output contract and CPU budget justify device selection. Measure net repairs and regressions before widening agent permissions. The table below records the initial proposal. See the [series overview](../actuarial-series/README.md) for the revised priorities.

| Priority | Experiment | Evidence required |
|---|---|---|
| P0 | Four MCP modules, templates and read-only preview | Trace one object across all views. Support offline target planning. Reject stale or cross-project bindings and split recurrences. Exercise concurrent edits and retries. |
| P0 | Step 3 submission and Step 4 checks | Distinguish worker-only changes. Expire outdated links and block affected trials on classification conflicts. |
| P0 | Hold inputs and outputs fixed within each of #90 and #94. Compare Rust on 1, 2, 4 and 8 cores versus native CUDA P and PS | Isolate balancing, reuse, maturity exit, sorting, copies and fusion one at a time. Keep policy and portfolio benchmarks separate. |
| P1 | Hold paths at 30,000 across 10,000 × 3, 1,000 × 30 and 100 × 300 | Build separate references for new scenarios. Test layout, 64/128/256-thread blocks, cold and warm calls, residency and tiling. |
| P2 | Portfolio feedback, long scans and dynamic account values | Verify barriers, maturity month, death before lapse, midyear exit, commissions, stress restoration, near-zero net amounts and rounding. |

First match scenarios, IDs, field order, errors and values. Preserve the first discrepancy. Report signed errors, net portfolio differences and sums of absolute policy differences. Keep each benchmark’s own tolerances, including absolute 1e-6 for #94. Formal acceptance still requires the workflow’s corresponding Excel evidence. For key configurations, target at least 10 independent cold starts and 100 warm calls across processes. Record p50, p95, host working set and device memory peaks.

Time identical inputs through availability of the same ordered results. Report compilation, initialization, packing, sorting, upload, computation, download, restoration and file output separately. Synchronization waits may overlap device events. Inspect launches and transfers with Nsight Systems, then bandwidth, FP64 utilization, divergence and registers with Nsight Compute. Mark a backend verified only after observed execution and successful reconciliation. Show assumptions and outstanding checks for unmeasured options.

## 7. External research and engineering precedents

These sources inform the experiments. Performance figures do not transfer directly between products, hardware or toolchains.

| Source | Application to this project |
|---|---|
| [Harrington et al., High-Performance Reserve Calculations for Life Insurance Portfolios (2013)](https://actuaries.org/app/uploads/2025/08/harrington-dahl-sestoft-christiansen-20130531.pdf) | Sections 4–5 cover the customer–rate-path matrix and interleaving. Compare policy-major and scenario-major layouts. |
| [Actulus / NVIDIA, GPUs and DSLs for Life Insurance Modeling](https://developer.nvidia.com/blog/gpus-dsls-life-insurance-modeling/) | Ordered contract solvers, contract parallelism, sorting and generation on a different language stack. |
| [NVIDIA CUDA Samples · MC_SingleAsianOptionP](https://github.com/NVIDIA/cuda-samples/blob/master/cpp/2_Concepts_and_Techniques/MC_SingleAsianOptionP/src/pricingengine.cu) | C++/CUDA path assignment and in-thread time loops. Try eliminating full path storage for PV-only runs. |
| [NVIDIA CCCL](https://github.com/NVIDIA/cccl) · [CUB BlockScan](https://nvidia.github.io/cccl/unstable/cub/api/classcub_1_1BlockScan.html) | Test block scans, reductions, identity values and carry across tiles. |
| [NikolaiVogl/ActuarialSimulationBenchmarkCuda](https://github.com/NikolaiVogl/ActuarialSimulationBenchmarkCuda) | Aggregation over risks for each event suggests a scenario-level reduction. |
| [doandanhtu/ulp-model-torch](https://github.com/doandanhtu/ulp-model-torch) | PyTorch example of universal-life account values and per-policy versus summary outputs. |
| [CMU · Scans and Linear Recurrences](https://www.cs.cmu.edu/~scandal/alg/scan.html) · [GPU Gems 3, Ch. 39](https://developer.nvidia.com/gpugems/gpugems3/part-vi-gpu-computing/chapter-39-parallel-prefix-sum-scan-cuda) | Associativity, scan depth, work and conditions for time parallelism. |
| [CUDA C++ Best Practices](https://docs.nvidia.com/cuda/cuda-c-best-practices-guide/) · [CUDA Graphs](https://developer.nvidia.com/blog/cuda-graphs/) · [Nsight Compute Roofline](https://developer.nvidia.com/blog/accelerating-hpc-applications-with-nsight-compute-roofline-analysis/) | Test coalescing, repeated launches and bandwidth versus compute limits. |
| [NVIDIA · Floating Point and IEEE 754](https://docs.nvidia.com/cuda/floating-point/index.html) | Test fused multiply-add, reassociation and rounding. |
