# When Fewer Formula Evaluations Take Longer: Validating CPU and GPU Optimisations for Life Insurance Cash Flows

Research manuscript · 1 January 2027 · [Evidence and replication materials](#data-and-replication)

## Abstract

Policy maturity can end insurance cover before the final claim payment or expense is due. An early exit from a cash flow projection can therefore omit a payment or suppress an error. We study how to identify periods that can be skipped while preserving observable state, and how to measure the cost of doing so. In a constructed set of 212 admissible boundary cases, stopping at maturity produced 184 discrepancies against an independently specified event schedule, including 68 missed errors. A dependency-based stopping rule matched the schedule in all 212 cases. A separate implementation study compared three schedules in a Rust executable on CPU and CUDA. For ten million requests, enabling truncation in the segmented CUDA schedule avoided approximately 3.01 billion original formula dispatches. Median end-to-end time nevertheless rose from 29.497 to 87.136 seconds. These measurements distinguish reduced formula dispatch from improved throughput. They concern a particular implementation and workload, leaving the hardware mechanism and the conditions for selecting a device open.

**Keywords** · actuarial computation, cash flow projection, dependency analysis, translation validation, parallel execution

## 1. The last month of a policy

A contract matures in December. A claim recorded at maturity is payable in February. The January coverage balance is zero. A projection that treats the first zero balance as permission to stop can reproduce December's closing exposure, omit the February payment and overstate the present value of the insurer's net cash flows. An implementation that continues to visit every month may perform unnecessary work. How can a compiler distinguish these cases, and what is the value of doing so?

Harrington et al. (2013) examined specialised code generation, contract grouping and memory layout for life insurance reserve calculations. Gan (2025) places such methods in the wider development of actuarial software. We study discrete monthly recurrences obtained from spreadsheets. An implementation must preserve the identity of a lookup, the timing of conditional payments and the behaviour of an expression that can fail. Each constrains the schedule available to a parallel implementation.

We combine an exact, reproducible counterexample with a retrospective analysis of a generated program. The first study tests whether a rule can omit work without losing contractual events. The second compares the cost of introducing a segmented schedule with the cost of taking the jumps it enables. The two studies have different models and measurement units. We use the first to specify what must survive an optimisation and the second to test a performance claim.

## 2. A contract for omitting work

### 2.1 Dependencies and observations

For policy $p$, scenario $s$ and month $t$, write the state transition and cash flow as

$$
(x_{p,s,t}, c_{p,s,t})=F_t(x_{p,s,t-1}, u_p, v_s, w_t).
$$

Here $u_p$ denotes policy data, $v_s$ scenario assumptions and $w_t$ time-dependent inputs. Paths may run independently only in the absence of cross-path dependencies such as portfolio-wide allocations. Within a path, a month that reads the preceding balance must follow its producer. A premium depending only on $u_p$ may be reused across scenarios. A premium that also reads a mortality shock requires that shock in the reuse decision.

Let $O$ include all requested amounts in order, identifiers, duplicate request positions, state read later and the first observable failure. Write $P_{1:k}$ for the original computation through month $k$ and $C_k$ for its proposed replacement of the remaining work. For a set of admissible requests $D$, a valid cut must satisfy

$$
O(C_k(P_{1:k}(d))) = O(P_{1:T}(d)),\qquad d\in D.
$$

The equality is exact for event order, identifiers, error positions and discrete decisions. For numerical outputs it represents the agreed comparison at the specified precision. If a coarser scheduling unit extends the cut to a later month, the same condition must hold there. A closing routine that credits an unpaid claim at its future payment date must stop crediting it once the ordinary loop has paid it.

A useful construction traces each observation backwards. For each required update $v$, find an upper bound $h_v$ on the last month when omitting it could affect the observation, allowing for any proven reconstruction. The maximum of the bounds is a conservative horizon. Retain all periods when a dependency is unknown. If a known liability lies beyond the model's horizon, the model needs an explicit terminal treatment or a longer projection.

### 2.2 A negative control for reuse

In a separate [synthetic calculation](performance.py), 200 policies were evaluated under three scenarios with 25 amounts per path. Replacing the mortality multiplier in every lookup with the baseline multiplier simulated an omitted cache dependency. One scenario changed surrender alone, so it could not expose the omission. The mortality stress did. At an absolute threshold of $10^{-6}$, 200 of 600 paths and 2,890 of 15,000 amounts differed. The maximum absolute difference was 287.52 currency units.

Matching values in the first two scenarios would have provided attractive but misleading evidence for reuse. The example explains why our comparison retains a reference external to the optimised schedule. Following the principle of translation validation (Pnueli, Siegel and Singerman, 1998), we ask what can be checked for a particular transformation. The empirical checks below do not establish compiler correctness for arbitrary workbooks.

## 3. Study I. How much of the tail is necessary?

### 3.1 Events and reference calculation

The [public experiment](horizon.py) projects 240 months at an effective monthly rate of 1%. A policy pays 10 each month through maturity $M$, incurs commission of 3 in month one and pays a maturity benefit of 70. An optional additional claim of 40 is registered at maturity and paid after a lag $d$. Subsequent service expenses are 2 per month for $f$ months. An optional guard deliberately raises a division-by-zero error in month $M+2$ when enabled.

The monthly implementation tracks active status and the pending claim date. It accumulates 20 annual net amounts and four component present values. It calculates net present value from those components. A separately written reference enumerates dated events and discounts each amount $A_t$ as $A_t(100/101)^t$. It adds the signed values directly. Both use exact rational arithmetic. The reference shares the researchers and contractual assumptions with the recurrence but uses neither its state updates nor its stopping decision.

Each normal observation contains two identifiers and 25 amounts. An error observation instead records the identifiers, the error category and the first failing month. For a known path in this experiment the last necessary month is

$$
H=M+\max(d, f, 2I),
$$

where an absent claim contributes zero lag and $I$ is one for an enabled error guard and zero otherwise. The guard is known at entry. For an additional example with an unanalysed expense rule, the implementation retains all 240 months. This simple expression depends on the stated event model.

### 3.2 Boundary design

We crossed eight maturities (1, 11, 12, 13, 237, 238, 239 and 240), four claim settings (absent, immediate, one or two months late), three fee durations (0, 1 and 3) and three guard settings (absent, disabled, enabled). Of 288 combinations, 76 were rejected because the declared event or guard schedule extended past month 240. Domain validation requires room for a declared guard even when disabled. The disabled guard can subsequently be skipped.

The three strategies were a full projection, a cut immediately after maturity and a cut at $H$. A selected error ends execution at its first occurrence. We compared complete observations with the event reference and separately checked active status and the pending claim date for the dependency-based rule.

**Table 1. Exact comparisons on the same 212 admissible cases.**

| Schedule | Months visited | Discrepant observations | Expected errors missed |
|---|---:|---:|---:|
| Full projection | 39,888 | 0 | 0 |
| Through maturity | 17,490 | 184 | 68 |
| Through the dependency horizon | 17,846 | 0 | 0 |

The dependency rule visited 356 more months than the maturity rule. It retained the 68 errors and corrected the other 116 discrepancies. Compared with the full schedule it avoided 22,042 visits. This is a count of monthly updates, with no assumed conversion to elapsed time.

For a concrete boundary case, a policy maturing in month 12 has first-year net cash flow of $120-3-70=47$ before the additional claim. Immediate payment reduces it to 7. Payment two months later leaves 47 in year one and contributes −40 in year two. Using the first scenario's stopping month for both paths drops the entire second-year payment. The difference survives aggregation by year and changes the present value.

## 4. Study II. The cost of jumping past formula instructions

### 4.1 Generated schedules

We reanalysed the [native selector experiment](https://github.com/ferryhe/excel_to_act/pull/184) at [revision a550fd5](https://github.com/ferryhe/excel_to_act/tree/a550fd520c9a8e7974d63bd86b7cb0f2d3d992ec). A bounded integer selects a request from the workbook. The generator records bound expressions, their ordered result slots, the source coordinates and the requested targets. The Rust executable offers explicit CPU and CUDA modes. In CUDA mode an individual thread follows the dependency order within its request. The experiment concerns this particular research entry point.

A segment begins at a guard whose inactive branch writes positive zero. Following operations qualify only when the implementation can establish their effect under that guard, including the finiteness of factors where needed. A jump reconstructs written slots required by subsequent instructions. For example, multiplication by a negative value can produce negative zero. Clearing only the final output would also risk reusing state left by an earlier, longer request.

The compiler retains observations, lookbacks, reductions and operations that can still fail. For an unknown bound the relevant instructions execute in full. Device failures are replayed in the original order to identify the first visible error. The [public replay materials](../issue177/README.md) include a reservoir example with shutdown, restart and terminal lookback. It exercises state handling outside insurance. It does not reproduce the insurance benchmark timings.

Three schedules isolate two changes.

| Schedule | Segment structure | Jump allowed | Purpose |
|---|---|---|---|
| F, `full` | Original program | No | Existing cost and output |
| S, `segment-full` | Added | No | Cost of restructuring |
| J, `segmented` | Added | Yes | Incremental effect of skipping and reconstructing |

The contrast J versus S holds the segment structure fixed. J versus F answers whether the complete change should replace the existing implementation. The counter for skipped instructions counts original formula writes bypassed. It excludes the additional control markers and reconstruction writes. Neither a formula dispatch nor a monthly visit is a processor instruction.

### 4.2 Timing and numerical checks

The experiment used 10,000 policies under three scenarios and 100,000 policies under 100 scenarios. At each scale the same machine, logical CPU budget, ordered requests and output requirements were used across schedules. Six fresh-process runs per configuration were interleaved. Timing included startup, production of the complete ordered file and exit. The first run was reported separately. Each remaining observation still includes a process launch.

The two workloads wrote to different storage systems, a Windows mount and a Linux volume respectively. We compare schedules within each workload. We separate device event duration from end-to-end elapsed time following the measurement distinction in the [CUDA Best Practices Guide](https://docs.nvidia.com/cuda/cuda-c-best-practices-guide/index.html#timing).

The experiment checked two identifiers and 25 amounts per request against a frozen independent reference. Reported maximum absolute discrepancies were $4.729\times10^{-10}$ and $6.112\times10^{-10}$ at the two scales. A separate [earlier validation](https://github.com/ferryhe/excel_to_act/pull/174) compared 750,000 amounts in the smaller workload against freshly recalculated Excel, with maximum absolute discrepancy $3.64\times10^{-11}$ for both Rust paths. This earlier test cannot certify the later segmented variants. No fresh ten-million-row Excel calculation was reported.

### 4.3 Results

**Table 2. End-to-end seconds. Each entry gives the median of the last five launches and their observed range.**

| Requests | Backend | F | S | J |
|---:|---|---:|---:|---:|
| 30,000 | CPU | 0.579 [0.469, 1.357] | 0.578 [0.577, 2.588] | 0.675 [0.472, 1.522] |
| 30,000 | CUDA | 0.928 [0.776, 1.135] | 0.729 [0.677, 0.877] | 0.934 [0.773, 1.285] |
| 10,000,000 | CPU | 89.008 [88.458, 103.798] | 88.764 [87.611, 103.275] | 89.710 [88.766, 102.481] |
| 10,000,000 | CUDA | 28.761 [27.214, 29.523] | 29.497 [29.145, 33.029] | 87.136 [81.997, 98.146] |

For ten million requests, J bypassed approximately 3.01 billion original formula dispatches on each backend. On the CPU the J/S ratio of medians was 1.01. On CUDA it was 2.95, an increase of 57.639 seconds. The median change from F to S on CUDA was only 0.736 seconds. Thus the main observed increase appears when jumps are enabled. At the same scale, the median CUDA event duration rose from 9.289 to 62.324 seconds.

The larger CUDA contrast is visible without assuming a particular pairing. Let $t_J$ and $t_S$ be any two of the five respective reported observations. Then

$$
\frac{t_J}{t_S}\geq\frac{81.997}{33.029}>2.48.
$$

This lower bound describes the reported runs only. It is neither a population confidence bound nor an estimate of the median paired ratio. The ranges for the smaller workloads overlap. The first large CUDA launches took 82.995, 52.085 and 104.795 seconds for F, S and J respectively. Removing startup from the interpretation of Table 2 would be unwarranted.

## 5. Implications for execution policy

The synthetic example and the implementation study suggest two separate acceptance decisions. First, can the candidate preserve the required observations? Second, under the deployment workload, is it preferable to the fastest eligible alternative? The maturity rule fails the first question. The tested segmented CUDA variant preserved the checked amounts but failed the experiment's 10% improvement criterion. The original full schedule remained the default.

An independent [reuse experiment](https://github.com/ferryhe/excel_to_act/pull/182) provides a second reason to avoid dispatch count as a selection metric. On its own workload, Rust cold-process medians increased from 0.781 to 1.026 seconds when reuse was enabled. A reduction in table lookups can coexist with additional bookkeeping. These measurements concern different trials and cannot be added to Table 2.

Program lifetime further changes the decision. In the earlier [one-logical-CPU comparison](https://github.com/ferryhe/excel_to_act/pull/174), the first fresh launch took 0.359 seconds on Rust CPU and 0.611 seconds on Rust CUDA. Median subsequent batches in resident sessions took 0.350 and 0.135 seconds respectively. The two timing boundaries differ. Estimating a break-even batch count requires whole-session observations with matched output handling.

## 6. Threats to validity and next experiment

The 212 cases intentionally concentrate on boundaries. They cannot estimate the prevalence of unsafe termination in an insurance portfolio. The event schedule is independent of the recurrence code but shares its interpretation of benefits. A reviewer with access to actual policy terms would be needed to validate a product.

For the large native trials we have summary statistics and implementation artefacts. We lack individual paired run records and a distributable copy of the underlying workload. The increase in device event duration weakens an explanation based exclusively on output costs, but it does not identify the mechanism. In particular, subtracting two separately reported medians cannot allocate time to individual phases.

A discriminating experiment would hold storage, output precision, batch size and policy mix fixed. It would vary the dispersion of the last required month while holding the total number of eligible periods fixed. For each schedule it would count reconstruction writes and record branch efficiency, memory traffic, device time, synchronisation and end-to-end time for the same run. Comparing adjacent paths with similar and dissimilar horizons would test whether divergence explains the slowdown. A second product with different terminal obligations would test transferability. The CPU reference should include the fastest validated parallel implementation within the same resource budget.

## 7. Conclusion

A date in the contract marks the end of cover. It does not by itself identify the last required operation. In the boundary experiment, accounting for delayed payments, fees and selected errors preserved all tested observations. In the native implementation, eliminating billions of original formula dispatches increased elapsed time. For this workload the defensible choice is to retain the ordered full program and keep the segmented path available for controlled experiments.

## Data and replication

From the repository root in the project environment, run the following checks.

```sh
python -I -S tools/research/actuarial-series/horizon.py
python -I -S tools/research/actuarial-series/performance.py
python -m pytest -q -rs tests/test_selector_segments.py tests/test_selector_evidence.py
```

The first command verifies Table 1, the state trajectory and additional ordering cases. The second reproduces the omitted-dependency control and reads historical summaries. The tests include checks conditional on the native toolchain. For explicit CPU and CUDA replay follow the [segment instructions](../issue177/README.md). Table 2 is a secondary analysis of the [reported measurements](https://github.com/ferryhe/excel_to_act/pull/184). The commands above do not recreate those hardware measurements.

**Use of AI.** AI assisted with the literature search, manuscript preparation, inspection of implementations and calculation checks. The hardware observations were taken from the cited experiments. Authorship, funding and competing-interest declarations remain for the authors to confirm before submission.

## References

- Gan, G. (2025). [Actuarial software: from tables to high-performance computing](https://doi.org/10.1017/S1748499525100183). Annals of Actuarial Science.
- Harrington, C., Dahl, N., Sestoft, P. and Christiansen, D. R. (2013). [High-Performance Reserve Calculations for Life Insurance Portfolios](https://actuaries.org/app/uploads/2025/08/harrington-dahl-sestoft-christiansen-20130531.pdf). IT University of Copenhagen.
- NVIDIA. [CUDA C++ Best Practices Guide, Timing](https://docs.nvidia.com/cuda/cuda-c-best-practices-guide/index.html#timing).
- Pnueli, A., Siegel, M. and Singerman, E. (1998). [Translation Validation](https://doi.org/10.1007/BFb0054170). Tools and Algorithms for the Construction and Analysis of Systems, 151–166.
