# Selector device layout ablation

Issue #159 compares explicit research candidates on one physical CUDA device. The layout uses the independent requests and coordinate map verified in #155 and the guarded numeric-zero groups proved in #157. It tests the grouping model in the second paper, §§5.4 and 6, and the endpoint and host contracts in the fourth paper, §§4.1 and 4.6–4.8. [Performance paper](../actuarial-series/02-graph-performance.md) · [Rust and CUDA paper](../actuarial-series/04-rust-cuda.md)

## Entry points

Generate with `write_selector_hybrid(..., evidence=proof, device_layouts=True)` and call
`SelectorModel.run(requests, "require-device", layout=...)` in the generated package.
The optional batch scope also accepts `layout` on `run` and reuses verified host work
across caller-supplied chunks. Each device shard is bounded by the existing tile and
each lane represents one supplied request. Repeated selectors retain distinct original
positions. The legacy export, default modes, and streaming CLI use their existing path.

| Layout | Request order | Group evaluation |
| --- | --- | --- |
| `original` | Original | Full |
| `sorted` | Stable decreasing estimated group work within the shard | Full |
| `bounded` | Original | Per-request bounds |
| `sorted-bounded` | Stable decreasing estimated group work within the shard | Per-request bounds |
| `policy` | Group adjacent requests by verified object position | Full |
| `combined` | Full same-object warps, then compact and sort the remaining requests by estimated group work | Per-request bounds |

The four cutoff and sort comparisons share the same compiled layout kernel and launch
format as the other two arms. A full arm supplies the full extent of each eligible group.
Equal or unproved period profiles retain original order. All reorderings require
estimated savings of at least the work of one average original warp. The policy layout
also requires improved same-policy adjacency and still executes the full group extents.
Requests without verified coordinates retain original order. Requests with a fractional, out-of-domain
or nonfinite endpoint execute the full affected group. Groups spanning host and device or
with device-only endpoints also keep their original execution. Verified device members
in retained groups contribute their full extent to each work estimate. Unproved periods
have no period count. Each request keeps its own scenario state and original position.

Every omitted guarded suffix slot is written as numeric positive zero before downstream
reads. The interpreter still dispatches all ordered device slots and executes required
dependencies, errors, and reductions. Each active returned lane carries a current launch
receipt and its omitted-member count. The runtime verifies receipt, synchronization, length,
errors, and finiteness before crediting device targets. Active error replay uses the original
request position. Each physical launch clears active output cells before writing new results.

## Run the public comparison

Use Linux with project dependencies, CUDA Driver and NVRTC, and
`nvidia-smi`. Put the output in a new directory outside the checkout.

~~~sh
export PYTHONPATH="$PWD/src:$PWD"
python -B -m tools.research.issue159.ablation /path/to/new-output
EXCEL_TO_ACT_TEST_HYBRID=1 python -B -m pytest tests/test_selector_hybrid.py
~~~

The primary comparison runs six alternating forward/reverse rounds for the vertical
cash-flow model and the horizontal loan ledger. Both have independently computed full
reference rows. The ledger includes a balance recurrence and a terminal fee. Scenario
positions shift the cutoff for the late fee in both workbooks. The mixed requests span
a full shard and a short tail, with varied lengths and repeated positions. A resident
probe per layout also covers equal-length, small, sparse, and zero-useful-work requests.

Each new-process observation covers startup, execution, ordered JSON output and exit.
The resident comparison reuses one isolated package and device context per profile,
so the first layout in each profile pays device initialization and compilation. All
layouts use the same writer, affinity, request sequence, and reference within a profile.
The fixed CPU uses bounded groups and verified reuse with the same result columns.
Resident API timing ends when the ordered values are available to the caller. Resident
ordered-output timing includes encoding, writing, and closing the file. Reference reads
and checks are reported separately. The manifest records source,
coordinate proof, plan and generated files, request order, and reference digests.

`rounds.jsonl` includes device target ordinals, confirmed launch and download counts,
bytes in both directions, host and CUDA event timing, bound evaluation, grouping,
gather/scatter, file output, and reconciliation. The useful numerator is computed
from the same per-request proven group limits for every device layout. Processed and
omitted counts are guarded group members, with omitted members checked against the
device receipt. Warp, block and launch work is modeled from group maxima and reported
separately from elapsed time, unused lanes, padded buffer rows, and the interpreter's
dispatched slots. The ratio is null at zero denominator. A fixed full run with zero
useful work has ratio zero. Table scope identifies immutable device tables and
host reuse from the verified batch. Hardware memory transactions require a profiler.
Peak RSS is the process high-water mark, cumulative in the resident process. Reserved
VRAM covers tracked workspace and buffers. The separately reported driver memory
sample is whole-device used memory sampled at synchronized boundaries.

## Observed comparison

A Linux run on an RTX 5080, driver 610.88, with one pinned logical CPU reconciled
all 224 scored and probe receipts. The largest absolute public value difference was
3.41 × 10⁻¹³. Times below are the median of rounds 2–6 in milliseconds. The resident
columns include ordered output.

| Layout | Cash flow cold | Cash flow resident | Loan cold | Loan resident |
| --- | ---: | ---: | ---: | ---: |
| Original | 1,343.20 | 21.52 | 1,275.09 | 11.12 |
| Sorted | 1,342.19 | 22.37 | 1,254.38 | 11.57 |
| Bounded | 1,318.94 | 22.60 | 1,302.82 | 11.51 |
| Sorted and bounded | 1,324.91 | 22.21 | 1,285.63 | 11.84 |
| Policy | 1,298.76 | 21.74 | 1,278.62 | 12.82 |
| Combined | 1,351.18 | 21.79 | 1,305.84 | 12.84 |
| Fixed CPU | 1,253.06 | 140.32 | 1,112.47 | 54.25 |

The bounded cash-flow and loan arms omitted 1,616,992 and 595,554 verified
group members, respectively. Sorting those arms reduced estimated warp group work
from 84,480 to 35,456 and from 31,680 to 13,534. No layout met the 10% end-to-end
improvement criterion against the original layout. The 10,000-policy selector
can verify its request coordinate map, and #157 finds no contiguous bounded group
on that binding. Its established path executes the full plan. These synthetic
outcomes carry no default-selection eligibility.

## Native Rust eligibility

The #165 Rust program keeps its original/full CUDA variant. Its host validates a
compile-time row width and a packed buffer of `CONSTANTS + lane count + rows`, launches
consecutive requests, and reads one status cell after the requested device targets.
The layout kernel adds per-request bounds, a launch generation, and two receipt
cells. The native host does not supply those fields or restore a permutation.
Consequently the six layout candidates are available through the generated Python
host only and are excluded from #161 Rust comparison until the same native program
explicitly exposes and reconciles them. The original/full Rust candidate continues
to have its own existing contract and evidence. [Native selector protocol](../issue165/README.md)
