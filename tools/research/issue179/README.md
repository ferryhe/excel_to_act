# Issue #179 — ordered Rust and CUDA comparisons

This research entry measures the cost of delivering independently checked ordered
results. It keeps the development matrix, independent confirmation, and eventual
[#163 scoring](https://github.com/ferryhe/excel_to_act/issues/163) separate.
The evidence produced here can be consumed by [#161](https://github.com/ferryhe/excel_to_act/issues/161).

## Why the historical times differ

| Cohort | Observation | Boundary and limits |
| --- | --- | --- |
| #151 Windows Rust, original 12 processes | 45.49 s median of the five later rounds | Existing executable read 12 prepared inputs and wrote 12 result shards. The public baseline keeps all six process-launch-to-exit observations. |
| Later Windows reproduction, original executable | 46.93 s median of the five later rounds | New execution of the old binary. Its preparation, output, and verification boundaries belong to that reproduction. |
| Windows fixed-template CUDA prototype | 13.13 s median of the five later rounds | Precomputed policy templates were broadcast to 100 scenarios. The prototype sorted across the full input by remaining period, clipped proved tails, reused fixed workspaces, and overlapped calculation with parallel encoding. It started from a different input layout. |
| #179 rebuilt legacy arm | See the matching platform's matrix | Original source rebuilt for that platform, combined CPU and memory budget, contiguous position shards prepared from the common input, full restored and synced file, and independent verification. |
| #179 native Rust CPU and forced CUDA | See the matching platform's matrix | One generated selector plan per workbook. Explicit all-period CPU and CUDA isolate device placement. Independently measured CPU variants, including reuse and period pruning, determine the fastest eligible CPU for that scope. |
| #179 same-host CUDA combination | See the matching platform's matrix | The Rust receipt must show fixed-work reuse, omitted period work, actual reordering, restored device results, and concurrent ordered delivery. The complete positional check verifies the restored output. |

The three historical Windows times come from distinct cohorts. The prototype suggests
where savings came from, but it cannot isolate the benefit of a mechanism. Its global
sort and application-specific template preparation differ from the verified bounded
work of the general generator. The older Rust path uses independent read and write
shards. Native GPU measurements include the real device and host work. Timing across
operating systems, filesystems, or these historical boundaries supplies context only.
See [the versioned source and evidence inventory](baseline.json), [#153's baseline](../issue153/baseline.json),
[paper 2 §§5–6](../actuarial-series/02-graph-performance.md#5-常驻程序和扩大规模的旁证),
[paper 4 §§4–5](../actuarial-series/04-rust-cuda.md#4-统一-rust-宿主与有序执行),
and the [2026-12-31 supplement](../actuarial-series/addendum-2026-12-31.zh-CN.md).

## Native Windows GNU results

The formal v2 matrix ran six fresh-process rounds for all nine arms on the same
Windows 11 host, using NTFS, 12 fixed logical CPUs, a 4 GiB process-tree private
commit allowance and an 8 GiB temporary allowance. The eight native arms shared
one Rust executable, build receipt and generated plan. The separate legacy arm
used its original source rebuilt for the same host and launched 12 processes.
CUDA ran on the RTX 5080 with driver 610.88. The preflight observed the Balanced
power policy. An independent custody check matched the two stored executable
identities, bytes and timestamps at the observed checks. These v2 records
precede the current per-launch artifact receipt. USN journal evidence was
unavailable.

All **54 of 54** rounds reconciled. Each arm's first round independently checked
all 10,000,000 ordered requests, 20,000,000 identifiers and 250,000,000 finite
amounts. The largest absolute amount difference was 1.204 × 10⁻⁹ against the
1 × 10⁻⁶ limit. Each of the five later outputs matched the full shard digests
from its own verified first output. The first wall includes full reference
verification. The later wall includes complete output digest verification.

| Arm | First wall s | Later median s | Later range s | Execution RSS MiB | Full session tree RSS MiB |
| --- | ---: | ---: | ---: | ---: | ---: |
| Rebuilt legacy Rust, 12 processes | 412.812 | 58.238 | 57.879–60.735 | 112.24 | 317.90 |
| Native CPU, one worker, full | 714.778 | 353.110 | 351.733–353.603 | 14.11 | 219.23 |
| Native CPU, parallel, full | 430.367 | 70.725 | 70.379–71.294 | 39.77 | 242.68 |
| Native CPU, parallel, reuse | 492.853 | 132.416 | 131.572–133.359 | 940.21 | 1137.02 |
| Native CPU, parallel, segmented full projection | 431.644 | 71.334 | 70.980–71.807 | 41.41 | 243.63 |
| Native CPU, parallel, truncation | 429.921 | 71.227 | 70.478–71.740 | 40.79 | 244.36 |
| Native CPU, parallel, reuse and truncation | 500.106 | 138.614 | 137.868–141.092 | 979.45 | 1166.16 |
| CUDA, original order and full projection | 393.391 | 35.155 | 34.943–35.636 | 148.99 | 354.11 |
| CUDA, reuse, truncation, layout and ordered pipeline | 386.276 | 28.054 | 27.734–28.512 | 250.89 | 452.54 |

The rebuilt legacy arm was the fastest eligible CPU, so it also supplies that
control's identity. The CUDA combination's later wall was 0.482 times the
legacy median and 0.397 times the same-host parallel CPU median. Both meet the
engineering margin. Its execution RSS was 2.24 and 6.31 times the respective
controls, so both peak-memory replacement guards failed. The combination stayed
within the frozen private-commit allowance, with a peak of 591.94 MiB. These
are development results for this workload and setup. The 10,000,000-request
development set covers the selector domain, and a qualifying independent B
holdout was unavailable. Hardware selection remains unverified and the final
#163 scoring cohort remains separate.

The combination exercised all five optimizations in every measured round. It
recorded 119,099,700 cache hits, 1,505,427,000 omitted segment periods,
9,998,766 reordered rows, 10,000,000 device and writeback rows, and 2,442
synchronized device round trips. The host used 12 workers with 8,192-row
blocks and up to 24 in flight. Parallel CPU arms ran 11 workers with
4,096-row blocks and up to 24 in flight. The sampled device-wide used peak was
1,411.56 MiB. The program's own reserved buffers peaked at 93.40 MiB.
These have different scopes.

In the five later rounds, legacy input splitting took a median 1.457 s. The
child-process interval, including calculation, encoding and shard writes, was
44.171 s. Ordered merge and write took 6.580 s, sync 1.828 s, and full-file
digest readback 4.215 s. The executable exposes a combined child interval
for its computation and encoding. The two one-time builds took about 18.25 s
for legacy Rust and 182.45 s for the shared native executable. Deployment
duration was unavailable.

The CUDA combination's later medians were 16.463 s for the native process
through synchronized publication, 7.432 s for executed-request readback,
and 4.231 s for the complete output digest. Within its native receipt,
initialization was 0.103 s, layout 1.427 s, host-to-device and device-to-host
copies were 0.094 s and 0.372 s, and device events totaled 10.784 s. The
kernel-and-sync counter was 10.847 s. Calculation and encoding were 26.695 s
and 10.718 s of work across the workers. File writes and sync took 0.822 s and
1.113 s. The original-order CUDA arm had a shorter device-event counter
(8.629 s) and a longer complete later wall (35.155 s). The stage clocks
overlap, and per-stage medians are computed separately from the total.
The matrix shows the combined result at this scope. It does not isolate
individual optimization effects.

Separate Windows observations cover the public reservoir and the B60k
resident run. The reservoir checked 25 rows, 50 identifiers, and 875 amounts
with zero error on each of CPU full, CPU truncation and CUDA full. CUDA
processed all 25 device rows. The resident run reconciled 24 batches across
eight native arms, three batches per process. Each arm's first 60,000 rows were
checked independently and both later outputs matched its complete digest.
For CUDA combined, the native API clocks were 0.318 s, 0.214 s and 0.214 s.
The legacy program has no comparable resident session. These observations
and the B60k pilot supply functional or stage evidence.

The formal screen reused zero pilot or historical rounds. #178 helps explain
device mechanisms and deployment costs under its own budgets and endpoints.
#180 supplied no qualifying alternative CPU arm for this matrix.
See [the machine-readable evidence](baseline.json) for per-arm stage and
resource values, individual round times and separate observations.

## WSL2 Linux GNU results

The formal v2 matrix ran inside a WSL2 Linux GNU container on the same Windows
host and RTX 5080. The output used a 9p bind backed by host NTFS. Each arm used
the same 12-CPU affinity and cgroup CPU quota of 1,200,000 µs per 100,000 µs.
The cgroup memory hard limit and temporary allowance were each 8 GiB. The
comparison applied a separate 4 GiB physical process-tree RSS acceptance
limit. The Windows host reported Balanced power. The eight native arms shared
one executable, build and generated plan, and the same-source legacy rebuild
spawned 12 processes. This matrix uses the same ordered result contract as
Windows. The systems, filesystems and memory accounting each define a
separate comparison.

All **54 of 54** rounds reconciled. Each arm's first output independently
checked all 10,000,000 ordered rows, 20,000,000 exact identifiers and
250,000,000 finite amounts. The largest absolute difference was 6.112 × 10⁻¹⁰
with a 1 × 10⁻⁶ limit. Each later file matched the full shard digests of its own
verified first output. All sessions started fresh processes with warmed request
bytes, and arm order reversed on alternate rounds. The first wall includes
independent positional checking. The later wall includes full digest checking.

| Arm | First wall s | Later median s | Later range s | Execution RSS MiB | Full session tree RSS MiB |
| --- | ---: | ---: | ---: | ---: | ---: |
| Rebuilt legacy Rust, 12 processes | 382.380 | 71.150 | 69.929–80.932 | 77.50 | 297.95 |
| Native CPU, one worker, full | 420.573 | 129.188 | 125.808–129.702 | 9.91 | 230.52 |
| Native CPU, parallel, full | 330.776 | 41.073 | 40.009–41.743 | 58.42 | 279.03 |
| Native CPU, parallel, reuse | 426.007 | 125.870 | 123.240–138.818 | 1,993.99 | 2,183.04 |
| Native CPU, parallel, segmented full projection | 341.263 | 42.313 | 41.387–42.679 | 60.49 | 280.63 |
| Native CPU, parallel, truncation | 332.864 | 41.596 | 41.442–42.681 | 60.92 | 281.06 |
| Native CPU, parallel, reuse and truncation | 426.686 | 133.668 | 132.848–146.924 | 1,992.14 | 2,197.29 |
| CUDA, original order and full projection | 349.522 | 59.687 | 57.168–61.045 | 200.22 | 418.64 |
| CUDA, reuse, truncation, layout and ordered pipeline | 325.598 | 38.709 | 36.610–40.236 | 328.64 | 548.94 |

The same-host parallel full CPU arm was also the fastest eligible CPU. Its
two comparison names refer to one control. Compared with the rebuilt legacy
arm, the CUDA combination's later median ratio was 0.544053 and passed the
engineering speed margin. Its ratio against the fastest CPU was 0.942458,
short of the required 10% improvement. The respective execution RSS ratios of
4.241 and 5.626 failed both replacement guards. The combination's execution
and full session tree RSS peaks were 328.64 MiB and 548.94 MiB, within the
study's 4 GiB acceptance limit. No independent B holdout was available.
Hardware qualification remains unverified, separately from the failed
engineering comparison.

The combined arm used all five optimizations in all six rounds. It recorded
119,099,700 cache hits, omitted 1,505,427,000 segment periods, skipped
3,010,854,000 formula instructions, reordered 9,998,766 rows, restored
10,000,000 device rows and wrote all of them in order, with 2,442 synchronized
device round trips. It ran 12 workers with 8,192-row blocks and up to 24 in
flight. The parallel CPU arms ran 11 workers, 4,096-row blocks and up to 24 in
flight. The device-wide used peak was 1,443.56 MiB and the combination's own
reserved buffers peaked at 93.40 MiB.

The native runtime's #176 preflight observed approximately 7.80 GiB of
additional cgroup headroom. That receipt uses process address-space
accounting, and its approximately 8.51 GiB effective value adds the
coordinator's accounted address space. The hard cgroup limit stayed at 8 GiB
and the physical acceptance threshold stayed at 4 GiB. The CUDA combination
reduced its internal cache growth ceiling to 4 GiB in every session after
implementation-driven process growth. Workers, block size and pipeline depth
stayed within the measured scope. This adjustment remained part of every
reported session. The budget ceiling, RSS, and address-space figures have
different units of accounting even when expressed in bytes.

The later legacy medians were 1.859 s for input splitting, 33.002 s for the
children including calculation, array encoding and shard writes, 21.287 s
for order recovery, JSONL merge and write, 0.819 s for sync, and 14.097 s
for digest readback. First-round independent verification took 311.535 s for
legacy and 288.356 s for the combination. The one-time legacy and native
builds took 8.52 s and 178.40 s. Artifact checks at launch are separate from
the clocks below, and deployment duration was unavailable.

The combination's later medians were 20.060 s for the native process through
synchronized publication, 5.364 s for executed-request readback, and
13.594 s for the complete output digest. Its native receipt reported 0.159 s
initialization, 1.200 s layout, 0.401 s gather, 0.232 s scatter, 0.214 s
writeback, and 0.146 s and 0.450 s for transfers. Its device-event time was
10.419 s, kernel-and-sync time 10.532 s, worker calculation 26.172 s, and
encoding 9.346 s. Writes and sync took 14.224 s and 0.818 s. Full CUDA
recorded 9.444 s of device events and a complete later wall of 59.687 s.
Stage counters overlap and their independently computed medians should not
be added. The native receipt provides no separate process launch and plan load
duration, and the legacy executable does not separate calculation and encoding.

The separate public reservoir replay on the verified 9p bind checked 25 rows,
50 identifiers and 875 amounts on each of CPU full, CPU truncation and
CUDA full, with zero difference. All 25 CUDA rows ran on the device. The
B60k resident replay reconciled 24 batches across eight native arms. Each arm
had an independent first check and two complete repeat digest checks.
CUDA combined native API times were 0.502 s, 0.205 s and 0.189 s. The legacy
program has no comparable resident session.

An earlier B60k short probe imposed a 4 GiB address-space cap. Seven arms
reconciled and two CUDA arms failed initialization with device status 2,
after 0.201 s and 0.094 s. A corrected cgroup short probe reconciled its
three requested arms. A separate first attempt at the full matrix was stopped
before the first output when its actual 9p mount was reported as overlay.
The formal rerun used the corrected mount observation and exited successfully.
The failed attempt and short probes contributed zero formal rounds.

The public result covers the frozen B workload, the measured resource
settings and these two environments. It provides no cross-platform ranking
and no positive independent confirmation. Native physical Linux is
unverified. The development observations, independent holdout design and
eventual #163 scoring cohort remain separate. Neither environment qualifies
the combination for #161 automatic selection. See [the machine-readable evidence](baseline.json)
for round times, stages, peaks, observed settings and the separate cohorts.


## Memory headroom after screening

After seeing the screening results, the user allowed additional host memory
for a speed gain when the observed working set is well below the effective
allowance and there is ample headroom. On Windows, the old Rust and combined
execution RSS peaks were 112.24 and 250.89 MiB. Whole-session RSS rose from
317.90 to 452.54 MiB. Before each of the six combined launches the system had
7.99–8.08 GiB available. The combination's sampled private-commit peak was
591.94 MiB against the 4 GiB execution allowance.

In WSL2, the old Rust, fastest CPU and combined execution RSS peaks were
77.50, 58.42 and 328.64 MiB. Whole-session peaks were 297.95, 279.03 and
548.94 MiB. The 8 GiB cgroup left 7.791–7.793 GiB available at the six
combined starts, the governing constraint despite 13.42–13.43 GiB available
in the guest. The combination used 328.64 MiB against the separate 4 GiB
execution RSS limit, leaving 3.679 GiB against that limit. The old execution
peak is the sampled tree across twelve processes.

Both runs had adequate absolute headroom under the conditions observed.
The later permission allows further research for those conditions while the
original relative peak guards remain recorded as failed. The WSL2 speed
comparison against the fastest CPU still missed the engineering margin.
Confirmation, other memory or concurrency conditions, and hardware placement
each require their own evidence.

## Replaying a measurement

Run from the repository root with the project's Python. Real measurement uses `psutil`
from the existing native dependency group, or the Windows dev extra. The synthetic
replay is hardware-independent.

```text
python -B -m tools.research.issue179.fixture synthetic scratch/synthetic
python -B -m tools.research.issue179.pairs replay scratch/synthetic/registration.json scratch/synthetic/pairs.jsonl
python -B -m pytest -q tests/test_issue179.py
```

The public reservoir uses the existing independent #177 calculation and an actual
generated selector. It has two IDs, 35 amounts, deliberately reordered requests, and
repeated IDs. Generate it with the installed Rust compiler.

```text
python -B -m tools.research.issue179.fixture reservoir scratch/reservoir --rustc rustc
python -B -m tools.research.issue179.measure scratch/reservoir/recipe.json scratch/public-pilot --pilot
```

For the public pilot, create `recipe.json` beside its manifest. Choose CPU IDs from
the process's actual affinity and set the temporary budget for the chosen disk. The
CUDA example requires a compatible real device and link/runtime toolchain.

```json
{
  "manifest": "manifest.json",
  "case": "C",
  "cpu_ids": [0, 1],
  "temp_bytes": 67108864,
  "timeout": 60,
  "cache_state": "warm",
  "arms": {
    "cpu-full": {"mode": "cpu", "variant": "full", "bundle": "native", "binary": "selector.exe"},
    "cpu-segmented": {
      "mode": "cpu", "variant": "segmented", "bundle": "native", "binary": "selector.exe"
    },
    "cuda-full": {
      "mode": "require-device", "variant": "full", "bundle": "native", "binary": "selector.exe"
    }
  }
}
```

For frozen B, use the authorized #153 manifest and its original ordered input, with
`case: "B"`. Use `source` only when the manifest's original absolute workbook path
requires a local translation. The file must match the manifest digest. Each native
arm specifies its bundle, binary, device mode, variant and any actual execution
options, such as `workers`, `pipeline`, `layout`, `block-rows`, `in-flight`,
`cache-entries`, `device-bytes`, or `device-ordinal`. Set `combined: true` on the
forced CUDA combination. A legacy arm uses `mode: "legacy"`, `variant: "full"`,
an explicitly supplied local source and binary, and a compilation receipt with
`source_sha256`, `binary_sha256`, compiler identity, flags and target. Rebuild the
original source for the same host toolchain with
`rustc --edition=2021 -Awarnings -O SOURCE -o BINARY`. A legacy arm always launches
12 processes. The shared affinity and quota are the CPU budget for all processes,
encoders, and verification. The 12-process count is a control definition.

```text
python -B -m tools.research.issue179.measure recipe.json scratch/development --thin-verified-repeats
python -B -m tools.research.issue179.study screen scratch/development scratch/screen.json --requests FROZEN_REQUESTS
python -B -m tools.research.issue179.measure recipe.json scratch/resident --resident-batches 2
```

Use a fresh destination with sufficient disk space. `--pilot` performs one new
session per arm. The default performs six rounds alternating the arm order.
`--thin-verified-repeats` releases only this invocation's redundant verified
scratch results. The first full result, output and execution receipts, per-round
shard digests, any different result, and failures remain available. The separate
resident invocation records one process per native arm and the first and later
native batch timings. The historical arm opens a fresh program per batch and is
listed as unavailable for the resident comparison. Engineering qualification requires six complete rounds. Confirmation requires its own fixed set of new sessions.

## Boundaries and resource evidence

The measured wall starts before either arm's input preparation and stops after
durable file output, execution readback and verification. The request file is read
before starting each new session to verify its digest and establish a consistent
warmed-input procedure. This is a fresh process test with warmed request bytes
and observed resource conditions. The operating system retains its existing disk cache.

- Legacy request slices are contiguous in caller order, with no assumption that
  selectors increase or are unique. Actual child exit statuses are retained.
  The legacy children write one Rust debug-formatted numeric array per line.
  The coordinator restores each slice's positions and merges them as ordered
  JSONL, flushes and `fsync`s, then takes the shared verification path.
- The native receipt provides request staging, initialization, calculation,
  transfers, layout, reordering and restoration, synchronization, encoding,
  writing, file sync, queue and device-event fields where available. Legacy
  compilation and deployment retain their own evidence. The original legacy
  executable exposes no separate calculation and encoding clocks. Its child
  process interval includes both and the shard writes. Comparing that interval
  alone with complete delivery would omit input partitioning, merging, sync, and
  verification.
- The first completed output for each arm undergoes #153's independent ordered
  check. B checks both IDs and 25 finite amounts per row at an absolute tolerance
  of 1e-6. Later files are completely read and hashed by shard. A changed digest
  triggers full verification and identifies the first discrepant position.
  Engine work and output checks remain separately recorded, even on failures.
- Native stage clocks can overlap across workers and across the host and device.
  Use the recorded wall. `resources` measures the execution process or all
  sampled legacy children and supplies the frozen execution allowance check.
  `session_process_tree` independently samples the coordinator and all active
  descendants through verification. Screening and confirmation require both
  samples. Native OS peaks,
  sampled RSS, Windows private commit, Linux address space, container memory,
  controlled device allocation, and driver-observed device usage have separate
  boundaries. Use each peak within its measured scope. Legacy process-tree memory is sampled.
- Freeze one available working allowance per environment using #176. Windows
  native uses private commit where it is available. For WSL2, an explicitly
  applied Rust address-space limit can prevent the CUDA driver from mapping
  resources even when physical memory is available. Use `memory_mode: "cgroup"`
  with a verified finite cgroup limit. The same external scope applies to every
  arm, the comparison samples tree RSS, and the native runtime still observes the
  cgroup with #176. The Linux probe resolves the process's cgroup v2 membership
  and visible ancestors through the same mount resolution as #176. It records the
  governing CPU quota relative to its period, effective memory cap and the
  observed member and governing-group memory usage. Report those limits along
  with the mount and GPU. The failed explicit address-space cohort remains separate.
  New development rounds record the bounded groups' limits and usage before and
  after each run. The original single-group WSL2 matrix records governing and
  member readings against its frozen cgroup configuration.
- Build and staging are outside the session clock, with their own commands,
  artifact digests and elapsed values where recorded. `api_ns` in the
  resident receipt has its native boundary and is descriptive. Neither the
  native clocks nor the storage counters imply a cache reset or a physical
  Linux result from WSL2.

## Independent confirmation and handoff

`study screen` checks each round's arm fingerprint and common frozen matrix fingerprint
before it considers performance. The matrix fingerprint includes the run identity,
builds, input, contract, environment, budgets, arm order and session settings.
Older logs without these round bindings remain historical evidence. The current
screening command requires version 2 receipts. New sessions recheck the frozen
executable, build receipt and source or plan before starting the timed work, and
refresh any registered math binding. The program checks file identity at launch
and before accepting the output. Preflight time is kept separately from the
successful session wall clock and is charged to the confirmation campaign.
Earlier v2 receipts keep their recorded scope. Their launch-time artifact
continuity requires independent evidence from the original run.

`study screen` leaves failed arms out of the compliant timing order and retains
their individual observations. Read the first, median and range for completed
arms, the peak working sets, the selected CPU control, and the separate cold and
peak replacement guard. Each platform and resource envelope has its own matrix.
The same-host arms in this campaign share the generated plan, compilation receipt,
and executable. The separately rebuilt legacy 12-process arm keeps its own
identity. Mixed native builds supply diagnostic observations and cannot produce a
same-host confirmation. Held-out measurements require an engineering improvement
against the eligible controls.

A physical confirmation registration names both arms by their complete build,
plan, binary and option fingerprints, the hash of the development screen, the
fastest eligible CPU, the independent holdout request and reference digests, the
output contract, the environment, limits, session length and the primary
`typical_session` objective. The dedicated #163 scoring identity is reserved
and can remain empty until #163 supplies its own data. Development, confirmation
and any supplied scoring identities and request/reference hashes must be distinct.
The physical runner checks the actual inclusive selector bounds of each dataset.
Reordering any of the same selectors cannot establish a held-out domain. An
interleaved cohort needs separate evidence before it can enter this runner.
Use the generated synthetic `spec.json` as the schema example. For a live run include
both arms' measured `runtime_scope` from the development report and the `budget_plan`
with separate full-session estimates, reset/check allowance and one-time build/staging. Set
`synthetic: false` only for an actual measured campaign.

```text
python -B -m tools.research.issue179.pairs freeze confirmation-spec.json scratch/registration.json
python -B -m tools.research.issue179.study confirm held-out-recipe.json scratch/registration.json scratch/screen.json scratch/confirmation
python -B -m tools.research.issue179.pairs replay scratch/confirmation/registration.json scratch/confirmation/pairs.jsonl
python -B -m tools.research.issue179.study qualify scratch/screen.json CUDA_COMBINATION scratch/qualification.json --comparison legacy REGISTRATION PAIR_LOG --comparison parallel REGISTRATION PAIR_LOG --comparison fastest REGISTRATION PAIR_LOG
```

The design fixes at least 30 new session pairs, AB/BA order from the saved seed,
observed external disturbance thresholds, a whole-pair replacement queue and a
machine-time limit. Confirmation probes available memory again and records that
observation alongside the frozen allowance. Both arms use the registered limit
when the observed headroom supports it. In process mode, each arm takes a fresh
#176 budget snapshot just before launch, including system reserve and applicable
commit or address-space limits. Replay recomputes the saved budget decision and
requires its additional available bytes to cover the frozen execution allowance.
In cgroup mode, confirmation records
the effective cgroup and ancestor limits and all bounded groups' current usage.
The smallest remaining allowance governs. Missing observations or changed bounds
leave the comparison unverified. Preflight checks each arm can use the frozen
allowance before launching it. Each independent session has one unique ID and a non-overlapping
clock window. Execution uses one monotonic campaign deadline for input warmup,
each child launch, legacy merging, and independent output verification. A
deadline receipt retains the executed side and its charged time when a pair ends
early. An arm's disk, input, artifact or environment preflight failure also leaves a terminal
pair receipt with the executed side and actual cost. Streaming readback checks
the deadline in bounded chunks. A blocking filesystem call can return after the
deadline before the process can stop.

The development screen checks the full-reference-first, digest-repeat chain in
the bound round records. Confirmation replay validates its arm and context proof,
file coverage, and measured execution allowance before accepting the session.
Live confirmation requires the registered combined CUDA
variant and evidence of all five optimizations in each native batch. Raw receipts
must agree with the expected execution path and show completed rows without
fallback. CUDA batches must show device identity, device rows, launches, completed
round trips and writeback. Optimized CPU controls also require actual reuse hits
or period omission for their specified variants on every batch. Full-period CUDA
remains available as a development control.

Confirmation tests external CPU pressure against simultaneous observations on the
registered logical CPU IDs. It checks that the recorded IDs match before and after
each arm. Linux maps the samples to the logical CPU IDs reported by the kernel.
Windows scoped samples require one processor group. Unavailable or mismatched
observations leave the comparison unverified. Whole-machine CPU use is descriptive,
including in the existing v2 development matrix. An objective external disturbance
can exclude the full pair and schedule two new sessions. A host memory reading
below the disturbance floor before launch can establish pre-existing pressure.
A low reading seen only after a run can include its own working set or file
cache. A host or cgroup drop without independent evidence of external pressure
leaves the pair unverified and charged. The disturbance floor and the frozen
launch allowance serve separate checks. A native adjustment caused by
the implementation stays in the cost. Missing evidence, an unresolved cause,
changed output, resource violations and process failures cannot be converted into
a shorter passing sample. Equal names do not create samples. Two names may refer
to the same result only when both arms and the independent record are identical.
A session used by a different comparison is rejected. Synthetic results expose the
same statistics for inspection and carry no hardware recommendation.

#161 can replay each registration and JSONL read-only to check pair counts,
ratios, median, and the unmodified `placement.py` one-sided 95% upper bound.
An individual replay reports its statistical conclusion. The candidate-level
`qualify` command compares all required controls from the same screen, platform
and applicability scope. If the fastest CPU and another control have the same
complete identity, one exact registration and pair log may satisfy both. The
qualification can recommend hardware placement when every distinct required
control meets the 0.90 median and strictly-below-1 upper bound. Cumulative time,
stage boundaries, order, time strata, cold starts, and resource sensitivity remain
separate evidence. Missing confirmation or a rejected campaign supplies no
automatic placement recommendation.
