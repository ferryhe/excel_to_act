# Period segments for the native selector trial

This research entry implements the bound and state-reconstruction experiment in
[paper 2, §§5–6](../actuarial-series/02-graph-performance.md) and
[paper 4, §§4–5](../actuarial-series/04-rust-cuda.md). Generate with
`period_segments=True` or `replay build --period-segments`. The existing
`full` entry remains the original ordered program. The two new variants require
an explicit `cpu` or `require-device` mode.

- `segment-full` executes the complete ordered formula schedule with the new
  segment structure and no jumps.
- `segmented` enables the jumps. When the proof or runtime domain does not
  qualify, the corresponding formula instructions still execute.

## Replay the public examples

Run from the repository root with project dependencies and Rust installed.
Use a fresh output directory. This reservoir inventory workbook has horizontal
periods, scenario-dependent starting coordinates, a recurrence, signed releases,
shutdown credit, post-shutdown service and restart, and a terminal lookback. Its
reference computes inventory and event amounts without interpreting formulas.
Every period's observed stock also reveals which guard ran and which distinct
lookup increment was selected.

```sh
python -m tools.research.issue177.fixtures /tmp/reservoir
python -m tools.research.issue165.replay compile /tmp/reservoir/bundle /tmp/reservoir/selector

root=/tmp/reservoir
for variant in full segment-full segmented; do
  "$root/selector" cpu "$variant" "$root/$variant" 2 1048576 "$root/requests.txt"
  python -m tools.research.issue165.replay verify "$root/bundle" "$root/$variant/1"     "$root/requests.txt" "$root/contract.json" --independent "$root/reference.jsonl"
done
```

On Linux or Windows with the CUDA driver and NVRTC, substitute `require-device` and use
fresh run directories. Both native modes use the same nonempty spans and the
same ordered request file. To replay an unknown scope, repeat the commands with
a new root created using `python -m tools.research.issue177.fixtures ROOT --unknown`.
The observed skipped formula instruction count is zero in that replay. To
replay the injected-error matrix, run `python -m pytest -q tests/test_selector_segments.py`.
Set `EXCEL_TO_ACT_TEST_NATIVE_CUDA=1` to include the native CUDA cases.

The [#178 native replay](../issue165/README.md#178-组合回放) also combines the
same segments with verified reuse, device layouts and ordered output. Generate
with the same evidence and select `reuse-segmented` when listed in the plan.

## Execution contract

`period-segments.json` is `step5.selector_period_segments.v1`. It carries the
Step 4 binding and the ordered-program and binding-file digests from `plan.json`.
The exporter derives it again from the workbook and the verified selector
receipt. The replay compiler checks versions, binding and file digests. A
segment run receipt identifies the compiled proof and, on device, its specific
kernel. The binary uses only its compiled proof and operands. An external
report cannot enable jumping in a different generated program.

Group ordinals are zero-based indices into `groups`. Each group comes from
guards tied to a physical row or column with a consistent offset. Each segment
gives the original signed integer period and the half-open range of original
formula slots. The last required period is inclusive. For `<`, the upper bound
is endpoint minus origin minus one. For `<=` and `==`, the upper bound is endpoint
minus origin. For equality all earlier periods execute, including nonmatching
ones. Origin, endpoint, and their nonliteral arithmetic operands must be
finite exact integers in the declared range. Outside that range the group
executes in full. The selector's existing input bounds still apply.

Each span starts with a guard that writes positive zero in its inactive arm.
Following writes are eligible only when they provably compute zero from that
state, using supported aliases, signs and arithmetic. Products with previously
bound factors also require those factors to be finite for that request. The
fill performs the recorded zero arithmetic so a negative factor can still
produce negative zero. Both backends write every slot in a skipped span before
the next instruction, even for short-long-short requests that share a device
buffer. `retained_readers` records original consumer positions outside the
span. Positions below the number of bound formulas name formula slots. The
positions thereafter name target ordinals in output order.

The complement of those spans, along with all target evaluation, is the
retained work and implements the original closeout. It includes any still
necessary observations, lookbacks, reductions, discounting, lookups and
operations that can fail. Return rows and failures use the caller's original
positions, including duplicates. Failure positions are one-based. A CUDA failure is replayed through the
original ordered formula schedule for the first visible fault. A selected
failing lookup reports its attempted coordinate and owning formula slot in
the segment variants. The full control remains available for comparison.

Work counters distinguish segment opportunities from formula instructions.
`processed_segment_periods` and `omitted_segment_periods` count eligible
group-period opportunities. `skipped_formula_instructions` counts original
formula writes bypassed by a span jump, while `retained_formula_instructions`
counts original host and device instructions executed. On CUDA,
`device_dispatched_formula_instructions` counts original formula dispatches on
the device. It excludes control markers and fill writes. `device_rows` and the
device target ordinals record device contribution. These counts measure work
per request, without estimating hardware instruction throughput or granting
automatic selection.
