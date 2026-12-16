---
name: excel-model-performance
description: Benchmark and speed up generated Excel-to-Act Python models, including batch execution, profiling, comparison with fresh Excel results and decisions about a Rust prototype. Use for performance work on an existing standalone model.
---

# Excel model performance

Keep the original standalone folder, source workbook and workflow approvals intact. Build candidates in new directories from the generator in the checkout. Check the model's documented public interface before using these helpers. They expect the exploratory Excel-to-Act model with `run_model(inputs, external_data)` and optionally `run_batch(requests, include_cells=..., workers=...)`.

## Establish the comparison

Freeze one JSON list of full requests. Each row contains exactly `case_id`, `inputs` and `external_data`. Use the reviewed request files or `make_request` for new cases. Keep unique IDs, ordered axes, source hashes, rate versions and direct input vectors. Include a saved case, single-input changes, combinations, boundary cases and scenarios exposing different lookup branches when available. Record the workbook digest. Retain independent active address sets from the source traces. Never infer expected coverage from the optimized program.

From this skill directory run the benchmark in separate processes on the same machine, Python and ordered input list. Use a fresh directory per run. The benchmark times model execution including asset checks, worker startup and result transfer. Input file reading, module imports in the parent and writing the output JSON are outside the timer.

```powershell
python -B -E -s -S scripts/benchmark.py OLD REQUESTS.json before --mode single
python -B -E -s -S scripts/benchmark.py NEW REQUESTS.json serial --mode batch
python -B -E -s -S scripts/benchmark.py NEW REQUESTS.json parallel --mode batch --workers 4
python -B -E -s -S scripts/compare_runs.py before serial
python -B -E -s -S scripts/compare_runs.py before parallel
```

Time each variant at least three times for the final comparison. Report medians and ranges. Keep the evidence level equal. `--mode compact` only checks the summary projection and is useful for estimating output overhead. For a fair user-facing comparison, also time the CLI separately when file loading or writing matters.

## Find and remove measured costs

Profile an ordinary case and a different active branch using `cProfile` outside the timing loop. Inspect both self time and cumulative time. Avoid summing nested cumulative times.

* If asset parsing dominates, verify and read a single snapshot per batch or worker. Initialize fresh logical values and defaults for every case.
* If table scans dominate, index resolved keys once per request. Preserve first-match order, case-insensitive text, numeric and approximate lookup rules and lazy return columns. Never cache unresolved formula slots or values from another case.
* If execution still dominates, measure single-process changes separately from process parallelism. Test repeated and reversed requests, changes followed by defaults, invalid IDs, stale axes, a failed worker and equality of all cells across worker counts. Require a main guard for Windows multiprocessing in user scripts.
* If considering Rust, profile the optimized version first. Prototype one substantial computation per language crossing, retain Python validation and reporting, then include conversion costs in the measurement. State when there is no Rust benchmark.

## Reconcile before claiming equivalence

For fresh comparisons use the project's independent Excel capture on a private copy, with macros and links disabled. For literal scalar and direct-vector scenarios, `excel_to_act.steps.step5.scenario_excel.capture_scenarios` writes every scalar and rate before a full rebuild. Bind target addresses and ranges from source evidence. Check workbook hashes, request identity, Excel completion, all supplied literals, axes and named outputs. Run `compare_scenario` with the independently determined active addresses and separately reject extra or missing model cells. Keep the established tolerance. Use the formal workflow and its review gates when formal acceptance is requested.

Report cases, outputs, active evaluations, mismatches, worst address and absolute difference. Separate fresh Excel results from saved receipts. Report Excel capture time separately from Python throughput. Save the benchmark JSON, reconciliation table, tested command and unresolved product assumptions. Run evidence applies to the tested cases only.
