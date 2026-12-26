---
name: excel-model-performance
description: Benchmark and speed up generated Excel-to-Act Python models, including batch execution, profiling, comparison with fresh Excel results and decisions about a Rust prototype. Use for performance work on an existing standalone model.
---

# Excel model performance

Keep the original standalone folder, source workbook and workflow approvals intact. Build candidates in new directories from the generator in the checkout. Check the model's documented public interface before using these helpers. They support generated modular and exploratory models with `run_model(inputs, external_data)` and optionally `run_batch(requests, include_cells=..., workers=...)`.

## Classify in Step 4 and measure generated code in Step 5

Run `workflow calculate --workflow DIR` after design approval. For a v2 design inspect the bound `classified_ontology.json` and its per-Calculation `classification`. Record formula families, templates, structure and P/S/T classifications with separate denominators. Step 4 identifies candidates. Step 5 generates code and reports actual binding and implementation counts, module sharing and source bytes. P varies by policy, S by scenario and T by projection period. Distinguish shared constants, per-policy and per-scenario calculations, mixed axes, unresolved objects and trace-only evidence. An axis label alone cannot authorize reuse. Preserve the formula order within a request. Split independent requests across CPU processes.

After the modular model is generated and approved, Studio Step 5 and `workflow batch --workflow DIR --workers 2` compare its full batch with serial calls. This optional trial does not grant approval or replace independent Step 6 Excel reconciliation. Use a main guard for multiprocessing. When available, pass a fresh `stats={}` to `run_batch` and report actual workers, formula hits by axis and identical-request hits. Keep experimental inputs in a separate engineering copy.

## Establish the comparison

Freeze one JSON list of full requests. Each row contains exactly `case_id`, `inputs` and `external_data`. Use the reviewed request files or `make_request` for new cases. Keep unique IDs, ordered axes, source hashes, rate versions and direct input vectors. Include a saved case, single-input changes, combinations, boundary cases and scenarios exposing different lookup branches when available. Record the workbook digest. Retain independent active address sets from the source traces. Never infer expected coverage from the optimized program.

From this skill directory run the benchmark in separate processes on the same machine, Python and ordered input list. Use a fresh directory per run. Use the same verified bundle to compare execution modes. Each invocation saves the full first result and checks that all repeats produce identical evidence. The API timer excludes request file reading, the initial model import, result validation by the script and evidence file writes.

```powershell
python -I -B -S scripts/benchmark.py MODEL REQUESTS.json serial --mode single --repeat 6
python -I -B -S scripts/benchmark.py MODEL REQUESTS.json batch-one --mode batch --workers 1 --repeat 6
python -I -B -S scripts/benchmark.py MODEL REQUESTS.json batch-parallel --mode batch --workers 4 --repeat 6
python -I -B -S scripts/compare_runs.py serial batch-one
python -I -B -S scripts/compare_runs.py batch-one batch-parallel
python -I -B -S scripts/benchmark.py MODEL REQUESTS.json cold-parallel --mode batch --workers 4 --cold
```

Use `--mode single` for cumulative `run_model` timing (`serial_api_cumulative`). Both one-worker and multi-worker `--mode batch` time the full `run_batch(include_cells=True)` call (`batch_api`), including internal checks, worker startup and transfer. `timing.json` records the first API call, the repeated call median and range, machine and Python details, bundle and request hashes, and per-sample workers and reuse where the model exposes them. Keep the bundle, requests, and exact `results.json` alongside that record to replay the run.

Compare `first_speedup` and `warm_speedup` separately. The comparator reports ratios only with matching bundle, requests, environment, full result evidence and sample counts of at least six. Historical records or runs against different bundles can still be checked for output drift. Compare distinct policies crossed with distinct scenarios to measure shared work. Keep `--mode compact` observations separate. They check the summary projection. `--cold` launches a new Python process for one API sample and records `process_end_to_end` through the last benchmark output write. After the child exits successfully, the parent saves that observation in `cold_timing.json` alongside the separate API record.

## Find and remove measured costs

Profile an ordinary case and a different active branch using `cProfile` outside the timing loop. Inspect both self time and cumulative time. Avoid summing nested cumulative times.

* If asset parsing dominates, verify and read a single snapshot per batch or worker. Initialize fresh logical values and defaults for every case.
* If table scans dominate, index resolved keys once per request. Preserve first-match order, case-insensitive text, numeric and approximate lookup rules and lazy return columns. Never cache unresolved formula slots or values from another case.
* If execution still dominates, measure single-process changes separately from process parallelism. Test repeated and reversed requests, changes followed by defaults, invalid IDs, stale axes, a failed worker and equality of all cells across worker counts. Require a main guard for Windows multiprocessing in user scripts.
* If considering Rust, profile the optimized version first. Prototype one substantial computation per language crossing, retain Python validation and reporting, then include conversion costs in the measurement. State when there is no Rust benchmark.

## Reconcile before claiming equivalence

For fresh comparisons use the project's independent Excel capture on a private copy, with macros and links disabled. For literal scalar and direct-vector scenarios, `excel_to_act.steps.step5.scenario_excel.capture_scenarios` writes every scalar and rate before a full rebuild. Bind target addresses and ranges from source evidence. Check workbook hashes, request identity, Excel completion, all supplied literals, axes and named outputs. Run `compare_scenario` with the independently determined active addresses and separately reject extra or missing model cells. Keep the established tolerance. Use the formal workflow and its review gates when formal acceptance is requested.

Report cases, outputs, active evaluations, mismatches, worst address and absolute difference. Separate fresh Excel results from saved receipts. Report Excel capture time separately from Python throughput. Save the benchmark JSON, reconciliation table, tested command and unresolved product assumptions. Run evidence applies to the tested cases only.
