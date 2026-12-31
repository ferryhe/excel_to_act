# Reproduce the bounded-period fixtures

The life fixture uses a vertical monthly cash flow and returns the existing 27-column
selector row shape. The loan fixture uses a horizontal balance recurrence with business
periods starting at 9. Both have two scenario coordinates per policy and retain the
original output order. The six-column loan row has its own contract.

Create either workbook with `tools.research.issue157.fixtures.fixture`. The function
returns the arguments to `prepare_selector_evidence` and the coordinate declaration.
Pass the verified evidence and `bounded=True` when calling `write_selector_model`.
The default model and the default generation mode use full calculation. An explicit
bounded export without coordinate proof keeps full calculation and records why.

- Python and compiled Rust accept `--batch 0` for a no-cut run and
  `--batch 0 --bounded` for bounded calculation with reuse held off. Each selector is
  an integer on stdin and each result is one ordered JSON array on stdout.
- Add `--period-trace` after the cache limit to get one diagnostic record per successful
  request on stderr, followed by the batch summary. The trace reports group IDs from
  the generated `EFFECTIVE_PERIOD_BOUNDS` record. A null bound indicates missing
  evidence, including selector-wide bounds. Individual traces can also be consumed
  through Python's `period_trace` callback or Rust's `run_with_period_trace`.
  A bounded export without coordinate proof keeps the original stream and reports
  empty group bounds and a null upper bound for each traced request. Its batch
  summary reports zero proved-group work and the missing-evidence reason.
- The formal synthetic bundle is built by `formal_fixture` in
  `tests/test_period_bounds.py`. Use `run_batch(..., include_cells=False, bounded=True, stats={})`
  for target-only execution. A verified top-level IF preserves its branch mask
  when the driver reconstructs its proven numeric tail. The driver retains full
  calculation for complete cell evidence, unsupported branch observations, an exact-case
  variant or an input outside the proven bound. For a no-cut comparison add
  `track_periods=True` when passing `stats`; ordinary statistics keep their existing fields.
- For an approved saved scenario, run `python model.py --bounded` or call
  `run_model(bounded=True, include_cells=False, stats={})`. The bundle validates its
  source and program assets before using the saved-scenario guard. Explicit
  bounded or period-tracking calls use each bundle's checked programs. If the
  process has an incompatible support module loaded, the explicit call identifies
  that module and asks for a fresh process. The CLI writes period statistics to stderr while writing
  the usual result file.

Only guarded cells proved to produce a numeric zero can be skipped. The generated
program supplies that value and keeps the original reduction order and shape.
Counts cover periods in proved groups. Independent rows or outputs can still
require the original projection. A failed batch reports the first error and has
no completed batch totals.

Run the regression matrix with the following command.

~~~sh
PYTHONPATH=src:. python -m pytest tests/test_period_bounds.py tests/test_selector_model.py \
  tests/test_rust_loops.py tests/test_step4_modular_compiler.py tests/test_execution_plan.py
~~~
