# Native Excel parity fixtures

`A.xlsx` and `B.xlsx` and their matching JSON records were captured for #65. The 20 tests replay those files directly. A preserves Boolean `TRUE`, text `"2"` and numeric `3` as different input types. The formula set also checks exact errors and their positions. The default Python CI jobs discover all parity tests with pytest on Linux.

## Synthetic term-life workbook

The workbook projects 1,000 identical policies over four annual periods with a 10,000-unit face amount. The 1.8% annual premium rate gives a level premium of 180 units per in-force policy. The rate table has five attained ages (35–39) and two columns of synthetic annual mortality probabilities. `Main!B4` selects standard (1) or preferred (2). An exact age lookup uses issue age plus year minus one. `Main!B3` scales the selected mortality probability.

Each year starts with the previous year's closing in-force, or 1,000 in year one. Premiums are received on opening in-force. Expected deaths equal opening in-force times the selected mortality. Claims equal deaths times face amount. Net cash flow is premiums less claims. At the end of the maturity year, deaths are applied first and the remaining policies expire with no maturity benefit. Later rows retain their attained age for traceability and have zero in-force and cash flow. Expected policy counts may be fractional. There are no other decrements, expenses or discounting.

| Case | Issue age | Mortality multiplier | Column | Term |
| --- | ---: | ---: | ---: | ---: |
| `baseline` | 35 | 1.0 | 1 | 3 |
| `age_only` | 36 | 1.0 | 1 | 3 |
| `rate_only` | 35 | 1.5 | 1 | 3 |
| `age_and_rate` | 36 | 1.5 | 1 | 3 |
| `rate_column` | 35 | 1.0 | 2 | 3 |
| `last_maturity` | 35 | 1.0 | 1 | 4 |

The required coverage is fixed in `capture_term_life.py`. Every case compares five targets (`Main!B9` and `Main!B18:B21`) and all nine calculated columns in each of the four projection rows (`Main!B12:J15`). The source evaluator, freshly compiled mapped formula functions and a fresh standalone package each compare all 41 coordinates against the Excel record. Comparisons check formula identity, exact coordinates and scalar types. Absolute and relative numerical tolerances are both `1e-12`. The standalone process runs with isolated Python and site imports disabled, after removal of its scenario workbook.

## Capture and review on Windows

Run from the repository root with desktop Excel and the `excel` extra installed. The capture explicitly requires `EXCEL_TO_ACT_TEST_NATIVE=1` and a new output directory whose parent exists.

```powershell
uv sync --locked --extra dev --extra excel
. .\.venv\Scripts\Activate.ps1
$env:EXCEL_TO_ACT_TEST_NATIVE = '1'
python tests/fixtures/excel_parity/capture_term_life.py --out "$env:TEMP\term-life-capture-review-1"
python -m pytest -q tests/test_saved_scenario_cli.py
Remove-Item Env:EXCEL_TO_ACT_TEST_NATIVE
```

The capture opens an isolated, read-only copy in a new Excel instance. The shared native capture disables macros, events and link updates, writes the scenario inputs, checks typed readbacks and confirms that `CalculateFullRebuild` completed. The new record stores the source and opening-copy SHA-256 digests, tool and package versions, Excel version/build, UTC time, case IDs, typed input readbacks and their digests, formulas and raw Excel `Value2`. The synthetic business model expects numeric results. An Excel cell error aborts capture. The existing A/B samples retain their genuine error codes and raw Excel error values.

Review the staged record before replacing `term_life.json`. Confirm the source and copy digests match, every case has four input readbacks, every target and period has the intended formulas and values, and the maturity row and later rows behave as described. Repeat the native capture in another new directory and compare all records. UTC will vary. A different Excel build or capture-script revision can also change provenance. The committed capture was independently reproduced on Excel 16.0 Build 20625, including 24 typed input readbacks and 246 formula/value records. A disabled or failed capture leaves the existing reference intact.

## Offline replay

After installing the project and pytest using the existing CI setup, run these commands from a clean checkout without opting in to Excel. Replay needs no network or Excel. A missing required workbook, record, case or formula coordinate fails the tests.

```sh
python -m pytest --collect-only -q tests/test_excel_parity.py
python -m pytest -q tests/test_excel_parity.py tests/test_saved_scenario_cli.py \
  tests/test_step5_workflow.py tests/test_step5_variations.py tests/test_output_scope.py
python -m pytest -q -s tests/test_excel_parity.py -k shared_formula_parity
```

The parity module collects 40 items, including 20 individually reported shared formulas and six term-life scenarios. The six workbook/JSON files total 78,950 bytes as stored in Git and in a clean Linux checkout. The term-life pair accounts for 55,088 bytes. Local sizes for the A/B JSON files may vary with Git's checkout line endings. The test format has no production approval or delivery effects. Stage 5 uses its native oracle preflight and exact-case receipt checks during reconciliation and finalization.

An isolated Ubuntu 24.04 WSL run with Python 3.12.3 and only loopback collected and passed 111 tests in the selected suites. Fresh pytest processes ran the new parity suite in 1.44 s on the first run and 1.06 s on the repeat. The same 71 existing tests took 2.17 s and 1.62 s on the baseline and 1.76 s and 1.75 s with the fixture change. These wall-clock observations did not flush the system disk cache.
