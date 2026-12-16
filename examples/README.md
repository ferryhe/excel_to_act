# examples

The demo below creates a small synthetic workbook locally. Do not commit client workbooks.

## Pricing input combinations

For an existing Pricing workflow, [pricing-domain.json](pricing-domain.json) declares the numeric limits and extra source table cells. [pricing-changes.json](pricing-changes.json) selects a 37-year-old female, a 27-year term and four payments with the packaged rates. See the [build and calculation commands](../docs/cli.md#exploring-new-input-combinations). The workbook and rate values are local inputs.

Use [pricing-batch.json](pricing-batch.json) to run the saved defaults, two single changes and a joint change. See [batch calculations](../docs/cli.md#batch-calculations).

## Saved scenario from Excel to Python

Run the [complete CLI example](../tests/test_saved_scenario_cli.py) from the repository root with the development dependencies installed.

```powershell
python -m pytest -q tests/test_saved_scenario_cli.py
```

The test creates a three-sheet workbook in a temporary directory. The workbook name `TotalCost` points to `Summary!D4`. The formula applies an 8% rate from a second sheet to an amount of 125. The test extracts and indexes the workbook, builds the input catalog, maps the formula, generates a standalone bundle and checks that Python returns 135. The input values are both worksheet literals. No external capture is needed.

To include native Excel on Windows, run the same example with the following setting. It opens a temporary copy with macros disabled, rebuilds the workbook and compares the two inputs, named result and formula cell.

```powershell
$env:EXCEL_TO_ACT_TEST_NATIVE = "1"
try { python -m pytest -q tests/test_saved_scenario_cli.py }
finally { Remove-Item Env:EXCEL_TO_ACT_TEST_NATIVE }
```

The fixture simulates reviews only in its own temporary test workflow. For a real source, follow the [CLI guide](../docs/cli.md) and obtain each actual decision. The example prepares five files. Step 3 drafts two of them and writes a separate review file for each. Check the drafts before using them with a new workbook.

| File | Source of its contents |
| --- | --- |
| `targets.json` | Output name, start cell, order and shape for the selected scenario |
| `input_catalog.json` | `draft-catalog` proposes inputs, groups, coordinates and value-source policy for those targets |
| `semantic_map.json` | `draft-semantic-map` proposes logical variables and equations from the candidate trace and profile |
| `design.json` | Checked continuation analysis, scenario inputs and calculation path |
| `implementation.json` | Current discovery, name and cell bindings, and ordered execution pass |

## Step1 directory demo

Run from the repository root after installing the package. Create the demo under the ignored `input/` directory, then convert, check, and finalize it under `output/`. The CLI also records unsupported and unreadable files alongside successful conversions:

```powershell
excel-to-act step1 tools
excel-to-act step1 agent
$demoInput = "input/step1-demo"
$demoOutput = "output/step1-demo"
New-Item -ItemType Directory -Path $demoInput -Force | Out-Null
python -c "from openpyxl import Workbook; import sys; book = Workbook(); sheet = book.active; sheet.title = 'Demo'; sheet['A1'] = 2; sheet['A2'] = 3; sheet['B1'] = '=SUM(A1:A2)'; book.save(sys.argv[1]); book.close()" "$demoInput/example.xlsx"
$converted = excel-to-act step1 convert $demoInput --out $demoOutput | ConvertFrom-Json
$run = Join-Path $demoOutput $converted.entries[0].run_path
excel-to-act step1 check --run $run
$finalized = excel-to-act step1 finalize --run $run | ConvertFrom-Json
$finalRun = Join-Path $demoOutput $finalized.final_output
$finalRun
```

The conversion JSON gives each candidate's `entries[].run_path`, relative to the output directory. The saved `batch_handoff.json` is inside the returned batch artifact path. Finalization returns `final_output`; use `$finalRun` as `step1 report --run` for a new workflow. Inspect `handoff.md` for the human boundary and `handoff.json` for the host agent. Formula values are not recalculated, and finalization does not record Agent or human approval. The agent chooses from the installed tool catalogue, follows diagnostics, and stops after two consecutive no-progress results or three cumulative recovery attempts.

Logical coverage and package-part parsing use separate ratios. `--parsed-package-min` sets a lower bound on actually parsed package parts (default `0`), and `--opaque-max` sets an upper bound on opaque package parts (default `1`); each denominator is all non-directory OOXML ZIP members. Opaque parts are byte-preserved but never count as parsed. `--no-allow-opaque` rejects them regardless of those numeric limits.
