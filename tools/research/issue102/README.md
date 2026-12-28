# Optional Formualizer numerical comparison (#102)

The production preview uses the same bound workbook, captured inputs and approved
targets as Python discovery. It returns an engine, version, source and fallback
status. Python discovery still provides the active evidence used by generation,
native Excel reconciliation and delivery. The preview writes no evidence used by
those stages. See [CLI](../../../docs/cli.md) and [Studio](../../../docs/studio.md).

## Matched inputs and first differences

Microsoft Excel recalculated private copies with macros, events and link updates
disabled. The original three-formula example matched Python, the Rust wheel and
the native Rust workbook across four scenarios and 12 target observations. The
three-sheet restructured model moved the input to `Input Deck!G9` and introduced
a defined selector, intermediate calculations, a reversed lookup, OFFSET, a
legacy array and lazy and active cycles. Seven supported outputs matched across
four scenarios and 28 target observations. Excel capture excluded the active
cycle as a comparison target. The wheel and native API returned typed `#CIRC!`
for it. Python blocked the active cycle with the cell path. The independent
fixtures have no external cuts. The production external-capture regression
uses the approved override and identifies it in the preview.

| Evidence | First difference and scope |
| --- | --- |
| Wheel static graph | In the saved `Main!D1` run, the graph adds the unused `C1`. It also includes both lookup return rows. Formula text is normalized, for example `=IF(A1 = 1, B1, C1)`. With one node and one link, its result explicitly reports truncation and at least two omitted items. |
| Public Rust `RecordingContext` with `ReadLog` | Original IF and VLOOKUP give the selected arm, lookup key range and selected return as 0-based inclusive rectangles. The error branch returns `#DIV/0!` only when executed. The probe carries the original formula and harness-provided owner position. The recorder itself gives no branch site or argument number, lookup selection reason or per-cell consumption inside a recorded rectangle. |
| Restructured direct reads | `Settlement!K12` records the selected cached `Settlement!C8` and the selector. The Python path also records `C8 → Rate Shelf!K17`. That transitive edge is absent from a single recorded interpreter call. The public `ReadSink` callback exposes the folded name `settlementmode` when implemented by this probe. Plain `ReadLog` discards it, and the callback gives no name resolution scope. OFFSET gives the resolved rectangle, whereas Python also captures the base address and offsets. |
| Arrays and cycles | The Rust interpreter run at the array anchor returns the 1 × 2 array; the workbook value API exposes two scalar cells. The follower contains no original formula text to interpret. Python records `Settlement!N21 → M21` as an array-anchor edge. Both skip the self-edge in the inactive cycle arm. Python's active cycle blocks discovery and provides the path. |
| Change set and cache | The Rust target delta includes the initial three output positions, is empty on the unchanged call, and includes the outputs again on switching and restoration. It does not list the still-relevant inputs. An empty delta proves no recorded value changes. The Python same-evaluator repeat kept the same cache size and returned the same values. The Rust per-formula probe reinterprets independently over the evaluated workbook and cannot establish production cache hits, invalidation reasons or which formula was natively rerun. |

A complete Rust trace would need a public production evaluation stream with
formula ownership and original source text, dynamic predecessor edges through
evaluated and reused nodes, branch sites and selections, lookup selections,
resolved name scopes, dynamic range provenance, spill-anchor links, typed
errors and cycles, cache invalidation and coverage limits. The probe uses only
public upstream APIs at
[Formualizer 0.18.0 release commit](https://github.com/PSU3D0/formualizer/tree/8acc18ce5fe973333daad9ff05ecac34b98c2b56)
and has no dependency on the upstream test workbook or private engine code.
The supported production scope is a pinned, explicit numerical preview of
approved targets. Workflow progress requires regular Python discovery and the
existing review and reconciliation evidence.

## Existing Step 3, 4 and 5 cases

The Windows x64 Formualizer 0.18.0 wheel used the unchanged existing test
workbooks below. The comparison records each source SHA-256 before returning
results. The Step 4 capture and both Step 5 Excel receipts have separate hashes.

| Existing fixture | Bound scenario and result |
| --- | --- |
| [Step 3 formula workbook](../../../tests/test_step3_calculation.py) | Saved inputs and no external overrides. Python reads `Main!D1` (`=IF(FALSE,1/0,7)`) as 7. The wheel first diverges at workbook load with `#NAME?` for the unrelated external reference in `Main!D15`. It never receives the requested `D1` target. |
| [Step 4 external-input workflow](../../../tests/test_step4_external_inputs.py) | Saved `Main!A1 = 3`, target `GP` at `Premium!J1`, rate axis `Rates!A2:A3 = [0, 1]` and approved cuts `Rates!B2:B3 = [3, 4]`. Without the capture, discovery blocks before native evaluation. With the approved rate-file capture, Python and the wheel both return 6. |
| [Step 5 native Rust trial](../../../tests/test_rust_trial.py) | No external overrides. In one wheel workbook the edit to `Model!A1` is 10 → 15 → 10. The same Step 3 evaluator and the wheel agree with the native Excel receipts at `Model!B2/B3/B4/C1`: [12, 22, 32, 66], [30, 45, 60, 135], [12, 22, 32, 66]. Restoration checks the first receipt again. All 12 values agree. The Python record keeps the IF and IFERROR branch selections separately. |

Reproduce on Windows with desktop Excel, Rust, Chrome or Chromium, Python with
the repository's `excel,dev` extras, Playwright and the pinned wheel. Use a fresh
external lab directory. The existing test captures macro-disabled native
Excel evidence. The comparison command reads those receipts and uses private
temporary files for the Step 3 and 4 fixtures.

```powershell
$lab = 'C:/bench/issue102-existing'
New-Item -ItemType Directory -Path $lab | Out-Null
$env:PYTHONPATH = "$PWD/src;$PWD;$PWD/tests"
$env:EXCEL_TO_ACT_TEST_NATIVE = '1'
python -m pip install --only-binary=:all: formualizer==0.18.0
python -m pytest -q tests/test_rust_trial.py::test_rust_trial_with_real_excel_rust_and_chromium --basetemp "$lab/native"
$case = Get-ChildItem -LiteralPath "$lab/native" -Directory -Filter 'test_rust_trial_with_real_exce*'
python tools/research/issue102/compare_existing.py $case.FullName > "$lab/existing.json"
```

Keep the pytest log, `existing.json` and the case's two `excel_oracle.json`
receipts with the matching workbook to replay the comparison offline.

## Matched #93 timing

One Windows host, Intel Core Ultra 7 265KF. Ubuntu 24.04 under WSL2, CPython
3.12.3, Formualizer 0.18.0 Linux x64 wheel, Rust 1.100.0 release build with
optimization level 2. Six isolated serial runs per row with rotated engine
order, reused OS cache and native thread limit 1. Every row returned all 180
expected typed values across five requests and six cells. The isolated
standalone runner also compared all 30 active formula cell values to the
separate Excel capture. It used the established compiler, removed the bound
source workbook, ran the generated bundle with `-I -S`, and asserted that
Formualizer, openpyxl and the project package were absent.

| Path | First call ms | Changed input ms | 5-case process wall ms | Peak RSS MiB |
| --- | ---: | ---: | ---: | ---: |
| Python evaluator and active evidence | 2.599 | 1.618 | 534.079 | 41.188 |
| Rust wheel, numerical only | 0.310 | 0.024 | 591.888 | 59.166 |
| Rust executable, numerical only | 0.174 | 0.025 | 4.056 | 14.375 |
| Rust executable plus partial direct reads | 0.214 | 0.043 | 3.829 | 14.375 |
| Rust with complete active trace | Unavailable | Unavailable | Unavailable | Unavailable |
| Python active evidence and Rust wheel together | 2.916 | 1.619 | 594.324 | 59.436 |
| Generated standalone Python bundle | 0.918 | 0.360 | 36.434 | 18.883 |

First and later call columns include input writes and calculations. Python
reopens its evaluator for each changed workload. Rust and the wheel reuse their
native workbook; their separate load medians were 1.363 ms (executable),
1.223 ms (direct-read executable), and 1.463 ms (wheel). The executable
partial-recording boundary includes interpreter construction, parse and read
log projection. The wheel boundary includes the two input writes and one
bulk read, conversion across the Python/native boundary. Native execution
and wheel calls were measured separately; subtracting their durations would
mix different builds and should not be used as a precise FFI measurement.
The double path runs both whole scenario sequences in the same process. Its
wall time includes both setups, both passes and output serialization. RSS is
the kernel process peak from GNU time. The native processes were a single
process each. These scope-specific measurements exclude approvals, Excel
reconciliation and delivery. The small one-shot wall variation between Rust
rows does not establish an end-to-end improvement. The #100 archive is
unchanged.

## Reproduce

Run from the repository root with Python dependencies, the pinned Formualizer
wheel for the comparison, a clean external probe directory and the pinned
upstream Rust checkout. Install the Excel extra for native capture on Windows.

```bash
export PYTHONPATH="$PWD/src:$PWD"
TOOL="$PWD/tools/research/issue102"
LAB=/absolute/path/to/fresh-probe-directory
mkdir -p "$LAB"
git clone https://github.com/PSU3D0/formualizer.git "$LAB/upstream"
git -C "$LAB/upstream" checkout 8acc18ce5fe973333daad9ff05ecac34b98c2b56
cp -R "$TOOL/rust" "$LAB/probe"
cargo +1.100.0 build --release --locked --manifest-path "$LAB/probe/Cargo.toml"
PROBE="$LAB/probe/target/release/excel-issue102-read-probe"

for layout in issue restructured; do
  python "$TOOL/compare_reads.py" "$LAB/matched" prepare "$layout"
  for mode in python wheel static; do
    python "$TOOL/compare_reads.py" "$LAB/matched" "$mode" "$layout" > "$LAB/matched/$layout/$mode.json"
  done
  for mode in plain read delta; do
    "$PROBE" "$LAB/matched/$layout/input.xlsx" "$LAB/matched/$layout/spec.json" "$mode" > "$LAB/matched/$layout/rust-$mode.json"
  done
done
```

On Windows with Excel, run `compare_reads.py LAB/matched native {issue,restructured}`
for each layout and `python -m tools.research.issue93.benchmark --capture --out
LAB/issue93-capture --engine-python PATH_TO_PINNED_REFERENCE_ENV --formualizer-mode
targets`. The capture leaves the original inputs intact. Move its output files
with their relative paths intact for Linux timing if needed.

```bash
python "$TOOL/standalone.py" "$LAB/matched/standalone" --prepare "$LAB/issue93-capture/synthetic-claims.xlsx"
python -I -S "$TOOL/standalone.py" "$LAB/matched/standalone" > "$LAB/matched/standalone/isolated-results.json"
python "$TOOL/time_reads.py" "$LAB/matched" "$PROBE" > "$LAB/matched/timings.json"
python "$TOOL/verify_reads.py" "$LAB/matched" "$LAB/issue93-capture"
```
