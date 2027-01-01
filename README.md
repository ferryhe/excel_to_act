# excel_to_act

English | [简体中文](README.zh-CN.md)

Licensed under the [Apache License, Version 2.0](LICENSE). See [NOTICE](NOTICE).

[Excel benchmark rankings](https://ferryhe.github.io/excel_to_act/?lang=en) · [Original tool catalog](https://ferryhe.github.io/AI-Actuarial-CaseStudy/excel/) · [Build and publish](tools/research/issue95/README.md)

## Workflow and ontology studio

Run `excel-to-act views serve --projects output` and open [the local Studio](http://127.0.0.1:8765/). Sign in as `studio` with the password printed in the launch terminal. Select a project or upload a workbook. Track the eight steps on the left and use chat on the right for actions and approvals. Ask “Show GP dependencies” or “Show the differences in a table in the center” to display one result at a time. Choose **＋ Options** for manual editing and other commands. Studio saves versioned annotations and connects to your signed-in Codex CLI for scoped discovery and independent review. See the [Studio guide](docs/studio.md) for prerequisites and acceptance limits.

See [project tools](docs/studio.md#optional-project-tools) for optional MCP access to stage reports, workbook cells, scenarios and ontology dependencies.

Use **Formula capabilities** in Studio or `excel-to-act capabilities model.xlsx` to inspect formula coverage and backend gaps without running the model. [Python, CLI and MCP examples](src/excel_to_act/report/README.md#formula-capabilities)

Studio supports English and Simplified Chinese, light and dark themes, a workbook selector and Codex suggestions for inputs, outputs and test values. In Step 3, generate an editable scenario matrix automatically or pick raw scalar inputs and numeric formulas by name or cell address in Excel first. Check ranges, edit variations and request independent review. Native recalculation requires Windows and Microsoft Excel. Models with external rate vectors require existing scenario-specific evidence.

Run `excel-to-act views studio --workflow WORKFLOW_DIR --out output/studio.html` and open the new local file. Browse all available reports, trace Step 3 objects back to Excel, review agent suggestions and edit business definitions. See the [studio guide](docs/studio.md) for offline drafts, discovery and preview validation.

Use the complete [`excel-to-act` skill](.agents/skills/excel-to-act/SKILL.md) for agent-driven conversion. The [release guide](docs/release.md) covers the versioned skill/plugin ZIP, matching Python wheel, installation, checksums, and publication requirements. The runtime includes dedicated Step 7 delivery and Step 8 reporting skills.

The native workflow has eight steps. After design approval, **4 · Calculation classification and optimization candidates** identifies formula structures and how calculations vary by policy (P), scenario (S) and period (T). It writes a classified ontology, preserving the approved design. Step 5 generates code from that revision. Once the model is approved, Step 5 can compare CPU batches with individual calls and report actual reuse. Steps 6 through 8 independently reconcile with Excel, deliver internally and produce the final report.

For new input combinations in a reviewed variable model, see [Exploring new input combinations](docs/cli.md#exploring-new-input-combinations). The separate Python model leaves the accepted cases and their approvals unchanged.

For [batch calculations](docs/cli.md#batch-calculations), supply an ordered list of named scenarios. The [performance skill](.agents/skills/excel-model-performance/SKILL.md) measures the speedup and checks scenario-level results.

## Workflow

```mermaid
flowchart TD
    X[Excel in input/] --> S1[1 · Extract and preserve]
    S1 --> A1{Agent → human}
    A1 -->|approve| S2[2 · Index and validate]
    S2 --> A2{Agent → human}
    A2 -->|approve| S3I[3a · Classify and confirm inputs]
    S3I --> A3I{Agent → human}
    A3I -->|confirm| S3[3b · Analyze and design]
    S3 --> A3{Agent → human}
    A3 -->|approve| C[4 · Classify calculations and identify opportunities]
    C --> S4[5 · Generate standalone Python]
    S4 --> A4{Agent → human}
    A4 -->|approve| S5[6 · Validate and reconcile]
    S5 --> A5{Agent → human}
    A5 -->|approve| S6[7 · Prepare internal package]
    S6 --> A6{Agent → actual human}
    A6 -->|approve| D[Deliver exact package and verify readback]
    D --> S7[8 · Final conversion report]
    S7 --> A7{Agent → actual human}
    A1 & A2 & A3I & A3 & A4 & A5 & A6 & A7 -->|reject| R[Return to a responsible stage · revise · review]
```

Use `step1 report --run FINAL_RUN --out NEW_DIR`, then follow the Step 2–6 commands and review gates. A passing saved-scenario comparison verifies a standalone Python bundle for that scenario. Step 7 internal delivery also requires a variable-input contract and matching case evidence. Native `exact_cases` workflows use the approved Step 6 aggregate report directly. See [delivery prerequisites](docs/cli.md#6-package-and-internally-deliver-the-approved-tool) for the other routes. `workflow status --workflow DIR` shows current evidence, effective internal delivery, and the next permitted stage. Step 7 requires review of its exact package and report pair before delivery, followed by successful execution and readback of the delivered files. The [workflow guide](docs/workflow.md) also describes attaching approved parent evidence as read-only input.

## CLI and deliverables

Run `excel-to-act stepN tools`, `excel-to-act stepN agent`, or `--help` for current commands, limits, and instructions.

CLI commands and approval IDs remain stable for existing projects. Studio steps 5–8 use `step4` through `step7`. Read `steps` and `next_step` in `workflow status` and use the corresponding `approval_stage` for decisions.

| Stage | Main commands | Main deliverables |
| --- | --- | --- |
| 1 · Extract | `step1 convert`, `check`, `finalize`, `report` | Preserved source parts, inventories, `import_checkpoint.json/.md` |
| 2 · Index and read | `step2 index`, `validate`, `prepare`, `query`, `trace`, `report` | Index, source-bound reading package, bounded evidence packets and traces |
| 3 · Analyze and design | `step3 prepare`, `fields`, `dependencies`, `input-catalog`, `query`, `trace`, `source-trace`, `produce-exact-cases`, `profile`, `plan`, `check`, `report`, `interface` | Confirmed inputs, targets, source candidates, variables, equations, modules, and `analysis_design.json/.md` |
| 4 · Classify calculations | `workflow calculate --workflow DIR` | Classified ontology, risks and optimization candidates |
| 5 · Generate | `step4 capture-external`, `discover`, `plan`, `generate` | Modular standalone bundle, source map, separate input/metadata records, generation report |
| 6 · Validate | `step5 validate`, `oracle`, `reconcile`, `finalize-cases` | Isolated execution evidence, native Excel capture, numerical comparison report |
| 7 · Internal package | `step6 candidate`, `deliver`, `revoke` | Versioned exact bundle, candidate JSON/Markdown pair, separate delivery and readback record |
| 8 · Final report | `step7 report`, `skill`, `template` | Human conversion report and JSON evidence |
| Workflow | `workflow attach`, `bind-comparison`, `status`, `confirm`, `reject` | Native or pinned-parent origin, current decisions, effective internal delivery |

Step 3 works backward from declared results and confirms scalar, vector, table, raw, and formula-derived input boundaries. Step 5 generates modular code only for supported, bound designs, after the semantic mapping and implementation preflight pass. Check the current tool catalog and source adapter for formula and input-shape limits; the workflow is not a universal Excel compiler. Formula caches are not model inputs, and extraction does not run VBA. Step 5 smoke evidence proves bundle execution only. Native Excel comparison requires Windows and Microsoft Excel. A tested scenario does not establish all-configuration coverage, actuarial certification, feedback solving, or GPU support.

Primary handoffs lead with the decision, scope, verified results, limits, unresolved choices, links to JSON/Markdown evidence, and the next review action. Detailed provenance and review records stay in the evidence appendix. Missing facts are unknown or “Not recorded,” never zero. `workflow.json` is the current acceptance ledger.

## Use

Python 3.13 is the minimum. Use [uv](https://docs.astral.sh/uv/) with Python 3.14 for development. CI tests both versions. Use 3.14 in production after validating the dependencies and optional features needed by that deployment. Install the optional `vba` extra when using the VBA inspection tools.

For a first conversion, verify one saved scenario before opening the model to variable inputs.

The [runnable example](examples/README.md#saved-scenario-from-excel-to-python) shows all five input files and checks a three-sheet model with an optional native Excel comparison.

1. **Choose a result.** Start with a scalar formula named at workbook level. Record the cell, units and intended use. Step 3 can analyze larger regions. Confirm that every output has an executable name binding before generation.
2. **Define the inputs.** Use `step3 draft-catalog` to trace backward from the result. Review raw inputs, axes, constants and external data. Follow the [Step 3 guide](docs/cli.md#3-explore-and-report-the-design) to confirm the catalog. Keep that analysis intact. Trace and profile formulas in a new directory, run `step3 draft-semantic-map`, review the open items, then plan and check the model.
3. **Generate and run.** Start with `step4 discover` when there are no external inputs. For external rates, follow the design and import them directly with `step4 capture-external --rate-file rates.json` or calculate them with native Excel using `step4 capture-external`. Run implementation preflight before Python generation.
4. **Compare with Excel.** Run `validate`, `oracle` and `reconcile` in order for the [saved scenario](docs/cli.md#saved-scenario-validation). Check coverage first. For differences, start with the upstream input or formula identified by `first_divergence`. The report marks insufficient evidence as `unresolved`. Reconcile the saved scenario before considering variable inputs or delivery.

The [Step 1 demo](examples/README.md) creates its own synthetic workbook and runs extraction through finalization. Native Step 6 approval requires [finite-case preparation](docs/cli.md#finite-case-preparation) and [variation testing](docs/cli.md#exact-case-validation). Run `excel-to-act step5 run-variations --workflow WORKFLOW_DIR` to check every approved request in isolated Python and native Excel. A saved scenario alone cannot pass this gate.

```powershell
uv sync --locked --extra vba
. .\.venv\Scripts\Activate.ps1
excel-to-act step1 tools
excel-to-act step1 agent
excel-to-act workflow status --workflow WORKFLOW_DIR
$BUNDLE = "output/WORKFLOW/stage4/bundles/revision-NNNN/bundle"
python "$BUNDLE/model.py" --out "output/result.json"
```

This runs the generated bundle's saved scenario. Add `--inputs REQUEST.json` only for a bundle with an approved variable-input contract. The stage reviews still apply.

## Toolchain compatibility

| Component | Version and scope |
| --- | --- |
| Python | CPython 3.13 minimum, 3.14 for development and validated deployments. CI tests both with uv and Ruff. |
| Rust | Generated crates use edition 2021 and a pinned Cargo.lock. The #90 and #94 research extensions use PyO3 0.30.1, which requires Rust 1.85 or newer. Build separately for each CPython minor version. |
| C | No standalone C compiler is required by the default Python package. Native dependencies need a compatible platform, compiler runtime and Python ABI. |
| CUDA | Optional. Match the GPU architecture, driver, toolkit and runtime libraries for the selected backend. The #165 Linux probe looks for NVRTC 13, 12 or 11.2. Library discovery alone does not establish compatibility. Real GPU checks cover native Windows and Linux GNU under WSL2 (Docker Desktop). Native Linux on separate hardware remains unverified. |

The [#90](tools/research/issue90/README.md) and [#94](tools/research/issue94/README.md) extensions are tested separately from the default package. See the [native build checks](docs/release.md#native-extension-checks) for setup and limits.

## Development and packaging

Run these commands from the repository root. Clear the generated `build/` directory before every build so setuptools packages the current source and resources. Keep source files and workflow evidence outside `build/`.

```powershell
uv sync --locked --extra dev --extra mcp
uv run --no-sync python -m pytest -q
uv run --no-sync ruff check .
if (Test-Path -LiteralPath .\build) { Remove-Item -LiteralPath .\build -Recurse -Force }
uv build --out-dir output/package-build
```

Run `uv run --no-sync ruff format path/to/file.py` on edited Python files. CI lints the whole repository and checks formatting on added and modified Python lines in each PR. The optional `xlcalc` engine depends on legacy NumPy 1.x and has no verified installation on these versions. Keep it separate from `oracle-formulas`.

These development builds go to `output/package-build/`. For a versioned distribution, use the [release guide](docs/release.md), which requires a new output directory before building and preserves each completed package. Building a package does not approve or deliver a converted model.

See the [eight-step workflow](docs/workflow.md), [CLI guide](docs/cli.md), [generic Agent contracts](docs/design/generic_agent_contracts.md), [result-driven analysis guide](docs/design/result_driven_analysis.md), [model objects and execution proposal](docs/design/model_objects_and_execution.md), and [report contract](docs/design/model_conversion_report.md). Source workbooks and run evidence under `input/` and `output/` are local data. The README pair is bilingual; other authored project documentation is in English.
