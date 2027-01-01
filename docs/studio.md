# Workflow and ontology studio

## Local application

From a source checkout with uv and Python 3.13 or newer (3.14 recommended), run the following commands and open [Studio](http://127.0.0.1:8765/).

```powershell
uv sync --locked
uv run --no-sync excel-to-act views serve --projects output
```

Sign in as `studio` with the random password shown in the launch terminal. The default password changes on restart. The local HTTP server uses browser HTTP Basic authentication for the page and all API routes, including reports and evidence. Keep it on loopback. For an unattended launch, use `--password-stdin` and supply a random password of at least 16 printable ASCII characters on the first line of standard input from a trusted source. Keep the password out of URLs, command arguments, logs, agent prompts and project files.

Studio is a single-operator application. The signed-in operator can switch among all projects under `--projects`. Reports, Excel evidence, writes and job controls also require a project-specific request token. Open raw reports and evidence from Studio so it can send the token in a request header. A token on its own grants no access. Keep the browser and credentials under the operator's control. The service cannot distinguish a person from automation using that same authenticated browser or protect files from other processes that already have filesystem access. Standalone MCP servers receive no Studio login credentials.

Each project has its own `PROJECT/workflow/workflow.json` below the projects directory. Use `--project PROJECT` to open an existing project, or choose it in the header. Keep this directory limited to trusted local conversion projects. The service listens on loopback. Stop it with Ctrl+C after jobs finish.

In a native project, **Formula capabilities** opens a read-only scan of the current sealed workbook. It shows function usage, address examples and backend gaps. The optional `read_formula_capabilities` MCP tool returns the same JSON from the configured project. [Report limits and examples](../src/excel_to_act/report/README.md#formula-capabilities)

1. Upload one XLSX or XLSM file under a new project name. Re-extraction starts a separate project. The initial view checks report hashes. **核验流程** runs full evidence checks in the background. A cached verification shows its time. Run it again when external evidence changes.
2. Choose a step and follow the suggested action. Expand the unavailable actions to see missing prerequisites. The approval timeline shows the recorded decisions, reasons and timestamps. Use the section menu or search field to jump through a long report. Logs show elapsed time and progress. Pause takes effect at the next safe point between operations or cases. A single native calculation or Codex request can finish before pausing. If an action fails, read its reason before retrying.
3. Review each current report. **Codex 独立复核** can record an Agent decision on that exact revision. An inconclusive response leaves it pending. Human approval requires your explicit confirmation after Agent approval. Rejection routes to the same step and can invalidate downstream approvals and delivery. Legacy histories are read-only. Attached workflows inherit Steps 1–5.
4. In Step 3, create and review a scenario matrix, then submit its input boundary. For a baseline-only run, select **Baseline only, no scenarios** and submit the output selection. This uses the saved Excel inputs and keeps any existing matrix draft. Review the boundary separately, then prepare the semantic mapping and preview and submit the design. A prepared design belongs to that boundary revision alone. To remap an existing design, first submit and confirm a new boundary. For descriptive edits you can directly preview the draft. Unresolved mappings still require analysis.
5. Use **本体图谱** to select an object. Search by address, formula, name or definition and inspect downstream outputs. Use the resizable right drawer to ask questions, discover definitions or review existing ones. Accept or dismiss each suggestion. **编辑定义** saves descriptive changes automatically. **修订记录** lets you undo or restore a version. For an existing model, preview the saved draft directly in Step 3. Submitting replaces the current design revision and can revoke active delivery.
6. After design approval, run **Step 4 · Calculation classification and optimization candidates**. Expand the report to inspect structure, policy (P), scenario (S) and period (T) dependencies. Static candidates and observations on tested paths have separate counts. Select a calculation to see its classification on the ontology graph. Step 5 generates Python using the classified revision and reports formula bindings, implementations and source sizes. After model approval, use Step 5 for an optional CPU trial on two or more approved cases. Choose 1–4 workers to compare complete results with separate serial calls. The panel shows actual workers, formula reuse and repeated requests from the last matching successful trial. Step 6 requires Windows with native Excel. A saved scenario can be reconciled as a baseline. Formal acceptance requires a complete, previously approved exact-case matrix with its bound inputs and native evidence. Studio runs that matrix and can repeat the reviewed IFERROR fallback test using a private Excel copy and an isolated bundle. This probe requires pywin32. A baseline-only project stops at `variation_required`. For a matrix project, review the passing aggregate, build the candidate, review it, explicitly deliver it and then generate the final report.

## Conversation and progress

Step 4 shows **Batch request order** from the current saved classification in live Studio and offline snapshots. It compares confirmed reuse candidates and names the outer and inner grouping when both independent input axes are supported. See the [batch order rule and command](cli.md#batch-order-recommendation).

Select the progress count on the left or ask “Show workflow progress” to see all eight steps and the next action. The overview separates the approved input boundary from the submitted design. A later matrix draft stays separate until you submit and confirm it. Step 6 counts comparisons across cases, so four outputs across 32 cases produce 128 output comparisons. Independent engineering records remain available for reference and never count toward approval.

In **Generate model**, open **Formualizer numerical preview** under the additional actions to compare the approved saved scenario. The comparison uses the optional Formualizer 0.18.0 binary wheel installed in Studio's Python environment. The result shows agreement, differences, or a fallback to Python. The usual Python discovery, generation and Excel reconciliation actions provide workflow evidence.

Track progress on the left. Select a step to see one artifact in the center and the next decision in chat. Codex stays on the right on desktop. Drag its edge to resize it, or collapse it to make room. On a narrow screen, use **Open Codex** to open the drawer. **History** shows earlier messages saved in this project. In Step 3, describe your inputs, test values and expected outputs in one message. You can also reply to a finding with a correction. Codex uses the selected step, recent conversation, review findings and applicable scenario evidence. Questions leave the model unchanged. Check the proposal before generating a draft or applying a scenario correction. Submissions and approvals still require separate decisions.

Switch between **Directory** and **Steps** to browse the same workspace. The directory lists workbook and extraction, index and sources, inputs and scenarios, ontology and design, calculation model, validation evidence, and delivery and reports. From an artifact tab, **Locate in directory** and **Locate step** reveal its location while you keep reading. Steps show the workflow's current position separately from the step you are browsing.

In a live project, open **Directory → Changes** to read its Git status and selected text diffs. Staged changes compare HEAD with the index. Unstaged changes compare the index with the working tree. Untracked and binary files show their path and status. The comparison excludes workbook files, session data and private evidence, including generated Excel workflow files. In Excel projects, **Saved scenario differences** compares the latest saved draft with the current submitted revision by scenario and input cell. It works without Git and shows both version IDs. **Refresh** rereads the comparison.

Open artifacts from the directory, a step, or chat. Studio reuses a tab when you open the same version and object again. Pin a tab and choose **Split view** to keep it beside another tab on desktop. Narrow screens show one tab. **Workflow** returns to the original editors and approvals. Studio restores tab and navigation choices when you return to a project in the same browser session.

Saved reports show their project-relative path and version. Inherited reports identify the parent workflow. History uses the recorded revisions in `workflow/workflow.json`, including the exact input boundary and request references for a submitted scenario set. A missing or changed file produces a message in the tab. Earlier calculation plans are available when a published pointer was retained. Agent queries use the same workspace directory from `workflow_status`; pass its revision and digest to `read_stage_report` or `read_scenarios` for an exact version.

Use **＋ Options** in the conversation to pick a view, edit inputs, open the ontology editor or inspect other actions. Type “Show Step 2 JSON”, “Show GP dependencies” or “Open the input boundary” to display a saved artifact. These commands record the conversation without running Codex or changing the draft or approvals. Type “Next step” to bring back the current decision.

For a new comparison, ask “Show the differences in a table in the center.” The screen can render Markdown reports and tables, expandable JSON and linear Mermaid flows. Other diagram syntax stays visible as source. Ordinary questions keep the current view. **Show in center** reopens a reply from chat or history. **Back** restores the underlying artifact. Generated answers are for discussion and do not count as evidence or approval.

## Step 3 in three phases

Native workflows show eight steps. The automatic planning step adds no human decision. Existing approval IDs and links are preserved.

1. **Define model scope**. Choose the outputs, inputs and optional scenarios. Review and confirm the input boundary.
2. **Build ontology**. Trace the confirmed formulas and check semantic mappings. The workbench creates an editable ontology draft without submitting a new revision. A project with checked mappings can build directly from them.
3. **Review design**. Preview and submit the design report for independent review and approval. Only an approved design unlocks Step 4. In chat, **＋ Options → Ontology editor**, then **＋ Options → Refine ontology (optional)** lets you review suggestions separately. You can leave them pending.

For an exact-case design, “Show the scenario matrix” opens the submitted cases read-only, with changes from the baseline highlighted. “Show the draft matrix” opens the editor. A separate, unsubmitted matrix draft does not change the confirmed scope. Submitting a new boundary starts a new round of scope review.

### Plan execution

Open **Execution plan** from the ontology or the **Display** menu in Step 3 after submitting a native design with a v2 ontology. Inspect the calculation IDs, prerequisites, row offsets and any declared recurrence boundaries. Enter calculation IDs in execution order and assign each calculation to one partition. The preview shows which partitions depend on each other and which can run in the same wave according to the recorded dependencies. Keep coupled recurrences together and follow the same-row prerequisites.

Choose **Preview execution plan** to check the layout and see which saved evidence the change affects. **Confirm and submit this preview** creates a new Step 3 design revision for independent review and human approval. Open **Execution plan** again to inspect the settings saved with that revision. The workflow keeps the older reports and decisions. Its calculation classification and any generation and reconciliation evidence tied to the earlier design become stale.

CPU and GPU labels record the intended target. An approved CPU plan can drive the Rust trial. A plan with eligible GPU calculations can drive the CUDA trial. The regular workflow generates Python and verifies results through its existing reconciliation steps. If a later semantic revision changes the calculation IDs or dependencies, the Step 3 report revalidates the saved settings. Update the settings in the revised design input or remove its optional `execution_plan` entry before starting a new plan from the new ontology.

## Select inputs and outputs and design scenarios

In Step 3, **Suggest and verify inputs and outputs** asks Codex for one main business output independently of saved choices and chat history. A formula can be an output of one module and an input to another. The workbench distinguishes direct copies from same-sheet and cross-sheet calculations. Formula components help explain the result and are not automatically selected.

The first request scans the sealed workbook and caches the output candidates by workbook hash. After output selection, the workbench traces the baseline calculation back to raw sources. Unsupported formulas fall back to a static trace, which can miss dynamic references. Codex receives the reachable named scalars and up to 64 additional unnamed candidates, with source values, labels and validation rules. It classifies up to 12 representative fields as model points, conditional inputs, assumptions, product rules or fixed parameters. Range references provide context for lookup tables.

Windows desktop Excel with pywin32 runs on a private copy with macros disabled. Each probe changes one model point or conditional field. The workbench rejects invalid probes and checks the restored baseline. Only model points with an observed numeric output change are recommended. Conditional fields remain separate. These checks apply to the tested values and baseline, not every possible product configuration. Recommendations leave the draft and approvals unchanged.

Once extraction has produced a source copy, the read-only check is available in Step 3. Matrix editing still requires Step 2 approval. The Step 3 button, an independent request in conversation and the Skill share one recommendation engine. For example, ask “Identify what affects GP, classify those inputs and test them in Excel.” This request uses only the current message and workbook evidence. **View Excel calculation records** opens the individual results, including the restored baseline. These records stay under the project's `.workflow-studio-evidence/recommend-*/` directory.

For the Skill, sign in to Codex CLI and run `uv sync --locked --extra excel` from the checkout. Run `uv run --no-sync excel-to-act step3 recommend-inputs --workbook BOOK --out NEW_DIR` to start with the workbook alone. Supply `--target NAME` only for an explicit output. The new directory contains `report.md`, `recommendation.json` and the native Excel records. This does not approve a workflow step.

The header language and sun/moon controls retain your choices in this browser. Source text, approval records, prior messages and signed reports keep their original language.

1. Choose **＋ Options → Edit inputs, outputs and cases** in Step 3, then open **Define outputs** or **Define inputs** to inspect the fields. **Business scenarios** appears once there are variable inputs. Click the same button to collapse it. To start automatically, choose **Trace inputs from outputs and generate cases**. On existing drafts this action is under **Define outputs**. Codex receives up to 120 candidate formulas, names and adjacent labels. If inputs were not picked manually, the draft uses the verified input recommendations. Review the replacement warning if you have a draft already.
2. Within either section, use **Pick in Excel** to choose fields yourself. Search by name or address. Select raw numeric, text or Boolean inputs and single-cell numeric formula outputs. A workbook name or a qualified address such as `Premium!J1` can be used through generation and reconciliation. AI keeps your selections for each role you specify and suggests the missing role and test values. **Define outputs** → **Enter name or address** also lets you generate a draft without Codex. Inputs outside the selected outputs’ source catalog are rejected. The selector shows last saved values and never executes macros.
3. Under **Define inputs**, **Edit inputs and values** opens the selected fields. **Suggest values with AI** tests Codex proposals for the selected fields only. If a field has no valid change affecting an output, the draft stays unchanged. Otherwise the verified values rebuild the draft. Clear **Selected only** to search all traced inputs. Choose up to 64 fields with one to six test values per field. Excel lists of constants and static numeric bounds constrain edits. Check dynamic rules, units and cross-field restrictions separately. AI test ranges are suggested samples. Rebuilding replaces cases and clears the review. Each variable needs an isolated change, and multiple variables need a combined change. Up to 512 cases are supported. Use **Review scenarios** for a separate check of the actual case changes.
4. Resolve any requested changes. A rejected or inconclusive matrix requires another review. Only after the current review passes, **Confirm and submit boundary** records a new input boundary. The submitted cases collapse into a summary. Choose **Review input boundary**, then record a human decision separately. Preparing the semantic mapping now uses real Excel on private copies and checks a separate plan for every request. Preview and submit the design, approve the design and model separately, then run the Step 6 matrix. Keep the workbook, project files and evidence directories together.
5. **View submitted matrix** loads the exact request references and summarizes changed external vectors without altering the submitted version. External inputs such as rate vectors require evidence for each case. The scalar generator does not derive them from formula caches. A separate engineering replay, when present for the same workbook digest, is shown for comparison only and never advances a stage.

Matrix generation writes only draft files and analysis evidence. Submitting the boundary records the input boundary policy and new revision together in the workflow manifest. Regenerating a matrix through manual selection, AI or chat backs up the previous matrix and its review under `workflow/studio-work/matrix-backup-<revision>.json`. If the draft or workflow changes during generation, refresh and review the latest state.

Studio stores draft versions and chat in `.studio.sqlite3` in the project folder. Drafts bind to the Step 3 report pair and ontology. An approval alone does not reset them. Concurrent edits from an older tab are rejected. Generated analysis and preview files live in `workflow/studio-work` and the project evidence directory. Keep the project and its original evidence together. Only the offline mode below needs manual packet exchange.

In Stage 3, type your instructions in the Codex drawer and choose **Set up draft**. Keep the existing matrix fields, use your Excel picks, or let Codex identify inputs and outputs. Check the listed fields before choosing **Allow once and generate draft**. This sends the instructions and relevant workbook evidence, regenerates all test values and scenarios, and replaces manual changes and the draft review. Submitted records stay intact. **Ask only** includes the current inputs, output selectors, cases and review summary in scenario mode. Baseline mode excludes the draft.

Choose **Diagnose** for a read-only assessment and a preview of case changes. Optionally run native Excel on a private macro-disabled copy. It checks input validation rules after recalculation, nonnumeric outputs and results identical to baseline. A missing validation rule is not a pass. Check the proposed changes before choosing **Apply to draft**. This saves a local backup and clears the draft review. Run **Review scenarios** separately to record an independent opinion. A native diagnostic does not count toward Stage 5 reconciliation.

After building the ontology in Step 3, open **Ontology editor** in the sidebar. Naming runs locally without a Codex call. Manual names take priority. For an unnamed object the workbench uses a unique Excel name for the exact cell or range, then an explicit column name from a Names row. Otherwise it uses the smallest unambiguous enclosing named range and one-based indices. A column series uses its column number, a cell in a matrix uses row and column, and a cell in a vector uses its position. Remaining objects use the sheet and address, such as `Premium_F10_F39`. Object details show the source. Edit the name there to override it without changing the Excel formula or identifier.

Codex is optional for missing business definitions. It uses formula and dependency evidence and cannot rename ontology objects. For a batch, filter the graph directory and open **本体编辑 → 本体完善（可选） → Codex 补充定义**. Each click requests up to eight objects. Select fixed sources separately. Review the address and reasoning in **AI 建议**. Choose **确认到草稿**, **修改后确认** or **忽略**. Confirming saves the business text to the draft and preserves the original Excel formulas and object identifiers.

To process the remaining business objects in one run, choose **本体编辑 → 本体完善（可选） → 用 Codex 补充剩余定义**. This covers the entire project regardless of graph filters. It skips fixed sources, complete objects, pending suggestions and previously handled suggestions. The local service processes eight objects at a time and saves each batch of validated suggestions. You can close the browser while the service runs. Keep the computer awake and the service running. Reopen the project to check progress, pause or resume. If the service stops, restart it and choose the same action to pick up remaining work.

After completion, review the saved suggestions together. Some fields may still lack evidence. Edit or dismiss exceptions individually, then use **全部确认到草稿** to accept the remaining definitions with one explicit confirmation. This covers the entire pending list, including suggestions outside the current graph filter. Report submission and approval remain separate.

Codex actions use the installed, signed-in Codex CLI. Only send content approved for this service. Object requests include selected annotations, source addresses, dependency and formula evidence, plus recent conversation for chat. Independent stage review sends a report excerpt and selected checks. The Codex process runs read-only with no workbook attachment. Neither an ontology suggestion nor a chat response grants formal approval.

The language switch applies to the workspace, progress indicators and new Codex requests across tabs on the same local service. In live projects, visible Codex feedback in another language is translated on demand using the signed-in Codex CLI. The project caches translations locally. Use **Original** to check the source wording. Changing the display language preserves workbook names, formulas, user input, original reports and approval records. The editor retains the original draft wording until you change it. Offline snapshots and simulated projects do not make automatic translation requests.

The TypeScript sources live in [web/studio](../web/studio). Run `npm ci` and `npm run build` after editing them, and include the emitted `studio.js` in the wheel.

## Rust execution and comparison

In the model generation step, choose **Rust execution and comparison**, then **Build, run and compare**. The trial uses a saved and approved Step 3 CPU execution plan, current calculation classification, and the matching approved Python model with a frozen exact-case matrix. Put `cargo` and `rustc` on the Studio server's PATH. The build uses Cargo's locked dependencies for the local `rustc` host target. The first build may need registry access for the pinned JSON parser and its dependencies. The compile section reports the toolchain version and target.

This subset covers scalar finite numbers, booleans, text, blanks and Excel errors, static cell references, scalar names, `+`, `-`, `*`, `/`, unary sign and percent. It supports scalar `&` and compares text separately from numbers and booleans. Text comparison uses case-insensitive ordering and does not implement Excel's full locale collation.

Python, Rust and Ruby share rules for arithmetic, comparisons, concatenation, `SUM`, `SUMPRODUCT`, `IF`, `IFERROR` and `IFNA` in their supported contexts. `SUM` distinguishes arguments passed as references from direct values. `SUMPRODUCT` accepts 1–255 arguments, including scalar values and bound reference rectangles. Each position multiplies operands in argument order, then products are added in worksheet row order. Text, logical values and blank entries contribute zero in multi-cell ranges. Errors in single-cell references, including `#VALUE!` for a blank cell, take priority over errors in larger ranges. Within each group, errors propagate in argument order before shape validation. Different dimensions cannot be paired, even when the number of cells matches. Python also supports other array expressions.

The numeric selectors and CUDA require equal shapes for direct `SUMPRODUCT` rectangles during generation. The selectors require finite numerical values and an actual dependency on the bounded selector. An IF arm disabled by a fixed numeric test cannot establish that dependency. Both arms must still use supported expressions. CUDA requires finite numerical inputs and an approved device partition with at most eight distinct scalar coordinates per formula. The capability report screens these forms without generating projects or reconciling cases.

`IF`, `IFERROR` and `IFNA` evaluate only the selected arm. The project executes the reviewed coordinates in order, including ascending recurrence rows with their bound seeds. The trial supports both named and direct-address scalar outputs. Scalar arithmetic coerces numbers written with a decimal point, grouping commas, dollars or percentages where Excel expects numbers. The capability report identifies supported lookup, reference and array forms. The trial requires bound CPU inputs and approved exact-case requests.

Step 3 and generated Python, Rust and Ruby render numbers in concatenation with up to 15 significant digits. The supported representation uses a decimal point, removes trailing zeros, and uses decimal notation when the unsigned result fits within 20 characters. Larger representations use scientific notation. Workbook display formats and locale-specific rendering are outside this boundary.

Each trial creates a standalone `project` under the displayed `workflow/rust/trial-*` directory. It includes the frozen public request JSON files and a revision record with the design, classification, generation, case evidence, toolchain target and project file hashes. Use the recorded toolchain to rebuild and run it on the stated host.

```text
cargo build --locked --target HOST_TARGET
target/HOST_TARGET/debug/excel-to-act-model requests/0.json
```

On Windows the executable has an `.exe` suffix. Pass an approved request as JSON. Changes to whitespace, object key order or string escaping are accepted when the parsed request matches an approved case. The trial uses and verifies the original saved request files for formal evidence. Each successful invocation emits the case ID and typed results under the approved output selectors. The text value `"#N/A"` stays a JSON string. An Excel error is returned as an object such as `{"excel_error":"#N/A"}`.

Independent verification can compare blank, logical, numeric and text values and Excel error codes. Formal output approval still requires finite numbers. For a Rust verification build, enable Cargo's `trace-reads` feature to write the coordinates read and evaluated to standard error. For a Ruby verification run, set `EXCEL_TO_ACT_TRACE_READS=1`.

The comparison section uses the current full Python and native Microsoft Excel case receipts. Each row reports the case, output identifier and selector, Rust, Excel and Python values, and signed Rust-minus-reference differences where the values are numeric. Matching uses the approved absolute and relative tolerances and the existing shape and Excel error rules. Missing evidence blocks comparison. A changed bound file or workflow revision makes the displayed result stale. Rebuild after restoring or refreshing that evidence. The Rust trial records its build, run and comparison results in its own directory. Python approvals and delivery continue through the regular workflow.

## GPU execution and comparison

In the model generation step, choose **GPU execution and comparison**, then **Run CUDA trial**. The trial uses the approved Step 3 execution plan, current classification, matching approved Python model and complete native Excel receipts for the same frozen cases. It uses CUDA-enabled PyTorch with Jiterator on the Studio server and binary64 on the selected NVIDIA device. PyTorch is optional for this trial.

CUDA runs finite numeric scalar formulas with direct cell references, unary signs and `+`, `-` and `*`. Each kernel evaluates one formula across at least two approved scenarios with matching active formula coordinates. One formula can read up to eight distinct scalar coordinates. CPU work also supports a single static row or column `SUM`, and runs each approved recurrence in ascending order. Keep recurrence objects in a CPU partition. The trial blocks unsupported operations and shapes and identifies the affected calculation when available.

The result displays the planned and actual device for each partition, the observed toolchain, synchronized timings and differences from Python and Excel at the approved tolerance. All active formula cells and named or direct-address outputs are compared. **Run approved Python CPU fallback** explicitly reruns the approved model in a separate process and records **CPU fallback** when it matches. A CUDA pass requires a completed real kernel and matching results. The generated kernels, checked revision, exact-case comparison and timings are saved under `workflow/gpu/trial-*`. Changed inputs, receipts or revisions invalidate the saved result. The normal Python workflow handles approvals and delivery.

The [CUDA trial measurements](gpu-trial-measurement.md) record the tested model, hardware, transfer and runtime costs and replay commands.

## Native Excel evidence and tests

Before opening a private XLSX or XLSM copy, Studio checks its package for Excel 4.0 macro sheets. It stops if the check fails or the workbook contains such a sheet. Excel must also confirm that automation macros and events are disabled. These records describe the precautions taken. They cannot establish which macros ran in a past session. If older evidence contains only `macros_executed: false`, capture fresh evidence before using it for reconciliation or release.

The default test suite exercises formula tracing, code generation, standalone execution and reconciliation for a defined name and a cell address using fixed responses at the Excel process boundary. To run the same two cases with desktop Excel on Windows, use the following commands from the repository root in PowerShell.

```powershell
$env:EXCEL_TO_ACT_TEST_NATIVE = "1"
python -m pytest -q tests/test_studio_matrix_native.py::test_scalar_matrix_reconciles_full_native_excel
```

## Codex conversation in live Studio

Ordinary chat uses a local Codex App Server. Each project keeps its own conversation and shows pending, running, completed and interrupted turns. The **Options** menu includes **Use CLI**. Independent review and Excel recommendation use their existing isolated CLI paths.

Sign in once with Codex CLI 0.177.3 or a compatible release. Studio uses a separate Codex profile under `%LOCALAPPDATA%\ExcelToAct\codex` on Windows or `~/.local/state/excel-to-act/codex` on macOS and Linux. Run the login command in a separate terminal, then close that terminal.

```powershell
$env:CODEX_HOME = Join-Path $env:LOCALAPPDATA 'ExcelToAct\codex'
codex login
```

```sh
CODEX_HOME="$HOME/.local/state/excel-to-act/codex" codex login
```

Set `EXCEL_TO_ACT_CODEX_HOME` in the environment that runs Studio if you use a different absolute profile directory. Use that same directory for its Codex login. Keep this profile outside the projects directory with Codex's default file-based login settings. If the separate login or read-only configuration is unavailable, Studio keeps the question and offers a retry or CLI fallback.

Chat restores based on the current project configuration and evidence versions. Read-only tools still need authorization in the current Studio session. Reconnect checks the existing request before resubmitting it. Retry starts a new request with the selected scope.

## Optional project tools

Run `uv sync --locked --extra mcp` (include `--extra excel` as well for native Excel). Start Studio with `uv run --no-sync excel-to-act views serve --projects output --chat-mcp`, then open **＋ Options** in step chat and enable read-only access for this project. Access is off by default. Codex can read workbook windows, reports, scenarios, ontology records and saved reconciliation evidence. It uses the same project comparison as **Changes** when asked about Git or saved scenario differences. Studio can assemble an analysis from captured tool results. Open completed batches from the conversation while later results are still running. Use the action preview to confirm a new Excel verification. The server grants access for the selected project and workflow version after an explicit opt-in. The tab retains the grant when reloading the same Excel project. Turning access off or opening another Studio project in the tab revokes access to captured results and subsequent tool calls. A tool already running may finish. Independent review keeps its own evidence scope. External clients can run `excel-to-act mcp --projects ABSOLUTE_DIRECTORY --project PROJECT` over stdio. The optional `--allow-proposals` flag on the standalone command enables pending business definitions. Users still decide whether to accept them. See the [design and tool reference](design/workbench.md).

## Open a standalone project

Each directory immediately under `--projects` can supply a [version 1 `studio.json`](../examples/studio/research/studio.json). The project picker also includes Excel projects with their original `workflow/workflow.json`. A directory with both descriptors opens the Excel workflow, whose records control progress and approval.

```powershell
excel-to-act views serve --projects examples/studio --project research
```

The example opens with two steps, two directory categories and a local Markdown artifact. `categories` and `steps` display in their declared order. Categories and steps have stable IDs. Each step names its category and can list prerequisites by step ID, artifacts by project-relative file path, and tools as `service-id/tool-name`. Declared artifacts can be opened as UTF-8 text up to 1 MB. Generic steps provide navigation and keep their navigation state when browsed or queried. Optional `views` entries map a captured result to a component by exact `service-id/tool-name`. A table rule can select its row list, visible columns and stable record key. Studio keeps the original result available if the configured view cannot use it.

To enable the example's queries, supply a local Streamable HTTP or stdio MCP connection for each service. Save the following registry in an operator-controlled location outside shared project files and change the URLs to match the services you run. Each service must publish `search` with MCP's `readOnlyHint: true`. `readOnlyTools` is the explicit operator allowlist.

```json
{
  "version": 1,
  "servers": {
    "library": {"url": "http://127.0.0.1:8801/mcp", "readOnlyTools": ["search"]},
    "notes": {"url": "http://127.0.0.1:8802/mcp", "readOnlyTools": ["search"]}
  }
}
```

For a stdio registration, supply `command` and optional `args` in place of `url`. Use absolute paths for local server files. Keep connection credentials in the environment of the configured service. `studio.json` refers to service IDs and describes the project.

```powershell
excel-to-act views serve --projects examples/studio --project research --chat-mcp --mcp-registry C:/local/studio-mcp.json
```

Open **Options** in the Codex panel and allow read-only queries for this project. Codex uses the configured service ID to route even tools that share a name. It can answer follow-up questions during the current open project. **Reopen project** refreshes the directory, steps, tool availability and view metadata. Switching, reopening or restarting starts a fresh Agent context and requires a new opt-in. A malformed service registration identifies the field and leaves other registered services available. An offline service marks its affected steps while leaving the rest of the project browseable.

With `--chat-mcp`, the same opt-in lets Codex read **Changes** in the current standalone project. The built-in Git comparison works without a service registration.

## Offline snapshot

Build one offline snapshot in a new file. The UI is in Chinese and runs in a local browser without a server, external libraries or network calls. Rebuild after workflow changes. Checking a large workflow can take several minutes because the same evidence checks used by `workflow status` run before rendering.

```powershell
excel-to-act views studio --workflow WORKFLOW_DIR --out output/studio.html
```

For fast browsing of a large native workflow, add `--reports-only`. This verifies the current JSON/Markdown report hashes and skips approval and delivery checks. Keep the same mode when loading suggestion packets. Run the default command to assess effective workflow status.

Each step shows its status and available report. Reviewable steps also show their approval evidence. Step 3 also includes its input boundary. A legacy workflow's final report belongs to Step 6. Delivery and approval remain separate. There are no execution, approval or publication actions in the snapshot.

## Inspect a model

The studio reads the embedded `step3.ontology.v2` from the current Step 3 report. If it is absent, add `--ontology PREVIEW_DIR/analysis_design.json` to load a matching Step 3 preview. A standalone v2 JSON also works for browsing. Prefer the preview because it carries the object model annotations, axis profiles and branch policy needed for a complete draft. External models must match both workbook and semantic plan hashes and are marked as candidates. Before Step 3 is available the step reports are still accessible.

Use the object directory to filter by role and module, or search names, source addresses, formula text and definitions. The center shows one object's immediate neighbors. Select a neighbor to continue tracing, including prior-row dependencies and output bindings. The footer follows all downstream paths with cycle detection. Reachability in a union of observed cases does not imply a numerical effect in every case. Input, calculation and output keys stay distinct even when labels match.

## Refine ontology (optional)

The review page checks for missing units, sources, classifications, business formulas, definitions, unconnected objects and existing review findings. These are prompts for review. Their presence or absence does not change workflow status.

1. Filter the object directory, then choose **本体编辑 → 本体完善（可选） → 导出 AI 发现任务**. The exported JSON includes the selected objects, their neighbors and source formulas. Keep workbooks, snapshots, requests, drafts and suggestions within the approved data environment.
2. Ask the host agent running the Excel-to-Act skill to process the file. The task includes a response template. A response uses `schema_version` equal to `studio.suggestions.v1`, the exact `fingerprint`, and a `suggestions` array. Each item has a typed `key`, one of the object's addresses as `source`, a `reason`, and nonempty text fields under `changes`. For example, a change to a calculation can include `label`, `module`, `definition`, `unit` or `business_formula`. An input or output cannot own a business formula.
3. Import the response with **导入草稿或建议** or add `--suggestions suggestions.json` when generating another file for the same snapshot. Review each proposed change against its source. Accepting a suggestion only updates the draft.

## Revise and preview

**编辑定义** changes descriptive annotations. Input and calculation annotations live under `object_model.objects`; output annotations live on the matching design target, where the unit field is `units`. The design report retains the business definitions. Calculation programs and dependencies still come from the verified plan and trace. To change object boundaries or executable relationships, revise the semantic map and rerun plan and check.

The browser stores changes locally when available. Export a history backup before moving the file, switching browsers or clearing storage. Import a backup only into a matching snapshot. The backup contains the revision log and pending suggestions. The separate design export produces the Step 3 input for a new preview.

```powershell
excel-to-act step3 report --workflow WORKFLOW_DIR --analysis ANALYSIS_DIR --design design-draft.json --preview-out NEW_DIR
```

Use the paths shown in the export dialog, from the directory containing the downloaded draft. Attached and legacy upstream reports are read-only. Preview in the corresponding writable native workflow. Reopen the preview with `--ontology NEW_DIR/analysis_design.json` even when the workflow has an embedded model. Compare the preview's JSON and Markdown before submitting any new revision. Submitting a revision can invalidate downstream decisions and revoke an active delivery. A draft, suggestion or preview grants no approval.
