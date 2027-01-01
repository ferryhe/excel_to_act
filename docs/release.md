# Excel to Act skill release

The distribution pairs the eight-step `excel-to-act` skill with the Python runtime from the same source. It supports local agent execution and reviewed internal model conversion. Source workbooks, workflow receipts, native Excel captures, and delivered business models stay in their conversion directories.

The repository skill lives at `.agents/skills/excel-to-act/`. Automatic calculation planning at Step 4 preserves the seven approval IDs. The Python package includes dedicated delivery and reporting skills under `step6` and `step7`, displayed as Steps 7 and 8. Use `workflow status` for display order and `stepN agent` and `stepN tools` for each review stage.

## Build the distribution

Build with uv and Python 3.14 from the repository root. Require green Python 3.13 and 3.14 jobs, including the isolated runtime and formula checks. Validate each deployment’s selected extras before promoting the 3.14 build. Start with an empty release output directory. Keep local evidence under `input/` and `output/` and out of packaging intermediates.

```powershell
$releaseDir = "output/release-0.1.0"
if (Test-Path -LiteralPath $releaseDir) { throw "Release directory already exists; choose a new path." }
New-Item -ItemType Directory -Path $releaseDir -ErrorAction Stop | Out-Null
uv sync --locked --extra dev --extra mcp
uv run --no-sync python -m pytest -q
uv run --no-sync ruff check .
if (Test-Path -LiteralPath .\build) { Remove-Item -LiteralPath .\build -Recurse -Force }
uv build --out-dir $releaseDir
uv run --no-sync python tools/build_skill.py --wheel "$releaseDir/excel_to_act-0.1.0-py3-none-any.whl" --out $releaseDir
```

The directory guard runs before either build command. Each build uses a fresh output directory and preserves completed distributions. `build_skill.py` checks the distribution name/version and every packaged Python module and declared resource against the current source. A stale, missing, or changed file blocks packaging, and existing release ZIPs and checksum files are not overwritten. The package version and wheel path must match.

The resulting files are:

| File | Purpose |
| --- | --- |
| `excel_to_act-0.1.0.tar.gz` | Python source distribution |
| `excel_to_act-0.1.0-py3-none-any.whl` | Installable Python CLI and stage resources |
| `excel-to-act-skill-0.1.0.zip` | Portable plugin layout with one complete skill and its matching wheel |
| `SHA256SUMS` | SHA-256 of those release artifacts |

Inside the ZIP, `excel-to-act/plugin.json` identifies the portable plugin, `skills/excel-to-act/` is the installable skill folder, and `release.json` records the version, `packaged` status, license presence, runtime path, and exact packaged file hashes. The wheel is under that skill's `runtime/`. Packaging selects only the maintained skill files and verified wheel. The Apache 2.0 `LICENSE` and copyright `NOTICE` are included in both the plugin and standalone skill folders, and the Python wheel and source distribution include both files.

## Install and verify locally

Extract the ZIP to a new directory. Verify each release artifact against `SHA256SUMS` with `Get-FileHash -Algorithm SHA256` before using it. Keep installed skill folders and their matching runtime wheel together.

```powershell
Expand-Archive -LiteralPath "$releaseDir/excel-to-act-skill-0.1.0.zip" -DestinationPath output/skill-install-check
$skill = (Resolve-Path "output/skill-install-check/excel-to-act/skills/excel-to-act").Path
uv venv --python 3.14 output/skill-runtime-check
uv pip install --python output/skill-runtime-check/Scripts/python.exe "$skill/runtime/excel_to_act-0.1.0-py3-none-any.whl"
& output/skill-runtime-check/Scripts/excel-to-act.exe --help
& output/skill-runtime-check/Scripts/excel-to-act.exe step7 template
```

Python dependencies may need network access during installation; the bundle is not a complete offline dependency mirror. VBA inspection additionally needs the `vba` extra. The runtime installs no skill automatically and requires no OpenAI API key. Native Excel comparison needs Windows with Microsoft Excel; generated model bundles run without Excel.

For repository use, Codex discovers `.agents/skills/excel-to-act/`. For use in another project, copy the extracted complete skill folder, including `runtime/`, into that project's `.agents/skills/` or the user's skill directory, then invoke `$excel-to-act`. The extracted root also follows the [official portable plugin format](https://developers.openai.com/plugins/build/plugins); installation in a plugin host and marketplace review are separate from building this ZIP. See the [official skill discovery guidance](https://learn.chatgpt.com/docs/build-skills) for supported local locations.

Test the installed runtime with the [synthetic Step 1 demo](../examples/README.md), using that environment's Python and CLI. Verify that it stops for actual-human stage decisions. Installation, package smoke tests, and software publication must not create conversion receipts or deliver a business model.

## Release decision

Publish from a reviewed commit with passing CI. Retain its exact distributions, checksum list, local installation result, and review evidence. Check that the ZIP and wheel identify the same version and that all seven packaged Agent contracts are readable. CI retains the distribution as `excel-to-act-distribution`. Creating a GitHub Release, uploading to PyPI, or submitting a plugin marketplace listing is a separate publishing action.

The project is licensed under the [Apache License, Version 2.0](../LICENSE). Python package metadata declares `License-Expression: Apache-2.0`, and the skill manifest records `license_recorded: true`. Dependency licenses retain their own terms. Optional `oracle-formulas` is a separate EUPL opt-in and is not bundled into the default runtime.

The validated real-model scope is the Pricing workbook and its 32 approved requests. Each conversion's accepted evidence defines its supported source and scenarios. Public distribution, production activation, and publication of source workbooks or conversion evidence require explicit instructions for those actions.

## Native extension checks

The optional research extensions use [PyO3 0.30.1](https://docs.rs/crate/pyo3/0.30.1) with Rust 1.85 or newer. Use a separate output directory and virtual environment for each CPython minor version. On Windows GNU without `dlltool.exe`, set `$env:PYO3_USE_RAW_DYLIB = '0'` when the matching Python import library is installed.

Run these commands from the checkout in PowerShell. Repeat with `$version = '3.13'` in a fresh terminal. The default wheel does not bundle these binaries.

```powershell
$version = '3.14'
$out = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString()))
$env:UV_PROJECT_ENVIRONMENT = Join-Path $out.FullName 'venv'
uv sync --locked --python $version --extra dev --group native
$python = Join-Path $env:UV_PROJECT_ENVIRONMENT 'Scripts/python.exe'
$env:PYTHONPATH = (Get-Location).Path
$prepared = Join-Path $out.FullName 'issue90'
$env:ISSUE90_BINARIES = Join-Path $prepared 'binaries'
$env:ISSUE94_BUILD = Join-Path $out.FullName 'issue94'
& $python -B tools/research/issue71_cpu/prepare.py $prepared
& $python -B tools/research/issue90/build90.py $prepared
& $python -B -m tools.research.issue94.benchmark build $env:ISSUE94_BUILD
& $python -m pytest -q -ra tests/test_issue90_extension.py tests/test_issue94_benchmark.py
```

Require zero skips. These checks use synthetic data and compare the #94 extension with NumPy. They do not reproduce the archived Excel, lifelib or CUDA benchmarks. See [NVIDIA's compatibility guide](https://docs.nvidia.com/deploy/cuda-compatibility/latest/) before validating a GPU deployment.
