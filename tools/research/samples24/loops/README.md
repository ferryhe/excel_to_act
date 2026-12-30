# Rust 公式分组对照

2026-12-29 在同一台 Intel Core Ultra 7 265KF、WSL Ubuntu 24.04 主机，对比[基线 a209f3a](https://github.com/ferryhe/excel_to_act/commit/a209f3ae26e4ee80311edab57b86632667d2aeee)和[实测版本 3528a49](https://github.com/ferryhe/excel_to_act/commit/3528a499f64994ae4dda5928532a1fe7f224320b)。[网页](https://ferryhe.github.io/excel_to_act/?view=loops&lang=zh)与[逐轮汇总](results.json)只覆盖 excel_to_act。旧版榜单、第三方结果和评分不变。

## 固定输入的合成模型

无缓存的 Main 表有两列。A 列为行号，B 列从 `=A1+10` 向下复制，所有 B 格都作目标。两个长度各有一个源映射组。转换时合并运算、常量、绑定和引用步长都一致的连续成员。原来每行单独计算，新版每组生成一个有界循环，无标量回退。移走原表后，生成的 Rust 命令行程序独立启动 6 次，每格均为行号加 10。

| 指标（基线 → 实测版本） | 106 行 | 1,060 行 |
| --- | ---: | ---: |
| 计算体 | 106 → 1 | 1,060 → 1 |
| 循环 | 0 → 1 | 0 → 1 |
| 全部生成源码，字节 | 17,122 → 13,733 | 118,489 → 82,773 |
| 单独的静态数据及清单，字节 | 108 → 216 | 108 → 217 |
| 含 Cargo 配置和锁文件的源码包，字节 | 20,030 → 16,749 | 121,397 → 85,790 |
| 可执行文件，字节 | 645,904 → 656,336 | 934,304 → 1,014,208 |
| 转换，ms | 264.40 → 262.95 | 311.40 → 454.78 |
| release 编译，ms | 602.69 → 524.25 | 8,234.44 → 1,061.03 |
| 首次启动至输出，ms | 1.467 → 1.633 | 1.742 → 2.272 |
| 后五次中位数，ms | 1.256 → 1.439 | 1.498 → 1.418 |

模型源码和源码包都缩小了。静态输入与目标地址仍随行数增长。分组增加了转换工作，两种长度的可执行文件都变大了。以上是一次配对，启动耗时受系统波动影响。编译器可以优化固定场景，不能据此推算变更输入后的速度。

## 23 份工作簿与万单

- 沿用[统一测试](../uniform/README.md)的原始 SHA-256、目标地址和已有参考值。共 16,478 个目标，其中 16,475 个可核对。数值采用绝对和相对容差 1e-9，文本、布尔、空白和错误分开核对。每份成功转换的模型移走原表后在新进程内连续调用 6 次，每次取回全部目标。每个目标必须 6 次均正确。缺少参考值的文件无法整本通过。
- Rust 保住 Other、mistakes、backslash、prefixed、text_equals 共 5 份和 23 个目标。mistakes 的 17 个成员生成 13 个计算体、1 个循环，另有 6 个标量和 3 个孤立或变体成员单独计算。其他四份均为标量。Python 两版都整本通过 18 份，核对正确 16,416 个目标。repeated_formula_families 的首个差异仍为 Returns!J4。
- shared_formula_loading 的 14,501 个目标各映射一次。461 个源组中有 105 个含多个成员。Python 生成 503 个计算体、3 个轴循环，13,887 个成员有变体或绑定例外，14,501 项全对。Rust 仍缺 Summary!D2 的范围引用和 Summary!B3 的 `SUM(列*列)` 等运算。按追踪顺序预检时先遇到 D2，原先按执行顺序先遇到 B3。上面的复制公式只证明已支持的重复模式。
- [万单程序](../life10k/README.md)按原有方式生成，前后生成源码散列相同。模板校验后清空公式缓存。`Results!B5` 取 1–30,000，读取 `C12:AC12`。两版语言各运行 6 轮，每轮 30,000 行 × 27 列，保单号、情景顺序正确，750,000 个有限数值的最大绝对误差约 4.73×10⁻¹⁰，限值 1e-6。额外核对 1 → 30000 → 10001 → 1，拒绝 0、30001、2.5。变更静态表需重新生成。

固定工作簿的转换与编译分别计时。Rust 只替换计时入口，计入请求解析和模型调用。复算取进程内后五次中位数，排除启动和写日志。原全对集合的用时取单份中位数，内存取最高运行 RSS。万单用 12 个进程，计时从启动到写完并退出，取后五轮中位数，内存取最高合计 RSS。各自三组交替配对，先算新版除以基线，再取三组中位数。

| 项目 | 转换 | 复算或整批耗时 | 峰值内存 |
| --- | ---: | ---: | ---: |
| 固定输入 Rust | 0.992 | 0.987 | 1.000 |
| 固定输入 Python | 0.997 | 0.995 | 1.000 |
| 万单 Rust | — | 0.999 | 1.000 |
| 万单 Python | — | 1.024 | 0.997 |

初测按整批工作簿交替运行，部分轮次与其他测试重叠。Python 复算的三组比值为 1.122、1.117、0.943，中位数 1.117，超过 1.10。逐文件比对 19 份成功转换的 Python 包，生成源码和数据的 SHA-256 均相同，只有记录生成信息的 `model_manifest.json` 不同。停止并行测试后，对每份工作簿的同一引擎相邻测量两版，按轮次和文件序号交换先后顺序，重新跑了三组。表中固定输入采用这三组结果。万单单独配对计时。

JSON 的 `samples`、`selector` 为首组，`retests` 为追加两组，`paired_ratios` 保留各组比值，`performance_recheck` 记录初测与核查。按文件查看 `convert`、`compile`、`run`、`samples_ns`、`generation`、`failure`、`first_difference`。转换失败的文件没有运行时间。万单的 `samples_ms` 使用另一计时口径。

## 正式 Python 包的重复请求

23 份独立模型没有走正式包的请求验证。为检查这条路径，在 Windows 上用同一份合成工作簿生成两套正式测试包。工作簿 SHA-256 为 `8b906df4423ef64b0a895c4fbad9cf803a22f66b14372fc4d4dc8dd2b30c5cfa`。测试沿用原生 Excel 夹具中的两条请求，将 Model 表 B 列递推延长到 B1061，C1 汇总 B2:B1061。

最初把 Rust 步骤写进 Python 每次都要解析和校验的场景文件，使单份文件从 190,562 增至 755,045 字节。现在每份恢复到 190,562 字节。每个场景另有 10,215 字节的压缩调度文件。Python 仍核对文件摘要，正式 Rust 试算才解压。包括两个场景的完整包从基线的 1,095,998 字节变为 1,117,174 字节。

| Model!A1 | Model!B4 | Result | 修复前耗时 ÷ 基线 | 修复后耗时 ÷ 基线 |
| ---: | ---: | ---: | ---: | ---: |
| 10 | 32 | 5,625,420 | 1.380 | 1.023 |
| 15 | 60 | 8,450,850 | 1.426 | 1.002 |

前后各自对基线交替跑三组。使用 Windows Python 3.11、逻辑 CPU 6。每次在没有原表的新进程中先后执行两条请求，每条调用 `model.run_model` 75 次，每次核对结果。取第 12 至 75 次的耗时中位数，再取三组配对比值的中位数。该测试单独报告，不计入 Linux 实测或榜单。

## 公开复跑

在包含上述两个提交的完整检出中，从仓库根目录用 Bash 运行。实测使用 Python 3.12.3、项目及测试依赖、NumPy、psutil、Rust 和 Cargo 1.101.0、GNU time、timeout 与 taskset。保持 Python 断言开启。按主机调整 CPU 编号，两边采用同一组 CPU 和依赖。为避免一侧沿用旧的 Python 字节码，两版在同一个新缓存目录预编译相同模块并载入相同依赖，测量期间禁用字节码写入。首次 pytest 会预取锁定依赖。预热后离线编译，共用 Cargo 依赖缓存，各轮用新的工作目录，串行执行。

```bash
set -euo pipefail
export L="$PWD/tools/research/samples24/loops"
export BENCH="$(mktemp -d)"
export CARGO_TARGET_DIR="$BENCH/cargo"
export OPENBLAS_NUM_THREADS=1 OMP_NUM_THREADS=1 MKL_NUM_THREADS=1 NUMEXPR_NUM_THREADS=1 RAYON_NUM_THREADS=1
before=a209f3ae26e4ee80311edab57b86632667d2aeee
after=3528a499f64994ae4dda5928532a1fe7f224320b
python3 -m pytest -q -rs tests/test_rust_loops.py tests/test_rust_trial.py tests/test_selector_model.py
for rev in "$before" "$after"; do
  mkdir "$BENCH/$rev"
  git archive "$rev" | tar -x -C "$BENCH/$rev"
done
cd "$BENCH"
select_revision() {
  export ISSUE121_REPO="$BENCH/$1"
  export PYTHONPATH="$L/../uniform:$ISSUE121_REPO/src:$ISSUE121_REPO:$ISSUE121_REPO/tests"
}
export PYTHONPYCACHEPREFIX="$BENCH/python-cache"
unset PYTHONDONTWRITEBYTECODE
for rev in "$before" "$after"; do
  select_revision "$rev"
  taskset -c 6 python3 -m compileall -q "$ISSUE121_REPO/src/excel_to_act" "$ISSUE121_REPO/tests/excel_parity_support.py" \
    "$ISSUE121_REPO/tools/research/samples24" "$ISSUE121_REPO/tools/research/issue93"
  taskset -c 6 python3 -c 'import openpyxl, pydantic, numpy, psutil; from tools.research.samples24 import project_replay, benchmark; from excel_parity_support import generate_standalone'
done
export PYTHONDONTWRITEBYTECODE=1
select_revision "$before"
taskset -c 6 python3 "$L/replay.py" synthetic warmup
taskset -c 6 python3 "$L/replay.py" synthetic baseline
select_revision "$after"
taskset -c 6 python3 "$L/replay.py" synthetic candidate
cat baseline/summary.json candidate/summary.json
```

合成工作簿只生成一次，两个提交共享同一文件。不同日期生成的 xlsx 带有不同时间戳，比较时核对同次复跑的双方输入散列。Rust 编译使用 `cargo build --locked --offline --release -j 1`。工作目录中保留生成源码和每轮日志，勿公开上传原始运行目录。

单元测试还核对 104 期双状态快照的 208 个结果、例外、跨期引用和拒绝路径。另有两组各 8 格的跨期测试，前一列读取上一期结果，后一列读取本期结果。同表时共用一个循环。拆到两张表后，按核验过的单元格顺序交替计算，在 `schedule.json` 中记录 `checked cell order` 回退。

缺 Cargo 时编译测试跳过。原生 Excel 需要单独在装有 Excel、pywin32、Rust 和 Chromium 的 Windows 中设置 `EXCEL_TO_ACT_TEST_NATIVE=1`，运行 `python -m pytest -q -rs tests/test_rust_trial.py`。本次本机实际跑通两个合成请求的原生 Excel、Python 和 Rust 对照、哈希及第三请求拒绝，也从安装后的 wheel 生成并编译了 Rust。测试夹具中的审批仅用于自动化。研究回放不生成业务审批。上述 23 份与万单沿用已有 Excel 和独立参考值，没有重新采集整批 Excel。

## 用已有私有输入复跑

按上述 uniform 和 life10k 说明准备 `ISSUE121_DATA` 绝对路径。根下放 `original.json`，`data/原序号/` 内放去缓存工作簿、`targets.json` 和 `base.json`，`life/` 内放 `model.xlsx`、`excel.json` 和 `expected.npy`。接着在同一个 Bash 会话运行。缺少原数据时只能重跑公开合成测试和校验汇总。

```bash
select_revision "$after"
taskset -c 6 python3 "$L/replay.py" shared shared-coverage
for pair in 1 2 3; do
  for i in {1..20} {22..24}; do
    order=("$before" "$after")
    if (( (pair + i) % 2 )); then order=("$after" "$before"); fi
    for engine in rust project; do
      for rev in "${order[@]}"; do
        select_revision "$rev"
        ISSUE121_ENGINE="$engine" taskset -c 6 python3 "$L/replay.py" samples "samples-$pair-$i-$engine-$rev" "$i"
      done
    done
  done
done

for pair in 1 2 3; do
  order=("$before" "$after")
  if [[ "$pair" == 2 ]]; then order=("$after" "$before"); fi
  for rev in "${order[@]}"; do
    select_revision "$rev"
    taskset -c 0-5,7,9,11,13-15 python3 "$L/replay.py" selector "selector-$pair-$rev"
  done
done
```

`shared` 独立核对映射。原始第 21 份是无可核对目标的 encrypted.xlsx，沿用原榜单的其余 23 份。`samples` 逐文件输出，`artifact_sha256` 记录生成物的文件摘要，可检查两版源码与静态数据是否相同。`selector` 复用原有 12 进程程序并检查非法序号。发布时只保留经过筛选的汇总与错误位置。浏览器下载由[既有静态构建](../../issue95/README.md)校验文件摘要和测量内容。

## Shared plan backend comparison

The [#132 aggregate](backend-comparison.json) records the 2026-12-29 comparison. `baseline` identifies the starting main commit. `candidate_tree` identifies the source snapshot used for the paired Python and Rust regression. The Ruby run records its wheel SHA-256. Use the historical [#121 method above](#用已有私有输入复跑) for the 23 cache-stripped workbooks and their frozen targets, reference provenance and type checks. A file passes only if every target has a reference and matches in all six calls in a new process with the workbook removed. The historical leaderboard retains third-party results, including `excel_to_code`.

The emitters consume the shared mapped plan, bound expressions, verified order and target coordinates. Ruby supplies a small scalar runtime and an exact-request JSON entry point. CUDA keeps the approved scenario lanes and CPU recurrence. It multiplies equally shaped direct range values in argument order and adds each FP64 product in row order. See the [Ruby CLI](../../../../docs/cli.md#standalone-ruby-for-approved-scalar-cases) and [CUDA measurement method](../../../../docs/gpu-trial-measurement.md).

The published timing matrix compares the same 12 workbooks passed by Python, Rust and Ruby. Conversion includes formula extraction, binding and source generation. Cargo build is tracked separately. The first and repeat columns measure model calls on each backend. Python imports the model before the timer and reads and parses the layout during every call. Rust reads the request file before the timer and parses its JSON bytes during every call. Ruby reads and parses the request file before the timer and matches the exact case during every call. The repeat measure takes the median of calls two through six. The separate total-process measure covers startup, loading, all six calls, and writing results. Runtime and conversion RSS are the largest per-process peaks across the common subset. Use the whole 23-workbook coverage section to compare the supported scope. The separate 10,000-policy selector review uses the six interleaved candidate batches.

### Public synthetic checks

Run from the repository root with Python 3.11 or newer and Ruby 3.2.3 or newer. Use an isolated wheel installation so the test invokes the installed generator.

```bash
python -m pip install build
python -m build --wheel
bench=$(mktemp -d)
python -m venv "$bench/venv"
"$bench/venv/bin/python" -m pip install dist/*.whl pytest
ruby --version
"$bench/venv/bin/excel-to-act" step4 generate-ruby --help
PYTHONPATH="$PWD" "$bench/venv/bin/python" -m pytest -q \
  tests/test_ruby_project.py \
  tests/test_gpu_trial.py::test_gpu_sumproduct_lowers_ordered_fp64_and_counts_distinct_coordinates \
  tests/test_gpu_trial.py::test_gpu_multi_array_sumproduct_lowers_six_and_eight_distinct_reads
python -m unittest discover -s tests -p test_issue95_pages.py
python -m tools.research.issue95.build "$bench/pages"
```

For the CUDA comparison, use Windows with desktop Excel, the package's `excel` and test dependencies, `psutil`, and CUDA-enabled PyTorch on a supported NVIDIA device. The two-array and three-array synthetic fixtures each approve two cases, reconcile against native Excel and Python, refuse a third request and exercise the explicit CPU fallback. The benchmark loads the verified case receipts and measures six calls from a new process. The first device call includes JIT and synchronization. Repeat kernel and transfer timings are separate. CPU fallback runs the full approved Python path with zero CUDA kernels. The main website table reports the two-array trial. The separate three-array trial reads six distinct cells and transfers 96 bytes to the device and 16 bytes back in each measured batch.

```powershell
$env:PYTHONPATH = 'src;.;tests'
$env:EXCEL_TO_ACT_TEST_GPU = '1'
$run = Join-Path $env:TEMP ('excel-cuda-sumproduct-' + [guid]::NewGuid())
python -m pytest -q tests/test_gpu_trial.py::test_gpu_sumproduct_against_approved_python_and_excel --basetemp $run
Get-ChildItem $run -Recurse -Filter workflow.json | ForEach-Object {
    $log = Join-Path $run ($_.Directory.Parent.Parent.Name + '-timing.json')
    python tools/benchmark_gpu_trial.py $_.Directory.FullName $log --repeats 6
}
```

### Frozen Ruby replay with authorized inputs

Use the same Linux/WSL host and frozen data layout as [#121](#用已有私有输入复跑). Prepare the wheel environment above. Provide the frozen `ISSUE121_DATA` directory and hold other measurements until this run finishes. The original private workbooks and target references are needed for the full replay. The synthetic checks and aggregate validation can run without them.

```bash
export ISSUE121_DATA=/path/to/frozen-inputs
export ISSUE121_REPO="$PWD"
export CARGO_TARGET_DIR="$bench/cargo"
export PYTHONDONTWRITEBYTECODE=1 OPENBLAS_NUM_THREADS=1 OMP_NUM_THREADS=1 MKL_NUM_THREADS=1 NUMEXPR_NUM_THREADS=1 RAYON_NUM_THREADS=1
export PYTHONPATH="$PWD/tools/research/samples24/uniform:$PWD:$PWD/tests"
sha256sum dist/*.whl
taskset -c 6 "$bench/venv/bin/python" tools/research/samples24/loops/ruby_replay.py "$bench/ruby-replay"
```

`backend_comparison.py --help` describes the aggregation inputs. It checks the paired Python and Rust target sets against their own baselines and the three languages' input, target and reference digests against each other. It publishes counts by frozen workbook index and omits private cell values, failure addresses and original run logs. The static build checks the workbook identities, coverage totals, shared timing subset, selector results and CUDA transfer counts independently of the historical files.
