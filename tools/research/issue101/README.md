# Formualizer 0.18.0 可选计算试验

现有 #93 和 #100 研究基准可以显式选择 `full` 或 `targets`。两条路径都调用上游原生 Python wheel。项目的默认安装、默认求值、CLI、Studio、Rust/GPU 试验和独立生成入口沿用原来的实现。

[查看 #93、稀疏与全量配对、24 份工作簿复跑结果](report.md)

## 安装和复跑

在仓库根目录运行。以下示例用 Python 3.11 建立项目和参考两个虚拟环境。将 `$work` 设为仓库外新目录。参考捕获需要 Windows 桌面 Excel 和 `pywin32`。保存原始收据、工作簿、日志和逐次测量，发布时只使用核准的合成样本汇总。

```powershell
py -3.11 -m venv C:/bench/issue101-project
$project = 'C:/bench/issue101-project/Scripts/python.exe'
& $project -m pip install -e '.[excel]' 'openpyxl==3.1.5' 'psutil==7.2.2'

py -3.11 -m venv C:/bench/issue101-engines
$ref = 'C:/bench/issue101-engines/Scripts/python.exe'
& $ref -m pip install -r tools/research/issue93/requirements.txt

# 安装项目和 pytest 后，在已经装好固定 wheel 的参考环境运行可选测试。
& $ref -m pip install -e . pytest
$env:EXCEL_TO_ACT_TEST_FORMUALIZER = '1'
& $ref -m pytest -q tests/test_issue101_formualizer.py

# $receipt 指向 #93 已捕获的 native-receipt.json，并与合成原表同目录。
& $project -m tools.research.issue93.benchmark --replay $receipt --engine-python $ref --out "$work-93-full" --formualizer-mode full
& $project -m tools.research.issue93.benchmark --replay $receipt --engine-python $ref --out "$work-93-targets" --formualizer-mode targets

& $project -m tools.research.samples24.reference $work
& $project -m tools.research.samples24.benchmark $work $ref --paired-sample12
& $project -m tools.research.samples24.benchmark $work $ref --formualizer-mode full
& $project -m tools.research.samples24.quality $work
& $project -m tools.research.samples24.summarize $work
```

`requirements.txt` 固定 `formualizer==0.18.0` 且只允许该包使用二进制 wheel。只安装 Formualizer 时可用 `python -m pip install --only-binary=:all: formualizer==0.18.0`。按 PyPI 的对应平台标签选择安装。基准在需要时才探测发行版本和 `Workbook` 的计算、批量修改和读回能力，分别报告 wheel 缺失、版本不符、平台或 API 不支持。Windows x64 是本次验证的平台。换环境或为全 24 份改用 `--formualizer-mode targets` 时，另建测量目录并准备同一份参考。第 12 份配对的逐轮结果和资格检查在 `$work/12/paired/summary.json`。

## 调用和证据边界

- 原有 #93 案例依次执行基线、只改保额、切换压力分支、连续改值和恢复。所有案例沿用同一个工作簿，请求中每个连续输入矩形用一次 `set_values` 写入。录有改值的 #100 文件按原值、改值和恢复顺序复用一个工作簿。#100 的文件首轮和后续五轮各加载一次，未改值时不调用 `set_values`。不连续或跨工作表的输入批次会明确拒绝，避免覆盖未提交的单元格。
- `full` 调用一次 `evaluate_all`，再逐坐标调用 `get_value`。`targets` 调用一次 `evaluate_cells`，按请求顺序对应返回值。两者均从 `Workbook.from_path(..., backend="native")` 加载输入。只对空公式缓存的合成表运行 #93，并沿用 #100 去掉临时副本公式缓存的流程。计算调用不执行宏，也不刷新外链。重新加载总是新建实例，以源字节为准，修改只属于当前实例。
- 保留空字符串、布尔值和类型化错误。Formualizer 返回 `None` 时，首次遇到该值才向原生工作簿读一次 `sheet_names`。已载入工作表上的 `None` 原样保留，归为 `blank_or_unresolved`，未载入工作表、漏键或读取异常归到 `missing`。同表上的 `None` 还可能是尚无结果，wheel 无法进一步区分。仍按 #100 的原口径给有参考值的公式计分，差值容差为绝对和相对 1e-9。#93 沿用 1e-12。载入拒绝、未支持、超时、漏值和类型或数值不符分别保留证据。
- 对照沿用 #100 的 16,475 个有参考的公式。第 2、3 份共有三个外部参考缺失的目标，继续排除出逐格分母，同时保留到全表速度资格检查。第 21 份是故意损坏的文件，单列是否拒绝。样本中 14 份来自 Formualizer，另有 6 份是同一生成器的封装或内容变体。结果仅覆盖这批合成工作簿。
- 第 4 份 `macros.xlsm` 的 `Data!F2:F9` 调用 VBA 函数 `Margin`，独立参考沿用合成生成器。Formualizer 原始结果保留类型化 `#NAME?`。这八个已确认依赖 VBA 的结果单列未支持，仍用 16 格计分。其他 `#NAME?` 按普通类型化错误比较。
- 进程启动、加载、改值、求值、读回与调用数可从原始记录追查。`evaluate_cells` 的原生结果转换包含在求值 API 的计时内，`evaluate_all` 路径的逐格取值计到读回。调用方的坐标转换和规范化计入总时间。沿用现有约 5 ms 间隔进程树工作集采样，可能漏掉采样间隔内的短峰。保留操作系统文件缓存。配对试验在同机串行运行，每种工作量六轮，两种模式轮换先后，每次重新启动 Python 并加载工作簿。正确性通过后才汇总计时。
- 原值、改值和恢复的 `maintenance_phases` 按各工具实际调用拆分。formulas 分开准备输入、`calculate`、读回与规范化。Pycel 分开登记输入格、`set_value`，以及求值和读回合并阶段。项目记录一次源追踪与计划准备，随后对每个案例记录输入准备及生成调用的编译、执行和取回合并时间。三个案例复用计划，生成调用各执行一次。
- 数值对账、源公式追踪和可交付代码有各自的证据。Formualizer 在这里仅提供数值。#93 的 `quality.json` 沿用现有追踪、生成和独立运行，#100 的 `standalone.json` 来自原有生成器，把工作簿移走后核对 Python 产物。新增的独立工作簿使用不同的工作表布局、跨表依赖和变量，分别验证数值、文本、布尔值、空白、Excel 错误、同路径换源、失败后重试和跨工作簿隔离。

## Windows x64 wheel 来源和许可

- 发布标签 `v0.18.0` 的标签对象为 `5b7625ad8f246032f70a49c51844ca413a9dca4b`，指向 `8acc18ce5fe973333daad9ff05ecac34b98c2b56`。该提交与 #100 部分工作簿的固定锚点相同。工作簿授权与 wheel 依赖分别核对。 [发布页](https://github.com/PSU3D0/formualizer/releases/tag/v0.18.0)
- 实测包 `formualizer-0.18.0-cp310-abi3-win_amd64.whl` 的 PyPI 和下载字节 SHA-256 均为 `9b9159c5464bce816649b2eb3e746617c5fc4c2965563ace468de7d72649b183`。包头标记 `cp310-abi3-win_amd64`、`Root-Is-Purelib: false`、maturin 1.16.0，项目元数据要求 Python ≥3.10，默认 Python 依赖为空。其余平台使用各自的 PyPI wheel，这里只核对了 Windows 包的编译图和内容。 [PyPI 0.18.0 文件](https://pypi.org/project/formualizer/0.18.0/#files)
- Windows 上游作业用 Rust 1.100.0、MSVC x64、maturin 1.16.0、`--release --manifest-path bindings/python/Cargo.toml`。PyO3 启用 `extension-module`、`abi3-py310`、`chrono`、`multiple-pymethods`。原生引擎禁用默认 features，启用 `eval`、`workbook`、`sheetport`、`parse`、`xlsx-recalc`、`system-clock`、`arrow`。绑定的默认 `allocator-jemalloc` 在 MSVC 上不选择 `tikv-jemallocator`，Windows 构建用系统分配器；未启用可选的 tracing features。直接 Rust 依赖版本与 feature 依赖由发布的 `Cargo.toml` 和 `Cargo.lock` 固定。 [Windows 发布构建](https://github.com/PSU3D0/formualizer/actions/runs/50143378992/job/154626619632) · [绑定 Cargo 配置](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/bindings/python/Cargo.toml) · [Cargo.lock](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/Cargo.lock)
- Wheel 内含 Python 封装、`.pyd`、`LICENSE-MIT` 和 `LICENSE-APACHE`。Python 元数据标注 `MIT`，Rust 根与直接绑定声明 `MIT OR Apache-2.0`。wheel 内附的 CycloneDX 清单注明 `all_targets`，也列出 `stub_gen` 等构建目标。Windows `.pyd` 导入 `python3.dll`、`VCRUNTIME140.dll` 和 Windows 系统 DLL，wheel 内无额外 DLL 和单独的传递依赖 NOTICE。实际 wheel 的内含文件、编译图和二进制来源标记是不同证据。
- [逐依赖许可和通知清单](windows-wheel-licenses.tsv) 以官方构建日志中的 189 个 crate/version 对为起点。按同一 `Cargo.lock` 用 `cargo tree --locked --target x86_64-pc-windows-msvc --manifest-path bindings/python/Cargo.toml --features pyo3/extension-module,pyo3/abi3-py310 -e normal,no-proc-macro` 核对 134 个运行路径依赖。在 `.pyd` 中能找到 50 个 crate 的可辨识源文件标记。另有 55 个仅见于构建或宿主图。优化或去符号后可能没有来源标记，编译与 SBOM 只能给出候选范围，不能证明逐 crate 的最终机器码。清单列出锁定版本、SPDX 表达式、来源及源码侧可查的许可或通知文件。例如 `arrow-array` 为 `Apache-2.0 AND MIT`，`encoding_rs` 含 BSD-3-Clause，`unicode-normalization` 含 Unicode-3.0。仓库不分发 wheel、Rust 源码或二进制，默认运行依赖政策继续适用。 [默认依赖政策](../../../docs/design/decision_default_dependency_licenses.md)
- `pyo3-stub-gen` 0.23.3 的 crates.io 包未包含许可正文。清单指向该包 `.cargo_vcs_info.json` 锁定的源码提交，其中可查 `LICENSE-APACHE` 和 `LICENSE-MIT`。 [对应源码](https://github.com/Jij-Inc/pyo3-stub-gen/tree/4c722f3c0e823c9eb3bb70d836ce07d034cbb55b)
