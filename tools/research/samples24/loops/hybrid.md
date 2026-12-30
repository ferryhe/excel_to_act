# 固定输入的 CPU 与 CUDA 对照

2026-12-30 按 [#132 的相同口径](backend-comparison.json)复跑 23 份去缓存工作簿。强制 CPU 和自动分配均保持原 Python、Rust 的同一组 18 份整本通过，16,478 个目标中 16,475 个有参考，16,416 个连续六轮相符。自动模式有 17 份完全由 CPU 通过，1 份每轮都有参与输出的设备结果，0 份只在部分轮次用卡。详见 [issue143.v1 逐轮汇总](hybrid-results.json)。

| 编号 | 结果 |
| --- | --- |
| 1、5–10、13–20、22、24 | 全部正确。可合并的独立算术组最多 7 项，两种模式均未导入设备驱动。 |
| 12 | 14,501 个目标全部正确。自动模式每轮 1 次内核，直接写入 9,900 个目标。 |
| 2 | 活跃的自定义函数不受支持，转换阻断。18 个目标缺 1 个参考。 |
| 3 | 外部工作簿引用不受支持，转换阻断。25 个目标缺 2 个参考。 |
| 4 | 活跃的宏函数不受支持，转换阻断，保留 16 个目标。 |
| 11 | 两种模式均有 1 个错误码与参考不同，和基线 Python 的同一目标一致。1,059 / 1,060 项正确。原 Rust 未能生成。 |
| 23 | 源读取器未找到所需工作表，转换阻断，保留 2 个目标。 |

## 第 12 份的成本和收益

同一份生成包，WSL2 Ubuntu 24.04，单逻辑 CPU 6，Python 3.12.3，RTX 5080，驱动 610.88，算力 12.0。转换一次用时 5,086.65 ms，峰值 RSS 412.37 MiB。移走输入工作簿后，每种模式各启动一个新进程。一次调用从读取布局到获得全部结果，包含设备同步及回传。进程时间另含解释器启动、载入、写出核对数据和退出。

| 模式 | 首轮 ms | 后五轮中位 ms | 六轮调用之和 ms | 整进程 ms | 峰值 RSS MiB | 设备保留峰值 B |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| 强制 CPU | 455.02 | 93.62 | 928.55 | 1,010.43 | 262.47 | 0 |
| 自动 | 955.98 | 60.88 | 1,271.54 | 1,393.92 | 392.71 | 80,928 |

首轮自动模式含设备初始化 398.18 ms、NVRTC 编译 129.86 ms、装载 1.40 ms。**六次整进程仍慢 383.49 ms**。后续调用中位数每次少 32.74 ms。假定后续每次均保持这个差值，从实测六轮进程时间外推，约第 18 次调用可收回额外时间。这是基于六轮数据的估算，单次运行宜选 CPU。其余 17 份通过样本的首轮中位数为 0.593 / 0.603 ms，复算中位数为 0.119 / 0.122 ms，按 CPU / 自动排列。

步骤 5 沿用公共绑定成员、实际依赖边和 Python 拓扑顺序。先完成上游 CPU 标量，再将同一步内 66 个共享公式族的 150 项按两个方向广播，合计 9,900 个互不依赖的双精度加法。每轮同步往返 1 次。首次上传 216 个数，共 1,728 B。后续复用连续的 150 个固定输入，上传 528 B。每次取回 79,200 B。设备峰值按成功申请且仍保留的输入和输出缓冲区合计，含缓存，无分配池，不含上下文、驱动和已装载模块。

分配时至少需要 512 个独立计算位置，并要求预计复算成本低于原循环。估算单位为 ns。CPU 按每次二元计算 600 估算。CUDA 包括启动和同步 150,000、每个打包输入 180、每个回填结果 55、每个传输字节 1。硬件探测中，7 项广播的重复设备调用约 134 µs，9,900 项约 110 µs。估算采用保守的单次固定开销，另计 Python 打包和写回。第 12 份的候选组估算为 CPU 5.94 ms、CUDA 0.81 ms，实测复算中打包、传输、内核同步和回填合计中位数为 0.45 ms。这组估算不含一次性启动和编译。

## 生成与运行

通过设计审批和实施预检后，执行 `step4 generate --workflow DIR --hybrid`，或调用 `generate_model(workflow, hybrid=True)`。沿用当前 `calculation.plan.v2`、已核验的表达式、语义计划和追踪结果。仅支持单个固定输入，拒绝显式分区、变量请求、外部捕获和旧算术模式。原正式多场景 GPU 试验继续单独审批。生成物含 `hybrid_plan.json`，逐组记录顺序、轴、落点、理由和绑定。普通包和生成阶段的独立烟测继续运行 CPU 入口。

批准当前生成修订后，`step5 validate --workflow DIR` 在隔离目录运行混合包，默认 `auto`，也可加 `--hybrid-mode cpu` 或 `--hybrid-mode require-device`。验证器核对完整文件清单和审批绑定，专用的 `hybrid.py` 必须与当前安装版本逐字节一致。结果和回执记录实际执行模式、设备状态、目标贡献及计划摘要。Windows 上执行 `step5 oracle --workflow DIR` 捕获同一固定输入，再执行 `step5 reconcile --workflow DIR --validation VALIDATION.json --oracle ORACLE.json`。基线对账成功仍须满足原有变体矩阵要求才可审批。独立合成例经此流程验证 2,049 个活动公式，真实设备启动一次内核，结果经 CPU 汇总进入一个下游目标，全部与原生 Excel 一致。

23 份研究样本沿用原去缓存回放适配器，通过同一个 `build_modular_bundle_files(..., hybrid=True)` 从绑定表达式生成。研究样本没有正式工作流的分类计划和审批，生成物的 `calculation_plan_sha256` 为空。进入生成的 `bundle` 目录后，可以用独立 Python 进程执行。

```python
from hybrid import HybridModel

with HybridModel() as runner:
    result = runner.run_model(mode="auto")
    print(result["hybrid"])
```

`cpu` 始终执行原 Python 计算体。`auto` 仅在符合条件的组首次运行时加载可选设备库，设备不可用时记录原因并执行原计算体。`require-device` 在没有设备结果进入目标时拒绝。内核编译、启动或拷贝出错会报告失败。同点依赖复用线程内的中间结果。非数值输入回到 CPU，非有限输出整组丢弃并按原规则重算。文本、查找、惰性分支、数组和有序递推保留原 CPU 逻辑。

另用 Windows 原生 Excel 对照 3 份自建模型，每份 8,204 个目标。覆盖 CPU 查找、数值链、跨段回传、溢出后 IFERROR、IFNA、惰性分支及递推。强制 CPU、真实自动分配、要求真实设备和缺库自动回退逐份六轮全对。缺库要求设备时均被拒绝。三例每轮均启动两个内核、同步往返两次，显存缓冲峰值 81,936 B。按直接 / 下游目标统计，常规例为 4,096 / 5，变更输入后为 2,048 / 6,151，全部有限时为 6,144 / 2,056。设备丢弃的溢出结果保留启动和传输计数，贡献只统计最终提交的组。

## 复核

在仓库根目录，用安装过项目测试依赖的环境即可校验公开汇总。真实设备测试另需同一 Python 环境可用的 `cuda-bindings==13.5.1`、`nvidia-cuda-nvrtc==13.5.79`，以及可见的 NVIDIA 驱动。

```bash
set -eu
L="$PWD/tools/research/samples24/loops"
python -m pytest -q tests/test_hybrid_model.py
python "$L/hybrid_replay.py" validate "$L/hybrid-results.json"
EXCEL_TO_ACT_TEST_HYBRID=1 python -m pytest -q tests/test_hybrid_model.py -k "real_device or cpu_array or approximate_lookup or exact_vlookup or observed_positions"
python -m pytest -q tests/test_saved_scenario_cli.py
```

复跑实表需要 [已有的授权私有输入](README.md#用已有私有输入复跑)、GNU time、timeout、taskset 和 nvidia-smi。将 `ISSUE121_DATA` 设为包含 `original.json`、`data/` 的绝对路径，保留 Python 断言。复用已有回放模块的环境变量，过程中不调用 Rust。实测以相同依赖预编译项目字节码。

```bash
export ISSUE121_REPO="$PWD"
export PYTHONPATH="$L/../uniform:$PWD/src:$PWD:$PWD/tests${PYTHONPATH:+:$PYTHONPATH}"
export OPENBLAS_NUM_THREADS=1 OMP_NUM_THREADS=1 MKL_NUM_THREADS=1 NUMEXPR_NUM_THREADS=1 RAYON_NUM_THREADS=1
private="$(mktemp -d)"
export CARGO_TARGET_DIR="$private/cargo"
taskset -c 6 python -m compileall -q src/excel_to_act tests/excel_parity_support.py tools/research/samples24 tools/research/issue93
taskset -c 6 python "$L/hybrid_replay.py" run "$private/run"
python "$L/hybrid_replay.py" validate "$private/run/summary.json"
```

只允许公开核验后的 `summary.json`。保留其余内容在本机。校验器检查输入身份、冻结目标与参考文件摘要、原通过集、六轮结果、落点、传输和设备贡献。数值沿用绝对及相对容差 1e-9，其他类型按原分类比较。每份的 `allocation.candidates` 通过组编号与 `cpu.rounds`、`auto.rounds` 关联。目标关联摘要来自原目标列表中直接和间接使用设备结果的序号，保留原 CPU 排程。逐元素数组按对应行列和已确认的广播连接各结果及后续公式，无法证明位置关系的重排不计贡献。数组根公式为 IF 时，仅对同形直接区域与数值常量的逐项比较、且两臂为不同数值常量的情形连接对应位置。近似 VLOOKUP 只计读取的键和命中行的返回值。

精确 MATCH 按每个查找值与对应位置核对实际搜索前缀，再取并集。普通查找未命中时保留完整搜索，输入错误直接传回时不计搜索。INDEX 的选择参数为数字常量、已锁定的单格数值原始输入，或可唯一确认的直接标量精确 MATCH 时，分别核对搜索前缀和实际选中的单格、整行或整列。对同范围的额外汇总，按公式内实际决策顺序核对标量 IF、IFERROR 和 IFNA，只计已执行的分支。独立的汇总、额外单格和重叠范围分别保留。无法从现有记录确认的条件读取不扩展前缀。

当 IFERROR 实际回退，且能证明主表达式必然因固定零分母或固定 Excel 错误而失败时，被丢弃的读取不计设备贡献。错误必须是与捕获记录一致的错误常量或已锁定的原始错误值，文本不作错误处理。这里的固定零仅包括数字常量、已锁定的原始数值，以及只依赖已锁定原值且已核实为零的 CPU 标量。设备结果能决定分母时保留其贡献。备用值和其他实际使用相同范围的位置仍单独计入。VLOOKUP 只在整张表的读取都已被丢弃时排除该表。若同一公式仍有其他实际查表用途，保留已记录的合并读取范围。

IFNA 只捕获 `#N/A`。标量四则计算中，左侧已确定产生这个错误时，右侧读取不影响备用值的选择。只有右侧固定为 `#N/A` 时，还须证明左侧不会先产生其他错误。这里仅核验数字常量、已锁定的单格数值和直接区域的 SUM。求和项必须来自已锁定的数值或仅使用这些数值的独立双精度算术。按项数和幅值上限排除溢出风险，无法证明时保留左侧依赖。

实际采用一组设备结果时精确核对下游数量，多组时按去重和直接目标重叠核对可行范围。只有六轮均全对且每轮都有目标使用设备结果才标记 `cuda`。不改变现有榜单。
