# lifelib 万单计算

[来源和许可](../../issue94/NOTICE)沿用 [lifelib cluster 基准](../../issue94/README.md) 的固定版本、合成保单和三种情景。测试日期为 2026-12-28 至 2026-12-29。本目录只保存生成与验证代码和[汇总结果](results.json)。原始资产和按保单展开的工作簿仅在本地使用。

## 工作簿

[生成器](model.mjs)把 BasicTerm_ME_for_Cluster 的月度投影写成普通 Excel 单元格公式。Policies 有 10,000 行原始保单。Rates 保存年龄和保单年度对应的死亡率，以及按投保年龄和保险期间匹配的月保费率。Assumptions 保存情景、费用、通胀和折现等输入。Monthly 递推 240 个月。每月先处理到期和新单，再算死亡、退保和期末存续。按月初折现，按预测年度汇总净现金流。

在 Results!B5 输入 1 至 30000。每 10000 行一个情景，顺序为基准、退保率乘 1.50、死亡率乘 1.15。第 12 行显示保单编号、情景序号、20 项年度净现金流和保费、赔款、费用、佣金、净现金流的 5 项现值。批量版用 Excel 原生单变量模拟运算表把同一组公式应用于所有序号，结果在 C13:AC30012。切换单笔会更新第 12 行。修改假设后在桌面 Excel 按 F9 刷新全表。工作簿没有宏、外链和 Python 依赖。

## 对账与计时

1. 桌面 Excel 实算并保存。六张原始结果表仅供外部核对。逐行验证保单 ID 和情景，逐列核对 750000 个数值，绝对误差上限 1e-6，缺值、非有限数值或顺序错误均不通过。重开后复核。另对照独立的上游运行，将两个压力倍数改为 1.35 和 1.08，刷新后再恢复，分别核对全量。
2. 使用添加模拟运算表之前由 Excel 保存的同一份模板。移除公式缓存，由各项目改写 B5 并读取 C12:AC12。无需第三方工具实现 Excel 的 TABLE 函数。Codcel 要求保留空的 v 元素，否则跳过输出单元格。没有给任何引擎提供求值答案。对账通过后才能记录速度。
3. 同一台 Intel Core Ultra 7 265KF，限制到 12 个逻辑 CPU。每个引擎单独运行，每轮启动新进程，运行 6 轮。每轮从进程启动计到写完 30000 行 JSON 数组并退出。计入加载、计算和结果输出，排除转换、编译与外部对账。吞吐量为 30000 除以后 5 轮整批秒数的中位数。用 psutil 每次采样后等 1 毫秒，取 6 轮进程 RSS 同一时点总和的最高值。共享页可能重复计入，短峰可能漏采。
4. [同批版本和 WSL 环境](../uniform/README.md)下的独立转换器每轮各启动 12 个进程，每个进程从标准输入顺序读取一段连续的 2500 个序号。相同 CPU 集、超时和输出格式。Formualizer 从导出的数据重建工作簿，Pycel 载入图，Codcel 加载生成的 Rust 和表格，formulas 恢复表达式。通过后额外检查 1 → 30000 → 10001 → 1。转换或单轮运行超过 180 秒、不能独立运行、数值不符均不排名，未完成整批的内存不与全量结果比较。
5. 原生参考使用 Windows。lifelib 用 modelx 0.33.0 在一个进程内按情景对所有保单向量化计算。Excel 用隔离进程只读打开已核验的工作簿，禁用宏和外链，通过 CalculateFull 完整重算模拟运算表，内存含 Python 驱动和 Excel 进程。原生参考采用相同的冷启动、写出、对账和统计方式，但运行环境、数据加载和并行策略有区别。
6. 首页转换综合分沿用 23 份等权样本，万单列单独展示。切换到万单榜时，原生参考引擎加入同一张表。每个成功项目均提供 6 轮时间和内存记录。历史 Excel 原始对账记录里的 seconds 仅指生成工作簿时的一次重算，榜单使用 engines 下的新测量。

## excel_to_act 独立运行

原有固定输入导出继续校验批准的请求。万单测试显式指定一个整数输入和范围，使用 Step 3 公式解析器和 Step 4 的 `write_selector_model` 生成独立代码。生成器读取完整的静态数字查找表，分析 IF 两支，拒绝不支持的表达式。该数值导出方式只接受作为 IF 判断条件的比较表达式。引用逻辑值的汇总会在导出时被拒绝。只嵌入查找数据、常量和计算逻辑。保单或费率表改变时需重新生成。

```python
from excel_to_act.steps.step4.selector_model import write_selector_model
from trial import INPUT, TARGETS

for suffix in ("py", "rs"):
    write_selector_model("model.xlsx", f"model.{suffix}", INPUT, TARGETS, 1, 30000)
```

Rust 用 `rustc --edition=2021 -O model.rs` 编译。移走模板，运行 `python3 -I -S model.py` 或 `./model`，标准输入每行一个序号，每行输出一个 JSON 数组。Python 也支持 `model.run_model({"Results!B5": 10001})["targets"]`。两版都额外核对 1 → 30000 → 10001 → 1。

[统一计时脚本](standalone.py)单独记录本项目首次转换耗时和进程树峰值。转换数据不参与万单速度或运行内存排序。

## 复跑顺序

在私有工作区准备 issue94 原始资产和独立输出、uniform 的运行环境。将仓库、src、tests 加入 PYTHONPATH。使用新的运行目录避免复用旧输出。

仅复测本项目时，准备好 `life/model.xlsx`（Excel 保存的 template.xlsx）、`life/excel.json` 和 `life/expected.npy` 即可。使用 Python 3.12、已安装的项目依赖、NumPy、psutil 和 rustc。将 `L` 设为本脚本目录的绝对路径，在包含 life 的目录运行。以下 CPU 编号对应测试机，其他机器请按实际配置选取 12 个逻辑 CPU。

```sh
taskset -c 0-5,7,9,11,13-15 python3 "$L/trial.py" rust project
```

检查 `life/rust/standalone.json` 和 `life/project/standalone.json`。逐轮计时与机器和系统负载有关。脚本使用断言核对结果，运行时不要启用 Python 优化模式。

首页保留提交 `0fde9c6` 发布时的测量记录。`generated_sha256` 标识当次计时使用的源码。合入前又修正了 IF 分支引用的求值时机和 Rust 的小数舍入，因此当前生成的源码散列有变化。使用同一份模板在 WSL 复测，Python 和 Rust 均连续 6 轮通过 750000 项核对，最大绝对误差均为 4.73 × 10⁻¹⁰。当前版本在 Linux 上生成的源码 SHA-256 前 12 位分别为 `5ac94e1a6af6` 和 `f04ab02f57f8`。

- Windows 新建 WORK，运行 prepare.py ASSETS WORK。在 WORK 中用 Node.js 和 `@oai/artifact-tool` 运行 model.mjs，接着执行 excel_run.py WORK OUTPUT.xlsx 和 verify.py OUTPUT.xlsx INDEPENDENT_UPSTREAM。使用 Python 3.11、psutil、Excel COM 和原版 modelx 环境执行 native_batch.py WORK ASSETS OUTPUT.xlsx MODELX_PYTHON。另在 Windows 依赖环境执行 excel2py.py template.xlsx，日志存为 excel2py.log。
- WSL 将本目录 Python 文件和 WORK 中的 excel.json、excel-native.json、lifelib-native.json、excel2py.log、expected.npy 放在运行根下的 life 目录。把 template.xlsx 复制为 life/model.xlsx。将 uniform 脚本目录加入 PYTHONPATH，将 BLAS、OpenMP、Rayon 和 NumExpr 线程数设为 1，设置好 CARGO_TARGET_DIR 和已缓存的依赖。用 taskset 将全部转换器限定在 0-5,7,9,11,13-15。
- 从运行根执行 python3 life/trial.py rust project，再运行 python3 life/trial.py afc excel_to_code excel2py modelwright xl_translator excel_grapher formualizer pycel formulas。Excel Grapher 额外在 life/excel_grapher 加载 eg 及 addon 模块路径后运行 ../grapher.py，保存 direct.log。
- 从 life/formualizer、life/pycel、life/formulas 分别运行 python3 ../standalone.py 引擎名。把 formulas 运行日志保存到 life/fair-formulas.log，记录超时前观测的内存。Codcel 在 life/check-code/blank 运行 python3 ../../codcel.py，再运行 python3 ../../standalone.py codcel。最终从 life 运行 publish_results.py，核对散列后构建页面。

## CPU 与 CUDA 选择器

[独立汇总](hybrid-results.json)与原榜使用同一份去缓存模板、输入域、目标顺序和 180 秒限时。离线校验只需仓库与标准库，在仓库根目录执行。

```sh
L="$PWD/tools/research/samples24/life10k"
python3 -I -S "$L/hybrid_replay.py" validate "$L/hybrid-results.json"
```

生成器与现有 Python、Rust 共用一个选择器绑定过程。CPU 执行 10 个查表、路由、十进制舍入及其前置步骤，保留保单编号和情景。CUDA 计算其余 2,905 个有序步骤并直接返回 25 项指标。每条记录由一个线程顺序递推 240 个月。IF 中的条件查表留在分支内。按绑定表达式生成 13 种运算模板，静态查找数据和操作数在首批上传。每批最多 4,096 行，末批只算 1,328 行，传输量计入固定容量的填充位置。改动表格或假设后重新导出。

```python
from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid
from trial import INPUT, TARGETS

write_selector_hybrid("model.xlsx", "bundle", INPUT, TARGETS, 1, 30000)
```

生成物包含私有输入，仅在本地使用。进入生成的 `bundle` 目录，运行 `python -B batch.py auto stats.json`，每行输入一个序号，按原顺序输出 27 列 JSON 数组。也可以在该目录下先 `import batch`，再用 `with batch.SelectorModel() as runner` 重复调用 `runner.run([1, 30000, 10001, 1])`，从 `runner.stats` 读取本次记录。`cpu` 强制使用同包单进程 Python。`auto` 在少于 512 条记录、整批设备步骤少于 800 万次或没有可用设备时走 CPU。这是按本机新进程启动开销选取的阈值。`require-device` 要求设备实际贡献结果，缺卡或没有可用数值目标时会失败。编译、传输、执行或结果检查错误也会失败。

重新生成包后，可在生成目录选择有界写出。以下命令接受每行一个序号的 `selectors.txt`。省略 `--output` 时使用 stdout。

```sh
python -B batch.py --stream --mode cpu --chunk-rows 1024 --encoders 2 \
  --cpu-budget 3 --memory-bytes 1073741824 --temp-bytes 536870912 \
  --output results.jsonl --stats receipt.json < selectors.txt
```

`--encoders 0` 在计算进程内按块编码。正值设置编码进程的上限。为计算和每个编码进程各预留一个逻辑 CPU。自动设备选择按整批请求一次决定。输出队列按原始序号回收，CUDA 的计算分片保留原有容量。输出回执记录实际设备、计算与编码时间、队列深度、暂存字节与按原序计算的 binary64 摘要。

入口先逐行检查全部选择号，单行最多 65,536 字符。暂存预算包括每条选择号的 8 字节、每行每个目标最多 312 字节以及换行和可选回执余量。入口按总暂存预算检查全部产物，并按各卷的可用空间检查各自须承载的文件。低于保守上界时会在计算前报错。实际暂存写入量为回执中的 `temp_input_output_write_bytes` 加回执文件大小。

输出先暂存、同步和读回校验，再结束计算资源，之后才交付。普通结果用同目录原子替换。同时指定结果文件和回执时，提交前会保留旧结果的同目录硬链接，并暂时移开旧回执。文件系统须支持该硬链接，否则会在替换原件前失败。恢复点只增加目录项。提交期间回执路径可能暂不可读。发布失败会先恢复旧结果，再恢复旧回执。若恢复也失败，错误会列出保留的恢复路径。最后一次替换完成后收到合作取消信号时，命令完成清理并按成功退出。stdout 消费者在交付时关闭会返回失败，已传出的字节无法撤回。回执在 stdout 完成后发布，发布失败会返回非零。

流式命令在发布时按目标所在目录短时加锁，包括仅写结果文件的命令。同目录的重叠发布可能返回 `publication directory busy`，可在另一命令完成后重试。涉及两个目录时按固定顺序取得锁。锁由操作系统管理。stdout 传输期间不占目录锁，传输完成后才为回执取得锁。Windows 在改动原件前拒绝替换只读的结果文件或回执。

指定路径的结果和回执只接受不存在的目标或普通文件。管道消费者使用 stdout。若 stdout 重定向到普通文件，回执必须指向另一文件，使用硬链接或同一文件的其他路径时也会拒绝。

Windows 的 stdin 或 stdout 接管道时，流式命令可在管道对端保持打开但暂停读写的情况下响应 Ctrl+Break。各管道阶段按需启动一个短时 I/O 线程，计算阶段不占用该线程，进程树仍受内存和 CPU 限制。

Windows 由 Job Object 限制进程树的私有提交内存。Linux 优先使用已配置且可核验的 cgroup v2 `memory.max`。使用虚拟地址空间限制时，预检父进程使用总上限，确定实际编码进程数后再按此数分配上限。计算前按当前内存占用、Python 行对象、在途队列和编码缓冲检查所请求的分块。系统限额在执行期间持续生效，回执分列内存指标和计算前估算。CUDA 驱动的地址映射可能需要远大于常驻内存的虚拟地址空间。在已有 systemd 会话中，可用 `systemd-run --scope --quiet -p MemoryMax=1G` 启动上述命令，使进程树共享一份 Linux 内存限额。正常退出和可处理的异常会清理暂存。进程被强制终止时，文件目标仍只接收完整替换，遗留的同目录暂存文件可按 `.selector-*.tmp` 识别。

在 Python 中已有结果迭代器时，可用 `batch.write_rows(rows, stream, chunk_rows=1024, width=len(runner.plan["targets"]))` 逐块编码。它返回按原序计算的摘要，写入和关闭由提供 `stream` 的调用方负责。

2026-12-30 在同一台 WSL 主机上实测。表中时间单位为秒，内存单位为 MiB，每轮核对 750,000 个数。与独立参考的最大绝对误差为 4.73 × 10⁻¹⁰，与 Windows 原生 Excel 的最大差为 3.64 × 10⁻¹¹。变更两项压力假设后另核对整批，最大误差为 5.03 × 10⁻¹⁰ 以内。

| 路径 | 进程 | 首轮 | 后五轮中位 | 主机 RSS 峰值 | 设备保留峰值 |
|---|---:|---:|---:|---:|---:|
| Python | 12 | 0.7030 | 0.7099 | 652.45 | 0 |
| Rust | 12 | 0.0426 | 0.0440 | 37.66 | 0 |
| CPU + CUDA 自动分配 | 1 | 1.1054 | 0.8101 | 284.95 | 92.46 |

整批混合路径后五轮的设备初始化中位数为 217.8 毫秒，编译为 109.3 毫秒，同步核为 41.3 毫秒。每轮上行 2,640,528 字节，下行 6,815,744 字节。四笔切换时自动选 CPU，耗时 0.090 秒，强制设备耗时 0.466 秒。同包单进程强制 CPU 整批为 5.507 秒。以上差异受机器和系统负载影响。

### 私有复跑

Windows 使用原始 Excel 模拟运算表、原始模板和 issue94 的三组独立上游输出。将仓库和 src 加入 PYTHONPATH，用安装了 Excel COM、NumPy 和项目依赖的 Python 运行。将 CAPTURE 指向 Git 工作树外的新目录。脚本会先检查路径，再保存原始、变更、恢复三组 27 列原生结果，以及变更模板和变更参考。

```powershell
python "$L/verify.py" "$BATCH" "$INDEPENDENT_UPSTREAM" "$TEMPLATE" "$CAPTURE"
```

将 CAPTURE 内的文件和原榜的 `model.xlsx`（原始 template.xlsx）、`excel.json`、`expected.npy` 置于仓库外的 INPUT 目录。使用固定资产与已核验的原生捕获。脚本按散列核验两组独立参考和原生 Excel 数组。再次保存的变更工作簿可能带有不同时间戳，所以复验其去缓存后的绑定顺序、静态表和公式。WSL 的 Python 环境需安装项目依赖、NumPy、psutil、cuda-bindings 和 nvidia-cuda-nvrtc，PATH 中有 rustc 和 nvidia-smi。由仓库根目录执行，OUT 指向新的私有目录。

```sh
L="$PWD/tools/research/samples24/life10k"
export PYTHONPATH="$PWD:$PWD/src:$L"
export OPENBLAS_NUM_THREADS=1 OMP_NUM_THREADS=1 MKL_NUM_THREADS=1 NUMEXPR_NUM_THREADS=1 RAYON_NUM_THREADS=1
taskset -c 0-5,7,9,11,13-15 python3 "$L/hybrid_replay.py" run "$INPUT" "$OUT"
python3 -I -S "$L/hybrid_replay.py" validate "$OUT/summary.json"
```

每轮在生成目录运行独立进程。Python 和 Rust 各启动 12 个进程，混合路径只启动 1 个，共用同一组 12 个逻辑 CPU。计时从启动到按序写出 30,000 行并退出，包含设备初始化、NVRTC 编译和模块加载、同步内核、双向传输和结果组装。导出与 rustc 编译单列。每轮退出后严格核对行数、标识、顺序和全部 750,000 个有限数，分别与独立参考、原生 Excel 比较，绝对误差上限均为 1e-6。另验非法输入、无卡回退、强制 CPU、强制设备、假设变更与恢复。复用探针第二次倒序运行 29,999 行，同一工作区不再编译或上传静态前缀。复用探针耗时单独列出。

混合子进程写出各行时按顺序对全部 27 列双精度值计算 SHA-256，计入整批用时。采集端独立解析 JSON 输出，重算摘要并与执行记录比对。离线校验也会检查每轮输出摘要和执行记录的配对，包括两次复用探针。

主机内存沿用同时采样的 RSS 总峰值。设备保留内存含全局工作区、常量、输入输出缓冲，排除驱动上下文及代码。另用 CUDA 模块符号和函数属性核查工作区字节及每线程本地内存。校验器会重算各轮传输、同步、设备贡献、内存和统计量。原始输出和运行日志留在 OUT，仅发布经核验的汇总。
