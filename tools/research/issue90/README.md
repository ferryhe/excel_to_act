# PyO3 批算定期寿险研究

本实验沿用 [#88](../issue88/README.md) 的合成工作簿、原生 Excel 设置、生成 Python 入口、Rust 公式顺序和 CUDA 主机分工。实验只涉及研究工具。生产与 Studio 默认路径、工作流审批和 #88 复跑文件按原版本运行。

[实测报告](report.md) 给出两种规模的中位数、范围、吞吐量、宿主与设备内存、两套 Python 基准和同核数 Rust 接口配对。[逐次测量快照](measurements.json) 保留调用、阶段、进程、分块、计算、传输、内存、错误检查、完整结果指纹及版本。完整逐案输出和工作集采样由复跑目录保留。

## 当前扩展与历史实验

当前源码使用 PyO3 0.30.1，分别在 CPython 3.13 和 3.14 上构建。按[原生扩展检查](../../../docs/release.md#native-extension-checks)验证。以下命令记录原始实验环境，复现实测报告请按原始记录核对源码指纹和依赖版本。

## 复跑

在装有原生 Microsoft Excel 和实际 CUDA 设备的 Windows 主机运行。准备 Python 3.11、项目依赖、psutil、pywin32、CUDA 版 PyTorch、nvidia-smi 和 Rust/Cargo。本次用 1.85.1 的 Windows GNU Rust，工具链包含用于 PyO3 导入库的 dlltool。把本机 cargo、rustc 和 dlltool 所在目录放到 PATH。实验依赖只用于这些脚本。

```powershell
$env:PYTHONPATH = (Resolve-Path src).Path
$env:EXCEL_TO_ACT_TEST_NATIVE = '1'
$bench = 'C:/bench/excel-issue90'
New-Item -ItemType Directory -Path $bench

python -B tools/research/issue88/measure88.py prepare "$bench/legacy"
$prepTimer = [Diagnostics.Stopwatch]::StartNew()
python -B tools/research/issue71_cpu/prepare.py "$bench/prepared" --excel
if ($LASTEXITCODE -ne 0) { throw 'Preparation failed' }
$prepTimer.Elapsed.TotalSeconds.ToString([Globalization.CultureInfo]::InvariantCulture) |
  Set-Content -Encoding ascii "$bench/prepared/prep-seconds.txt"
python -B tools/research/issue90/build90.py "$bench/prepared"
python -B tools/research/issue90/measure90.py gate "$bench/prepared" "$bench/full"
python -B tools/research/issue90/verify90.py "$bench/prepared" "$bench/legacy" "$bench/full/accelerator-gate.json"
python -B tools/research/issue90/measure90.py run "$bench/prepared" "$bench/full" --modes python-1 python-2 pyo3-1 pyo3-2 cuda

python -B tools/research/issue90/measure90.py gate "$bench/prepared" "$bench/paired"
python -B tools/research/issue90/verify90.py "$bench/prepared" "$bench/legacy" "$bench/paired/accelerator-gate.json"
python -B tools/research/issue90/measure90.py run "$bench/prepared" "$bench/paired" --modes pyo3-1 subprocess-1 pyo3-2 subprocess-2 --oracle-run "$bench/full"
python -B tools/research/issue90/report90.py "$bench/full" tools/research/issue90 --paired-run "$bench/paired"
```

单独记录工作簿、生成模型、原生 Excel 和两个 release 构建的准备成本。连续运行多小时可用 PowerShell `Start-Process` 隐藏启动 `measure90.py run` 并重定向输出与错误。运行中看 `full/progress.json` 或 `paired/progress.json`。每个冷启动或完整的保留进程有一个 `done.json` 检查点。复跑使用原来的冻结配置、源码和硬件掩码。中断的进程目录保留为失败证据，再移出当前批次目录后重启。一次保留进程的首批和五个暖态批次须由同一个新进程重新完成。Windows 可能在进程退出后复用 PID，进程寿命按 PID 和首次 API 起点区分，逐批检查时间窗按顺序互不重叠。工作簿、公式模型、运行时、请求生成器、原始输入及 release 二进制均以 SHA-256 关联到两组门禁和原始记录。

五路主测和同期接口复测各自封存。复测重用同一 PyO3 release 和主测的全量生成 Python 参考输出，并在每个规模按单核 PyO3、单核子进程、双核 PyO3、双核子进程顺序实算。仓库快照保留原五路主测样本，替换早先由协调线程绑值和流式发送的旧接口试跑。实际复测在准备目录的副本运行，用 `build90.py --reuse-extension-from <原 binaries 目录>` 验证并复制原扩展、锁定构建修正的子进程。

## 测量口径

- 两组依次执行 10,000 和 100,000 份可区分保单。四个情景沿用 #71 每个年龄与情景的原费率向量，费率在请求对象间只读共享。保单标量沿用原大样公式并连续编号，校验最初 100 份的 400 条请求完全匹配。每 2,000 个请求是共同外层分块，每个双核分块再按 #88 的相同公式拆为两个有序连续范围。每条路径按同样的分块边界组装整批 Python 结果。
- Python 调用生成的 `run_batch(include_cells=False)`，双核沿用原工作进程池。在 Python 的首个冷批上建立大样参考，以原生 Excel 四案、独立生成模型入口的原有 400 案及扩展采样为门禁。对每次返回的每一个案例和六个目标核对顺序、名称、数据类型、Excel 错误码以及绝对和相对 `1e-12` 容差。工作进程、Rust 实际线程、请求复用和计算量逐块记录。
- PyO3 与配对子进程使用同一个 #88 公式发射结果及 `evaluate()`，构建锁定依赖的 release。两路先载入相同的完整、有序的结构化 Python 请求。PyO3 保留这些 Python 对象以及已导入的扩展和线程池。子进程以 #88 的文件读取和 serde JSON 解析方式一次预载紧凑请求。紧凑行存案例 ID、按原输入顺序排列的五个标量和等值共享费率表的索引。紧凑转换、编码、写文件、读取、解析和就绪握手依实测计入冷启动。输入文件随子进程关闭清理。原 #88 可执行文件的输入与输出协议用原 400 案直接回归。
- 每次暖态调用都按相同分块和同核数重新绑定 Rust 的 `Vec<Value>`。PyO3 校验类型、结构、轴与案例 ID，释放 GIL 完成计算并直接返回 Python 结果。旧接口按预校验结构检查数值及费率长度，沿用 #88 的线程职责，各线程逐案绑定、求值再组装 JSON 行。协调线程按分块顺序收集，先生成完整 JSON 字节缓冲区，再写入和刷新标准输出。适配的运行指令带外层分块大小，响应只携带六项目标的结果行，诊断在整批结果可用后用独立命令读取。
- 冷启动从监督器创建新 Python 调用方前起算，到该进程组装最后一个分块为止，包括载入输入、加载和初始化后端、必要的工作进程启动及结果返回。暖态在保留的调用方进程进行，首批另列。调用总耗时包含实际调度、校验、数据转换、进程或设备传输以及合并。只为采证的输出、对账、日志和额外遥测在时钟外。映射进度的设置和少量写入单列并从计时扣除。GPU 的设备事件间隔与主机显式等待可能重叠，分段耗时不直接相加。
- 宿主工作集从督导进程在其他逻辑 CPU 上约每 50 毫秒采样。时间窗口、实际采样间隔、每次读数的同时进程集合和合计工作集都保存。表中峰值来自完整落入窗口的样本，涵盖初始化时仅有调用方的时段。逐次数据另存只使用涵盖全部实际工作进程样本时的峰值和样本数。共享内存页可能重复计算，短于采样间隔的峰值可能漏记。GPU 显存只覆盖 PyTorch 的分配与保留峰值。
- 加速比为同规模、同阶段的调用方耗时中位数之比。生成 Python 同时执行接口检查、原模型结果元数据与缓存统计，两个 Rust 适配器直接返回六个目标。PyO3 的接口收益通过同核数、同公式的配对结果分辨。CUDA 另有设备初始化、传输以及主机递推成本。
