# #153 有序输出复核与主机耗时

本地研究工具覆盖正式 Python 模块和独立选择器。基线版本为 eac9a797411efc39236ace1651ae4bf8344eb188。旧账本的环境、计时与原值见 [基线清单](baseline.json)。本工具不改变 Step 5 生成方式，也不改变 Step 6 的 Excel 对账要求。

## 无 Excel 或 GPU 复跑

在仓库根目录，用当前工作树的 src 和既有 Python 环境。Windows 的预算和主机内存监测沿用 psutil。Linux 可用系统的 CPU affinity，安装了既有 psutil 的环境还会记录进程树 RSS。

~~~powershell
$env:PYTHONPATH = "$PWD/src"
$env:PYTHONUTF8 = '1'
$Evidence = 'C:/local-evidence/issue153'
New-Item -ItemType Directory -Path $Evidence | Out-Null
python -B -m tools.research.issue153.fixtures "$Evidence/fixtures"
python -B -m tools.research.issue153.measure run "$Evidence/fixtures" A "$Evidence/A"
python -B -m tools.research.issue153.measure run "$Evidence/fixtures" B "$Evidence/B"
python -B -m tools.research.issue153.measure run "$Evidence/fixtures" C "$Evidence/C"
python -B -m tools.research.issue153.measure verify "$Evidence/fixtures" B "$Evidence/B"
~~~

在新建的 Evidence 目录运行命令。fixtures 和各运行输出目录必须是新目录。输入与参考以 JSONL 按请求位置对齐。manifest.json 保留生成物、工作簿、计划、参考、输入和目标顺序。三类合成输入的独立参考均由算式生成。

| 夹具 | 真实入口 | 核对范围 |
| --- | --- | --- |
| A | #71 设计生成的正式模块，分别调用 run_model 和 run_batch | 4 案各 1,566 个单元格和 6 个目标。包含情景变更、输入恢复、分支、逻辑变量轴与零折现分母错误 |
| B | 现有 Python 选择器与 CPU 模式的混合选择器 | life10k 的 Results!B5 和 27 列顺序。检查两个标识及 25 个有限指标，绝对容差 1e-6 |
| C | 现有 Python 选择器与 CPU 模式的混合选择器 | 稀疏的有序请求与合法重复，包含首期、末期、跨行还款合计和期末费用 |

复验逐位置定位首差。Difference.detail 提供 position、field、expected 和 actual。位置 0 代表批级元数据。B 按情景分段重复抽取同一组保单。夹具的测试覆盖原顺序、标识重复、错列、缺列、非有限值、回填错位和超差。执行测试另外覆盖输入或 CPU 预算不同、缺轮、无人证实的设备声明、同步未完成以及报告与原始收据分歧。

## 本地万单与扩容

使用原工作簿和独立参考。输出目录必须在 Git 工作树外。本步骤将来源路径和摘要写入清单，同时把有序请求与独立参考分片保存在外部路径。指定以下方式之一。

- --reference-npy 接受场景优先的 25 列独立参考，数组形状为 scenarios × policies × 25 或平铺的同序形状。用内存映射逐行取值。
- --reference-jsonl 可重复指定独立参考分片，每行含两个标识和 25 个指标，顺序与请求一致。
- --order 可重复指定已有的有序选择号分片，每行一个整数。省略时按全部情景和保单原序生成。--sample 在每个情景分段取同一数量的开头保单。

~~~sh
export PYTHONPATH="$PWD/src"
python -B -m tools.research.issue153.private "$WORKBOOK" "$FIXTURES"   --policies 10000 --scenarios 3 --reference-npy "$EXPECTED"   --origin "$PINNED_INDEPENDENT_REFERENCE" --rustc "$RUSTC"
python -B -m tools.research.issue153.measure run "$FIXTURES" B "$RUN"   --baseline selector_rust --mode require-device --device-budget "RTX 5080"   --cpu-id 0 --cpu-id 1
python -B -m tools.research.issue153.measure verify "$FIXTURES" B "$RUN"
~~~

扩容使用 --policies 100000 --scenarios 100。已有多个切片时按原顺序传入 --order 和 --reference-jsonl。一份完整扩容须核对 10,000,000 行、250,000,000 个数值。一次运行始终只处理有限行数的工作块，原序参考每 4,096 行保存一份分片。Rust CLI 直接从文件流读取。首轮逐行与独立参考比对。后续轮原始分片摘要完全相同时，引用相同生成物、输入、契约和参考对应的首轮核对。摘要变化时重做逐行比对。万单完整范围每轮为 30,000 行、750,000 个数值。report.json 和终端判定直接显示本轮核对数、声明的全量规模和全量状态。请求数达到全量规模时还会检查每个选择号是否恰好出现一次。历史的 1,008 行扩容抽样只支持样本内结论。

CPU 预算取 --cpu-id 参数指定的实际逻辑处理器，省略时使用当前进程可用的全部逻辑 CPU。选择器核对实际产物的工作簿身份、有序计划和目标顺序。Python 与 Rust 源码须与所绑定计划的生成结果一致。Rust 编译收据再绑定可执行文件。需要 GPU 的比较使用 require-device 和设备名称。同一宿主的 CPU 路径也使用同一 CPU 预算。Rust 可选择单进程 CPU 与混合候选对比；其现有 CLI 无常驻 API，候选的常驻观测仍单列。实际 CUDA 执行必须与已绑定的设备目标位置，以及 driver 的成功发射、同步、回读和设备名称对应。自动回退的原因保留在逐块记录中。失败时判定指出后端、轮次、请求模式和原因，并给出原进程日志。子进程无收据时，执行路径和实际贡献标为未观测。

## 计时与证据边界

cold.jsonl 按基准、候选顺序交替各六轮。复验读取实际进程启动和退出窗口，要求下一轮在上一轮退出后启动。每轮新进程，墙钟从启动覆盖按序落盘与进程退出。落盘使用可读写文件，若宿主仍有文件缓存，进程退出未要求持久介质刷新。文件回读、摘要、独立参考核对和汇总在墙钟之外。每侧常驻请求组在各自进程内测量，复验要求 API 时间窗在进程窗口内按序、互不重叠。常驻 API 时间累计实际调用，首批、续五批中位数与范围及文件读、编码、写盘分别归档。Rust CLI 记录进程启动到退出的墙钟，无法单独观测导入及初始化，也没有最后写出时间点。导出与 rustc 编译单独保存。

report.json 的 output_readback_seconds 保留回读验证总耗时。output_read_and_digest_seconds 包含原始输出文件读取和分片摘要计算。independent_reference_check_seconds 单列重读输出、请求和独立参考并逐值核对的耗时。分片摘要命中时，后者为 null，independent_reference_checked 为 false。终端判定保留这些字段的计时口径。

输出目录含命令、stdout/stderr、逐轮 API 证据、主机进程和 RSS 采样、实际设备贡献、输出及各分片摘要。阶段时间有重叠，整批用单独测得的墙钟。生成的 CUDA 路径无 CUDA event，设备阶段记录主机从发射到同步的区间。VRAM 记录生成程序报告的已保留缓冲和工作区，另标驱动上下文及瞬时磁盘峰值缺项。本地 CPU 的内存结果按采样窗口报告，样本过短时保留缺项原因。合格指本地证据与契约通过。

按既有入口验证历史账本与同包完整输出比较。

~~~powershell
python -I -B -S tools/research/samples24/life10k/hybrid_replay.py validate tools/research/samples24/life10k/hybrid-results.json
python -B -m pytest -q tests/test_batch_probe.py tests/test_issue71_cpu_experiment.py tests/test_selector_hybrid.py tests/test_issue153_evidence.py tests/test_issue153_fixtures.py tests/test_issue153_measure.py tests/test_issue153_freeze.py
~~~

[原同包 benchmark 和 compare_runs](../../../.agents/skills/excel-model-performance/SKILL.md)依然验证同一生成包和完整结果。#151 的旧项目方混合路径后五轮整批中位数为 147.52 秒，内核计算及同步 15.51 秒的逐轮来源缺失，两项保持原来源。#71 逐期试验的完整证据峰值从 497.40 MiB 增至 576.79 MiB，超过原协议的内存上限。

## 24 式起始冻结

~~~powershell
python -B -m tools.research.issue153.reliability "$Evidence/probe"
~~~

工具读取[起始版本的 24 式观测](starting-probe.json)。该归档绑定 eac9a79 的 Git 源树及[原探针](../actuarial-series/reliability.py)。原日志中的 24 式分类和逐请求原值由该 Git 源树重新执行核对，16 个可生成目标的 Python 和 Rust 源码与已记录摘要一致。probe.json 逐目标保存源构造、M!A1 的三次输入、M!B1 的地址、起始生成源码摘要、原始 Python 结果和分类、手算参考级别。每份合成工作簿保存在 workbooks，记录相对路径和原始字节摘要。

默认从归档读结果。--probe-log 可附带与起始归档摘要一致的原日志。需要测量当前生成器时，单独执行 python -B tools/research/actuarial-series/reliability.py --probe 并保存当次日志。--rust-log 与 --native-root 另绑定真实二进制运行和同源的原生 Excel 收据。原生证据在论文发布时尚未获取，随本次复跑另列。历史 #142 只保留公开汇总与摘要，逐格结论仍标为未验证。

仓库中的历史文本按 Git 的 LF 换行内容计算 SHA-256。工作簿、运行收据、生成物和结果文件使用原始字节摘要。
