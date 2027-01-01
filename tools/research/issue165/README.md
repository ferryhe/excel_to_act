# #165 同一 Rust 程序的 CPU 与 CUDA 研究

独立研究入口处理一个有界整数选择格，按绑定的格序返回全部指定有限数值。Step 5 从同一绑定生成原序全期 CPU、主机路由和 CUDA 内核。原有正式生成、路径选择和审批继续通过既有入口。实验输出及对账记录供 #161 和 #163 消费。研究依据见[第二篇 §6](../actuarial-series/02-graph-performance.md#6怎样识别同一-rust-程序的设备边界)及[第四篇 §§2、4、6](../actuarial-series/04-rust-cuda.md)。

`binding.json` 记录源格、有序运算、内联分支、槽位、表来源、目标位置和已证期间。给出 #155 证据时也绑定对象与情景映射。CUDA 每条线程保留同一请求的依赖顺序，主机动作无设备回读依赖。验证过的期间组一旦跨越主机和设备边界，整组及前置依赖回到主机。两期样例的 13 个目标生成 4 个主机步骤和 8 个设备步骤。只交付末期金额时，末端取分把该目标的七个步骤全部留在主机。见[原样例及手算](../actuarial-series/trace_formula.py)。

| 模式 | 何时可用 |
| --- | --- |
| `cpu full` | 完整原序参考。独立可执行文件只需系统运行库。 |
| `require-device full` | 当前目标含设备贡献，Linux CUDA Driver 与 NVRTC 可用。复用 #149 的 FP64 内核、原有分片和布局，编译用 `--fmad=false`。 |
| `cpu reuse` / `require-device reuse` | #156 有效复用。CPU 用已证组与不可变表坐标，CUDA 只在有效主机步骤复用。按已证位置、工作集和资源预算确定容量。 |
| `cpu bounded` / `cpu reuse-bounded` | #157 已证的数值零后缀。原输出形状、错误守卫和汇总仍执行。有效期间无法证明时保留对应组的全期计算。`bounded` 关闭跨请求缓存。 |
| `auto` | 使用当前绑定可用的 CPU 变体，等待 #161 的设备选择资格。 |

以生成物 `plan.json` 的 `variants` 为实际清单。无相应证明时对应变体被拒绝。当前排除 #159 的设备布局及 CUDA 截断。活跃的 Excel 错误会导致整批失败，选择器输出契约只表示有限数值。修改源表、坐标证据或目标次序后重新生成及编译。也可用同一常驻程序依次读取多个已绑定范围内的请求文件。

## 编译和公开算例

在仓库根目录运行以下命令。生成用项目的 Python 环境，编译用 Rust 1.85 或更新版本。示例使用 #153 的非寿险还款夹具和独立参考。输出目录须为新目录。

~~~sh
export PYTHONPATH="$PWD/src:$PWD"
ROOT=$(mktemp -d)
python -B -m tools.research.issue153.fixtures "$ROOT/fixtures"
python -B -m tools.research.issue165.replay build "$ROOT/fixtures/C/source.xlsx" "$ROOT/native" \
  --selector 'Loan!A1' --lower 1 --upper 5 \
  --target 'Loan!A6' --target 'Loan!B6' --target 'Loan!C6' \
  --target 'Loan!D6' --target 'Loan!E6' --target 'Loan!F6'
python -B -m tools.research.issue165.replay compile "$ROOT/native" "$ROOT/selector"
python -c 'import json,sys; print(json.dumps(json.load(open(sys.argv[1]))["C"]["contract"]))' \
  "$ROOT/fixtures/manifest.json" > "$ROOT/contract.json"
"$ROOT/selector" cpu full "$ROOT/cpu" 1 1048576 "$ROOT/fixtures/C/requests.jsonl"
python -B -m tools.research.issue165.replay verify "$ROOT/native" "$ROOT/cpu/1" \
  "$ROOT/fixtures/C/requests.jsonl" "$ROOT/contract.json" \
  --independent "$ROOT/fixtures/C/reference.jsonl"
~~~

编译收据绑定二进制摘要、计划摘要、编译器、命令、字节数和构建时间。如需手工编译，使用 `rustc --edition=2021 -Awarnings -O "$ROOT/native/selector.rs" -o "$ROOT/selector"`。编译后 CPU 可在只保留可执行文件及请求文件的目录运行。CUDA 使用按需加载的 Linux Driver 和 NVRTC，NVRTC 编译器文件可由系统动态库搜索路径指向。

运行参数依次为模式、变体、新的运行目录、重复轮数、每批临时字节预算和一个或多个请求文件。请求文件前可加 `--memory-bytes BYTES` 指定宿主预算，也可加 `--cache-entries N` 指定复用容量。省略内存参数时，程序读取当前宿主和容器的字节快照。省略容量时，使用可新增空间和经验证的键推导容量。容量为零时逐请求计算。Linux 独立宿主接到显式上限时，先预检工作集并设置进程地址空间限制，再运行。已有的更紧进程限制继续生效。平台无法设置该限制时拒绝显式预算请求。驱动或 CUDA 上下文的映射需要更大的地址空间时，该轮会失败。自动模式继续按受控分配预测准入，容器余量按容器口径单列。预算不足时先缩小分片，一行的工作集仍放不下就拒绝。每份输入按行给出一个域内整数，允许重复和倒序。每轮依次消费所列文件。每批以受预算约束的连续分片处理请求。CPU 使用单条计算线程。进程线程数如实记录，逻辑 CPU 预算由测量端的进程亲和性约束。运行时保留完整目标行及原位置，写入 `RUN_DIR/N/complete/rows.jsonl`，相同目录的 `stats.json` 给出原始指标。`requests.bin` 是实际被该进程验证并用于计算的原序选择号，每个 8 字节，按无符号小端整数保存。运行预算包含该文件、完整结果和执行收据。运行失败会留下 `RUN_DIR/N/failure.json`，已写的临时结果留在 `unverified`。对账先对照 `requests.bin` 核验所给请求文件，允许十进制前导零或空白等价写法。随后用 #153 逐位置核对全部输出，记录 `executed_requests_sha256`、二进制双精度值摘要和文件摘要。强制设备无贡献或出现故障时整批终止。设备回填除同步和尺寸外也核查有效设备行的状态与有限值，重用的设备输出区先写入 NaN。

## 配对实验

`pair` 默认为两臂各六个新进程和各六批常驻调用。新进程按 AB、BA 交替。首轮单列，之后各批给出中位数和范围。下例固定一个逻辑 CPU，取当前亲和性的最小编号替换 `CPU_ID`。万单三情景及其他规模按相同规则用独立路径和已冻结的参考再跑。绑定的分片、工作簿、参考和运行产物放在工作树之外。

~~~sh
python -B -m tools.research.issue165.replay pair "$ROOT/native" "$ROOT/selector" "$ROOT/pair" \
  "$ROOT/fixtures/C/requests.jsonl" "$ROOT/contract.json" \
  --independent "$ROOT/fixtures/C/reference.jsonl" --cpu-id "$CPU_ID" \
  --memory-bytes 1073741824 --temp-bytes 1048576
~~~

对账和配对须至少提供一份逐位置参考。有原生 Excel 捕获时追加 `--excel`，分别逐项核对两份参考。非有限标识的首差用可写入严格 JSON 的文字保留。对账容差须为非负有限数。计划绑定了 #153 的 B 选择格与完整目标集合时，验收要求 #153 规定的目标及列顺序、两标识及 25 项金额，绝对容差上限为 1e-6。契约按生成顺序声明 `targets`、`columns` 和起始标识列数 `id_columns`。仅有金额的目标子集用 0，仍逐位置核对。有 #155 坐标证据时，已绑定的标识按实际输出顺序取值。位置列使用获证的 P/S 映射，实体键列在相应的获证静态表中取键，键可随不同位置重复。比较优化变体时显式传入 `--candidate-mode cpu --candidate-variant reuse` 等清单中的组合。可用 `--rounds 3 --resident-sessions 3 --resident-rounds 11` 初筛。每臂测三个新进程和三个独立常驻进程，每个常驻进程记录一个首批及十个同序暖批。每个轴或分片边界使用独立的运行目录。正式试点与 #161 的独立确认分别留档。

首次对账回执写入 `RUN_DIR/N/reconciliation.json`。对同一执行、归一化请求、输出、契约和参考集合重试时返回原回执。后到的一组参考核对结果写入 `reconciliations/` 下的独立文件，这些外部回执在运行计量之外保存。发生数值或契约差异时，将该轮移入 `quarantine`，记录首差。若已保存成功回执，失败另存 `reconciliation_failure.json`，原成功记录和补充记录均保留。

新进程墙钟覆盖编译物启动、输出、收据发布、退出。墙钟止于阻塞式进程回收，超时保护独立发出终止信号并记录失败和退出状态。常驻 `api_ns` 自批次预检计至结果文件刷完，收据发布和独立回读单列。输出契约和摘要算法与 #160 相同，Rust 编码、写出与外部回读摘要按不同边界记录。与 Python+CUDA 配对时应用同一内核摘要及列序，单列写出器和 NaN 填充成本。设备事件用 `cuda_event_ns`，主机发射至同步用 `kernel_sync_ns`。收据的 `resource_budget` 与 `cache_resource_budget` 分别记录宿主工作集和缓存的预算。进程 `VmHWM` 是累计常驻内存峰值，与进程地址空间分别计量。用 `pair --memory-bytes` 可继续指定常驻峰值的验收线。省略该值时，每轮须有当前版本且已准入的原生自动预算回执。报告保留逐位置对账通过的配对时间、所报地址空间峰值及其与自动额度的差值，硬预算验收字段留空。GPU 保留字节只涵盖受控分配和工作区。驱动及上下文显存峰值需要外部观测。保留设备启用、发射、同步、传输、回填、写盘、暂存、失败与复核记录。配对在每个进程退出后复核冻结文件，并在每批对账中核对实际请求和读取的参考字节摘要，包括后续常驻批次。文件改变或读不到时，保留已启动的轮次、实际退出记录、可用的原生计量和失败原因，隔离已写完的输出。两条路径均成功对账且通过适用的资源条件后才汇总时间。参见[#153 对账协议](../issue153/README.md)与[#157 期限证明和适用域](../issue157/README.md)。

期间工作量只计已证调度组。`period_group_members_per_row` 是每行的已证全期组成员数，缺证明时为 null。`processed_group_periods` 和 `omitted_group_periods` 分别是保留与省略的成员，保留的全期范围中可包含缓存命中。复用命中另见 `formula_reuses_fixed_p_s_ps`，组期间计数无法换算成设备指令或逐式实际求值次数。
