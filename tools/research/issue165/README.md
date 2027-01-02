# #165 同一 Rust 程序的 CPU 与 CUDA 研究

独立研究入口处理一个有界整数选择格，按绑定的格序返回全部指定有限数值。Step 5 从同一绑定生成原序全期 CPU、主机路由和 CUDA 内核。原有正式生成、路径选择和审批继续通过既有入口。实验输出及对账记录供 #161 和 #163 消费。[#161 选择接口](selection.md)提供只读建议、显式研究执行及版本化回执。研究依据见[第二篇 §6](../actuarial-series/02-graph-performance.md#6怎样识别同一-rust-程序的设备边界)及[第四篇 §§2、4、6](../actuarial-series/04-rust-cuda.md)。

`binding.json` 记录源格、有序运算、内联分支、槽位、表来源、目标位置和已证期间。给出 #155 证据时也绑定对象与情景映射。CUDA 每条线程保留同一请求的依赖顺序，主机动作无设备回读依赖。验证过的期间组一旦跨越主机和设备边界，整组及前置依赖回到主机。两期样例的 13 个目标生成 4 个主机步骤和 8 个设备步骤。只交付末期金额时，末端取分把该目标的七个步骤全部留在主机。见[原样例及手算](../actuarial-series/trace_formula.py)。

| 模式 | 何时可用 |
| --- | --- |
| `cpu full` | 完整原序参考。独立可执行文件只需系统运行库。 |
| `require-device full` | 当前目标含设备贡献，Linux 或 Windows CUDA Driver 与 NVRTC 可用。复用 #149 的 FP64 内核、原有分片和布局，编译用 `--fmad=false`。 |
| `cpu reuse` / `require-device reuse` | #156 有效复用。CPU 用已证组与不可变表坐标，CUDA 只在有效主机步骤复用。按已证位置、工作集和资源预算确定容量。 |
| `cpu bounded` / `cpu reuse-bounded` | #157 已证的数值零后缀。原输出形状、错误守卫和汇总仍执行。有效期间无法证明时保留对应组的全期计算。`bounded` 关闭跨请求缓存。 |
| `cpu reuse-segmented` / `require-device reuse-segmented` | 同时具备 #156 与 #177 证据时启用，CUDA 复用限已证宿主步骤。 |
| `auto` | 使用当前绑定可用的 CPU 变体，等待 #161 的设备选择资格。 |

以生成物 `plan.json` 的 `variants` 为实际清单。无相应证明时对应变体被拒绝。见下方 #178 组合回放中的设备布局和截断适用域。活跃的 Excel 错误会导致整批失败，选择器输出契约只表示有限数值。修改源表、坐标证据或目标次序后重新生成及编译。也可用同一常驻程序依次读取多个已绑定范围内的请求文件。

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

编译收据绑定二进制摘要、计划摘要、编译器、命令、字节数和构建时间。如需手工编译，使用 `rustc --edition=2021 -Awarnings -O "$ROOT/native/selector.rs" -o "$ROOT/selector"`。编译后 CPU 可在只保留可执行文件及请求文件的目录运行。CUDA 使用按需加载的 Linux 或 Windows Driver 和 NVRTC，NVRTC 编译器文件可由系统动态库搜索路径指向。

运行参数依次为模式、变体、新的运行目录、重复轮数、每批临时字节预算和一个或多个请求文件。请求文件前可加 `--memory-bytes BYTES` 指定宿主预算，也可加 `--cache-entries N` 指定复用容量。省略内存参数时，程序读取当前宿主和容器的字节快照。省略容量时，使用可新增空间和经验证的键推导容量。容量为零时逐请求计算。Linux 独立宿主接到显式上限时，先预检工作集并设置进程地址空间限制，再运行。Windows 显式上限通过 Job Object 约束提交量，并为当前进程单独设置工作集硬上限。已有的更紧进程限制继续生效。平台无法设置该限制时拒绝显式预算请求。驱动或 CUDA 上下文的映射需要更大的地址空间时，该轮会失败。自动模式继续按受控分配预测准入，容器余量按容器口径单列。预算不足时先缩小分片，一行的工作集仍放不下就拒绝。每份输入按行给出一个域内整数，允许重复和倒序。每轮依次消费所列文件。每批以受预算约束的连续分片处理请求。CPU 默认使用单条计算线程。调度还受进程亲和性和可观测的 CPU 限额约束。运行时保留完整目标行及原位置，写入 `RUN_DIR/N/complete/rows.jsonl`，相同目录的 `stats.json` 给出原始指标。`requests.bin` 是实际被该进程验证并用于计算的原序选择号，每个 8 字节，按无符号小端整数保存。运行预算包含该文件、完整结果和执行收据。运行失败会留下 `RUN_DIR/N/failure.json`，已写的临时结果留在 `unverified`。对账先对照 `requests.bin` 核验所给请求文件，允许十进制前导零或空白等价写法。随后用 #153 逐位置核对全部输出，记录 `executed_requests_sha256`、二进制双精度值摘要和文件摘要。强制设备无贡献或出现故障时整批终止。设备回填除同步和尺寸外也核查有效设备行的状态与有限值，重用的设备输出区先写入 NaN。

## 178 组合回放

以下入口只用于研究。沿用[第 2 篇 §5–6](../actuarial-series/02-graph-performance.md)和[第 4 篇 §4–5](../actuarial-series/04-rust-cuda.md)中已证独立请求、原序递推和分块执行的约束。[补遗](../actuarial-series/addendum-2026-12-31.zh-CN.md)说明为什么还需观测主机回填和编码、独立记录启动与常驻调用。自动选择、正式生成和审批仍走原路径。

在新目录生成[公开水库模型](../issue177/README.md)。也可以在原有 `build` 命令中同时提供 `--evidence` 和 `--period-segments`。以下示例在同一程序中逐位置复核 20,003 行，包含重复、逆序和短尾。Windows 使用 `selector.exe`，在运行进程的 PATH 中提供 NVRTC 和匹配的 builtins。Linux 使用动态库搜索路径。CPU 不加载 CUDA。

~~~sh
root=$(mktemp -d)/reservoir
python -B -m tools.research.issue177.fixtures "$root"
python -B -m tools.research.issue165.replay compile "$root/bundle" "$root/selector"
python -B -c 'import sys; from pathlib import Path
from tools.research.issue177.fixtures import requests, reference
from tools.research.issue153.protocol import write_rows
root = Path(sys.argv[1])
ids = requests()*800 + requests()[:3]
write_rows(root/"batch.txt", ids)
write_rows(root/"independent.jsonl", map(reference, ids))' "$root"
run_trial() {
  name=$1
  mode=$2
  variant=$3
  shift 3
  "$root/selector" "$mode" "$variant" "$root/$name" 1 134217728 "$@" "$root/batch.txt" &&
    python -B -m tools.research.issue165.replay verify "$root/bundle" "$root/$name/1" \
      "$root/batch.txt" "$root/contract.json" --independent "$root/independent.jsonl"
}
run_trial cpu-one cpu full --workers 1
run_trial cpu-many cpu reuse-segmented --workers 4 --pipeline --memory-bytes 1073741824
run_trial gpu-full require-device full
run_trial gpu-reuse require-device reuse
for layout in original sorted bounded sorted-bounded policy combined; do
  run_trial "$layout" require-device full --layout "$layout"
done
run_trial sequential require-device reuse-segmented --layout combined --workers 6
run_trial overlap require-device reuse-segmented --layout combined --workers 6 --pipeline
run_trial tight require-device reuse-segmented --layout combined --workers 6 --pipeline --in-flight 1
~~~

### 选择与证据

- 线程块默认 128 线程。仅在无布局、无显式调度的 `require-device full` 原序整片中，若原网格块数少于设备多处理器数且每个多处理器至少可分到一个完整线程束，按 `cuda.serial_full_tile_sm_widths` 依次尝试 64、32。所选宽度必须与线程束对齐，且总块数足以覆盖多处理器数。尾片、缩容和查询不到多处理器数时保持 128。回执的 `device_multiprocessors` 为实测数，未测时为 null。`adjusted_threads_per_block` 记录实际调整宽度，无调整时为 null。`adjusted_launches` 记录调整次数，其余发射使用默认宽度。
- `full` 与 `reuse` 不传布局时保留旧内核。清单 `variants` 和 `device_layouts.names` 由同一绑定生成。计划、程序、内核文件摘要与受支持模式在构建和回放时核对。组合需要对应的证明。只执行实际请求，坐标取自内部位置，重复业务键不会合并请求。
- `--layout` 仅用于强制设备。原序、按期间稳定排序、只截断、排序加截断、按对象、组合六种选择沿用 [#159](../issue159/README.md) 的形状和收益检查。排序窗口默认最多跨两个设备分片。无可证形状、各行形状相同或节省不足一个原始线程束的平均工作量时保持原序。按对象布局还要求增加束内相邻同对象数。每个窗口检查排列无重无漏，恢复全部原位后按请求顺序核查错误。
- `full` 或 `reuse` 的 `bounded`、`sorted-bounded`、`combined` 布局只应用已证且可在主机得到端点的 #159 组界限，按实际值记录 `omitted_group_periods`。组说明不足时可为零。`segment-full` 保留完整结构，`segmented` 和 `reuse-segmented` 用 #177 守卫和重建，分别记录 `omitted_segment_periods` 与 `skipped_formula_instructions`。此时布局仅决定顺序，避免重复统计截断。可用的宿主端点也可用于估算排序收益。
- `--workers N` 限制本宿主的计算与流水线程总数。实际数量受系统并行度、亲和性、工作量、内存和在途上限约束。未传并行选项时沿用单线程。CPU 默认只并行计算，`--pipeline` 允许工作线程编码、主线程按序写出。CUDA 流水至少需要四个名额，分别用于准备、设备提交、编码和写出，增加的名额可用于编码。设备上下文始终留在提交线程。单线程或紧约束可串行。`--block-rows N` 和 `--in-flight N` 分别限制每块请求数和同时存活的块。用 `--cancel-file PATH` 指定取消标记，创建该文件后程序在工作边界终止。临时预算包含请求、结果、时间线和成功回执。
- `--device-ordinal N` 选择驱动可见序号，省略时使用首个可见设备。`--device-bytes N` 限制受控显存，包含设备静态工作区和单套串行提交的上传、下载及常量缓冲。容量不足时仅改变工作区的列数，按该列数编译并通过驱动查询实际字节。最小一行分配仍放不下时拒绝。内核摘要绑定模板，特化由 `capacity` 和 `device_workspace_bytes` 记录。`reserved_peak_bytes` 是受控分配峰值，`device_sampled_peak_used_bytes` 是设备全局使用量采样，包含其他使用者。二者均不能代表该进程的全部驱动开销。
- `resource_budget` 为初始预检，`initial_budget` 与 `initial_config` 为初始化后准入及实际配置。各计算线程平分一份缓存额度，汇总实际使用和上限。每个有界窗口排空后重查 #176 的可用空间和限制。调整按时点记录 `adjustments`，包含前后配置、进程增长与外部压力的观测依据。可降低在途数、缩块或收紧自动缓存增长。已创建的线程和已驻留的缓存仍计入进程。正常尾块不算收紧。缺测标记 `observation_missing`，无法建立硬约束则拒绝相应方案。
- Windows 显式预算分别核对当前工作集 `current_rss_bytes`、进程终身峰值 `peak_rss_bytes` 和工作集硬上限 `working_set_limit_bytes`。保留已有更紧的硬上限，加入 Job 后重新核验。启动已超额时直接拒绝。初始化后、每次窗口排空复查及发布前，若工作集或历史峰超过用户预算与实际硬上限中较小的值、硬上限不再生效或读数不可用，该批不会发布。提交量与工作集分别计量，自动预算继续使用共享资源快照。
- Windows 已有的 Job 提交硬限若足以约束用户预算，直接沿用，每次准入与窗口复查都读取当前额度。若硬限消失或放宽至无法覆盖用户预算，复查失败即中止。用户预算更紧或外层只有 CPU 限额时，会按用户预算与外层剩余额度设置内层硬限。Windows 的空句柄查询只能读取直接所属的 Job。此时 `outer_job_at_start` 单列已知的外层起始限制，`outer_job_start_commit_ceiling` 用起始剩余额度与本进程已用量约束后续准入。内层的实时读数另列，无法再读取的外层限制列入 `unobserved`，状态为 `observation_missing`，按单线程和单在途块执行。
- 一个原生进程承担全部工作，`worker_threads_peak` 指本宿主调度线程，`threads` 是工作期系统线程数采样，可包含驱动线程。Windows 默认串行 CPU 路径不枚举全系统线程，`threads` 记为 null 并注明原因。显式调度和 CUDA 保留采样。Linux 的地址空间峰值、Windows 的私有提交与 Job 提交峰值、两端的进程工作集峰值分列，单位均为字节，进程系统峰值跨同一常驻会话累积。运行时不创建子进程，也不覆盖外部启动器。缺失读数为 null 并列明原因。
- 显式线程、分块、在途、布局或流水选项会写出 `timeline.jsonl`。以批次起点为零，每个块记录首个原位置、行数、工作线程与编码线程索引及各阶段纳秒区间。`device` 是主机组包后提交、同步、传输与恢复区间。`cuda_launches` 每项为发射前时点、同步完成时点和独立 CUDA 事件耗时。计算不同块的交集时，先把同一阶段覆盖区间取并集。对每个发射区间，用事件时长扣除该区间未被另一阶段覆盖的时长，负数按零处理，得到保守交集估计。不同阶段的重叠时间不能累加成墙钟。每个批次仍以 `api_ns` 及外部整进程墙钟分别记录。

回归命令为 `python -B -m pytest -q tests/test_selector_native_pipeline.py tests/test_resource_budget.py`。设置 `EXCEL_TO_ACT_TEST_NATIVE_CUDA=1` 启用两种非保险样例的真卡验证。运行器的 `complete` 只表示本机事务完成，符合 #153 参考和性能条件仍需独立复核。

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

## #180 的 CPU 数学库对照

这个实验只在显式的 CPU 选择器中替换一次幂或浮点余数运算。普通构建和已生成的文件仍走上文的入口。研究依据见[公式可靠性与补遗 §一](../actuarial-series/addendum-2026-12-31.zh-CN.md)、[整批对照 §§5.5–6](../actuarial-series/02-graph-performance.md)、[独立验证 §§1.2–2.1](../actuarial-series/03-agent-validation.md)及[主机契约 §§4.4–4.5](../actuarial-series/04-rust-cuda.md)。[交接记录](cpu-math.json)分开列出实测范围、排除项和已知差异。没有变更正式后端、设备选择、审批或排行榜。

### 复验公开输入

下面的 Bash 命令使用新的目录。Windows GNU 用 Git Bash，给可执行文件加上 .exe。已有研究包须由同一源表及相应证据重新生成实验包。编译后的数学库对照需要保留生成包、构建回执、链接映射和对应的本机库。Linux GNU 需要 objdump 和 ldd，Windows MSVC 需要 dumpbin。

~~~sh
root=$(mktemp -d)
export PYTHONPATH="$PWD/src:$PWD"
python -B -m tools.research.issue165.math_fixture "$root/public.xlsx"
replay() { python -B -m tools.research.issue165.replay "$@"; }
targets=()
for col in E F G H I J K L M N O P; do targets+=(--target 'Math!'"${col}1"); done
replay build "$root/public.xlsx" "$root/native" --selector 'Math!A1' \
  --lower 1 --upper 16 --cpu-math --id-columns 0 --period-segments "${targets[@]}"
printf '%s\n' 1 2 3 4 5 6 7 8 9 16 > "$root/valid.txt"
arms=(original framework)
if rustc -vV | grep -q '^host: .*windows-gnu$'; then arms+=(pow fmod both); fi
for arm in "${arms[@]}"; do
  flags=()
  if [ "$arm" != original ]; then flags+=(--trace-math); fi
  replay compile "$root/native" "$root/$arm.exe" --cpu-math "$arm" "${flags[@]}"
  replay run "$root/native" "$root/$arm.exe" cpu full "$root/$arm" 1 1048576 "$root/valid.txt"
done
python -B -m pytest -q tests/test_selector_cpu_math.py tests/test_selector_probe24.py
~~~

构建数学对照包时，按输出契约用 `--id-columns` 声明开头需要精确比较的标识列数。可选 0、1 或 2，不能超过目标总数。上例只有数值指标，显式声明 0。声明写入计划，对账时必须一致。已有坐标证据指明的标识和位置列始终受保护。缺少坐标证据且未声明列数时，生成器保留前两列中所有可能影响标识的运算。

original 直接调用原运算。framework 加入同一调用边界，运算仍为 powf 和浮点余数。pow、fmod 和 both 分别在原生 Windows GNU 调用系统 UCRT 的指定符号。追踪构建在每批记录两种运算的实际调用次数，幂的非常规值及范围边缘单列保留次数。原版不计数。计时时重新编译并省略 --trace-math。此时次数为 null，诊断次数不能代替计时。普通程序继续支持 auto、CUDA 和混合运行。数学库对照的构建输出和 `plan.json` 的 `variants` 只列出 cpu，设备布局不开放。

Linux 上用 `pair` 比较同一数学库程序中的两种 CPU 变体时，在上文配对命令指定 `--candidate-mode cpu`。例如已生成分段包可用 `--baseline-variant full --candidate-variant segmented`。每个进程启动前复验该程序的构建凭据，各批次均用同一程序对账。对比不同的数学库实现在各自的构建和运行目录中进行。

编译回执记录目标、编译器、参数、生成包、原生程序和库身份。GNU 目标同时保留链接映射和解析到的静态归档成员、摘要或动态符号及版本。Windows 还在进程内用函数地址确认 UCRT 模块归属。replay run 在启动前重新核实绑定。使用 Python 驱动计时时，先调用 replay.math_environment(bundle, binary)，将返回的环境交给同一二进制程序。启动前的核实与进程执行分别计量。对账时在上文 verify 命令中加 --binary，使用同一原序请求和独立参考，必要时另加 --excel。漏传 --binary、路径误写或构建凭据无法核验时，可修正后直接重试，已对账的结果和回执保持原样。对账已成功且运行记录摘要未变时，误选另一份程序也可更正后重试。首次对账发现构建凭据与运行记录不符，或复验发现运行记录已变，仍隔离该次结果。回执失效、依赖缺失、预算不足、无可替换的指定运算或目标不可用均拒绝，不能作零命中加速。

### 适用域与反例

共享的绑定和计算次序不变。生成时沿原序传播选择格依赖及数值幅度上界，再逆序检查使用位置。决定 IF、比较、INDEX、MIN/MAX、ROUND、其他幂与余数、受检除法或标识的值保留原运算。无法界定后续算术、累计或乘积有限性时也保留。plan.json 的 cpu_math.sites 给出槽位、运算及保留原因，结合 binding.json 可追溯至源格。固定幂 2^3 在绑定中已经折叠。未选择的 IF 分支、复用命中的表达式和被证明可跳过的期间不计调用。两条幂入口共用既有零幂、输入和结果检查。固定非零和动态除数继续由同一 MOD 模板处理零除、零值和除数符号。ROUND 单条和批量均沿用原舍入。POWER()、EXP()、LN() 在此选择器入口仍明确拒绝。

令公开表 Math!A1 为 1，K1 计算 132 的九次方根。原生 Windows GNU 得 1.7203599582017453，桌面 Excel 与直接 UCRT 得 1.720359958201745。L1 放大这一个浮点末位后，原版 M1、N1、O1 为 11、42、1，Excel 为 12、41、0。候选保留 K1 的旧路径，未引入新的决策变化。这组输入仍不具备 Excel 等价资格。选择号 8 的最小正次正规数在 Excel 返回零，二进制层另核。选择号 10 至 15 分别触发负底数分数幂、零的零次或负次幂、溢出、零除及同一行两个错误。逐个核验首错请求、地址及代码。原 24 式和历史结果保持不变，普通 pytest 从原夹具重新生成并实际运行每个可用目标。硬件与桌面 Excel 的复验另列。

### 冻结 B 的全量对照与交接

**#179 继续使用 #178 的原 CPU 对照。** 本轮没有达到整批至少提速 10% 门槛的新数学实现。#161 不改变默认选择。以下是工程回归，尚未进行 #179 的独立确认，也未改变审批或发布状态。

表中为每组第 2 至 6 轮的原生进程墙钟中位数，单位为秒。仅在同一平台、同一规模内比较。原基线取 #178 的原程序，当前默认采用本次的普通构建，`original` 和 `framework` 都用原数学库。破折号表示该组未在冻结 B 上测量。

| 平台 | 请求数 | 原基线 | 当前默认 | `original` | `framework` | `pow` |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Windows GNU | 30,000 | 0.5996 | 0.6103 | 0.6059 | 0.5949 | 0.7062 |
| Windows GNU | 10,000,000 | 162.441 | 165.922 | 162.839 | 166.966 | 193.819 |
| WSL2 Linux GNU | 30,000 | 0.1759 | 0.1790 | 0.1760 | — | — |
| WSL2 Linux GNU | 10,000,000 | 40.271 | 39.679 | 39.877 | — | — |

Windows 上把每轮 `pow` 的耗时除以同轮原基线耗时，后五轮比值中位数分别为 1.1630 和 1.1932。两档的 `pow` 耗时范围均高于原基线，首轮耗时和采样驻留内存峰值也都增加了 10% 以上。当前默认与原基线的后五轮范围在四组中均有重叠。同轮比值中位数按表格顺序为 1.0143、1.0034、1.0136、0.9757。

两档 B 的每份实验计划都有 479 个可替换的正指数幂位置。另行追踪的 Windows 3 万行批次实际使用了 9,853,719 次 UCRT `pow` 结果，幂边缘回退和 `fmod` 调用均为零。全部 241 个 MOD 位置保留原实现。`fmod` 和 `both` 已在公开夹具运行，尚无冻结 B 上的单独收益证据。WSL2 使用容器中的 Linux GNU 工具链。独立原生 Linux 主机和 Windows MSVC 尚未验证。

#### 分开核对两类差异

- **独立参考。** 沿用 [#153 的冻结请求与参考](../issue153/README.md)。第一轮按原序逐行检查 27 列。两档每组分别核对 6 万和 2,000 万个标识、75 万和 2.5 亿个金额。标识全部精确，金额全部有限，零的符号一致，最大绝对误差为 1.2041141417284962 × 10⁻⁹，满足 10⁻⁶ 的金额上限。后五轮逐轮匹配各自已通过首轮的输出摘要。各实现与独立参考不完全相等的金额数、首差与最大误差详见 [JSON 交接记录](cpu-math.json) 的 `frozen_comparison`。桌面 Excel 复算另见上文公开样本。
- **同平台原基线。** Windows 千万行 `pow` 有 127,795 个金额与原基线不完全相等。首差位于第 1,100,096 行、第 5 列，列号包含两个标识。最大绝对差为 1.2041141417284962 × 10⁻⁹。标识和零的符号均未变化。其余各组与各自原基线的输出逐字节相同。

#### 重放条件

对持有冻结材料的复验者，使用原计划和坐标证据，分别生成普通包和加 `--cpu-math` 的实验包。用上文的 `compile` 命令为每个实验实现单独构建，计时省略 `--trace-math`。固定相同的四个逻辑 CPU、同一本地磁盘和请求原序。按实现交替运行六轮，每组每轮用一个新进程，原序全期计算，四个工作者有序写出，块大小和在途上限沿用默认值。实测进程硬限均为 4 GiB。

下例重放单个实验批次。先指定实验包 `BUNDLE`、对应程序 `BINARY`、新输出目录 `OUT` 和请求文件 `REQUESTS`。临时字节预算 `TEMP_BYTES` 在 1 万 × 3 时取 104857600，在 10 万 × 100 时取 6442450944。

~~~sh
replay run "$BUNDLE" "$BINARY" cpu full "$OUT" 1 "$TEMP_BYTES" \
  --workers 4 --pipeline --memory-bytes 4294967296 "$REQUESTS"
~~~

整批墙钟从原生进程启动计至有序结果发布并退出。构建、复制到本机运行目录、安装核验、启动前凭据检查与独立回读分别计量。JSON 同列首轮、后五轮中位数和范围，另列含凭据检查的墙钟、各阶段中位数、采样开销和内存峰值。计算与 JSON 编码可跨工作者重叠，不能把阶段时长相加当作墙钟。

扩展回归中，Windows 的 9.5 MiB 旧限额用例曾触发拒绝，原基线同样复现，当前版本单独复跑通过。WSL2 挂载盘上的旧 Python 顺序写出在原基线和当前版本都超过 30 秒。WSL2 的 Git 与 MCP 用例在补齐依赖和恢复真实文件描述符后通过。
