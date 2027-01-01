# lifelib cluster 多后端基准

[#94](https://github.com/ferryhe/excel_to_act/issues/94) 使用 lifelib cluster 的原始模型和合成模型点。每批处理 10,000 份保单、三个情景及 750,000 个数值。实测见 [report.md](report.md) 和 [measurements.json](measurements.json)。

## 固定数据与业务口径

按照固定提交的 `policy_id` 和原顺序读取输入。模型保留承保年龄、性别、保险期间、件数、保额和已有持续月龄。所选模型的费率不按性别分组。自原样本的年龄及期限匹配毛保费率并将每单月保费舍入到分。死亡率按到达年龄和保险年度匹配。持续月龄整除 12 得到从 0 开始的持续年度。前五个保险年度对应表头 0 至 4，从第六个保险年度起（持续满 60 个月）使用表头 5。退保年率从 20% 起按保险年度每年减 2 个百分点，下限为 2%。先对年率施加情景倍数，再换算为月度概率。每月先移除到期保单，再计算新单和减员。死亡减员在当月退保之前。首保险年佣金等于实收保费，新单每件有 300 取得费用，维持费用初值为每件每月 5 并按 1% 年通胀增长。每月初金额使用 3% 平坦年有效利率折现。月净现金流按投影年求和，现值科目按此顺序输出 `pv_premiums`、`pv_claims`、`pv_expenses`、`pv_commissions`、`pv_net_cf`。参见 [固定版本的库说明](https://github.com/lifelib-dev/lifelib/blob/7d6bedb9303d727bc4deb33d6c131ed768a46474/doc/source/libraries/cluster/index.rst) 和 [投影模型](https://github.com/lifelib-dev/lifelib/tree/7d6bedb9303d727bc4deb33d6c131ed768a46474/lifelib/libraries/cluster/BasicTerm_ME_for_Cluster)。

静态结果是基准、50% 退保压力和 15% 死亡压力各两张表。`cashflows_seriatim_10K*.xlsx` 的列为 `policy_id` 及整数 0–19。`pv_seriatim_10K*.xlsx` 的列为 `policy_id` 及上述五个现值字段。六张表逐张检查表名、列名、ID 和数值。独立上游进程直接调用固定版本 `net_cf_annual()` 和 `result_pv()`，对账使用完全相同的情景、字段和顺序。改值探针把退保和死亡压力改为 35% 和 8%，保留基准情景，再恢复全部原压力。

## 当前扩展与历史实验

当前源码使用 PyO3 0.30.1，分别在 CPython 3.13 和 3.14 上构建。按[原生扩展检查](../../../docs/release.md#native-extension-checks)验证。以下命令记录原始实验环境，复现实测报告请按原始记录核对源码指纹和依赖版本。

## 复跑

以下 Windows 示例从本项目根目录执行。`$bench` 必须位于本项目 Git 工作树之外。使用 CPython 3.11.9、Windows x64、NVIDIA CUDA 设备和驱动、`nvidia-smi`、Rust/Cargo 1.85.1。Windows GNU Rust 需在当次命令行的 `PATH` 上包含工具链和 `dlltool`。pandas 1.5.3 保留原上游模型使用的 `set_axis(inplace=False)` 参数。NumPy 1.26.4 与 pandas 1.5.3 一起锁定。

~~~powershell
$bench = 'C:/bench/issue94'
$pin = '7d6bedb9303d727bc4deb33d6c131ed768a46474'
New-Item -ItemType Directory -Force $bench
git -c core.longpaths=true init "$bench/lifelib"
git -C "$bench/lifelib" remote add origin https://github.com/lifelib-dev/lifelib.git
git -C "$bench/lifelib" fetch --depth=1 --filter=blob:none origin $pin
git -C "$bench/lifelib" sparse-checkout set lifelib/libraries/cluster
git -c core.longpaths=true -C "$bench/lifelib" checkout --detach FETCH_HEAD
py -3.11 -m venv "$bench/runtime"
$python = "$bench/runtime/Scripts/python.exe"
& $python -m pip install -r tools/research/issue94/requirements.txt
& $python -m pip install --no-deps --index-url https://download.pytorch.org/whl/cu130 'torch==2.14.1+cu130'
& $python -m pip check
& $python -m tools.research.issue92.catalog --catalog "$bench/catalog" import "$bench/reviewed-assets.json"
& $python -m tools.research.issue92.catalog --catalog "$bench/catalog" verify
& $python -B -m tools.research.issue94.benchmark build "$bench/release"
& $python -B -m tools.research.issue94.benchmark run --catalog "$bench/catalog" --upstream "$bench/lifelib" --build "$bench/release" --out "$bench/raw" --cores 0 1
& $python -B -m tools.research.issue94.report --catalog "$bench/catalog" --upstream "$bench/lifelib" --run "$bench/raw" --out "$bench/public"
~~~

在导入前，按 [#92 目录规则](../issue92/README.md) 维护外部的 `reviewed-assets.json`。每条记录的 `source` 使用固定提交的 `https://github.com/lifelib-dev/lifelib/blob/<revision>/lifelib/libraries/cluster/<relative-path>`，`file` 指向外部 checkout 的确切文件，`revision`、`sha256` 和审核绑定必须吻合。`assets.ASSETS` 列出全部 16 个资产及其类型，含九个 `workbook`、四个 `reference_code` 和三个 `external_data`。审核范围为 `lifelib-cluster-benchmark-v1`。运行要求每个资产均获 `local` 批准，公开报告要求同一批资产均获 `aggregates` 批准。按固定提交的 Git blob 和 SHA-256 复核后才复制原模型到私有运行目录并载入。请为构建及每次运行指定新目录，按实际主机选择两个可用逻辑 CPU。

## 计时与证据

Python 单核用 NumPy 按月递推。双核用两个固定进程按 4,096 份分块，并验证实际 PID、进程分工和输出重组。PyO3 release 在调用方进程内释放 GIL，运行原生计算并返回连续结果缓冲区。单核在当前线程计算，双核由两个 Rust 线程分块。CUDA 主机端组装输入和月度假设，GPU 完成 FP64 存续和现金流，结果通过 D2H 返回 CPU。每次验证两类工作进程或原生线程的实际数量，并检查 CUDA 设备、传输和分配器读数。

同一主机顺序运行 24 个进程，各路径三个冷启动和一个保留进程。保留进程做首批、五次完整重算、改值和恢复。独立上游对照先在单独进程执行。冷计时包含进程启动、依赖载入、输入表或模型载入及该批完整调用。暖计时包含本批输入组装、边界交互、投影和结果回收，沿用只读的原始输入表和已加载引擎。缓存 API 探针、构建、静态表读取和输出证据写入单独记录。CUDA 记录真实设备事件、主机等待和两项设备分配器峰值。主机端持续在同一采样时段读取启动器、投影进程及其实际子进程 RSS，保留每次样本的 PID、时间窗和总量。采样峰值可能遗漏瞬间变化，共享页可能重复计入。

`raw` 保留进程日志、每批 NPZ、完整轴和对账、实际进程树内存、设备内存、计时和验证结果。缺设备、超时、投影异常、未观测到真实执行主体或任一对账失败时，运行报错，公开生成器拒绝该矩阵。公开目录只由报告生成功能写入获准的聚合统计。许可证和来源见 [NOTICE](NOTICE)。
