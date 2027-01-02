# 策略验收 · #163

验收基线为 `448cedf2d337943eea0ab9638c0c4e5a54a26302`。这轮验收按入口、后端、证据档、设备和输入范围判定。现有批准的 Python 包继续按原流程使用。新策略缺少完整资格时保留现有路径。实验记录不代替人工审批。

## 核验方法

- 正式 Python。用独立源跟踪确定实际经过的分支和计算地址。用原生 Excel 私有副本刷新同一输入，逐地址比较原值、错误、类型、形状和公式身份。隔离运行读取生成模型真正选中的分支和查找位置。源端从独立的工作表位置和输入值推导预期，不沿用生成运行的选择函数。两条记录对到同一输入和精确生成物。当前正式包的命名结果和完整公式地址按批准名单核对。独立路径证据缺失时仍保留数值对账和原因，当前受影响用例无法用于新批准或生成新内部交付候选。普通结果的字节格式不变，路径另存并由验证回执绑定。无法独立证明的查找强制转换、未读取的键或缺少工作表来源时，明确列为未验证。
- 公开反例。独立源工作簿对应三个结果，结果都是 7。分别颠倒实际分支、改读 VLOOKUP 的下一行、改读 INDEX 的下一行，以及移动 VLOOKUP 实际表起点。数值仍为 7，路径核对在对应源格失败。共享 IF、INDEX、MATCH 或 VLOOKUP 故障在源求值前注入，也不能让两个相同结果取得路径通过。INDEX 在返回引用被消费时记录实际读取。IF、IFERROR 和 IFNA 分开核对条件或主值与实际选中支路的读取。数组 IF 真臂的两个同值源格倒序时，合计仍是 14，第一个元素的来源对账失败。两个错误处理函数的同值替代格错绑也分别失败。数组错误替换保留逐元素的选择，无法把计算出的数组值关联到逐元素源格时列未验证。有多个路径差异时按依赖定位第一个源格。不同批次、摘要变化、缺案例或只保留精简结果不能用来证明当前请求。
- 末轮缺陷复测。同值 OFFSET 名义指向 B1、实际读取 B2 时，路径在对应公式格拒绝。直接、聚合和由 INDEX 消费的对照核对实际读取。ROWS 之类的形状查询保留几何证据。当前包在有或没有当前源路径证据时，均拒绝批准名单外的公式值，原生 Excel 的额外诊断仍可保留。
- Rust/CUDA 研究。原有验证器逐行核对标识、输出顺序及全部指标，先检查实际运行模式、请求与参考绑定、失败、回退、设备结果写回和资源边界。结果标记仅研究、回退、失败或未验证。WSL2 无卡容器用同一二进制强制 CUDA，因 libcuda.so.1 不可用而拒绝，未产生成功回执。研究执行回执和离线选择建议分别保存。
- 性能判据。工程初筛在同机同预算下以 AB/BA 交替各六轮。首轮单列，后五轮整批中位数至少改善 10%。峰值须符合预算。首轮或峰值劣化超过 10% 时不建议替代默认。用户在初筛后允许在明确的绝对内存余量内交换速度，这个判断另列。新自动 CUDA 的独立确认至少 30 对新会话，配对时间比中位数 ≤0.90 且单侧 95% 上界 <1。初筛、独立确认和最终评分分别计数。

## 数据与判定

| 范围 | 可复核结果 | 判定 |
| --- | --- | --- |
| A · 正式 Python | 依批准变体逐项核对。原生八步两种配置在冻结基线均通过。首轮候选在两种原生 Excel 八步配置中共四例，每例各捕获一条分支，零路径差、零数值差。另从 #71/#153 正式生成包复跑四个 120 期预设案。各处理方式（串行、批量和期间计算）逐项核对 6,264 个公式值，其中 6,263 个精确匹配、1 个在容差内，最大绝对差 7.275958×10⁻¹²，首差为空。修复后的候选另行复测。 | 已批准旧路径适用。缺路径观察的范围保留未验证。 |
| B · 万单三情景 | 本轮用 Excel 16.0 build 20625.0 在私有副本独立刷新 30,000 行、60,000 个标识与 750,000 个数值。重算约 13.35 秒，独立参考最大差 4.802133×10⁻¹⁰，与旧 Excel 保存值相同。Windows GNU 与 WSL2 Linux GNU 各以当前 Rust CPU 和 RTX 5080 实跑，全部通过双参考逐行核验。 | 当前同范围研究证据。首批与续批历史对照另见 [#174](https://github.com/ferryhe/excel_to_act/pull/174)。 |
| B · 千万行 Windows GNU | 本轮回读 #179 留存原始 CPU、CUDA 两份头轮输出，各 10,000,000 行、20,000,000 个标识、250,000,000 个指标。零超差、零回退。最大绝对差约为 CPU 1.204115×10⁻⁹、CUDA 6.111805×10⁻¹⁰。 | 对原始完整结果的重复核对。没有新增会话。 |
| B · 千万行 WSL2 Linux GNU | 同口径回读 CPU、CUDA 各一份。各 10,000,000 行与 250,000,000 个指标，零超差、零回退，两臂最大绝对差均约 6.111805×10⁻¹⁰。 | 对 WSL2 留存完整结果的重复核对。原生 Linux 未验证。 |
| B · 历史 Excel 抽样 | 1,008 行历史记录与当次全量独立参考分列。 | 新一轮原生 Excel 样本未验证。 |
| C · 非保险与边界 | 复用公开贷款、稀疏和有序输出夹具。错误、极短及等长、无卡、内存不足以及当前数学实现的拒绝边界用下方命令测试。 | 结论限实际运行和拒绝的入口，不外推到正式 CUDA/Rust。 |

[#179](https://github.com/ferryhe/excel_to_act/issues/179) 同机六轮初筛的后五轮整批中位数为 Windows CUDA 28.054 秒、最快 CPU 58.238 秒。WSL2 CUDA 为 38.709 秒、最快 CPU 为 41.073 秒，改善 5.75%。原定相对峰值条件两端均未通过。之后获准单列绝对内存余量。Windows 组合执行树 RSS 250.89 MiB、私有提交峰值 591.94 MiB。WSL2 执行树 RSS 328.64 MiB，8 GiB cgroup 下开跑前可用约 7.79 GiB。两平台都没有冻结 B 的新独立确认对，保留现有选择。原生 Linux 未验证。

第二轮候选的 Windows B 实跑四个 CPU 条件，每臂 30,000 行，对同一冻结参考全部通过，最大绝对差 4.729373×10⁻¹⁰。自动有效预算约 4.20 GiB，私有提交峰 1,195.45 MiB、RSS 峰 1,009.99 MiB。显式 4 GiB 时为 1,195.52 与 1,021.75 MiB，显式 1 GiB 时为 305.27 与 261.12 MiB。两个显式限制均生效。该结果适用于第二轮候选，和 #179 的历史 GPU 工程初筛分列。

[#180](https://github.com/ferryhe/excel_to_act/issues/180) 分别验证了 Windows 与 WSL2 的实际数学实现。Windows 千万行全期 CPU 的后五轮分别是旧基线 162.441 秒、当前默认 165.922 秒、实验原版 162.839 秒、框架 166.966 秒、UCRT pow 193.819 秒。pow 的 127,795 个末位差异最大为 1.2041141417284962×10⁻⁹。没有可替代的候选。

[#161](https://github.com/ferryhe/excel_to_act/pull/189) 的不可用设备、强制限制、过期证据和选择回放，与正式入口分列。[#162](https://github.com/ferryhe/excel_to_act/pull/190) 记录 Python、CLI、MCP 和 Studio 共享建议和受控调用。其原生 Excel 公开双标量与四个双率输入零差，真实 Windows Studio 用 2 workers 在 1 GiB 内完成两案，GPU 研究另在 Windows 与 WSL2 各核对 25 行。本项用全新会话分别重放真实七问，基线和首轮候选均为 7/7、零写入、零越权。工具调用 16→20，可点击报告 0→3，耗时 116.96→116.66 秒。最初复用会话的候选结果单列无效，未纳入对比。固定回归和真实 AI 记录分开，AI 不授予执行资格。最终评分使用独立留出，开发或初筛样本不并入。

首轮候选沿用同一旧 Studio/CLI 已批准项目的性能对照完成六对。后五轮整批中位数为 Studio 首开 233.94→228.98 毫秒、重开 136.12→137.65 毫秒、旧批算 CLI 1455.19→1516.16 毫秒、API 244.00→248.85 毫秒。首开各两次请求、约 285 KB，进程树 RSS 峰值约 471.74→470.79 MB。结果适用于此旧工作流，修复后候选的实测另记。

首轮候选的正式第 6 步另做了三组各六对。第一组首轮整批耗时增加 39.8%，按预定规则追加两组，首轮分别增加 1.75% 和减少 0.87%，未复现第一组变化。三组后五轮中位变化依次为 −2.23%、−0.49%、+2.61%。旧目标和请求一致，后五轮峰值中位约降低 4.5%。这些是首轮代码树记录，修复后候选另测。WSL2 旧问题专项 15 项通过，包含 #174 的空参考、非有限标识和运行中更换证据。

第三轮候选在同父同长度目录中，正式对账后五轮整批中位比基线低 0.86%。普通完整批做三组各六对，分别增加 10.30%、4.31% 和 2.10%。第一组超过 10% 后追加两组，未复现。另两组旧 CLI 顺序后五轮中位分别降低 1.00% 和 1.39%，批算分别增加 4.91% 和降低 1.81%，Studio 打开分别增加 0.12% 和降低 1.28%。全部配对值一致。这些数据属于第三轮候选，后续树单独记录。

第四轮候选正式六对首轮为 +8.89%，后五轮整批中位为 −0.68%。普通完整批后五轮中位为 +1.80%。该树的两个原生 Excel 八步配置均通过。WSL2 逐格重跑 23 表，旧正确集合无损失，零新增不匹配。Windows GNU 的 24 式每端 46 匹配、2 显式退出、8 绑定拒绝。A 的正式三路各 6,264 个公式值均无超差。该树的 wheel、sdist 和技能包独立安装验证通过。以上为第四轮审查前冻结树的结果，修复后候选单独测量。

第五轮修补前的冻结树通过两个原生 Excel 八步配置、WSL2 23 表旧正确集合回放和 Windows 24 式典型输出验证；A 各路复核 6,264 个公式值。该树完成实际构建安装、Studio 七问和 922 项通过、75 项跳过的回归。第五轮独立审查要求修复公式范围和 OFFSET 实际取值。末轮例外采用实测修复，复跑上述两个反例及对照，未进行第六轮独立审查。修补前的验证只对应第五轮冻结树。

## 八项末轮复验

| PR | 复验用例和预期 |
| --- | --- |
| [#167](https://github.com/ferryhe/excel_to_act/pull/167) | `test_verify_cli_reports_missing_round_identity` 核对第二条缺 `round`、`side` 或 `scope` 时的机器可读首差。 |
| [#168](https://github.com/ferryhe/excel_to_act/pull/168) | 现有公式源跟踪检查动态 OFFSET、INDIRECT、INDEX、SUMIF 与多级幂。安全 OFFSET 为 7，普通 INDEX 为 33。当前 24 式按实际后端逐格比较。并重放本轮三条同值路径反例。 |
| [#169](https://github.com/ferryhe/excel_to_act/pull/169) | `test_sumif_scope_uses_the_worksheet_amount_range_implied_by_criteria` 验证 G5 到 G7，`test_late_arithmetic_type_errors_are_recorded_but_approved_numbers_are_coercible` 验证第 3 期文本错误保留。 |
| [#170](https://github.com/ferryhe/excel_to_act/pull/170) | `test_selector_checks_known_index_dimension_when_other_is_unproved` 在两个导出入口核对一维未知时拒绝另一维的冲突。 |
| [#171](https://github.com/ferryhe/excel_to_act/pull/171) | `test_derived_index_preserves_selected_addresses_and_reads` 与 `test_formal_header_index_counts_eager_reads_in_original_order` 核对实际读数、命中和顺序。 |
| [#172](https://github.com/ferryhe/excel_to_act/pull/172) | 已加载旧支持模块时，默认结果仍为 80。显式期间跟踪或截断拒绝，不写部分统计。隔离加载当前包，检查全期、截断、错误、顺序及实际计算期数。 |
| [#173](https://github.com/ferryhe/excel_to_act/pull/173) | Windows 阻塞 stdin 和 stdout 后用 Ctrl+Break 取消。保留原文件且无成功回执。Linux 单块与多块协调单列，包含后续 `2341e3c`。 |
| [#174](https://github.com/ferryhe/excel_to_act/pull/174) | 直跑和配对均拒绝空参考。标识 NaN 或无穷时保留首差。每批绑定请求及参考，运行中替换任一者隔离失败轮次。合法对照完成。 |

[#164 历史 23 表](https://github.com/ferryhe/excel_to_act/pull/168) 的统计每端为 16,478 个目标和 3 个无参考，旧正确集合为 Python 16,416、Rust 15,357。当前 Windows GNU 的 Python、旧式 Rust 导出和原生 Rust 三个入口均逐格通过冻结的 24 式。每端预定 72 次，8 式明确拒绝生成，2 次明确运行错误，46 次匹配。本项基线、首轮和第二轮候选在 WSL2 以同一源和参考逐格重跑 23 表。各轮的两个后端各 23 份回执，旧正确地址集合全部保留，无新增不匹配。第二及第三轮均通过 24 式重放与两个实际原生 Excel 八步配置。第三轮 A 的完整原生对照每臂 6,264 个公式值，两个回读来源均通过。24 式私有工作簿在 Excel 16.0 build 20625.0 刷新的 72 个结果均与冻结独立原生参考一致。

## 可公开复跑

在仓库根目录使用项目 Python 环境。原生 Excel 和设备相关测试按运行环境记录，跳过项单列。

```powershell
uv sync --locked --extra dev --extra mcp
uv run pytest tests/test_native_v2_workflow.py tests/test_step5_workflow.py tests/test_step5_variations.py tests/test_conversion_workflow.py tests/test_output_scope.py tests/test_period_bounds.py
uv run pytest tests/test_issue153_measure.py tests/test_step3_calculation.py tests/test_step4_modular_bundle.py tests/test_step4_modular_compiler.py tests/test_calculation_scope.py tests/test_selector_evidence.py
uv run pytest tests/test_selector_ordered_output.py tests/test_rust_selector_research.py tests/test_selector_selection.py tests/test_selector_probe24.py tests/test_issue179.py tests/test_resource_budget.py
uv run pytest tests/test_step5_workflow.py::test_generated_conditionals_reconcile_ordered_and_error_arm_reads
uv run pytest tests/test_step5_workflow.py::test_generated_offset_reads_follow_actual_consumption tests/test_step5_workflow.py::test_exact_case_replay_checks_model_scope
```

Windows/Python 3.14.11 定向回归为 865 通过、75 跳过。加上已安装的 Rust 1.101.0 Windows GNU 后，24 式、研究选择与对账、期间保护套件为 72 通过、12 跳过。后者的跳过条件是 Linux 亲和性与地址空间检查、挂载测量和专用 B 请求夹具。

公开输入及参考的生成方法见 [#153 回放](../issue153/README.md)，研究选择、实际运行和比较分别见 [#165 选择接口](../issue165/selection.md)。正式文件沿用当前工作流 `step5 validate`、`step5 capture-oracle` 与 `step5 reconcile`，已批准多案例走 `step5 run-variations`。使用自己的受权工作簿和私有工作流。千万行原始文件及独立留出原件保存在实测环境。

## 研究结论变更表

| 论文与原条件 | 对照和新证据 | 适用范围与待验 |
| --- | --- | --- |
| [第一篇 §§五至七](01-reliability.md)，数值与错误回归 | 等值分支、VLOOKUP 和 INDEX 反例显示逐地址的实际路径提供了独立检错能力。保持原 24 式分母。 | 作用限可观察的 Excel 路径。原历史工作簿准确率的估计范围不扩大。 |
| [第二篇 §§5.3–6](02-graph-performance.md)，固定硬件与同预算 | 重读 #179 的四个完整头轮。同一 WSL2 硬件下与最快 CPU 比较只改善 5.75%。 | 保留原默认。原生 Linux 和其他设备未验证。 |
| [第三篇 §§2、4–5](03-agent-validation.md)，独立条款和计算依据 | 逐地址实际选择与源跟踪分别形成。#162 同一调用边界可回放，初筛证据不用于最终评分。 | 增加同值路径检错例证。Agent 净修复率留给独立任务。 |
| [第四篇 §§4.1、4.8、5–6](04-rust-cuda.md)，研究宿主和正式工作流分工 | 原宿主、选中策略、回退、完整输出与独立参考按原协议核对。#179 初筛与 #180 实现独立记录。 | Python 正式流程保留。CUDA 自动切换缺独立确认。 |
| [补遗 §§一、三、待验收](addendum-2026-12-31.zh-CN.md)，同值与历史口径 | 同值错误能定位到源格。千万行原始回读分列两平台，既有 1,008 行 Excel 保留历史标记。 | 建议将实际路径与独立留出分开纳入未来验收。 |
