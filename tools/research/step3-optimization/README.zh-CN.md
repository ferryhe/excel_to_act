# 第三步的精算计算优化设计

[English](README.md) · **中文**　|　研究提案 · 2026-12-28 · [仓库基线 1179aef](https://github.com/ferryhe/excel_to_act/commit/1179aef0649f833f08f3318e345c53eaed013a36)

> **2026-12-30 修订**　[四篇配套研究与合并建议](../actuarial-series/README.md)更新了第 6 节的实施顺序。下文保留 12 月 28 日的设计基线、第三方研究和历史实验。

**建议在第三步提交设计后、独立复核前，提供四个可以分别打开的 MCP 分析模块。** 精算师在右侧与编程 Agent 讨论方案，中间查看预制的次数表、顺序图、设备分区和程序清单。每次修改都先预览差异。确认方案后，Studio 保存可复核的新版本。

首个原生 GPU 实验应让不同保单或保单情景并行，在每条路径内保留逐期精算顺序。没有合适 GPU 的机器也能完成四项分析，得到 Rust CPU 方案和明确的限制清单。本文只提出设计和试验方法。四个新工具、展示模板及原生 CUDA 后端尚未交付。

## 1. 从当前工作流接入

[Studio](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/docs/studio.md) 已有八个步骤、七个审批编号。第三步需要人工确认输入边界。在提交带 v2 本体的原生设计后，可编辑执行顺序和分区。现有 [执行计划校验器](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/steps/step3/execution_design.py) 要求对象恰好出现一次，同一递推组连续且同分区，遵守当期依赖，跨分区无环。`step3.execution_plan.v1` 的设备属性代表意向，状态为 `planning_only`。

```mermaid
flowchart TD
  A["第三步 · 已提交设计"] --> B["Agent 与只读 MCP"]
  B --> C["次数表"]
  B --> D["顺序与递推图"]
  B --> E["设备分区"]
  B --> F["程序清单"]
  C --> G["中间视图 · 方案差异"]
  D --> G
  E --> G
  F --> G
  G --> H{"用户选择"}
  H -->|修改| B
  H -->|放弃| I["保留当前版本"]
  H -->|确认提交| J["Studio 校验并保存新版本"]
  J --> K["独立复核与人工审批"]
  K -->|通过| L["第四步正式分类"]
  L --> M["第五步生成与试验 · 第六步对账"]
```

**避免循环依赖。** 第三步根据当前本体、公式、行偏移和已提交情景预分析。复用 [维度分析](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/steps/calculation_axes.py) 的纯计算部分，保留 `review` 和未知依赖，不创建正式分类记录。获批后再由[第四步](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/steps/calculation_plan.py)独立计算正式分类。若正式结果否定了复用条件或并行顺序，暂停相应加速路径，显示冲突对象和证据，回第三步修订。保留原 Python 工作流、旧项目和七个审批编号。

当前 Studio 的 Rust 试验只覆盖受限的 CPU 公式子集。现有 [GPU 试验](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/docs/gpu-trial-measurement.md) 使用 PyTorch Jiterator 计算部分标量公式，递推留在 CPU。研究目录里的 #90、#94 是另两组专用基准。三者均不能证明原生 CUDA 寿险生成器已可用。

## 2. 四个 MCP 模块和中间展示

建议每个模块有独立的输入校验、分析函数、版本化结果、预制双语模板和测试。可在同一个项目绑定的 MCP 服务中注册。任一模块均可单独打开，缺少依赖时按需生成只读预览或列出缺项。下列名称均为建议。

| 模块与拟议工具 | 核心问题与证据 | 中间预制视图 | 对话可修改的范围 |
|---|---|---|---|
| 计算次数 `analyze_frequency` | 对象依赖哪些轴？读取输入来源、值域和使用对象。 | `frequency` 按对象列出原次数、候选次数、实际计数、复用键及例外。 | 禁用复用、筛选预览情景、提出测量需求。 |
| 计算顺序 `analyze_schedule` | 哪些可同期算？读取先决条件、行偏移、种子和跨单反馈。 | `schedule` 展示执行波次、递推组、时间方向和必须等待的边。 | 选择逐期方案、调整分组，查看非法重排原因。 |
| 计算设备 `analyze_placement` | 在目标机上哪些分区适合 CPU 或 GPU？读取能力、批量、输出和预算。 | `placement` 对照原方案、推荐方案、强制约束、双向传输量和未测项。 | 锁定 CPU、限制显存、指定 GPU 候选组、允许或禁止回退。 |
| 计算程序 `analyze_program` | 如何为所选目标生成程序？核对支持的算子、类型、接口和工具链。 | `program` 列出 Rust 函数、CUDA 内核、缓冲区、编译目标、精度和缺失证据。 | 选择实现、线程映射、块大小候选、是否保留明细。 |

左侧仍显示八步进度。右侧回答提供“在中间查看”按钮。中间复用现有标签页，保留对象选择，可固定 CPU 方案与混合方案对照。四个视图共享同一对象 ID，点击“期初有效件数”可从次数表跳至递推组、设备分区和内核。普通问答不改变当前视图。

### 示例交互与版本约束

| 精算师在右侧说 | Agent 与 Studio 的响应 |
|---|---|
| “列出每个情景里重复计算的保费。” | 区分合同保费单价与实收保费。单价不随时间变化时，按是否依赖情景分为 P 或 PS。实收保费若依赖当期存续量，则检查 PT 或 PST。 |
| “有显卡时只把存续和现金流移过去，费率匹配留给 Rust。” | 打开设备图。若请求拆开递推组，显示最小完整分区及受影响对象，等待用户选择。 |
| “这次限定 4 核，不用 GPU。保留逐单年度输出。” | 重新计算 CPU 方案。给出相对上一版的分区、缓冲区、失效证据和未支持项。保留原试验记录。 |
| “同意该方案。” | 右侧显示绑定本次差异的确认操作，明确项目、版本、影响与提交范围。用户确认后才由 Studio 写入。仅接受讨论稿不触发提交。 |

[现有 MCP](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/interfaces/mcp_server.py) 的聊天查询须获授权，保持只读。沿用 `workflow_status`、`search_ontology`、`trace_dependencies` 和 `read_scenarios`。建议扩展 `display_artifact` 的视图白名单，由 Studio 根据结构化结果选择模板。Agent 只返回受约束的建议和视图标识。任意 HTML、命令、批准权及运行硬件探针的权限都不交给模型。

以下为建议的返回片段，记录一个“仅 CPU”的预览。`null` 表示尚未测量。

```json
{
  "schema": "optimization.preview.v1",
  "binding": {
    "project": "demo", "manifest": "<manifest-hash>", "designRevision": 7,
    "designDigest": "<report-pair>", "boundaryRevision": 2,
    "scenarioSource": "submitted", "scenarioRevision": 7,
    "draftVersion": 4, "profileDigest": "<target-profile>", "outputDigest": "<scope>"
  },
  "view": "placement",
  "objectIds": ["opening", "deaths", "lapses", "closing"],
  "requested": "cpu_only", "candidate": "rust_cpu",
  "actual": null, "observedMs": null, "status": "planning_only",
  "reasons": ["USER_PIN_CPU", "ORDERED_RECURRENCE"],
  "requires": ["operator_coverage", "reconciliation"]
}
```

四模块还应记录分析器版本、上游结果摘要、参数、证据链接和估算依据。只读分析使用已提交情景或明确标注的草稿，两者不能混合采证。对话修改产生新差异。更改次数策略要重算受影响的顺序、设备与程序。仅更换设备则重查适用性和程序，保留仍然成立的业务依赖。

**正式范围。** 筛选情景或切换输出粒度只改变研究预览。草稿不能作为正式证据。若要改变正式情景、输入边界或交付字段，返回相应的边界和设计流程，重新提交、复核和审批。不得把更小的测试集当作原范围已通过。

### 如何保存，哪些证据会失效

沿用 [Studio 的 open / preview / confirm](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/src/excel_to_act/views/studio_design.py)。现行校验器只接受 `order` 和 `partitions`，分区仅含 `id`、`device`、`objects`。将合法的顺序和 CPU/GPU 意向投影到这些字段。另拟 `optimization.plan.v1` 保存次数、目标约束、内核映射、数值规则和允许的替代方案，通过摘要与设计报告对绑定。不得将扩展字段直接塞进 v1。

现行服务拒绝未变化的执行设置。若只改核数、复用策略或内核，需扩展差异判断与预览凭据，把扩展摘要和工作负载绑定一起纳入，原子保存设计和扩展。实现前此类修改只可讨论。确认时再次核验版本、权限、输入边界与预览凭据。过期则展示冲突并重新预览。完全相同的提交不能重复建版。新设计重新复核，旧分类、生成、对账和交付记录保留历史并标记适用性。

## 3. 次数和顺序是两项独立判断

设 P 为保单数、S 为情景数、T 为投影期数。以 #94 的 10,000 × 3 × 240 为例，每个公式的稠密逻辑位置如下。表中示例是依赖成立时的建议，实际执行次数需要计数器核实。

| 轴 | 位置数 | 处理方法 |
|---|---:|---|
| fixed | 1 | Python 读取固定规则，每个版本校验一次。 |
| P | 10,000 | Rust 逐单匹配费率并舍入每单月保费，跨情景复用。 |
| S | 3 | 每个情景的冲击倍数只准备一次。 |
| T | 240 | #94 共用折现与通胀曲线，由 CPU 准备一次。 |
| PS | 30,000 | 每条路径的初值或最终现值。后者要等待跨期汇总。 |
| PT | 2,400,000 | 月龄用起始月龄加期次即可，优先现场推算以少读一张表。 |
| ST | 720 | 若利率随情景变化，每条曲线只准备一次。 |
| PST | 7,200,000 | 逐期死亡、退保和现金流，滚动维护状态。 |

**复用条件。** 静态轴只是候选。只有模型版本、全部有效输入及表版本、情景覆盖、单位、时点、舍入和 Excel 错误语义一致时才共享。#94 可分别为相同的退保冲击和死亡冲击准备月率表。禁用不确定的动态引用、缺失分支、易变公式和未解决反馈的复用。显示原始位置、去重后键数、实算次数、命中、回退及分配字节。缺实测时显示“未测”。

**顺序条件。** 同期无依赖的节点可并行。递推组先核对起始值和行偏移，再按规定方向逐期计算。若存在全组合分红反馈，每期要先算逐单现金流，再按情景汇总，更新共同假设后进入下期。同一期循环反馈需要另行定义求解方法。当前升序校验器不能证明倒序或隐式反馈合法。

## 4. 如何调节 Rust 与原生 CUDA 的范围

能力来自目标计算主机。区分编辑器、本地 Studio 服务和未来部署机。由获准的 Studio 动作获取 CPU 资源、可用 GPU、驱动、可用显存、编译或预编译产物和 FP64 自测。MCP 只读取带时间和版本的能力快照。远程规格可以模拟设计，不能标记为实机通过。

| 条件 | 分区建议 | 执行前检查 |
|---|---|---|
| GPU 可选，设备缺失、禁用或能力未知 | Python 负责流程。受支持的计算给 Rust CPU，其余显示 Python 参考或阻塞。 | 不要求安装 CUDA。不得显示 GPU 通过。 |
| GPU 必选但缺失、禁用或能力未知 | 保留 GPU 目标，标记执行阻塞。 | 列出缺少的能力证据，禁止自动切换 Rust。 |
| 有 GPU，低频或小批 | 先比较 Rust 的冷启动与 GPU 冷启动。 | 包含初始化与完整输出，不按保单数硬切。 |
| 常驻、大批、独立路径 | Rust 准备共享参数，C++/CUDA 完成整段投影和汇总。 | 先对账，再按相同输出比较端到端耗时和峰值。 |
| 显存不足或运行时设备丢失 | 设备可用且只缺显存时优先按已批准预算分块。仍不可行时，仅在已允许的情况下切换到已验证的 CPU 方案。 | GPU 必选且无法执行时阻塞。丢弃未完成批次，记录实际设备、原因和重跑范围。 |

锁定对象、核数上限、显存预算、允许设备和输出模式。用户的硬约束优先于优化建议。不能切开耦合递推。设备变化时重新核验能力与试验适用性。若方案超出已确认的替代范围，回到预览。数值不一致时保留首差并停止接纳，禁止用 CPU 重算掩盖失败。

### 中间视图示例 · 同一模型的两种方案

以 #94 为例。选择“期初有效件数”所在的递推组后，四个视图显示同一版数据。下表是界面示例，假设两台主机都允许 4 个 CPU 工作线程，尚无原生内核测量。

| 视图 | 仅 CPU | GPU 可用，允许混合 |
|---|---|---|
| 次数 | 月保费单价 10,000 个，30,000 条路径。 | 同左。迁移设备不增加计算次数。 |
| 顺序 | Rust 分块，路径内逐月算。 | 情景与保单并行，线程内每月先死亡后退保。 |
| 设备 | 费率和投影留在 CPU，无设备传输。 | 费率表由 Rust 准备，完整递推组进入 GPU。按原输出格式估算回传 6.24 MB。 |
| 程序 | Rust 的 FP64 分块函数，4 个工作线程。 | 原生 FP64 路径内核，先试每块 128 线程。显示“待编译、待对账”。 |

### 程序生成与线程映射

建议接口为 `Python → PyO3 → Rust → C ABI → native C++/CUDA`。Python 保留独立参考。Rust 管理类型、连续数组、分块和 CPU 投影。GPU 端用 nvcc 构建可选动态库，按批调用，明确定义缓冲区所有权、维度、步长、FP64、同步、异常状态和释放责任。第三步只输出生成计划。后续生成步骤才产生源程序、编译记录及可复现实验。

| 原生 CUDA 方案 | 适用范围与限制 |
|---|---|
| 一线程一单 | 情景少时复用保单输入，线程内依次算各情景、各月份。 |
| 一线程一条 P × S 路径 | 首选基准。按原顺序算完有效月份，年末和最后一个不足年的期间写出年度金额，再返回现值。 |
| 每期一次或多次内核 | 组合反馈时在设备端归约并推进状态。测试 CUDA Graphs 降低重复调度成本。 |
| 时间协作 | 独立时间点可直接并行。线性可组合递推可测 CUB 前缀扫描，逐期舍入或动态退保需单独证明。 |

优先测试列式保单数据、按剩余期限分组、整段内核融合和滚动累计。相邻线程处理相邻保单时，年度结果按 `[情景][年度][保单]` 排列。相邻线程改为处理相邻情景时，曲线可按 `[期次][情景]` 排列。实测排序、还原、寄存器溢出和跨设备读写。逐单明细与组合汇总分别比较。

## 5. 实测、推算与独立复算

### 5.1 仓库实测

[#71](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue71_cpu/README.md) 的 400 案逐期 CPU 试验，暖态中位耗时下降 35.00%，进程树工作集峰值增加 15.96%，超过该试验的 10% 上限，原型停止。这个上限不自动成为新项目的验收要求。

下表为 Windows、RTX 5080 的每批暖态中位数。两组均有三次冷启动、一次保留进程首批、五次暖态重算。主机列为暖态峰值中位数，顺序为 Rust / GPU 路径。

| 模型 | PyO3 双核 ms | PyTorch CUDA + CPU ms | 主机 MiB |
|---|---:|---:|---:|
| [#90](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue90/report.md) · 10,000 × 4 × 120 | 627 | 1,715 | 133.9 / 965.0 |
| #90 · 100,000 × 4 × 120 | 5,997 | 16,432 | 976.9 / 1,602.5 |
| [#94](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue94/report.md) · 10,000 × 3 × 240 | 8.562 | 5.883 | 64.789 / 933.375 |

#90 万单的[混合路径](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue88/gpu_batch.py)回传逐期死亡率与折现分母，主机递推约 1,124 ms，设备计算约 19 ms。#94 的[张量方案](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue94/project.py)在设备端完成存续、现金流与汇总。其 75 万个业务数值连同 ID 下载 6.24 MB，显存分配峰值 646.913 MiB。同期 [Rust](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue94/projection.rs) 返回复制约 1.850 ms。不同模型、算法和边界不能直接用来计算语言加速比。

#94 的新进程冷启动为 Rust 双核 562.907 ms、GPU 1,970.241 ms，保留进程首批分别为 8.804 和 230.124 ms。按 `首批 + (N − 1) × 暖态` 和[未舍入中位数](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue94/measurements.json)估算，GPU 约在第 527 批或第 84 批首次领先。两种起点不能相加。该估算未做长跑验证，新建的 C++/CUDA 后端必须重测。

### 5.2 #90 工作量推算

按[生成规则](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue90/workload90.py)，零起始保单编号 p 的期限为 `12 + (7p mod 109)`。万单四情景共 4,800,000 个稠密期次。保留满期当期后可缩至 2,639,540 个，少 45.01%。仅适用于满期后没有影响目标的现金流、错误或明细要求的情况。四个情景各自的 120 个折现分母可缩为 480 项，保留幂和除法原顺序。若只回传六个 FP64 目标，纯数值下载量为 1.92 MB，原中间量下载为 76.8 MB。

每单四情景连续排列。每 2,000 案一块，每块按 32 条路径分组，末组补零。用有效期数之和除以各组 `32 × 最长期限` 的总和，原序得到 64.06%，块内按期限排序得到 97.47%。这是循环位置利用率估计，不能当作 GPU 占用率或实测提速。它与 45.01% 分母不同。

### 5.3 独立 CPU 数值实验

使用 Python 3.12、NumPy 2.3.5 和 FP64，按[原始费率表](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tests/fixtures/excel_parity/term_life.xlsx)的 Rates!B2:C6、[公式](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue71_cpu/design.py)和上述生成规则重建万单四情景。逐案标量与逐期向量参考的 240,000 个结果一致。[比较标准](https://github.com/ferryhe/excel_to_act/blob/1179aef0649f833f08f3318e345c53eaed013a36/tools/research/issue88/reconcile.py)为 `math.isclose`，相对与绝对容差均为 1e-12。下表是独立 CPU 实验，未重新运行原生 Excel、生成包、CUB 或 GPU。

| 变体 | 净现金流合计超差 | 现值超差 | 超差数值合计 |
|---|---:|---:|---:|
| 按期限排序、满期退出、恢复原序 | 0 | 0 | 0 |
| 依次乘逐期存续因子 | 1,889 | 1,991 | 3,880 |
| 树形前缀乘积 | 1,883 | 1,991 | 3,874 |
| 单位保额和件数缩放 | 2,000 | 2,000 | 4,000 |

对预先确定的死亡率 q 和退保率 l，用 `(1 − q)(1 − l)` 的当期之前累计乘积乘初始件数得到期初有效件数。树形试验将 120 项补 8 个 1，先上扫再下扫，保留现金流汇总顺序。缩放试验按年龄与情景把保额和初始件数都设为 1，按期限取累计值后乘回保额与件数的乘积。

树形超差来自 1,991 条路径，集中在投保年龄 39 岁、情景索引 0。死亡率和保费率同为 1.8%，两项大额在实数运算下抵消，乘法与减法顺序变化会留下不同尾差。对一般仿射递推 `F(x) = ax + b`，两个连续阶段可组合成 `(a₂a₁, a₂b₁ + b₂)`。实数结合律允许树形扫描，不能保证浮点逐值等价。该发现支持先保留原递推，并不推翻 #94 的独立对账。

## 6. 从试验到验收

**新增建议（12 月 30 日）**　先冻结转换范围、错误分类和独立对账集。沿用 #149 的内核，用同一个 Rust 宿主比较 CPU 与 CUDA，分别计量构建、新进程和常驻调用。保留四个只读分析模块。设备建议先展示理由和缺测项，自动切换须有同机、同输出、同预算的配对依据。模型迁移中引入 Agent 时，先测净修复与回归，再考虑放大自动修改范围。下表为原提案，当前顺序见[系列总览](../actuarial-series/README.md)。

| 优先级 | 试验 | 验收依据 |
|---|---|---|
| P0 | 四个 MCP 模块、模板与只读预览 | 用同一对象贯穿四图。无设备仍可查看，拒绝跨项目或过期绑定，拒绝拆分递推组，覆盖同时编辑及重试。 |
| P0 | 第三步提交与第四步复核 | 仅改核数也能区分修订。旧链接失效，正式分类不符时阻止受影响的加速试验。 |
| P0 | 在 #90、#94 各自内部固定输入和输出，Rust 1、2、4、8 核与原生 CUDA 的 P、PS 对比 | 测均衡分块、复用、满期退出、排序、复制和内核融合，每次只改一个因素。保留逐单和组合两种独立榜单。 |
| P1 | 固定 30,000 条路径，对比 10,000 × 3、1,000 × 30、100 × 300 | 新情景另建参考。比较布局、64/128/256 线程块、冷暖启动、常驻与分块。 |
| P2 | 跨单反馈、长投影扫描和动态账户价值 | 检查跨期同步、满期月、先死亡后退保、年中退出、佣金、压力恢复、接近零的净额及舍入。 |

先核对相同情景、ID、字段顺序、错误和逐值结果。保留首差，分别报告正负偏差、组合净差和逐单绝对差之和。沿用各基准自己的容差，#94 为绝对 1e-6。正式验收仍需原工作流对应的 Excel 证据。性能阶段建议关键配置至少 10 次独立冷启动和 100 次跨进程累计暖算，记录 p50、p95、主机工作集和显存峰值。

从同一输入到相同有序结果可用计时，单列编译、初始化、打包、排序、上传、计算、下载、顺序恢复和文件写入。同步等待与设备事件可能重叠。用 Nsight Systems 检查启动和传输间隔，用 Nsight Compute 检查带宽、FP64 利用、分支和寄存器。只有真实执行且通过对账的后端才显示“已验证”，未测方案只展示假设与待办。

## 7. 第三方研究与可复用的工程思路

下列资料支持试验设计。不同产品、硬件或工具链的性能数字不能直接移用。

| 来源 | 对本项目的启发 |
|---|---|
| [Harrington et al., High-Performance Reserve Calculations for Life Insurance Portfolios (2013)](https://actuaries.org/app/uploads/2025/08/harrington-dahl-sestoft-christiansen-20130531.pdf) | 第 4、5 节讨论客户与利率路径矩阵和交错存储。用于比较保单优先与情景优先的布局。 |
| [Actulus / NVIDIA, GPUs and DSLs for Life Insurance Modeling](https://developer.nvidia.com/blog/gpus-dsls-life-insurance-modeling/) | 单合同有序求解、合同并行、合同排序与代码生成。其语言栈与本提案不同。 |
| [NVIDIA CUDA Samples · MC_SingleAsianOptionP](https://github.com/NVIDIA/cuda-samples/blob/master/cpp/2_Concepts_and_Techniques/MC_SingleAsianOptionP/src/pricingengine.cu) | C++/CUDA 的路径分配和线程内时间循环。只需现值时可试去掉完整路径存储。 |
| [NVIDIA CCCL](https://github.com/NVIDIA/cccl) · [CUB BlockScan](https://nvidia.github.io/cccl/unstable/cub/api/classcub_1_1BlockScan.html) | 测试线程块扫描、归约、单位元与跨块衔接。 |
| [NikolaiVogl/ActuarialSimulationBenchmarkCuda](https://github.com/NikolaiVogl/ActuarialSimulationBenchmarkCuda) | 风险与事件组合按事件汇总，可类比按情景归约。 |
| [doandanhtu/ulp-model-torch](https://github.com/doandanhtu/ulp-model-torch) | 万能险账户价值与逐单、汇总输出的业务参考。实现基于 PyTorch。 |
| [CMU · Scans and Linear Recurrences](https://www.cs.cmu.edu/~scandal/alg/scan.html) · [GPU Gems 3, Ch. 39](https://developer.nvidia.com/gpugems/gpugems3/part-vi-gpu-computing/chapter-39-parallel-prefix-sum-scan-cuda) | 结合律、扫描深度、工作量及时间协作条件。 |
| [CUDA C++ Best Practices](https://docs.nvidia.com/cuda/cuda-c-best-practices-guide/) · [CUDA Graphs](https://developer.nvidia.com/blog/cuda-graphs/) · [Nsight Compute Roofline](https://developer.nvidia.com/blog/accelerating-hpc-applications-with-nsight-compute-roofline-analysis/) | 验证合并访存、重复内核调度和带宽或计算瓶颈。 |
| [NVIDIA · Floating Point and IEEE 754](https://docs.nvidia.com/cuda/floating-point/index.html) | 检查融合乘加、运算重排和舍入。 |
