# excel_to_act

[English](README.md) | 简体中文

本项目采用 [Apache 许可证 2.0](LICENSE)，版权声明见 [NOTICE](NOTICE)。

[Excel 实测榜](https://ferryhe.github.io/excel_to_act/) · [原工具目录](https://ferryhe.github.io/AI-Actuarial-CaseStudy/excel/) · [构建与发布](tools/research/issue95/README.md)

## 图形化工作台

```powershell
excel-to-act views serve --projects output
```

打开[本地工作台](http://127.0.0.1:8765/)，用用户名 `studio` 和启动终端显示的本次密码登录。选择已有项目或上传工作簿。可在命令最后加 `--project 项目名` 直接打开指定项目。左侧跟踪进度，右侧对话提供当前可执行的操作和审批选项。中间一次展示一项内容。可以直接说「看看 GP 的依赖」「展示情景矩阵」或「把差异整理成表格放到中间」。输入「下一步」可回到当前决定。初次加载仅核对报告文件，通过对话框的「＋ 选项」可以核验流程。

在「本体图谱」检索对象、查看依赖和修改定义。修订自动保存到项目目录，可恢复旧版本。右侧 Codex 对话栏可以拖动、收起，使用本机已登录的 Codex CLI。发送前请确认所选对象及报告内容可以交给 Codex。采纳建议只更改草稿。需要更新模型时，在第 3 步先预览再提交，新版本需要重新审核。

工作台可通过 MCP 让 Agent 查询当前项目，读取报告、情景、Excel 单元格和本体依赖。见[目录设计、接入方式和实施顺序](docs/design/workbench.md)。

在工作台打开**公式能力**，或运行 `excel-to-act capabilities model.xlsx`，即可查看公式覆盖和各后端缺口。[Python、CLI 和 MCP 示例及统计口径](src/excel_to_act/report/README.md#formula-capabilities)

工作台右上角可切换中英文和明暗主题。第 3 步从「＋ 选项」打开「手动设置输入、输出与情景」，展开「定义输入」或「定义输出」，可在 Excel 中选择原始标量和公式，输出支持定义名称和直接地址（如 `Premium!J1`）。选定输入后可展开「业务情景矩阵」。选「仅用基线」时使用工作簿保存值，原草稿保留。也可以用「AI 识别并生成矩阵」，由 Codex 建议字段和测试值。工作台保留手选字段，自动补齐未选的类别。核对 Excel 允许范围、AI 建议和联动条件后，可修改情景、请求复核并确认提交。原生 Excel 采证和第 6 步对账需要 Windows 和 Microsoft Excel。外部费率向量仍需逐情景绑定。详见[工作台指南](docs/studio.md)。

也可以在第 3 步右侧 Codex 输入要求，在「＋ 选项」里点击「帮我设置」，选择沿用矩阵字段、保留 Excel 选取或重新识别。点击「允许一次并生成草稿」会重新生成全部测试值和情景，先备份原草稿和复核意见，再替换草稿。已提交记录保留。每次都要单独授权。直接提问不会修改设置。从「＋ 选项」点击「排查并修复」可在禁用宏的 Excel 副本上逐情景检查，预览差异后再决定是否应用。应用前自动备份，应用后需要重新复核。

### 离线快照

```powershell
excel-to-act views studio --workflow WORKFLOW_DIR --out output/studio.html
```

大型工作流可加 `--reports-only` 快速浏览。此模式只核对各步报告文件的哈希，不复核审批和交付。查看有效状态时使用默认模式。

用浏览器打开新生成的本地文件。左侧查看各步报告、输入边界和审批状态。第 3 步有 v2 本体时，按输入、计算、输出和业务分类筛选，搜索单元格、定义或公式，点击节点追溯依赖。旧报告可用 `--ontology` 指定同源的第 3 步预览报告或 v2 本体。

「发现与复核」可以把所选对象交给 Agent 分析，逐条核对并采纳建议。「编辑定义」保存本机草稿，「导出修订」可备份历史或下载供第 3 步预览的设计。快照包含内部报告和公式，请妥善保管。生成新快照时使用新的文件名。详见[工作台指南](docs/studio.md)。

面向 Agent 的完整转换入口是 [`excel-to-act` Skill](.agents/skills/excel-to-act/SKILL.md)。[发布指南](docs/release.md)说明带版本的 Skill/插件 ZIP、配套 Python wheel、安装、校验清单及发布条件。运行时包含第 7 步交付和第 8 步报告的专用 Skill。

原生工作流分为八步。第 3 步设计报告获批后，第 4 步「计算分类与优化建议」识别公式结构，判断哪些计算随保单（P）、情景（S）、投影期（T）变化，把分类、依据和优化建议写入新版 Ontology，保留第 3 步原件。该步不新增人工审批。第 5 步按分类后的本体生成代码，模型获批后可在本步运行 CPU 批量试算，对比逐案结果、查看实际复用次数。第 6 步独立用 Excel 对账，第 7 步内部交付，第 8 步生成最终报告。

已有通过第 5 步的可变输入模型时，可用 [generalize 命令](docs/cli.md#exploring-new-input-combinations)生成独立的 Python 模型，试算清单外的新组合。原有场景及其验收记录保持不变。按命令示例生成后，在项目根目录运行 `python output/pricing-explore/model.py --changes examples/pricing-changes.json` 即可试算。

使用[批量计算接口](docs/cli.md#batch-calculations)可以一次试算多组输入，按原顺序返回结果。参考[批量输入示例](examples/pricing-batch.json)和[模型性能优化技能](.agents/skills/excel-model-performance/SKILL.md)。

## 流程

```mermaid
flowchart TD
    X[将 Excel 放入 input/] --> S1[1 · 提取并保留]
    S1 --> A1{Agent → 人工}
    A1 -->|通过| S2[2 · 建立索引并验证]
    S2 --> A2{Agent → 人工}
    A2 -->|通过| S3I[3a · 分类并确认输入]
    S3I --> A3I{Agent → 人工}
    A3I -->|确认| S3[3b · 分析与设计]
    S3 --> A3{Agent → 人工}
    A3 -->|通过| C[4 · 计算分类与优化建议]
    C --> S4[5 · 生成独立 Python]
    S4 --> A4{Agent → 人工}
    A4 -->|通过| S5[6 · 验证与对账]
    S5 --> A5{Agent → 人工}
    A5 -->|通过| S6[7 · 准备内部工具包]
    S6 --> A6{Agent → 实际人工审阅}
    A6 -->|通过| D[交付同一运行包并验证回读]
    D --> S7[8 · 最终转换报告]
    S7 --> A7{Agent → 实际人工审阅}
    A1 & A2 & A3I & A3 & A4 & A5 & A6 & A7 -->|退回| R[返回责任步骤 · 修改 · 重新审阅]
```

运行 `step1 report --run FINAL_RUN --out NEW_DIR`，再按第 2–6 步命令和审阅要求操作。单个保存场景对账通过后，已有可独立运行并经过该场景验证的 Python 包。第 7 步内部交付还需要可变输入契约和对应的场景证据。原生 `exact_cases` 流程直接使用已批准的第 6 步汇总报告，其他路径见[交付条件](docs/cli.md#6-package-and-internally-deliver-the-approved-tool)。`workflow status --workflow DIR` 显示当前证据、有效的内部交付和下一步。第 7 步交付前须审阅确切工具包及报告对，交付后须成功执行并验证文件回读。[工作流指南](docs/workflow.md)同时说明如何只读挂接已批准的父流程证据。

## CLI 与交付物

运行 `excel-to-act stepN tools`、`excel-to-act stepN agent` 或 `--help`，查看当前命令、限制和说明。

为兼容已有项目，CLI 命令和审批编号沿用原值。工作台第 5 至 8 步对应 `step4` 至 `step7`。请查看 `workflow status` 的 `steps` 和 `next_step`，审批时使用对应的 `approval_stage`。

| 步骤 | 主要命令 | 主要交付物 |
| --- | --- | --- |
| 1 · 提取 | `step1 convert`、`check`、`finalize`、`report` | 保留的源文件部件、清单、`import_checkpoint.json/.md` |
| 2 · 索引与读取 | `step2 index`、`validate`、`prepare`、`query`、`trace`、`report` | 索引、来源绑定的读取包、有界证据包与轨迹 |
| 3 · 分析与设计 | `step3 prepare`、`fields`、`dependencies`、`input-catalog`、`query`、`trace`、`source-trace`、`produce-exact-cases`、`profile`、`plan`、`check`、`report`、`interface` | 已确认输入、目标、源候选、变量、方程、模块及 `analysis_design.json/.md` |
| 4 · 计算分类与优化建议 | `workflow calculate --workflow DIR` | 分类后的本体、待核实的风险和优化建议 |
| 5 · 生成 | `step4 capture-external`、`discover`、`plan`、`generate` | 模块化独立运行包、源映射、单独的输入/元数据记录、生成报告 |
| 6 · 验证 | `step5 validate`、`oracle`、`reconcile`、`finalize-cases` | 隔离执行证据、原生 Excel 捕获、数值对比报告 |
| 7 · 内部工具包 | `step6 candidate`、`deliver`、`revoke` | 版本化运行包、候选 JSON/Markdown 对、独立交付和回读记录 |
| 8 · 最终报告 | `step7 report`、`skill`、`template` | 面向人的转换报告和 JSON 证据 |
| 流程 | `workflow attach`、`bind-comparison`、`status`、`confirm`、`reject` | 流程来源、当前决定及有效的内部交付 |

Step 3 从声明的结果倒推，并确认标量、向量、表格、原始输入和公式派生输入边界。Step 5 仅在语义映射和实现预检通过后，为受支持且绑定清楚的设计生成模块化代码。请检查当前工具目录和来源适配器所支持的公式与输入形状；本流程不是通用 Excel 编译器。公式缓存不是模型输入，提取阶段不会运行 VBA。Step 5 冒烟证据只证明运行包可执行。原生 Excel 对比需要 Windows 和 Microsoft Excel。已测试场景不代表所有参数组合覆盖、精算认证、反馈求解或 GPU 支持。

主要交接报告先说明待审阅决定、用途和范围、已验证结果、限制、未决问题、JSON/Markdown 证据链接以及下一步审阅操作。详细来源信息与审阅记录留在证据附录中。缺失事实标为未知或“未记录”，不能写成零。`workflow.json` 是当前验收台账。

## 使用

最低兼容 Python 3.13。日常开发使用 [uv](https://docs.astral.sh/uv/) 和 Python 3.14。CI 测试两个版本。生产环境使用 3.14 前，需先验证部署所需的依赖和可选功能。使用 VBA 检查工具时，请安装可选的 `vba` 扩展。

第一次转换建议先验证一个保存场景，再逐步开放可变参数。

[完整示例](examples/README.md#saved-scenario-from-excel-to-python)演示如何准备 5 份输入文件、转换一个三表模型并验证结果。可选用本机 Excel 对账。

1. **选结果。** 优先选一个有工作簿级名称的标量公式，记录它的单元格、单位和预期用途。第 3 步可以分析更大的区域，生成前要确认每个输出都有可执行的名称映射。
2. **定输入。** 用 `step3 draft-catalog` 从目标倒查，核对原始输入、轴、常量和外部数据。按[第 3 步指南](docs/cli.md#3-explore-and-report-the-design)确认输入目录，保留原分析目录。在新目录完成候选追踪和公式分组后，用 `step3 draft-semantic-map` 生成映射草稿，复核待确认项，再运行计划和检查。
3. **生成并试跑。** 没有外部输入时直接运行 `step4 discover`。有外部费率时，按设计用 `step4 capture-external --rate-file rates.json` 直接导入，或用 `step4 capture-external` 从 Excel 重算取值。通过实现预检后再生成 Python 包。
4. **用 Excel 对账。** 按[保存场景验证指南](docs/cli.md#saved-scenario-validation)依次执行 `validate`、`oracle`、`reconcile`。先检查覆盖数。若有差异，从报告的 `first_divergence` 查看最先发现差异的上游输入或公式。证据不足时，报告会标为 `unresolved`。对账通过后再评估变参范围和交付。

[第 1 步示例](examples/README.md)会自行创建测试工作簿，并完成提取、检查和定稿。新建八步流程的第 6 步须先[准备变动场景](docs/cli.md#finite-case-preparation)，再运行 `excel-to-act step5 run-variations --workflow WORKFLOW_DIR`。程序按批准清单逐组运行独立 Python 和原生 Excel，核对输入、向量、公式和输出。多个输入可变时须包含单项和同时变动。报告列出各场景新增的原始值、向量位置和公式。单个基准通过后仍需完成[变动验收](docs/cli.md#exact-case-validation)。

```powershell
uv sync --locked --extra vba
. .\.venv\Scripts\Activate.ps1
excel-to-act step1 tools
excel-to-act step1 agent
excel-to-act workflow status --workflow WORKFLOW_DIR
$BUNDLE = "output/WORKFLOW/stage4/bundles/revision-NNNN/bundle"
python "$BUNDLE/model.py" --out "output/result.json"
```

以上命令运行已生成包的保存场景。用费率文件生成的保存场景包可用 `--rates 新费率.json` 替换整组费率，不会重算费率上游公式。基准对账仅适用于原始费率。仅在运行包支持经确认的可变输入时追加 `--inputs REQUEST.json`。每一步的审阅要求保持不变。

## 工具链兼容性

| 组件 | 版本与适用范围 |
| --- | --- |
| Python | 最低 CPython 3.13，日常开发和通过依赖验证的生产环境使用 3.14。CI 使用 uv 和 Ruff，测试两个版本。 |
| Rust | 生成的项目使用 Rust 2021 edition 和锁定的 Cargo.lock。#90、#94 研究扩展使用 PyO3 0.30.1，要求 Rust 1.85 或更高版本。每个 CPython 次版本需单独构建扩展。 |
| C | 默认 Python 包无需独立安装 C 编译器。原生依赖需匹配平台、编译器运行库和 Python ABI。 |
| CUDA | 可选。按后端匹配显卡架构、驱动、工具包和运行库。#165 的 Linux 探测程序查找 NVRTC 13、12 或 11.2，找到动态库后仍需实机验证。 |

[#90](tools/research/issue90/README.md) 和 [#94](tools/research/issue94/README.md) 的研究扩展独立于默认包验证。构建方法与验证范围见[原生扩展检查](docs/release.md#native-extension-checks)。

## 开发与打包

从仓库根目录运行以下命令。每次构建前先清理生成的 `build/` 目录，确保 setuptools 打包当前源代码与资源。源代码和工作流证据应保存在 `build/` 之外。

```powershell
uv sync --locked --extra dev --extra mcp
uv run --no-sync python -m pytest -q
uv run --no-sync ruff check .
if (Test-Path -LiteralPath .\build) { Remove-Item -LiteralPath .\build -Recurse -Force }
uv build --out-dir output/package-build
```

用 `uv run --no-sync ruff format path/to/file.py` 格式化修改过的 Python 文件。CI 检查全库代码，并校验每个 PR 新增和修改的 Python 代码行格式。可选的 `xlcalc` 依赖旧版 NumPy 1.x，尚未在这两个版本上通过安装验证，请与 `oracle-formulas` 分开使用。

这些开发构建写入 `output/package-build/`。带版本的分发包请按[发布指南](docs/release.md)操作；该流程要求在全新目录中构建，并保留每份完整安装包。构建安装包不会批准或交付转换后的模型。

参见[八步工作流](docs/workflow.md)、[CLI 指南](docs/cli.md)、[通用 Agent 约定](docs/design/generic_agent_contracts.md)、[结果驱动分析指南](docs/design/result_driven_analysis.md)、[模型对象与计算执行设计提案](docs/design/model_objects_and_execution.md)和[报告约定](docs/design/model_conversion_report.md)。`input/` 和 `output/` 下的源工作簿及运行证据属于本地数据。根目录 README 中英文版本为双语；其他作者编写的项目文档为英语。
