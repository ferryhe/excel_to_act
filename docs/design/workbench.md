# Excel-to-Act 工作台设计与接入步骤

右侧保留对话和当下需要的决定。中间一次显示一个结果，左侧跟踪八步进度。第 4 步自动分类，没有单独的审批编号。第 5 至 8 步沿用审批编号 4 至 7。

## 项目目录

| 位置 | 职责 | 处理 |
| --- | --- | --- |
| [web/studio](../../web/studio) | TypeScript 界面、聊天、情景、Excel、展示模板和双语文案 | 6 个源文件移出 Python 包，删掉重复的阶段判断 |
| [views](../../src/excel_to_act/views) | 本地 HTTP 服务、任务、持久化与离线快照 | 保留 HTML、CSS 和生成的 JS，继续支持已有快照和安装包 |
| [workbench/evidence.py](../../src/excel_to_act/workbench/evidence.py) | 核对版本、报告哈希、已提交情景和对应费率请求 | Web 与 MCP 调用同一实现，移除分散的私有实现 |
| [workbench/ontology.py](../../src/excel_to_act/workbench/ontology.py) | 本体字段、名称、公式证据、依赖和待补定义 | 把对象读取从 Codex 调用中抽出，支持按对象类型检索和分页追踪 |
| [interfaces/mcp_server.py](../../src/excel_to_act/interfaces/mcp_server.py) | MCP 协议和参数校验，每个进程固定一个项目 | 复用 Studio 的项目快照、工作簿窗口、建议校验与版本保存 |
| [steps](../../src/excel_to_act/steps) | 采证、分析、生成、对账、审批和交付 | 保留七个审批编号及第 3 步的输入边界确认 |
| [计算计划](../../src/excel_to_act/steps/calculation_plan.py) | 第 4 步分类与优化建议 | 分类写入派生本体，保留已批准设计和原始本体 |
| [验收范围](../../src/excel_to_act/steps/step5/output_scope.py) 和 [自动补测](../../src/excel_to_act/steps/step5/supplement.py) | 第 6 步从正式输出倒推分支，单独记录探索情景 | 工作台和命令行共用对账逻辑，补测不改变正式支持范围 |
| [技能](../../.agents/skills) 和 [打包工具](../../tools/build_skill.py) | 转换技能、性能评估技能及发行构建 | 转换技能的安装包随附同版 Python 运行包 |
| [tests](../../tests) 和 [examples](../../examples) | 回归测试和可分发示例 | 实际工作簿放在本机 `input/`，项目、审批记录和构建检查保留在 `output/` |

工作台仍使用原生 TypeScript、Python 本地服务和 SQLite。更换 React、HTTP 框架或打包桌面客户端都不影响本轮接口。当前的 Codex 对话仍使用短任务，每次最多带最近六条消息。网页历史与模型原生线程是两种记录。

## 运行

从仓库根目录执行以下命令，将 `demo` 换成已有的项目名。普通工作台和离线快照不要求安装 MCP。

```powershell
uv sync --locked --extra mcp
uv run --no-sync excel-to-act views serve --projects output --project demo --chat-mcp
```

用 `studio` 和终端显示的本次密码登录。登录后可以切换该目录中的项目，项目请求令牌仅能用于对应项目。展示链接不包含登录凭据。独立 MCP 进程没有工作台登录权限。请勿将密码或已登录的浏览器交给自动化工具。

启动时加 `--chat-mcp`，右侧步骤对话的 **＋ 选项** 里会出现 **允许 Codex 只读查询本项目的 Excel、报告、情景和本体**。默认关闭。勾选后，聊天标题出现“只读查询”，当前项目的局部单元格、公式、情景、业务定义或报告内容可能发给登录的 Codex。服务端核验当前标签页获准的项目和工作流版本。取消授权对之后的请求和重试生效，已开始的请求可能继续执行。独立复核、翻译和批量补定义使用原来的取证范围。这里的配置只传给当次进程，不会写入个人 Codex 配置。

在第 3 步试着问“查一下 GP 的公式和直接上游，给我一个查看 GP 计算关系的链接”。点回复里的展示按钮，中间会打开对应版本的视图。如果生成配置方案时其他客户端更新了草稿，页面会载入最新草稿并填回原问题，等你重新发送。旧方案不会执行。

其他客户端可以直接启动下面的 stdio 进程。命令等待客户端的 MCP 握手，标准输出保留给协议消息。查询无需先启动 Web 服务。打开返回的链接时，需有工作台使用相同项目目录和端口。

```powershell
excel-to-act mcp --projects output --project demo --studio-port 8765
```

在客户端的本地 MCP 配置中把 `excel-to-act` 设为命令，把后面的各项设为独立参数。建议使用可执行文件和项目目录的绝对路径。客户端不在同一台机器时，回环链接不会指向工作台所在机器。

需要把独立 MCP 进程固定在当前工作流版本时，可从仓库根目录计算清单文件的 SHA-256，再传入 `--expected-manifest`。也可使用之前的 `workflow_status` 返回的 `binding.manifest`。

```powershell
$manifest = (Get-FileHash output/demo/workflow/workflow.json -Algorithm SHA256).Hash.ToLowerInvariant()
excel-to-act mcp --projects output --project demo --studio-port 8765 --expected-manifest $manifest
```

每次工具调用都核对当前工作流清单，包括 Excel 查询和显式启用的待确认建议。哈希变化时，调用会报工作流版本已变更。确认新版本后，用新的哈希重启进程。省略此参数时，独立 MCP 进程读取当前版本。`--chat-mcp` 启动的进程会自动使用已获准的清单哈希。该参数只固定工作流清单版本。报告分页仍需用 `expected_sha` 核对报告版本，待确认建议仍需核对草稿版本。

| 工具 | 用法和边界 |
| --- | --- |
| `workflow_status` | 按 `steps` 读取八步进度，按 `approval_stage` 对应审批记录。`reportsOnly` 为真时只做了报告核对，完整依赖核验仍由工作台执行 |
| `read_stage_report` | 按审批编号 1 至 7 分页读取 Markdown 或 JSON。用 `boundary` 读取输入边界，用 `calculation` 读取第 4 步计算计划。续页带上前页的 `sha256` 作为 `expected_sha` |
| `recommend_batch_order` | 用当前第 4 步已核对的复用候选，建议独立批量请求按保单或情景分组。命令及 JSON 示例见[批量顺序说明](../cli.md#batch-order-recommendation)。实际复用和运行时间需另行验证 |
| `inspect_workbook` | 按工作表和从 1 开始的行列读取封存副本，单次最多 16 行 12 列。公式值来自保存时的缓存，工具不会打开 Excel 或执行宏 |
| `search_ontology` | 用业务名、Excel 名、地址或带类型的键查找对象。优先精确匹配，可限定 `input`、`calc`、`output` |
| `trace_dependencies` | 用搜索返回的键读取本体中的直接上下游、公式和行偏移。根据需要沿相邻键继续。范围限于已建立的本体 |
| `read_scenarios` | 明确选择 `submitted` 或 `draft`。前者验证已有设计的精确情景与输入边界，后者只返回未提交矩阵。情景值为相对基线的变化。用 `sourceRevision` 标注情景来源版本，当前提交记录另含 `boundaryRevision` |
| `read_reconciliation` | 读取已经保存且校验通过的 Excel 对账记录。可按精确的输出和情景 ID 查询。还没有正式对账时，可按精确输出名称或地址查询封存工作簿的已有输入实算记录。查询不启动实算 |
| `display_artifact` | 返回带版本的本机链接。可看报告、JSON、审批、证据、输入边界、情景、矩阵、本体、计算关系和 Excel。点击链接才展示，不执行流程 |
| `propose_definition` | 仅单独启动 MCP 并显式加 `--allow-proposals` 时提供。使用搜索结果中的 `manifest`、`fingerprint`、`version` 和原始来源地址。写入一条待确认的业务定义，禁止重命名、改公式、自动采纳或审批 |

审批、提交、Excel 原生实算和交付继续由工作台现有操作发起。MCP 未公开通用命令执行、文件系统、工作流写入或人工审批接口。待确认建议不会改变当前生效的定义。并发写入草稿时校验版本，单纯追加复核消息不覆盖草稿。

## 验证路径

1. 查 `workflow_status`，区分当前输入边界、未提交草稿与第 3 步设计报告。
2. 选择有公式的计算对象，用 `search_ontology` 搜索并限定 `calc`，再对返回的键调用 `trace_dependencies`。用 `inspect_workbook` 读取来源单元格，交叉核对 Excel 公式。
3. 在临时项目中保留一版已提交的情景，再创建一版行数不同的草稿。分别读取 `submitted` 和 `draft`，按各自版本核对行数、输入、输出顺序与基线差异。
4. 用 `display_artifact` 生成 `overview`、`submitted` 和 `matrix` 链接。链接固定项目、工作流、设计和草稿版本。矩阵链接还固定矩阵修订。旧链接应提示版本变化。
5. 只在临时项目验证建议、并发复核和人工确认。执行 `python -m pytest -q tests/test_workbench_mcp.py tests/test_workbench_ontology.py tests/test_live_ui.py`。前端改动后运行 `npm ci` 和 `npm run build`，提交时包含生成的 `src/excel_to_act/views/studio.js`。

## 后续实现顺序

1. **Codex 持续会话**。在 Python 后端接入 [Codex App Server](https://developers.openai.com/codex/app-server/)。按项目保存线程 ID 和当前版本，恢复会话时校验项目。用事件流显示生成中的文字、工具、进度、错误和中断。切换项目后仍能回到原会话，失败时保留现有 CLI 入口。先做一次授权范围内的真实模型联调。
2. **对话里的执行确认**。将现有动作目录、版本检查、作业队列和暂停恢复接到对话中。先预览影响和差异，用户确认后由同一个服务执行，避免不同进程各自启动 Excel。正式复核使用全新上下文，人工审批继续绑定报告对。先用临时项目测试冲突和重试，再在获准使用的模型上验证。
3. **多标签展示**。用现有视图和对象键作为标签标识，按需打开、固定和对照。先迁移展示层，再评估 React 组件化。验收时切换视图应保留对话、选中对象和未保存编辑，离线 HTML 仍能使用。
4. **更多执行端**。先验证 Copilot SDK，再验证 Claude Agent SDK。每个执行端单独处理认证、可选模型、权限、取消和会话恢复。共用项目工具，切换执行端时新开对应会话，显式选择要携带的项目摘要。
5. **计算后端和桌面包装**。计算次序、分区、CPU 与 GPU 目标应进入有版本的计算设计。Rust 或 GPU 结果要用同一批 Excel 证据对账。确认有桌面分发需求后再评估 Tauri。

参考 [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk/tree/v1.x) 和 [Codex MCP 配置](https://developers.openai.com/codex/mcp/)。
