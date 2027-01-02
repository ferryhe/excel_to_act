const studioPreferencesKey = "excel-to-act.studio.preferences";
type StudioLocale = "zh-CN" | "en";
type StudioTheme = "light" | "dark";
let studioLocale: StudioLocale = "zh-CN";
let studioTheme: StudioTheme = matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
try {
  const preference = JSON.parse(localStorage.getItem(studioPreferencesKey) || "{}");
  if (preference.locale === "en") studioLocale = "en";
  if (preference.theme === "light" || preference.theme === "dark") studioTheme = preference.theme;
} catch { /* The controls still work without storage. */ }

const trialPreviewRefusal = "未生成试算确认卡。请重新查询执行方式建议，再生成预览。";

const studioStrings: Record<string, string> = {
  [trialPreviewRefusal]:
    "No trial confirmation card was created. Query execution advice again, then request a new preview.",
  "受控试算预览需要当前执行建议。请启用项目查询后重新获取建议。第 5 步提供使用原设置的人工批量试算。":
    "A guarded trial preview requires current execution advice. Enable project queries and request fresh advice. Step 5 offers a manual batch trial with its usual settings.",
  "本次合同的验证范围": "Validation scope for this contract",
  "合同输出": "Contract outputs",
  "补测通过": "Supplemental tests passed",
  "补测未通过": "Supplemental tests did not pass",
  "未运行补测": "Supplemental tests were not run",
  "此版本的报告未记录按输出追溯的验证范围或独立补测。": "This report version has no output-level validation scope or supplemental test record.",
  "数值对账的结论仅适用于已验证的情景和计算路径。本体仍包含其他计算和分支。": "The reconciliation conclusions apply to the cases and calculation paths tested. The ontology retains the other calculations and branches.",
  "请选择有效的 Excel 区域。":"Choose a valid Excel range.",
  "请选择有效的 Excel 工作表。":"Choose a valid Excel sheet.",
  "请将选取目标控制在 2000 字以内。":"Describe your goal in up to 2,000 characters.",
  "未找到可推荐的公式。请切换到结果区域再试。":"No candidate formulas found. Navigate to an output area and try again.",
  "选择要验证的业务情景": "Choose business scenarios",
  "完整对账请在下方生成矩阵草稿。仅核对保存值时，可直接提交输入边界。": "Generate a matrix below for full reconciliation. Submit the input boundary directly to check saved values only.",
  "请填写输出的 Excel 定义名称，每行一个。": "Enter one defined Excel output name per line.",
  "工作簿已变化，请重新提取。": "The workbook has changed. Extract it again.",
  "未发现可变的源标量。请检查输出及输入范围。": "No variable source scalars found. Check your outputs and input scope.",
  "必须保留首行基线，最多 512 个情景。": "Keep the baseline first. A matrix can contain up to 512 cases.",
  "请使用唯一的英文情景编号，并至少修改一个输入。": "Use a unique case ID starting with a letter and change at least one input.",
  "需要与源类型相符、不同于基线的值。": "Use a value of the source type that differs from the baseline.",
  "与已有情景重复。": "Duplicate of an existing case.",
  "请核对单项或组合情景的变动字段数。": "Check the number of changed inputs in this case.",
  "请为每个启用字段提供单项变化。多个字段还需至少一个组合情景。": "Vary each enabled input in isolation. Include a combined case when multiple inputs vary.",
  "当前设计没有可读取的情景。": "The current design has no readable cases.",
  "正在核对已提交的情景及费率证据。": "Checking submitted cases and rate evidence.",
  "情景请求与输入边界不一致。": "Scenario requests differ from the input boundary.",
  "当前矩阵只支持标量及绑定的外部向量。": "This matrix supports scalars and bound external vectors only.",
  "请将识别范围缩小到 64 个输入以内。": "Select at most 64 inputs for identification.",
  "Codex 正在识别业务输入和候选变化值。": "Codex is identifying business inputs and possible variations.",
  "Codex 正在独立复核情景矩阵。": "Codex is independently reviewing the scenario matrix.",
  "请检查源类型、Excel 允许范围和基线值。": "Check the source type, allowed values and baseline.",
  "Codex 正在根据 Excel 公式识别输出。": "Codex is identifying outputs from workbook formulas.",
  "未找到命名输出，请在 Excel 中选择命名公式。": "No named output found. Pick a named formula in Excel.",
  "没有可用的建议值。请在 Excel 中选取输入并填写测试值。": "No usable test values. Select inputs in Excel and enter test values.",
  "所选单元格不是这些输出依赖的源输入": "These cells are not source inputs for the selected outputs",
  "情景矩阵已更新，请刷新。": "The matrix has changed. Refresh this page.",
  "请先生成情景矩阵。": "Generate a scenario matrix first.",
  "已提交的情景只读，请重新读取当前设计。": "Submitted cases are read-only. Reload the current design.",
  "请先复核当前矩阵并确认提交。": "Review the current matrix before confirming submission.",
  "请核对复核意见并重新复核。当前矩阵复核通过后才能提交。": "Check the review findings and review again. Submission requires a passing review of the current matrix.",
  "请选择 1 至 64 个可变字段。": "Select 1 to 64 variable inputs.",
  "请提供 1 至 6 个有效变化值。": "Provide 1 to 6 valid alternatives.",
  "不支持的情景操作。": "Unsupported scenario operation.",
  "矩阵输入和输出必须使用数字、布尔值或文本。": "Use numbers, booleans or text for matrix inputs.",
  "矩阵输入必须与工作簿当前的原始标量值一致。": "Matrix inputs must match the original workbook scalars.",
  "矩阵需要以 saved 保存情景开头，并包含至少一个变化情景，最多 512 个。": "Start with the saved case and include at least one variation, up to 512 cases.",
  "每个启用输入都需要一次单独变动。多输入矩阵还需要一次同时变动。": "Vary every enabled input separately and include a combined change for multiple inputs.",
  "业务情景矩阵需要使用 Excel 定义名称指定标量输出。": "Business scenarios require named scalar outputs in Excel.",
  "当前矩阵只自动绑定工作簿内的原始标量输入。": "Automatic binding requires raw scalar inputs from the workbook.",
  "工作簿的原始输入不能是公式或错误": "Raw workbook inputs cannot be formulas or errors",
  "情景包含需要明确语义映射的公式族或数组公式。": "These formula families or arrays need an explicit semantic mapping.",
  "情景公式的定义名称需要明确源坐标": "A formula name needs clear source coordinates",
  "定义名称需要唯一的逻辑对象": "Each defined name requires a unique logical object",
  "检查定义名称": "Checking defined names",
  "Codex 正在核对当前步骤和你的要求。": "Codex is checking your request against this step.",
  "检查缺失映射": "Check missing mappings",
  "修复缺失映射": "Repair missing mappings",
  "在 Excel 中定位": "Locate in Excel",
  "定位并修复映射": "Locate and repair mappings",
  "请从已提交的情景矩阵检查映射。": "Check mappings from a submitted matrix.",
  "未找到与此矩阵匹配的完整情景追踪记录。": "No complete traces match this matrix.",
  "情景矩阵与已提交的输入边界不一致。": "The matrix does not match the submitted input boundary.",
  "情景追踪与原始请求不一致。": "The trace does not match its source request.",
  "请重新检查并确认缺失的固定来源。": "Check and confirm the missing fixed sources again.",
  "固定来源与工作簿或可变输入冲突": "Fixed source conflicts with the workbook or a variable input",
  "情景追踪已丢失或发生变化。": "A case trace is missing or has changed.",
  "检查逐情景公式计划": "Checking scenario formula plan",
  "正在逐情景追踪公式依赖。": "Tracing formula dependencies for each case.",
  "未能保存进度摘要。": "Could not save the progress summary.",
  "模拟测试": "Simulation",
  "重试保存": "Retry save",
  "查看未保存的修改": "View unsaved edits",
  "导入草稿或建议": "Import draft or suggestions",
  "导出修订": "Export revisions",
  "切换项目": "Switch project",
  "新建项目": "New project",
  "核验流程": "Verify workflow",
  "公式能力": "Formula capabilities",
  "打开 Codex": "Open Codex",
  "收起 Codex": "Close Codex",
  "正在运行的任务": "Current task",
  "任务日志": "Task log",
  "转换工作流": "Conversion workflow",
  "各步骤报告": "Stage reports",
  "模型": "Model",
  "本体工具": "Ontology tools",
  "调整对话栏宽度": "Resize conversation pane",
  "发现、复核与模型问答": "Discover, review, and ask about the model",
  "收起": "Collapse",
  "对话记录": "Conversation",
  "选择对象范围": "Choose objects",
  "当前对象": "Current object",
  "筛选结果": "Filtered objects",
  "仅发送消息": "Message only",
  "给 Codex 的消息": "Message to Codex",
  "询问当前对象，或说明要复核的内容": "Ask about this object or describe what to review",
  "识别定义": "Discover definitions",
  "补充业务定义": "Suggest business definitions",
  "Codex 补充定义": "Suggest business definitions",
  "后台补充业务定义": "Generate definitions in the background",
  "后台补全剩余业务对象": "Complete remaining business objects",
  "续跑剩余对象": "Resume remaining objects",
  "请先生成当前版本的本体。": "Build the ontology for this version first.",
  "工作流已变化，请刷新后重新选择剩余对象。": "The workflow changed. Refresh and reselect the remaining objects.",
  "确认到草稿": "Confirm in draft",
  "修改后确认": "Edit and confirm",
  "沿用已有名称。按图谱筛选每次补全最多 8 个对象，固定来源需单独选取。确认后保存到草稿。": "Existing names are kept. Suggest up to 8 objects per batch using the graph filter. Select fixed sources separately. Confirm to save to the draft.",
  "复核定义": "Review definitions",
  "发送": "Send",
  "提取源文件": "Extract source",
  "索引与读取": "Index source",
  "分析与设计": "Analysis and design",
  "生成模型": "Generate model",
  "计算分类与优化": "Classify and optimize calculations",
  "计算分类与优化建议": "Calculation classification and optimization opportunities",
  "分类与优化报告": "Classification and optimization report",
  "分类与优化建议报告": "Classification and optimization opportunities report",
  "运行计算分类与优化": "Run calculation classification and optimization",
  "运行计算分类": "Run calculation classification",
  "按已批准的设计识别计算结构，生成优化计划并保留未解风险。": "Identify calculation patterns in the approved design, build an optimization plan, and record unresolved risks.",
  "按已批准的设计对本体中的计算对象分类，列出优化建议和未解风险。": "Classify calculations in the approved ontology and list optimization opportunities and unresolved risks.",
  "运行 CPU 批量试算": "Run CPU batch trial",
  "用当前模型批量计算已确认的请求，逐项对比串行结果。不会写入审批或替代 Excel 对账。": "Run the confirmed requests in a batch using the current model and compare them with serial results. Formal Excel reconciliation and approvals are separate steps.",
  "CPU 工作进程数": "CPU worker count",
  "正在核验模型和已确认的请求。": "Checking the model and confirmed requests.",
  "正在运行逐案对照。": "Running the serial comparison case by case.",
  "正在运行 CPU 批量试算。": "Running the CPU batch trial.",
  "请先批准第 3 步设计报告。": "Approve the Step 3 design report first.",
  "待生成优化计划": "Optimization plan ready to generate",
  "自动分析计算结构，无需再次审批。": "Analyze calculation patterns automatically using the approved design.",
  "优化计划已失效": "Optimization plan is out of date",
  "旧版分类计划": "Earlier classification plan",
  "生成新模型前，请在第 4 步重新分类。已有模型仍可继续验证。": "Rerun Step 4 before generating a new model. You can still validate the existing model.",
  "请按当前设计重新生成优化计划。": "Regenerate the optimization plan from the current design.",
  "计算分类已完成": "Calculation classification complete",
  "分类已写入本体。第 5 步将使用此版本生成代码。": "Classifications are recorded in the ontology. Step 5 uses this version to generate code.",
  "生成模型时将使用当前优化计划。": "Model generation uses the current optimization plan.",
  "请先完成第 4 步计算分类与优化。": "Complete Step 4 calculation classification and optimization first.",
  "请先完成第 4 步计算分类。": "Complete Step 4 calculation classification first.",
  "验证与对账": "Reconcile results",
  "内部交付": "Internal delivery",
  "最终报告": "Final report",
  "旧版最终报告": "Legacy final report",
  "已批准": "Approved",
  "待确认": "Needs confirmation",
  "已失效": "Stale",
  "受阻": "Blocked",
  "已退回": "Returned",
  "审批已记录": "Approval recorded",
  "不适用": "N/A",
  "未开始": "Pending",
  "待生成": "Pending",
  "边界已确认": "Boundary confirmed",
  "模拟确认": "Simulated confirmation",
  "模拟批准": "Simulated approval",
  "待补场景": "Needs scenarios",
  "输入": "Input",
  "计算": "Calculation",
  "输出": "Output",
  "业务名称": "Business name",
  "业务分类": "Business category",
  "业务定义": "Business definition",
  "单位": "Unit",
  "业务公式说明": "Business formula",
  "本体图谱": "Ontology graph",
  "本体编辑": "Ontology editor",
  "本体完善（可选）": "Refine ontology (optional)",
  "修订记录": "Revision history",
  "第 3 步内嵌本体": "Stage 3 ontology",
  "含第 4 步计算分类的本体": "Ontology with Step 4 classifications",
  "外部候选 · 未审批": "External draft · Unapproved",
  "绑定": "Binding",
  "上一行": "Previous row",
  "同行": "Same row",
  "偏移": "Offset",
  "草稿冲突，请先备份": "Draft conflict. Back up your edits.",
  "另一窗口已修改草稿。本窗口的修改仅保留在内存中，请先导出备份，再刷新页面。": "Another window changed this draft. Export your edits before reloading this page.",
  "离线快照": "Offline snapshot",
  "未持久化，请导出草稿": "Unsaved. Export the draft.",
  "浏览器无法保存本机草稿。关闭页面前请导出修订。": "The browser could not save this draft. Export your revisions before closing the page.",
  "对象、字段或来源不符合当前本体": "The object, field, or source does not match the current ontology.",
  "文件与当前工作流版本不匹配": "The file does not match this workflow revision.",
  "缺少建议列表": "The suggestion list is missing.",
  "缺少修订记录": "Revision history is missing.",
  "用导入的草稿替换当前修订记录和待审建议？": "Replace your revisions and pending suggestions with the imported draft?",
  "无法识别文件版本": "Unrecognized file version.",
  "替换尚未处理的 AI 建议？已保存的修改会保留。": "Replace the pending AI suggestions? Saved edits will be kept.",
  "导入完成": "Import complete",
  "关闭": "Close",
  "备份包含修订记录和待审建议，可在同一快照中重新导入。": "The backup contains revision history and pending suggestions. You can reimport it into this snapshot.",
  "设计草稿保留原始场景与证据引用。用下面的命令生成预览，重新核对后再按工作流提交。": "The draft retains the original scenarios and evidence references. Preview it with this command and review it before submission.",
  "文件含模型信息，仅供内部使用。导出不会变更审批或交付状态。": "This file contains model information for internal use. Exporting leaves approvals and delivery status unchanged.",
  "挂接阶段只读，请在原生工作流预览。": "Attached stages are read-only. Preview them in the original workflow.",
  "备份修订记录": "Back up revisions",
  "导出设计草稿": "Export design draft",
  "编辑定义": "Edit definition",
  "只修改业务说明。公式程序、依赖关系与 Excel 证据保持原样。清空非必填项可恢复原值。": "Edit the business description. Formulas, dependencies, and Excel evidence are preserved. Clear an optional field to restore its original value.",
  "取消": "Cancel",
  "保存草稿": "Save draft",
  "手动编辑": "Manual edit",
  "人工": "Human",
  "通过": "Approved",
  "退回": "Returned",
  "查看报告": "View report",
  "查看结构化证据": "View structured evidence",
  "输入边界": "Input boundary",
  "交付未核验": "Delivery unverified",
  "交付已生效": "Delivery active",
  "当前无有效交付": "No active delivery",
  "查看流程检查信息": "View workflow checks",
  "步骤报告": "Stage report",
  "分析设计": "Analysis and design",
  "查看本体": "View ontology",
  "当前没有可核验的步骤报告。": "No stage report is available to verify.",
  "报告与证据": "Report and evidence",
  "步骤状态与审阅记录": "Stage status and reviews",
  "Agent 复核": "Agent review",
  "人工审核": "Human review",
  "受托审批": "Delegated review",
  "审批记录": "Approval history",
  "无记录": "No record",
  "待审": "Pending review",
  "查看复核意见": "Read review comments",
  "跳到章节": "Jump to section",
  "选择章节": "Choose a section",
  "检索当前报告": "Search this report",
  "检索报告": "Search report",
  "上一个匹配项": "Previous match",
  "下一个匹配项": "Next match",
  "无匹配": "No matches",
  "没有匹配的对象。请调整搜索词或分类。": "No objects match. Try another search term or category.",
  "直接上游": "Direct upstream",
  "直接下游": "Direct downstream",
  "无直接关系": "No direct dependencies",
  "形状": "Shape",
  "标量": "Scalar",
  "数据类型": "Data type",
  "输入绑定": "Input binding",
  "执行方式": "Execution",
  "行起点": "Starting row",
  "索引轴": "Index axis",
  "覆盖范围": "Coverage",
  "结果选择": "Output selector",
  "草稿": "Draft",
  "AI 建议 · 待复核": "AI suggestion · Pending review",
  "采纳到草稿": "Apply to draft",
  "忽略": "Dismiss",
  "在 Codex 中查看": "View in Codex",
  "尚未填写": "Unspecified",
  "尚无业务公式说明": "No business formula recorded",
  "对象属性": "Object properties",
  "Excel 来源": "Excel source",
  "Excel 列名": "Excel column label",
  "Excel 定义名称": "Excel defined name",
  "未记录": "Not recorded",
  "原始结构与参数": "Source structure and parameters",
  "恢复原始定义": "Restore original definition",
  "当前输出": "Current output",
  "可达输出": "Reachable outputs",
  "无": "None",
  "静态候选": "Static candidate",
  "第 3 步已失效": "Stage 3 is stale",
  "本体设定": "Ontology settings",
  "对象目录": "Object catalog",
  "检索对象": "Search objects",
  "名称、地址、公式或定义": "Name, address, formula, or definition",
  "全部": "All",
  "全部业务分类": "All business categories",
  "依赖关系": "Dependencies",
  "← 返回": "← Back",
  "放大": "Zoom in",
  "适应": "Fit",
  "箭头从上游指向使用它的对象。存在路径不代表数值必然改变。": "Arrows point from a dependency to the object that uses it. An arrow indicates a possible effect on the result.",
  "对象详情": "Object details",
  "在对象详情中调整分类和业务定义。要更改场景、输入边界或公式，请回到第 3 步重新分析。": "Edit the category and business definition in object details. Revisit Stage 3 to change scenarios, the input boundary, or formulas.",
  "未连接到已选输出": "Disconnected from the selected outputs",
  "尚未指定输入边界": "Input boundary unspecified",
  "缺少来源坐标": "Missing source coordinates",
  "缺少单位": "Missing unit",
  "缺少分类": "Missing category",
  "缺少业务公式说明": "Missing business formula",
  "当前筛选没有匹配对象，请先调整对象目录。": "Adjust the catalog filters to match at least one object.",
  "未填写": "Unspecified",
  "AI 建议": "AI suggestions",
  "检查项": "Checks",
  "待补定义": "Missing definitions",
  "尚未填写业务定义": "No business definition recorded",
  "可按需补充业务定义。未采纳的建议不会写入设计报告，也不影响提交和审批。": "Add business definitions as needed. Suggestions you leave pending stay out of the report and do not block submission or approval.",
  "交给 Codex": "Send to Codex",
  "导出 AI 发现任务": "Export discovery task",
  "逐条审阅 Codex 建议。采纳后自动保存到草稿。": "Review each Codex suggestion. Accepted changes are saved to the draft automatically.",
  "在图谱中筛选对象，导出后交给受信任的 Agent 分析，再导入返回的建议文件。": "Filter objects in the graph, export a task for a trusted agent, then import the returned suggestions.",
  "任务包含所选对象的公式、地址与依赖。工作台不会联网或自动上传数据。": "The task contains formulas, addresses, and dependencies for the selected objects. This snapshot works offline.",
  "本组暂无待处理事项。": "Nothing to review in this group.",
  "草稿版本": "Draft versions",
  "撤回本次修改": "Undo this edit",
  "尚无修订。选择图谱中的对象，点击「编辑定义」开始。": "No revisions yet. Select an object in the graph and choose Edit definition.",
  "当前任务结束后可继续修改。": "Wait for the current task before editing.",
  "Codex 仅复核当前正式报告，不包含未提交草稿。明确的结论会写入报告的复核记录。退回可能使下游审批及交付失效。确认继续？": "Codex reviews the current submitted report. A definite decision is recorded on this revision. Returning it may invalidate later approvals and delivery. Continue?",
  "恢复这一草稿版本？当前版本仍会保留。": "Restore this draft version? The current version will be kept.",
  "恢复草稿版本": "Restore draft version",
  "移除这份未保存的副本？": "Remove this unsaved copy?",
  "工作台请求失败": "Studio request failed",
  "此标签页无法备份未保存的修改。请在关页前确认已保存。": "This tab could not back up your edits. Check that they are saved before closing the tab.",
  "未保存的修改": "Unsaved edits",
  "此标签页保留了以下修改。修订可逐条加入当前草稿。": "This tab retained these changes. Apply individual edits to the current draft.",
  "未保存的副本": "Unsaved copy",
  "移除此副本": "Remove copy",
  "加入当前草稿": "Apply to current draft",
  "这份副本仅包含建议状态变更。": "This copy contains changes to suggestion status only.",
  "源报告已换版，可在这里查看原修改内容。": "The source report has changed. Review the original edits here.",
  "恢复未保存的修改": "Restore unsaved edits",
  "有更新 · 正在保存": "Saving changes",
  "草稿未保存": "Draft not saved",
  "本页仍保留修改。": "This page still holds your edits.",
  "用时": "Elapsed",
  "请等待当前任务结束。": "Wait for the current task to finish.",
  "正在提交": "Submitting",
  "重试": "Retry",
  "刷新工作台": "Refresh Studio",
  "工作流任务": "Workflow task",
  "重新连接": "Reconnect",
  "运行中": "Running",
  "等待暂停": "Pausing",
  "已暂停": "Paused",
  "继续": "Resume",
  "取消暂停": "Cancel pause",
  "请求暂停": "Request pause",
  "任务失败": "Task failed",
  "已完成": "Completed",
  "进行中": "In progress",
  "设计预览": "Design preview",
  "我已了解并确认继续": "I understand and want to continue",
  "运行": "Run",
  "开始新项目": "Start a new project",
  "上传 Excel 模型后可直接运行各步骤。": "Upload an Excel model to run each stage here.",
  "Codex 独立复核": "Independent Codex review",
  "人工通过": "Approve as human",
  "人工退回": "Return as human",
  "核验审批": "Verify approvals",
  "执行与复核": "Run and review",
  "退回可能使后续步骤和当前交付失效。": "Returning this report may invalidate later stages and the current delivery.",
  "复核结论与依据": "Review decision and rationale",
  "我已审阅当前报告，并确认记录此决定": "I reviewed the current report and confirm this decision",
  "请填写复核依据。": "Enter the review rationale.",
  "项目名称": "Project name",
  "项目名称可使用英文字母、数字、下划线或连字符。": "Use letters, numbers, underscores, or hyphens in the project name.",
  "Excel 文件": "Excel file",
  "请选择非空的 XLSX 或 XLSM 文件。": "Select a nonempty XLSX or XLSM file.",
  "初始草稿": "Initial draft",
  "版本": "Version",
  "恢复该版本": "Restore this version",
  "暂无早期版本。": "No earlier versions.",
  "未选定对象": "No objects selected",
  "Codex 问答": "Ask Codex",
  "Codex 识别定义": "Codex discovery",
  "Codex 复核定义": "Codex definition review",
  "无法恢复未保存的副本。可以查看其中的修改。": "The unsaved copy could not be restored. Its edits are still available to inspect.",
  "选择项目": "Choose a project",
  "请输入给 Codex 的消息。": "Enter a message for Codex.",
  "请选择至少一个对象。": "Select at least one object.",
  "查看 Codex 对话": "View Codex conversation",
  "你": "You",
  "选择当前对象或使用目录筛选。采纳的建议会保存到草稿。": "Select the current object or filter the catalog. Accepted suggestions are saved to the draft.",
  "查看待审建议": "View pending suggestions",
  "本地工作台": "Local Studio",
  "本地工作流快照": "Local workflow snapshot",
  "仅核验报告文件": "Report files checked only",
  "下一步": "Next stage",
  "暂无下一步": "No remaining stage",
  "上次核验时间": "Last verified",
  "待扩展": "Needs scenarios",
  "待 Agent": "Agent review",
  "待 Codex 复核": "Awaiting Codex",
  "待人工": "Human review",
  "已确认": "Confirmed",
  "已记录": "Recorded",
  "只读": "Read-only",
  "待交付": "Pending delivery",
  "已交付": "Delivered",
  "失效": "Stale",
  "未导入": "Import failed",
  "无法读取草稿": "Could not read draft",
  "无法读取建议": "Could not read suggestions",
  "第 3 步尚无可展示的 v2 本体。": "No Stage 3 ontology is available.",
  "确认输入边界后，还需单独提交并批准第 3 步设计报告。": "After confirming the input boundary, submit and approve the Stage 3 design report separately.",
  "请先提交输入边界，完成 Codex 复核和人工确认。": "Submit the input boundary for Codex review and human confirmation first.",
  "已有设计可直接修改定义并预览。如需重新构建语义映射，请先重新提交并确认输入边界。": "Edit and preview the current design directly. To rebuild the semantic mapping, resubmit and confirm the input boundary.",
  "请先准备语义映射，生成设计草稿。": "Prepare a semantic mapping to create the design draft.",
  "当前模型已包含完整场景，请运行场景矩阵。": "This model already has a scenario matrix. Run the full matrix.",
  "仅有保存情景。正式验收需要第 3 步已确认的变化场景和重新生成的模型。": "Only the saved scenario is available. Formal acceptance requires a confirmed Stage 3 matrix and a rebuilt model.",
  "交付前须对当前候选包完成独立复核与人工确认。": "Complete independent review and human confirmation of the current candidate before delivery.",
  "已记录当前版本的交付，请核验交付状态。": "Delivery of this version is recorded. Verify its status.",
  "只读报告": "Read-only report",
  "此步骤沿用原工作流的记录。": "This stage uses the original workflow records.",
  "等待上游完成": "Upstream stage required",
  "指定输出并提交输入边界": "Select outputs and submit the input boundary",
  "每行填写一个 Excel 定义名称。系统会自动准备源分析，并生成输入边界报告。": "Enter one Excel defined name per line. Studio analyzes the source and creates an input boundary report.",
  "待生成报告": "Report pending",
  "数值对账通过，分支验证未通过": "Values match, branch coverage is incomplete",
  "查看未覆盖的单元格，回到第 3 步补充情景或验证依据。": "Check the uncovered cells and return to Step 3 to add cases or evidence.",
  "数值对账通过，分支验证未通过。请在第 6 步查看缺口。": "Values match, but branch coverage is incomplete. Open Step 6 to inspect the gaps.",
  "运行本步后可在这里查看报告和复核记录。": "Run this stage to view its report and review history.",
  "报告已失效": "Report is stale",
  "请检查来源或上游版本，重新生成当前报告。": "Check the source and upstream revisions, then regenerate this report.",
  "请按复核意见修订后重新提交。原版本不能再次批准。": "Address the review comments and resubmit a revision. The original revision cannot be approved again.",
  "仅完成基线对账": "Baseline reconciled",
  "正式验收还需要已确认的完整变化场景矩阵。": "Formal acceptance also requires a confirmed scenario matrix with variations.",
  "报告未通过检查": "Report checks failed",
  "解决报告中的问题后重新运行。": "Resolve the reported issues and rerun the stage.",
  "设计草稿已生成": "Design draft ready",
  "输入边界已有确认记录": "Input boundary confirmation recorded",
  "请预览、核对并提交设计报告。": "Preview, verify, and submit the design report.",
  "准备语义映射后，预览并提交设计报告。": "Prepare the semantic mapping, then preview and submit the design report.",
  "待执行内部交付": "Internal delivery pending",
  "交付时会再次核验当前版本、审批和上游证据。": "Delivery rechecks the current revision, approvals, and upstream evidence.",
  "已记录复核结果": "Reviews recorded",
  "尚未核验全部依赖。运行下一步时会重新检查审批。": "Some dependencies remain unverified. Running the next stage rechecks approvals.",
  "交付已核验": "Delivery verified",
  "审批已核验": "Approvals verified",
  "可以进入下一步。": "You can proceed to the next stage.",
  "最终报告已完成审核。": "The final report has been reviewed.",
  "待人工确认": "Human confirmation required",
  "请核对当前版本和复核依据，再决定通过或退回。": "Check this revision and the review rationale before deciding whether to approve or return it.",
  "待 Codex 独立复核": "Independent Codex review required",
  "独立复核通过后才能人工批准。发现问题也可直接退回。": "A human can approve after an independent pass. You may return the report as soon as you find an issue.",
  "输入边界记录": "Input boundary record",
  "此处仅供查阅。请在当前设计版本上进行审批。": "Review this record here. Record approvals on the current design revision.",
  "从原工作簿新建转换": "Start a new conversion",
  "在独立目录重新提取工作簿并生成第 1 步报告。": "Extract the workbook into a separate project and generate the Stage 1 report.",
  "建立并验证索引": "Build and verify index",
  "读取已确认的第 1 步交接文件，生成索引和第 2 步报告。": "Read the approved Stage 1 handoff to create the index and Stage 2 report.",
  "生成新的第 2 步报告会使下游审批失效。": "A new Stage 2 report invalidates later approvals.",
  "准备源分析": "Prepare source analysis",
  "建立字段、依赖和执行计划并检查已索引的工作簿。": "Build the fields, dependencies, and execution plan and check the indexed workbook.",
  "提交输入边界": "Submit input boundary",
  "按指定的标量输出建立源输入目录。已有输入边界时可留空，重新提交同一范围。": "Catalog source inputs for the selected scalar outputs. Leave this blank to resubmit an existing input boundary.",
  "输出的 Excel 定义名称或单元格，每行一个": "Excel defined names or output cells, one per line",
  "新的输入边界需要单独审核，并会使下游审批失效。": "A new input boundary requires its own review and invalidates later approvals.",
  "准备语义映射": "Prepare semantic mapping",
  "输入边界已确认": "Input boundary confirmed",
  "建立本体": "Build ontology",
  "重新准备语义映射": "Rebuild semantic mappings",
  "从已检查的语义映射生成可编辑的本体草稿。": "Build an editable ontology from the checked semantic mappings.",
  "请先建立本体，再审阅模型设计。": "Build the ontology before reviewing the design.",
  "本体草稿已生成": "Ontology draft ready",
  "预览并提交设计报告。通过 Codex 复核和人工审批后进入第 4 步。": "Preview and submit the design report. Step 4 opens after Codex review and human approval.",
  "追踪公式依赖，检查语义映射，生成可编辑的本体草稿。": "Trace formulas and check semantic mappings to create an editable ontology.",
  "本体草稿 · 未提交": "Ontology draft · Not submitted",
  "正在生成本体草稿。": "Generating the ontology draft.",
  "按已确认的边界追踪公式、检查语义映射并生成可编辑的本体草稿。": "Trace formulas within the confirmed scope, check semantic mappings and create an editable ontology draft.",
  "设计预览缺少本体，请检查语义映射。": "The preview has no ontology. Check the semantic mappings.",
  "本体草稿与当前边界或设计不符，请重新生成。": "The ontology draft no longer matches the current scope or design. Regenerate it.",
  "根据已确认的输入边界追踪公式，分析公式族并检查映射草稿。": "Trace formulas from the confirmed input boundary, analyze formula families, and check the draft mapping.",
  "预览设计报告": "Preview design report",
  "验证当前设计草稿和已确认输入边界，生成报告预览。": "Check the design draft against the confirmed input boundary and generate a preview.",
  "提交设计报告": "Submit design report",
  "用当前设计草稿生成待审核的第 3 步报告。": "Generate the Stage 3 report from the current draft for review.",
  "提交新设计会使下游审批及已生效的交付失效。": "Submitting a new design invalidates later approvals and active delivery.",
  "生成 Python 模型": "Generate Python model",
  "Formualizer 数值试算": "Formualizer numerical preview",
  "对比已批准目标的数值，仅供预览。审批和生成继续使用 Python 追踪。": "Compare approved target values. Approvals and generation still use Python tracing.",
  "按已确认的设计检查接口、执行计划和独立模型。": "Check the interface, execution plan, and standalone model against the confirmed design.",
  "新模型需要重新审核和验证。": "The new model requires review and validation.",
  "用 Excel 对比保存情景": "Reconcile saved scenario in Excel",
  "仅核对工作簿保存情景。正式审核和交付还需要经确认的完整变化场景矩阵。": "Check the workbook's saved scenario. Formal review and delivery also require the complete confirmed matrix.",
  "将打开本机 Microsoft Excel 重新计算私有副本。": "This opens Microsoft Excel locally to recalculate a private copy.",
  "用 Excel 验证场景矩阵": "Reconcile scenario matrix in Excel",
  "逐一运行已确认的完整场景矩阵，对比 Python 和原生 Excel 的结果。": "Run each confirmed scenario and compare Python with native Excel.",
  "需要本机 Microsoft Excel。场景较多时可能耗时较长。": "This requires Microsoft Excel on this computer. Large matrices may take some time.",
  "准备交付候选包": "Prepare delivery candidate",
  "使用已确认的场景对比报告运行独立包，并送交审核。": "Run the standalone package with the confirmed reconciliation report and submit it for review.",
  "包版本": "Package version",
  "执行内部交付": "Execute internal delivery",
  "交付当前已审核的候选包并核对实际运行结果。": "Deliver the reviewed candidate package and verify its execution results.",
  "确认执行当前候选包的内部交付。": "Confirm internal delivery of the current candidate package.",
  "生成最终转换报告": "Generate final conversion report",
  "根据有效的交付、模型和验证记录生成最终报告。": "Generate the final report from the active delivery, model, and reconciliation records.",
  "转换工具": "Conversion tool",
  "转换目录已经存在。": "This conversion directory already exists.",
  "请选择 .xlsx 或 .xlsm 工作簿。": "Select an .xlsx or .xlsm workbook.",
  "新转换的输入目录只能包含所选工作簿。": "The input folder for a new conversion can contain only the selected workbook.",
  "正在提取工作簿。": "Extracting workbook.",
  "正在检查提取结果。": "Checking extraction results.",
  "正在封存源证据。": "Archiving source evidence.",
  "正在生成第 1 步报告。": "Generating the Stage 1 report.",
  "Studio 的工作目录必须位于当前转换内。": "The Studio working directory must be inside the current conversion.",
  "Studio 的分析证据目录必须位于当前项目内。": "The Studio evidence directory must be inside the current project.",
  "第 1 步交接文件中的目录无效。": "The Stage 1 handoff contains an invalid directory.",
  "第 1 步交接文件与已确认的源目录不匹配。": "The Stage 1 handoff differs from the approved source folder.",
  "正在建立源索引。": "Building the source index.",
  "正在验证索引及引用文件。": "Verifying the index and referenced files.",
  "第 2 步索引": "Stage 2 index",
  "正在绑定源分析与已确认的索引。": "Binding source analysis to the approved index.",
  "输入边界的源分析": "Input boundary source analysis",
  "索引已更新，请填写当前要转换的输出单元格。": "The index has changed. Enter the output cells for the current conversion.",
  "已提交的输出范围": "Submitted output scope",
  "已提交的输入目录": "Submitted input catalog",
  "请为每个输出填写一个不同的公式单元格或定义名称。": "Enter a different formula cell or defined name for each output.",
  "多个输出指向同一单元格。": "Multiple outputs point to the same cell.",
  "正在从输出反查输入并起草目录。": "Finding inputs from the outputs and preparing a draft catalog.",
  "正在验证输入边界。": "Verifying the input boundary.",
  "正在追踪已确认范围内的公式和源值。": "Tracing formulas and source values in the confirmed scope.",
  "正在分析公式族。": "Analyzing formula families.",
  "正在起草语义映射。": "Drafting semantic mappings.",
  "正在检查草稿能否覆盖已确认的范围。": "Checking that the draft covers the confirmed scope.",
  "正在准备设计草稿。": "Preparing the design draft.",
  "输入边界通过审核后，请先准备语义映射。": "Prepare the semantic mapping after approving the input boundary.",
  "设计缺少源分析目录。": "The design is missing its source analysis directory.",
  "设计必须引用当前工作流的源分析。": "The design must reference the current workflow's source analysis.",
  "正在导出已确认的工具接口。": "Exporting the confirmed tool interface.",
  "正在检查已有的生成计划。": "Checking the current generation plan.",
  "费率证据": "Rate evidence",
  "正在采集已确认的外部输入。": "Capturing the confirmed external inputs.",
  "需要与当前外部输入对应的追踪。": "A trace for the current external inputs is required.",
  "正在追踪将要生成的公式。": "Tracing the formulas to generate.",
  "已有实现映射": "Existing implementation mapping",
  "正在验证逻辑映射和执行计划。": "Verifying the logic mapping and execution plan.",
  "正在生成并试运行独立 Python 模型。": "Generating and test-running the standalone Python model.",
  "当前模型生成器需要至少一个指向结果单元格的 Excel 定义名称。请在第 3 步选择该名称。": "The generator needs an Excel defined name for at least one output cell. Select the name in Stage 3.",
  "第 4 步尚未包含已确认的变化场景矩阵。可以先核对保存情景，再回到第 3 步补齐场景。": "Stage 4 does not have a confirmed matrix yet. Reconcile the saved scenario or return to Stage 3 to finish the matrix.",
  "第 5 步尚未包含已确认的变化场景矩阵。可以先核对保存情景，再回到第 3 步补齐场景。": "Stage 5 does not have a confirmed matrix yet. Reconcile the saved scenario or return to Stage 3 to finish the matrix.",
  "异常分支验证记录": "Exception branch validation record",
  "正在运行完整 Excel 对照矩阵，所有场景通过后才生成报告。": "Recalculating the full matrix in Excel. A report is generated once all scenarios pass.",
  "当前模型已包含确认的场景矩阵，请运行场景矩阵验证。": "The model includes a confirmed matrix. Run matrix reconciliation.",
  "正在运行已保存情景的独立模型。": "Running the standalone model for the saved scenario.",
  "正在用 Excel 重新计算工作簿私有副本。": "Recalculating a private workbook copy in Excel.",
  "正在核对保存情景并生成基线报告。": "Reconciling the saved scenario and preparing the baseline report.",
  "第 5 步报告缺少已确认的基线请求。": "The Stage 5 report is missing a confirmed baseline request.",
  "第 6 步报告缺少已确认的基线请求。": "The Stage 6 report is missing a confirmed baseline request.",
  "旧版模型缺少分支覆盖记录。请先在第 3 步检查并提交设计，再重新生成第 5 步模型。": "The earlier model is missing branch coverage records. Check and submit the design in Step 3, then regenerate the model in Step 5.",
  "对照请求清单": "Comparison requests",
  "当前对比报告需要已绑定的基线请求。": "The reconciliation report needs its bound baseline request.",
  "正在打包，并用已确认的基线请求试运行。": "Packaging and test-running the model with the confirmed baseline request.",
  "当前转换不支持该操作。": "This conversion does not support that operation.",
  "未知转换操作。": "Unknown conversion operation.",
  "请输入有效的名称，不含路径": "Enter a valid name without a path.",
  "请选择步骤": "Select a stage.",
  "尚无可复核的有效报告": "No current report is available to review.",
  "继承的报告只读": "Inherited reports are read-only.",
  "复核期间报告发生变化，请重新打开当前版本": "The report changed during review. Open the current version and try again.",
  "未找到工作流项目": "Workflow project not found.",
  "工作流已发生变化，请刷新": "The workflow changed. Refresh Studio.",
  "请选择一个正式对账报告或当前失败任务。": "Select a formal reconciliation report or the current failed job.",
  "对账任务已失效，请重新执行或选择已保存的报告。": "This reconciliation job has expired. Run it again or select the saved report.",
  "对账证据已发生变化，请刷新。": "Reconciliation evidence changed. Refresh Studio.",
  "对账证据缺失或已发生变化，请刷新。": "Reconciliation evidence is missing or has changed. Refresh Studio.",
  "当前对账证据未绑定此业务输出。": "This output is unavailable in the selected reconciliation.",
  "当前项目没有正式 Excel 对账证据。": "This project has no formal Excel reconciliation evidence.",
  "对账报告已失效，请刷新。": "The reconciliation report is out of date. Refresh Studio.",
  "请选择当前报告中的一个情景。": "Select a case from the current report.",
  "保存情景没有独立回执可供选择。": "The saved scenario has no separate case receipt to select.",
  "项目会话已变更，请刷新页面": "The project session changed. Refresh Studio.",
  "当前工作台未启用项目查询。": "Project queries are unavailable in this Studio session.",
  "项目查询未授权或已失效，请重新勾选。": "Project access is off or has expired. Enable it again in Options.",
  "正在查看的报告仅供查阅。请打开当前报告后再复核或审批。": "The displayed report is available to browse. Open the current report to review or approve it.",
  "请从本机工作台操作": "Use the local Studio page for this action.",
  "核验期间输入发生变化，请重新核验": "Inputs changed during verification. Verify again.",
  "任务开始": "Task started",
  "请上传 .xlsx 或 .xlsm 工作簿": "Upload an .xlsx or .xlsm workbook.",
  "Excel 文件无效": "Invalid Excel file.",
  "项目目录已存在。请换一个新名称，原有工作簿和提取记录已保留。": "A project with this name exists. Choose another name. Its workbook and extraction records were kept.",
  "当前项目有任务正在执行": "A task is already running in this project.",
  "工作流或草稿版本冲突，请刷新后重试": "The workflow or draft changed. Refresh Studio and try again.",
  "缺少草稿": "Missing draft.",
  "找不到指定版本": "Version not found.",
  "正在核对审批记录、报告和上游证据": "Checking approvals, reports, and upstream evidence.",
  "不支持的请求": "Unsupported request.",
  "正在核验源文件、各步骤依赖和审批。大型模型可能需要几分钟。": "Verifying source files, stage dependencies, and approvals. Large models may take several minutes.",
  "不支持的工作流操作": "Unsupported workflow operation.",
  "表单字段无效": "Some form fields are invalid.",
  "请选择当前步骤的最新报告": "Select the latest report for this stage.",
  "核对最新报告并登记 Codex 独立复核结论": "Checking the latest report and recording the independent Codex review.",
  "证据不足，未写入审批": "Insufficient evidence to record a review.",
  "识别对象": "Discover objects",
  "复核本体": "Review ontology",
  "独立复核": "Independent review",
  "仅限本机访问": "Local access only.",
  "会话已变更，请刷新页面": "Your session changed. Refresh the page.",
  "请求为空或超出大小限制": "The request is empty or exceeds the size limit.",
  "请求格式无效": "Invalid request format.",
  "未知地址": "Unknown address.",
  "找不到 Codex CLI。请安装并运行 codex login。": "Codex CLI was not found. Install it and run codex login.",
  "Codex 等待超过 180 秒，请重试或缩小对象范围。": "Codex timed out after 180 seconds. Retry or select fewer objects.",
  "无法启动 Codex CLI，请检查安装。": "Could not start Codex CLI. Check the installation.",
  "Codex 登录已失效，请运行 codex login 后重试。": "Your Codex session expired. Run codex login and retry.",
  "Codex 达到额度或速率限制，请稍后重试。": "Codex reached a quota or rate limit. Try again later.",
  "Codex 无法连接，请检查本机网络后重试。": "Codex could not connect. Check your connection and try again.",
  "Codex 未能完成请求。请检查 CLI 版本、登录状态和网络。": "Codex could not complete the request. Check the CLI version, login, and network.",
  "Codex 未返回可读取的审阅结果。": "Codex returned an unreadable review result.",
  "所选对象不属于当前本体，请刷新后重选。": "The selected objects are outside the current ontology. Refresh and reselect.",
  "Codex 的回复缺少有效结论。": "Codex did not return a valid decision.",
  "请选择需要复核的工作流步骤。": "Select the workflow stage to review.",
  "当前步骤缺少完整且有效的产物。": "This stage needs a complete and current report.",
  "步骤报告已变化，请刷新后重新复核。": "The stage report changed. Refresh and review the current revision.",
  "Codex 正在独立复核当前步骤产物。": "Codex is independently reviewing this stage.",
  "未知的 Codex 操作。": "Unknown Codex operation.",
  "Codex 消息长度不能超过 4000 字符。": "Codex messages can be at most 4,000 characters.",
  "当前范围内没有可处理的对象。": "There are no eligible objects in the current scope.",
  "自动起草仅支持工作簿已保存的情景，不能忽略已确认的输入覆盖。": "Automatic drafts require the workbook's saved scenario and cannot bypass confirmed input overrides.",
  "草稿与当前本体不匹配": "The draft does not match the current ontology.",
  "需要本体对象": "Select an ontology object.",
  "对象、变更字段或理由无效": "The object, edited fields, or rationale are invalid.",
  "建议未引用当前对象的来源": "The suggestion does not cite a source for the current object.",
  "缺少修订时间": "Missing revision timestamp.",
  "只允许修改本体的业务说明": "Only the ontology's business descriptions can be edited.",
  "草稿版本冲突，请刷新后重试": "The draft changed. Refresh Studio and try again.",
};

const studioPatterns: [RegExp, string][] = [
  [/^第 (\d+)\/(\d+) 批已处理，新增 (\d+) 条待确认建议。$/, "Batch $1 of $2 processed. $3 new suggestions await review."],
  [/^偏移 (-?\d+)$/, "Offset $1"],
  [/^第 (\d+) 批暂时失败，稍后自动重试。(.+)$/, "Batch $1 failed temporarily. Retrying shortly."],
  [/^已处理 (\d+) 个对象，新增 (\d+) 条建议，共 (\d+) 条待确认。其中 (\d+) 个对象仍有字段缺少依据。未确认或提交任何修改。$/, "Processed $1 objects, with $2 new suggestions and $3 pending in total. $4 objects still have fields without enough evidence. Nothing was accepted or submitted."],
  [/^匹配到 (\d+) 个对象$/, "$1 matching objects"],
  [/^提交 (\d+) 个情景、(\d+) 个变化输入及 (\d+) 个固定源值。$/, "Submitting $1 cases, $2 variable inputs and $3 fixed values."],
  [/^(.+): Excel 输出 (.+) 必须是有限的数值标量，才能生成完整的对账报告。$/, "$1: Excel output $2 must be a finite numeric scalar for full reconciliation."],
  [/^矩阵情景 (.+) 的标识、类型或输入无效。$/, "Invalid case ID, type or inputs for $1."],
  [/^矩阵情景 (.+) 的分类与实际变动数不一致。$/, "Case $1 has a different number of changes than its type requires."],
  [/^矩阵情景 (.+) 与另一情景使用了相同输入。$/, "Case $1 duplicates another request."],
  [/^请先完成第 (\d+) 步的审批。$/, "Complete Stage $1 approvals first."],
  [/^请先完成第 (\d+) 步的内部交付。$/, "Complete Stage $1 internal delivery first."],
  [/^本机草稿 · (\d+) 次修订$/, "Local draft · $1 revisions"],
  [/^已保存 · 版本 (\d+)$/, "Saved · Version $1"],
  [/^(\d+) \/ (\d+) 步有审批记录$/, "$1 / $2 stages have recorded approvals"],
  [/^(\d+) \/ (\d+) 步已通过核验$/, "$1 / $2 stages verified"],
  [/^(\d+) \/ (\d+) 步已完成模拟审批$/, "$1 / $2 simulated approvals"],
  [/^使用当前目录筛选 · (\d+) 个对象$/, "Current filter · $1 objects"],
  [/^正在运行 (.+)。$/, "Running $1."],
  [/^请选择单个公式单元格或全局定义名称 · (.+)$/, "Choose one formula cell or a global defined name · $1"],
  [/^请选择单个公式单元格 · (.+)$/, "Choose one formula cell · $1"],
  [/^请选择不同的公式输出 · (.+)$/, "Choose distinct formula outputs · $1"],
  [/^找不到工作表 · (.+)$/, "Worksheet not found · $1"],
  [/^请填写(.+)。$/, "Enter $1."],
  [/^一次最多选择 (\d+) 个有效对象。$/, "Select at most $1 eligible objects."],
  [/^Codex 正在处理 (\d+) 个对象（(\d+)\/(\d+) 批）。$/, "Codex is reviewing $1 objects (batch $2 of $3)."],
  [/^撤回第 (\d+) 次修改$/, "Undo edit $1"],
  [/^当前设计中找不到 (.+)$/, "The current design does not contain $1"],
  [/^已导出 (\d+) 个对象的发现任务。交给受信任的 Agent 分析，再导入建议。$/, "Exported a discovery task for $1 objects. Have a trusted agent analyze it, then import its suggestions."],
];

function t(zh: string, en?: string): string {
  if (studioLocale === "zh-CN" || !zh) return zh;
  if (en !== undefined) return en;
  if (Object.hasOwn(studioStrings, zh)) return studioStrings[zh];
  for (const [pattern, value] of studioPatterns) if (pattern.test(zh)) return zh.replace(pattern, value);
  return zh;
}

function trStatus(s: string): string {
  return studioLocale === "en" ? t(s).split(" · ").map(part => t(part)).join(" · ") : s;
}

const ontologyTerms:Record<string,[string,string]>={
  native:["原生工作流","Native workflow"],production:["正式项目","Production"],
  calculation:["计算","Calculation"],inputs:["输入","Inputs"],number:["数值","Number"],
  boolean:["布尔值","Boolean"],text:["文本","Text"],unknown:["未知","Unknown"],
  request:["可变输入","Variable input"],fixed_source:["固定来源","Fixed source"],unclassified:["待分类","Unclassified"],
  review:["待复核","Review required"],scalar:["标量","Scalar"],table_map:["表格映射","Table mapping"],
  divide:["除法","Division"],multiply:["乘法","Multiplication"],add:["加法","Addition"],subtract:["减法","Subtraction"],
  if:["条件判断","Condition"],iferror:["出错时替代","Error fallback"],sum:["求和","Sum"],min:["最小值","Minimum"],
  max:["最大值","Maximum"],discount:["折现","Discount"],lookup:["查表","Lookup"],name:["名称引用","Name reference"],
  cell:["单元格引用","Cell reference"],transpose:["转置","Transpose"],negative:["取负","Negation"],
  literal:["常量","Constant"],unsupported:["暂不支持","Unsupported"],
  "unconfirmed row axis":["行的业务含义待确认","Row meaning needs confirmation"],
  "unresolved upstream":["上游计算仍需核对","Upstream calculations need review"],
  "incomplete formula coverage":["公式覆盖不完整","Incomplete formula coverage"],
  "unmapped source read":["存在未映射的来源","Unmapped source reference"],
  "unresolved cycle or forward dependency":["循环或前向依赖待核对","Unresolved cycle or forward reference"]
};
const classificationNotes:Record<string,string>={
  "Retained the Step 3 method.":"沿用第 3 步的计算方法。",
  "Formula templates apply along the declared source rows.":"公式模板沿声明的源表行应用。",
  "Direct reads of this object use earlier source rows.":"对该对象的直接引用来自源表的前序行。",
  "Feedback requires ordered evaluation along source rows.":"存在递推依赖，须按源表行顺序计算。",
  "A formula program contains a lookup or match operator.":"公式包含查找或匹配运算。",
  "An Excel reduction consumes a range.":"Excel 聚合运算读取一个单元格区域。",
  "One formula produces one declared cell.":"一个公式生成一个已声明的单元格。",
  "Uses declared and statically resolved formula dependencies, including guards.":"依据已声明和静态解析出的公式依赖，包括条件判断。",
  "Unowned reads are blank in the verified workbook and outside the declared inputs.":"未归属对象的引用在已核验工作簿中为空，且位于已声明输入之外。",
  "An index axis is declared for the source rows.":"源表行已声明索引轴。",
  "Step 3 declares the projection time origin.":"第 3 步已声明投影时间起点。",
  "Same-row formula reads align with a checked projection series.":"公式的同行引用与已核验的投影序列对齐。",
  "Same-row formula reads align with a checked table index.":"公式的同行引用与已核验的表格索引对齐。",
  "Verify Excel condition and error behavior before changing evaluation.":"更改计算前须核对 Excel 的条件判断和错误处理。",
  "Resolve Excel name bindings before changing how dependencies are evaluated.":"更改依赖的计算方式前须确认 Excel 名称绑定。",
  "Verify runtime reference targets before changing evaluation order.":"更改计算顺序前须核对运行时引用指向的位置。",
  "No checked case observed this object.":"已核验的情景均未触发该对象。",
  "A cycle spans multiple objects and needs its full schedule checked.":"循环依赖涉及多个对象，须核对完整计算顺序。",
  "A single source extent and formula templates are required.":"需要单一来源区域和公式模板。",
  "A formula has an unsupported operator.":"公式包含暂不支持的运算。",
  "An upstream object's dimensions or dependencies are unresolved.":"上游对象的维度或依赖关系待确认。",
  "Feedback ordering is unresolved.":"递推计算顺序待确认。",
  "A computed reference can select coordinates outside the observed reads.":"计算得到的引用可能指向已观察范围之外的单元格。",
  "Physical source rows have no verified projection-time alignment.":"源表行与投影时间的对应关系尚未核验。",
  "An unsupported formula can introduce unresolved dependencies.":"暂不支持的公式可能引入未确认的依赖。",
  "The checked traces contain a read without a closed object binding.":"已核验的计算轨迹中有引用尚未绑定到明确的对象。",
  "A traced upstream object has unresolved dimensions or bindings.":"计算轨迹中有上游对象的维度或绑定待确认。",
  "The observed source rows have no verified projection or index alignment.":"已观察到的源表行与投影时间或索引的对应关系尚未核验。",
};
function classificationNote(s:string) {
  if (studioLocale==="en") return ontologyTerm(s);
  if (Object.hasOwn(classificationNotes,s)) return classificationNotes[s];
  const label=(axis:string)=>axis==="projection-period"?"投影期":"年龄索引";
  return ontologyTerm(s)
    .replace(/^(\d+) formula template\(s\) cover (.+)\.$/,"$1 个公式模板覆盖 $2。")
    .replace(/^A single TRANSPOSE produces the declared (\d+ × \d+) block\.$/,"一次 TRANSPOSE 运算生成声明的 $1 区域。")
    .replace(/^A labeled (projection-period|age-index) grid at (.+) aligns to the fills\.$/,
      (_,axis,cell)=>`${cell} 处标明的${label(axis)}网格与公式填充范围对齐。`)
    .replace(/^The source column shares the labeled (projection-period|age-index) header at (.+)\.$/,
      (_,axis,cell)=>`来源列使用 ${cell} 处标明的${label(axis)}表头。`);
}
function ontologyTerm(s:string) {
  const pair=Object.hasOwn(ontologyTerms,s)?ontologyTerms[s]:undefined;
  if (pair) return t(...pair);
  return studioLocale==="en"?s:s.replace("unsupported function or arity:", "不支持的函数或参数个数");
}

// Translate only visible AI feedback. The original text remains the edit and approval record.
const translated=new Map<string,string>();
const visibleFeedback=new Set<HTMLElement>();
let translating=false, watchScheduled=false;
const feedbackObserver=new IntersectionObserver(entries=>{
  for (const entry of entries) {
    const el=entry.target as HTMLElement;
    if (entry.isIntersecting) visibleFeedback.add(el);
    else visibleFeedback.delete(el);
  }
  void translateVisible();
});
function feedback(text:string,rich=false):string {
  if (!text) return "";
  const original=rich?markdown(text):esc(text);
  const foreign=studioLocale==="en"?/[\u3400-\u9fff]/.test(text):
    !/[\u3400-\u9fff]/.test(text) && /[a-z]{2,}\s+[a-z]{2,}/i.test(text);
  if (!live?.project || !foreign || data.mode==="synthetic_fixture") return original;
  if (!watchScheduled) {
    watchScheduled=true;
    requestAnimationFrame(()=>{
      watchScheduled=false;
      document.querySelectorAll<HTMLElement>("[data-feedback]:not([data-watching])").forEach(el=>{
        el.dataset.watching="1";
        feedbackObserver.observe(el);
      });
    });
  }
  const wrap=rich?"div":"span";
  return `<${wrap} data-feedback="${esc(text)}" lang="${studioLocale}">${t("正在翻译…","Translating…")}</${wrap}>`;
}
async function translateVisible() {
  if (translating) return;
  const locale=studioLocale;
  const key=(s:string)=>locale+"\n"+s;
  const items=new Set<string>();
  let length=0;
  for (const el of visibleFeedback) {
    if (!el.isConnected || el.lang!==locale) {
      visibleFeedback.delete(el);
      feedbackObserver.unobserve(el);
      continue;
    }
    const s=el.dataset.feedback;
    if (!translated.has(key(s)) && !items.has(s) && items.size<16 && length+s.length<=24000) {
      items.add(s);
      length+=s.length;
    }
  }
  const texts=[...items];
  translating=true;
  try {
    if (texts.length) {
      const reply=await api<{translations:string[]}>("/api/translate",{project:live.project,locale,texts});
      texts.forEach((s,i)=>translated.set(key(s),reply.translations[i]));
    }
  } catch { /* Preserve an accessible original if the local Codex service is unavailable. */ }
  finally { translating=false }
  for (const el of visibleFeedback) {
    const s=el.dataset.feedback, value=translated.get(key(s));
    if (el.lang!==locale || (!value && !items.has(s) && s.length<=24000)) continue;
    visibleFeedback.delete(el);
    feedbackObserver.unobserve(el);
    const render=(v:string)=>el.tagName==="DIV"?markdown(v):esc(v);
    const toggle=document.createElement("button");
    toggle.type="button";
    toggle.className="link";
    let original=false;
    const draw=()=>{
      el.innerHTML=value?render(original?s:value):t("暂时无法翻译。","Translation unavailable.")+" "+render(s);
      if (value) {
        toggle.textContent=original?t("查看译文","Translation"):t("查看原文","Original");
        el.append(" ",toggle);
      }
    };
    toggle.onclick=()=>{original=!original;draw()};
    draw();
  }
  if (visibleFeedback.size) void translateVisible();
}

// Translate literal HTML labels while leaving interpolated workbook evidence intact.
function ui(chunks: TemplateStringsArray, ...values: unknown[]): string {
  const label = (s: string) => {
    const raw = s.trim();
    const translated = t(raw);
    return translated === raw ? s : s.replace(raw, () => esc(translated));
  };
  return chunks.map((chunk, index) => (studioLocale === "zh-CN" ? chunk : chunk
    .replace(/((?:aria-label|placeholder|title)=")([^"]*)"/g, (_all, start: string, value: string) => start + label(value) + '"')
    .replace(/<[^>]*(?:>|$)|[^<>]+/g, part => part.startsWith("<") ? part : label(part)))
    + (index < values.length ? String(values[index]) : "")).join("");
}

function studioPreferences(update: () => void) {
  const text = new Map<Text, string>(), attrs: {el: Element; name: string; value: string}[] = [];
  const reader = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
  while (reader.nextNode()) {
    const node = reader.currentNode as Text;
    if (node.parentElement?.tagName !== "SCRIPT" && Object.hasOwn(studioStrings, node.data.trim())) text.set(node, node.data);
  }
  for (const el of document.body.querySelectorAll("[aria-label],[placeholder]")) for (const name of ["aria-label","placeholder"]) {
    const value = el.getAttribute(name);
    if (value && Object.hasOwn(studioStrings, value)) attrs.push({el, name, value});
  }
  const language = $<HTMLButtonElement>("studio-language"), theme = $<HTMLButtonElement>("studio-theme");
  function apply() {
    document.documentElement.lang = studioLocale;
    document.documentElement.dataset.theme = studioTheme;
    const languageLabel = studioLocale === "en" ? "切换到中文" : "Switch to English";
    language.textContent = studioLocale === "en" ? "中文" : "EN";
    language.lang = studioLocale === "en" ? "zh-CN" : "en";
    language.title = languageLabel;
    language.setAttribute("aria-label", languageLabel);
    const themeLabel = studioTheme === "dark" ? t("切换浅色模式", "Switch to light mode") : t("切换深色模式", "Switch to dark mode");
    theme.title = themeLabel;
    theme.setAttribute("aria-label", themeLabel);
  }
  function translateChrome() {
    for (const [node, original] of text) node.data = original.replace(original.trim(), () => t(original.trim()));
    for (const {el, name, value} of attrs) el.setAttribute(name, t(value));
  }
  function store() {
    try { localStorage.setItem(studioPreferencesKey, JSON.stringify({locale: studioLocale, theme: studioTheme})); }
    catch { /* Apply the choice for the current page. */ }
  }
  function changeLanguage(next:StudioLocale) {
    if (studioLocale===next) return;
    studioLocale=next;
    apply();
    translateChrome();
    update();
    document.dispatchEvent(new CustomEvent("studio-language-change"));
  }
  language.onclick = () => {
    changeLanguage(studioLocale==="en"?"zh-CN":"en");
    store();
  };
  window.addEventListener("storage",event=>{
    if (event.key!==studioPreferencesKey || !event.newValue) return;
    try {
      const {locale,theme}=JSON.parse(event.newValue);
      if (theme==="light" || theme==="dark") studioTheme=theme;
      if (locale==="en" || locale==="zh-CN") changeLanguage(locale);
      apply();
    } catch { /* Ignore incomplete preferences from another tab. */ }
  });
  theme.onclick = () => {
    studioTheme = studioTheme === "dark" ? "light" : "dark";
    store();
    apply();
  };
  apply();
  translateChrome();
}
