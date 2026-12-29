# report

Phase 1 reports: model health, coverage, unsupported feature list, module breakdown, source-map summaries, and audit-ready Markdown/HTML.

## Formula capabilities

这份本地报告扫描 `.xlsx` 或 `.xlsm` 中每张工作表的公式格，包括隐藏工作表、共享公式从属格和数组锚点。它读取公式文本和工作簿源值，不启动 Excel、不运行生成程序、不读取公式缓存作为输入。条件表达式的各个分支都参与扫描。默认无网络调用，也无审批、生成或发布操作。

```python
from excel_to_act.report.capabilities import capability_report

report = capability_report("model.xlsx", targets=["Model!D12"],
                           selector="Model!B1", bounds=(1, 30000))
```

```sh
excel-to-act capabilities model.xlsx
excel-to-act capabilities model.xlsx --target 'Model!D12' --selector 'Model!B1' --selector-min 1 --selector-max 30000
```

重复 `--target` 可检查多个单元格。未提供目标时，报告仍扫描整份工作簿，并将目标范围记为 `unspecified`。选择器须同时提供一对闭区间整数上下限，CLI 请填写 `1` 这样的整数字面文本。这是专用路径的筛查参数，实际输入限制仍由生成的包负责检查。

可在原生项目工作台的项目选择器旁打开**公式能力**。页面按需扫描该版本的封存工作簿，并显示汇总、缺口和地址示例。项目或工作簿变更后，按页面提示刷新或重新提取。MCP 的 `read_formula_capabilities` 使用同一份 `excel.formula_capabilities.v1` JSON，默认扫描当前项目的封存工作簿。用 `workflow_status` 获取当前 `binding.manifest` 后可把它传给查询以固定版本。以下参数可省略，也可用 `{}` 得到工作台的默认报告。

```json
{
  "targets": ["Model!D12"],
  "selector": "Model!B1",
  "bounds": [1, 30000]
}
```

MCP 沿用工作台的项目授权。只有明确调用查询才将报告返回给 MCP 客户端。报告可能包含内部工作表名称和地址，请按模型数据权限处理。

- `coverage` 单列工作簿、工作表、公式格、已解析及未解析公式格。`expressions` 统计完整可解析树中的所有节点，`recovered_expressions` 统计从不完整树里恢复的节点。数组锚点计入公式格，声明范围内的跟随格单列。报告范围限于工作表公式，计算名称、条件格式或宏的规则不当作工作表公式格。
- `operations` 列出识别到的函数、运算符、引用和数组等用量。未完整解析的公式另外列出可识别的函数及运算符词元。`gaps` 按后端、原因和操作列出问题。同一公式可出现多个问题，每组最多给出五个不同地址。无法解析、找不到绑定或缺少类型信息时，报告保留 `unverified` 标记。
- `A1#` 溢出引用的实际范围和 Excel 公式里的 `#REF!` 缺失引用均记为未验证。同式可识别的分支仍计入用量。普通 `A1:A2` 的 `:` 计入运算符用量，整个区域在公式树中仍为一个引用节点。
- `backends.*.formula_cells` 的分母是整份工作簿的公式格。`selected_targets` 从明确给出的目标及其可静态追踪的依赖筛查，以提供的目标个数为分母。缺单元格、数组跟随格和直接源值另计。`supported` 表示静态表达式与可见输入符合已检查的限制。动态引用、实际分支、审批、设备和运行需要各自的证据。
- 报告分别检查模块化 Python、通用 Rust、专用 Python/Rust 选择器、CUDA 设备与混合 CPU。CUDA 的两个统计表示各自能处理哪些表达式。实际混合执行仍需分区及跨情景调度。项目 Ruby 记为 `not_integrated`。`code_generation`、`independent_run`、`reconciliation` 分别记录生成、独立运行和对账状态。这份扫描不尝试生成程序，后两项记为 `unverified`。
- 选择器路径会检查直接 `INDEX` 位置是否超出静态表，以及除法和 `MOD` 是否使用固定零除数。对选择器的直接比较可以缩小同一公式内 `IF` 分支的范围。计算得到的索引或除数和未核实的跨格分支保护需要进一步验证。工作表循环会阻止专用选择器，其他路径仍需核实活动分支及迭代设置。
- 选择器的幂运算可按固定值、选择器范围或加减一个固定值判断有限实数结果。已知会触发负底数小数次幂、零的负次幂或溢出的范围标为不支持。更复杂的底数、指数或守卫仍需验证。
- `workbook.sha256` 标识输入版本。复扫相同文件和参数得到相同 JSON，无时间戳和本机路径。冻结样本的历史对账适用于对应的输入与目标。请以实际对账为准，勿用 `supported` 数替代实测通过数。
