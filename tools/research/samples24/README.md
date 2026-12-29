# 24 份合成 Excel 样本

[排行榜](https://ferryhe.github.io/excel_to_act/?group=synthetic24) · [改进前后对比](after118/README.md) · [最新逐文件对比](after118/report.md) · [最新逐轮测量](after118/measurements.json) · [许可清单](catalog-export.json)

## #118 合并后

[新版测量](after118/README.md)使用 `fa6eab6` 的 Python 追踪求值入口。四款工具重新运行全部 24 份样本。按原参考，项目通过 16,458 / 16,475 格，整份全对 18 / 23，改值恢复 10 / 10，移走工作簿后的独立包通过 18 / 23。第 11 份的桌面 Excel 补测与原参考分列，第 12 份的独立包通过全部 14,501 格。可选 Rust 批算依赖预先批准的场景，未混入本次从工作簿开始的计时。

## #101–108 合并后

[历史榜单](https://ferryhe.github.io/excel_to_act/?release=2026-12-28.3&group=synthetic24) · [对比报告](after108/README.md) · [逐文件结果](after108/report.md) · [逐轮数据](after108/measurements.json)

在同一台机器上重新运行 24 份文件和四款工具。本项目的正确格数从 14,950 升到 15,879，整份全对从 11 份升到 18 份。10 份改值与恢复全部通过，移走工作簿后能独立运行且全对的 Python 包从 11 份增到 17 份。仍有 596 格没有有效结果，其中 579 格在第 11 份。Formualizer 仍以 16,289 格领先。

新版速度榜覆盖四方全对的 12 份文件，含新增的第 7 份。前后对比固定使用两次都全对的 11 份。本项目在这 11 份上的重复耗时从 30.16 增至 33.90 ms，文件峰值内存中位数从 56.34 增至 57.86 MiB。大表与部分通过的文件单列在[对比报告](after108/README.md)。

## #100 基线

[历史榜单](https://ferryhe.github.io/excel_to_act/?release=2026-12-28.2&group=synthetic24) · [逐文件对比](report.md) · [逐轮测量](measurements.json)

Formualizer 完整通过 18 份，在 10 次改值与恢复中全部通过。它在重复公式和共享公式样本中全对。文本比较由 formulas 领先，761 格中通过 690 格。formulas 在最大的共享公式样本上超过 180 秒，该文件的 14,501 格均未计为通过。不能把超时解释为逐格算错。

本项目在 11 份文件中完成了整份求值和脱离原表运行。维护试验有 7 份通过，另外 3 份受 ROWS 和结构化表引用限制。重复公式文件的独立生成还受 SUMIFS 限制，共享公式文件受 COUNTIF 限制。上述结果仅对应本次指定入口和样本。

## 公开范围

2026-12-28 按固定提交逐文件核对。SheetGraph 的 4 份和 Formualizer 的 14 份选用双许可中的 MIT，Excel-twin 的 6 份采用 MIT。保留三份完整许可和署名。许可仅覆盖清单内核过的具体文件，不推及上游其他工作簿、外部数据或依赖。重新分发时须附相应许可。

对照生成脚本重建并比对工作表的公式、类型和非空值。SheetGraph 的两张内嵌小图和合成 VBA 项目另做二进制比对。Formualizer 的三份 golden 样本同时检查对应的 gen_*.py、xlsxmini.py 和生成结果。ZIP 变体核对表格内容，info_zip 使用同源 openpyxl 基表比对，未复刻 Info-ZIP 封装。Excel-twin 的特殊命名空间、无效文件和文本等号样本核对包内原始内容或字节。未发现需另行授权的第三方数据。清单通过 #92 的逐文件许可绑定导出，允许本地测试、汇总发布和原件再分发。

仓库保存的是按 SHA-256 核过的上游原件，后缀加 .fixture 防止意外启动。**请勿直接启用宏、连接或外链。** 第 2 份含模拟连接，第 3 份含外链，第 4 份含合成宏。第 21 份只有 512 字节的模拟 OLE 文件头，专测无效输入。

## 实测方法

- 使用 Windows x64、Intel Core Ultra 7 265KF、Python 3.11.9、Excel 16.0 build 20625。主项目基线为 eb39156，两次复测分别为 8a9df06 和 fa6eab6。使用 #93 的三款固定版本参考工具。环境变量限制常见并行库为一个线程。文件和工具顺序固定，每对单独启动子进程，依次运行。
- 共 16,478 个公式坐标。第 2 份 Calc!B4 和第 3 份 Summary!B4、B5 依赖未提供给引擎的外部数据，保留尝试，排除出逐格分母。这两份不能算整份通过。第 21 份单列打开时是否拒绝，不参与公式计分。其余目标包括数组锚点和共享公式从属格，不扩展到无公式的溢出格。只测试公式语义，不测试 UI 控件、图表或实际 VBA 执行。
- 第 1、5、6、9、10、13–19 份使用禁用宏、事件和链接更新的桌面 Excel 全量重算。第 2–4 份从合成逻辑独立推导，含手算 Margin 预期值。Excel 拒绝打开的第 7、8 份按两个日期基准计算，第 11、12 份采用经重建核对的上游 Python 独立计算结果。第 20、22–24 份按生成器中的简单算式核对。布尔、字符串、Excel 错误分别匹配，数值相对和绝对容差均为 1e-9。Pycel 的标准错误字符串按错误处理。空字符串与缺失分开。
- 统一删除临时副本中公式的缓存值，其他输入保持原样。第 10–12、16、19、20、22–24 份因此重封装。每轮重新打开、构建、求值、读取并规范化全部目标。本项目使用 Step 3 FormulaEvaluator，Formualizer 执行 evaluate_all，formulas 构建并计算图，Pycel 按目标求值。不含启动、引擎导入、垃圾回收和参考核对，包含延迟初始化。首次单列，后五次取中位数。每对限时 180 秒。只有六轮稳定且正确的单元格计为通过。超时和异常没有完成耗时，未返回的目标仍计入分母。
- 排名只用四方全部通过的相同工作簿。按轮求和后取中位数，加速比为本项目合计耗时除以对应引擎合计耗时。每 5 ms 采样子进程树工作集，包含启动和依赖，截止最后一轮读回，可能漏掉短峰值。内存榜为共同文件各自峰值的中位数，范围为最小至最大。第 13–18 份为同一计算模型的六个容器变体，文件数不代表独立模型数。
- 代码质量用可复验的维护和独立运行测试衡量。第 1、5、6、9、13–18 份各改一个输入再恢复，三个状态均须全对。本项目复用相同映射和公式程序，通过 Step 4 生成函数回放，其他三款使用各自已有模型的输入接口。独立运行另测 23 份工作簿，移除临时工作簿后以隔离解释器运行生成包，全格核对。前两版使用逐格变量。#118 合并后复跑会合并列内连续复制的公式，并显式映射命名引用和数组跟随格，原目标分母不变。参考工具按求值接口接入，未测独立导出，不打主观源码分。

## 复跑

在仓库根目录使用已安装主项目、openpyxl、pywin32 和 psutil 的 Python 3.11。需要 Windows 桌面 Excel。另建专用环境安装参考引擎。选择新的仓库外工作目录，换环境或版本请新建目录，避免续用已有测量。

~~~powershell
$work = Join-Path $env:TEMP ("excel24-" + [guid]::NewGuid())
python -m venv "$work-ref"
$ref = "$work-ref/Scripts/python.exe"
& $ref -m pip install -r tools/research/issue93/requirements.txt
python -m tools.research.samples24.reference $work
python -m tools.research.samples24.benchmark $work $ref
python -m tools.research.samples24.quality $work
python -m tools.research.samples24.summarize $work
~~~

工作目录保留参考记录和日志。仅汇总文件 measurements.json 和 report.md 供核对后发布。页面构建方法见[实测档案](../issue95/README.md)。

现有 #100 报告保留原样。Formualizer 双路径和第 12 份配对复跑见 [#101 试验](../issue101/README.md)。

### 第 11、12 份的桌面 Excel 补充验证

在上述 Windows 环境中，从仓库根目录运行以下命令。使用新的仓库外目录，保留工作簿和逐格记录在本机。

~~~powershell
python -m tools.research.samples24.native_replay (Join-Path $env:TEMP ("excel-replay-" + [guid]::NewGuid()))
~~~

桌面 Excel 拒绝直接打开这两份原始容器。脚本清除公式缓存，用项目的读取器展开共享公式，另存可打开的副本。在禁用宏、事件和链接更新的 Excel 实例中，依次重算原值、改值和恢复值。直接求值和移走工作簿后的独立 Python 包各核对全部目标。每个状态重新生成独立包。第 11 份同时调整租金、业态和初始现金流，第 12 份把窗口长度从 6 改为 3。

第 11 份的 `Returns!F4` 为 `=1/0`。桌面 Excel 对 `Returns!J4` 的 `ROUND(XIRR(...),6)` 返回 `#DIV/0!`，上游生成器记录的是 `#VALUE!`。两种错误仍严格区分。桌面 Excel 对照和原排行榜各自使用原有参考，分别报告。第 12 份的 14,501 个原值在两种参考中一致，独立包还会核对两组数组的六个跟随格是否完整映射。

## 逐文件依据

文件名链接固定版本原件，项目名链接生成脚本，许可链接本地完整声明。

|序号|原件|生成脚本|许可|SHA-256|
|---|---|---|---|---|
|1|[Other.xlsx](https://github.com/asharma327/sheetgraph/blob/c137e61727dbfd7057ce2718d332c4b1e364d30b/tests/fixtures/Other.xlsx)|[sheetgraph](https://github.com/asharma327/sheetgraph/blob/c137e61727dbfd7057ce2718d332c4b1e364d30b/tests/fixtures/make_audit.py)|[MIT](fixtures/sheetgraph/LICENSE-MIT)|b42753d0651e30aea6b0b9e51dec55addfdfa6a8e3f09941ddc649eacb52b5fe|
|2|[audit.xlsx](https://github.com/asharma327/sheetgraph/blob/c137e61727dbfd7057ce2718d332c4b1e364d30b/tests/fixtures/audit.xlsx)|[sheetgraph](https://github.com/asharma327/sheetgraph/blob/c137e61727dbfd7057ce2718d332c4b1e364d30b/tests/fixtures/make_audit.py)|[MIT](fixtures/sheetgraph/LICENSE-MIT)|663bcc42b374588eb540c81c370c107000fbb117e3f80a012db1b92766ee7228|
|3|[features.xlsx](https://github.com/asharma327/sheetgraph/blob/c137e61727dbfd7057ce2718d332c4b1e364d30b/tests/fixtures/features.xlsx)|[sheetgraph](https://github.com/asharma327/sheetgraph/blob/c137e61727dbfd7057ce2718d332c4b1e364d30b/tests/fixtures/make_features.py)|[MIT](fixtures/sheetgraph/LICENSE-MIT)|e221b200c5308d90baa2ba88d4c451b9882e7919ebec8b953187eee1c85a1b94|
|4|[macros.xlsm](https://github.com/asharma327/sheetgraph/blob/c137e61727dbfd7057ce2718d332c4b1e364d30b/tests/fixtures/macros.xlsm)|[sheetgraph](https://github.com/asharma327/sheetgraph/blob/c137e61727dbfd7057ce2718d332c4b1e364d30b/tests/fixtures/make_macros.py)|[MIT](fixtures/sheetgraph/LICENSE-MIT)|f97cf472d32b4539e33bcee32809faaf244f3dc9d729f5b38ffa399033c2ef58|
|5|[controls.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/controls.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|04f53bb86b21c268bcb5a8cd6d091677186ce1ea378e36e0e44899362d14c60c|
|6|[controls_plain.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/controls_plain.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|af8be8e3cd31b4d098912ca3764e5edb8d3f7ff28beed136a1a6d34f9b39c449|
|7|[date1900_x15.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/date1900_x15.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|22f6752cfd1787205c1ea0085471665b47a964a5a3f86213feaba9276228262b|
|8|[date1904_x15.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/date1904_x15.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|da7083354be5e46a719928720e6808f40e0b0fb384fe9fa070b8f2e344f0232e|
|9|[tables_xr.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/tables_xr.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/excel_extensions/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|7d0c268201e07fc7f2fdd6a6358f79df249f6a22b58bc6cadf7c237b0a5ed8ba|
|10|[excel_text_comparison.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/golden/excel_text_comparison.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/golden/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|056935eec1dfc8faccf5640731dd1866b013c9dd0ccd0904832f1f2fa0d09f63|
|11|[repeated_formula_families.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/golden/repeated_formula_families.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/golden/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|35cccc5d931f1c0051503a76142ca85a49437b05ecbbd35727cdb785586b93f4|
|12|[shared_formula_loading.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/golden/shared_formula_loading.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/golden/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|ba6524cc9d3b220281042c44314ab5a169892e2a494e6eeeed7b592ca929bb5d|
|13|[descriptor_unsigned.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/descriptor_unsigned.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|4d2cb83428842bb496e1aded26f21b6544b11c1bba2f450a9757159bc35555ce|
|14|[excel_growth_hint.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/excel_growth_hint.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|2753d370005c977694287fa41a7c018c1b21d42356c2871b4aaf51e9e56f52fe|
|15|[info_zip.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/info_zip.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|1d607a91f1607e2697224bd858edeb1a39d1b7bb92e30bac412948672f0bae44|
|16|[libreoffice.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/libreoffice.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|3d3ffe2a8d87529464519f6b79ceffda3e6213f4fd86a013aed1bd21fe8d9f6a|
|17|[ntfs_times.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/ntfs_times.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|e1fd96073c473c54f3f9ad3e07988bdb99605088c7f9893b9c6238d8f0631f65|
|18|[openpyxl.xlsx](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/openpyxl.xlsx)|[formualizer](https://github.com/PSU3D0/formualizer/blob/8acc18ce5fe973333daad9ff05ecac34b98c2b56/crates/formualizer-workbook/tests/fixtures/zip_containers/generate.py)|[MIT](fixtures/formualizer/LICENSE-MIT)|9c511b6175a5ea96c09642626cc60f61703eff7702f8c687e2053693574ce804|
|19|[mistakes.xlsx](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/lint/mistakes.xlsx)|[excel-twin](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/lint/make.py)|[MIT](fixtures/excel-twin/LICENSE)|7a39184fe12d67c086f91e197d7edadbcfd41bc8f71b324e9417c62208b8d550|
|20|[backslash.xlsx](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/backslash.xlsx)|[excel-twin](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/make.py)|[MIT](fixtures/excel-twin/LICENSE)|8c9f18ce5fa2f0b5273293dd3def5af38bc41236adc9931c0712d2bce1a5781f|
|21|[encrypted.xlsx](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/encrypted.xlsx)|[excel-twin](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/make.py)|[MIT](fixtures/excel-twin/LICENSE)|a899fb4496afa7230c378d5be03cf3461990994993110fd2dad3257111081275|
|22|[prefixed.xlsx](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/prefixed.xlsx)|[excel-twin](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/make.py)|[MIT](fixtures/excel-twin/LICENSE)|fb6b379a388963c43c37b66792f03bd22bbcb57c971bf0ead72cdaeab3427d67|
|23|[strict.xlsx](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/strict.xlsx)|[excel-twin](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/make.py)|[MIT](fixtures/excel-twin/LICENSE)|399be98599ee09c8bc1d7f33585f960882646b5c990c9c46dcf26d2bc4ea0d26|
|24|[text_equals.xlsx](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/text_equals.xlsx)|[excel-twin](https://github.com/D0M3N1C0X/excel-twin/blob/e26e46f5563dd54a15d325dfb499aaf9e39a4bf9/tests/fixtures/odd/make.py)|[MIT](fixtures/excel-twin/LICENSE)|b0673363bcfb54e2c91681f0239dc2e0d6632a39169123e4182fd1ba75c638b0|
