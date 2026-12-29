# Excel 转换与计算早期对照

当前榜单见[统一性能测试](../uniform/README.md)。以下是直接求值、改值和早期独立运行的基线。

2026-12-28 在同一台 Windows 主机重新测试 11 个项目。[逐文件结果](measurements.json)记录原样本标识、去缓存输入的 SHA-256、版本、仓库提交、各项通过数、失败类型和可比计时。原始日志、环境目录和第三方生成物不随网页分发。

## 如何判定

- 使用[原来的 24 份文件](../README.md)。本次实跑复用上次的桌面 Excel 与独立生成器参考结果，未重新捕获 Excel。各项目读取的去缓存工作簿逐字节相同。第 21 份为无效文件，只记录响应。其余 23 份共 16,475 个有参考值的目标。2 份缺 3 个外链参考，无法整本通过。
- 早期榜单和下载只含 23 份有效文件，每份权重为 1/23。综合分 = 整本全对数 ÷ 23 × 50 + 各文件准确率的平均值 × 50。单份准确率为正确格数除以可核对格数。缺失结果不计正确，运行失败或超时的文件按零分计入平均。所有能执行的工作负载均核对六次基础输出。数值相对与绝对容差均为 1e-9，其余按类型核对。
- 10 份改值案例依次核对原值、修改和恢复。独立运行检查导出代码或保存的模型能否脱离 Excel 文件算对全部目标。允许依赖运行库和生成的数据表。每份按基础输入核验一次，生成失败也计入分母。独立运行与直接求值可走不同路径。Excel Grapher 导出路径在第 5、6 份有额外通过，第 19 份只在直接求值路径通过。
- 七个 Windows Python 接口共同全对 9 份，共 47 格。按工作簿、工具依次单进程复跑。首次单列，后五轮按轮求和取中位数，覆盖加载、建模或生成、计算和读取。内存为各文件进程树采样峰值中位数。Java 编译、WSL 中的 Rust 和 Ruby 以及启动失败的工具没有同口径性能数字。时间、内存、导出和改值均单列。不同版本的榜单分数不可直接比较。

## 实测路径

沿用[原四引擎入口](../benchmark.py)和[独立包检查](../quality.py)。外部 Python 项目使用单独的 Python 3.11 环境，按记录的提交安装三个项目。以已生成的工作目录运行 `python -m tools.research.samples24.extra_engines WORK`，每个项目与文件组合限时 180 秒。所有步骤均未调用 AI。

| 项目 | 运行方法和限制 |
| --- | --- |
| [Excel Grapher](https://github.com/Teal-Insights/excel-grapher) | 建依赖图后逐目标 evaluate，改值用 overrides。另按标量输入输出绑定生成 Python 包，在移走工作簿副本后调用 compute 函数。未用缓存填充 OFFSET。 |
| [Modelwright](https://github.com/UBC-FRESH/modelwright) | 提取工作簿、建图、翻译公式、推导输出契约、生成模块并调用 calculate。遇到不支持的依赖或公式会停止生成。 |
| [xl_translator](https://github.com/bdcbqa314159/xl_translator) | Python 版提取、建图、分类、生成脚本，执行后从 cells 读值。生成脚本无输入覆盖接口，改值未通过。 |
| [Codcel CLI](https://github.com/codcel-io/codcel-cli/releases/tag/v0.2.1) | Windows 官方发行包通过 SHA256SUMS 核验。使用免费 Rust 目标。按 targets.json 写独立的 --io-config，输出命名为 out 加序号，改值输入标为 amount，项目名用小写字母。cargo run 调用输出函数，CODCEL_TABLE_PATH 指向生成的 tables 目录。将字符串接口的数字及 ISO 日期规范成数值与工作簿日期序号。未改写 VBA 函数。 |
| [Abacus Formula Compiler](https://github.com/formulacompiler/formulacompiler) | JDK 8、Ant 1.10.15、Colt 1.2.0 完整库。按目标类型绑定 Java 输出方法，只用参考值的类型声明接口。加载、绑定、编译后调用 newComputation。另测保存 JAR 并重新加载。 |
| [excel_to_code](https://github.com/tamc/excel_to_code) | Ubuntu 24.04、Ruby 3.2，补回 File.exists? 到 File.exist? 的兼容别名。运行 excel_to_ruby -d -o sheet，实际实例化 Sheet 并读取目标方法。16 份生成 Ruby 文件，14 份没有目标结果，2 份全对。 |
| [excel2py](https://github.com/mgrazebrook/excel2py) | 对各文件执行 excel2py.py。全部在构造函数访问未初始化的 self.inputs 时报 AttributeError，尚未连接 Excel。0 表示没有产出通过结果。 |

三个新增 Python 入口和七个 Python 接口的对照测量复用原有计时器。其他运行时的输出按文件和目标地址独立核验。未把工具自己的缓存或自动生成的断言当作参考答案。

## 独立运行补测

按输入 SHA-256 核对同一批 23 个文件。导出使用临时副本，移走副本后在新进程中恢复，参考答案只由外层核对。下载数据记录 export、核对成功格数或出错阶段及异常。对应的直接计算成绩保持原值。

| 项目 | 全对 | 实测路径和限制 |
| --- | ---: | --- |
| Formualizer | 16 | 自建适配器通过 Python API 读出公式、原始常量和表结构，保存为 JSON。按原日期系统重建再整本计算。未将 XLSX 副本或输出缓存当成模型。适配器未完整支持名称、数组与外链，结果只适用于该适配器。 |
| formulas | 14 | dill 0.4.1 序列化尚未计算的 ExcelModel，恢复计算图后调用 calculate。3 份在解析公式时失败，最大样本导出加复算超过 180 秒。 |
| Pycel | 13 | 先请求全部目标来建图，再用 to_file 与 from_file 保存和恢复。默认 JSON，第 10 份因代理对编码问题改用 YAML。 |
| Abacus AFC | 3 | [Java 入口](../StandaloneAfc.java)以原有 bindings.tsv 绑定输入输出。带文件名启动保存 JAR，移走表后无参数启动新 JVM，使用 FormulaRuntime.loadEngine。4 份生成成功，其中一份只算对 16/17。 |
| excel2py | 0 | 逐份运行 excel2py.py，23 次都在构造函数访问未初始化的 ExcelToPy.inputs 时报错。没有生成可运行代码，无法评估生成物的计算精度。 |

在配置好实测版本的 Python 环境中运行 `python -m tools.research.samples24.export_replay check ENGINE WORK`，ENGINE 可选 formualizer、formulas 或 pycel，WORK 为原去缓存样本和参考结果目录。可在末尾追加原始样本序号。只复算本次生成的本地模型。

## excel_to_act 的本地分析与复算

从仓库根目录运行 `python -m tools.research.samples24.project_replay WORK NEW_DIR`，使用新的输出目录名。工作簿逐份执行 Step 1 清点、Step 2 索引和依赖图准备。14 份清点通过，5 份部分通过，共建成 19 份图。第 12、22 份读取时出现 idx 未初始化错误，第 20、23 份无法解析工作簿或工作表关系。工作簿清点与榜上的按目标追踪是独立测量，建图成功不代表完整业务分析或人工验收。

Windows 上，早期对照的 9 份重开计算合计 28.08 ms。单独调用已生成的 Python 包 run_model() 合计 5.27 ms。对 18 份独立全对样本分别为 482.94 和 184.37 ms。复算不含分析、生成、首次导入或进程启动。每轮核对结果稳定性，取第 2 至 6 轮总时间的中位数。原始 23 份重开合计 632.05 ms，含部分正确结果。

Rust 使用项目自带的 write_project 后端和标量计算顺序，研究脚本从测试追踪结果构造固定基础输入，不替代正式审批或通用输入模型。对 23 份试生成，5 份能编译运行。使用 WSL Ubuntu 24.04、rustc 1.101.0、Python 3.12.3 运行 `python3 tools/research/samples24/project_cli.py WORK/NEW_DIR`。每份分别执行 cargo build --locked --release，再交替启动 Rust 与 Python 进程，各 6 次。对 cli.json 的两组目标分别按原容差核对 base.json，包括第 19 份浮点末位差异。5 份均全对，后五轮合计中位数为 4.65 与 241.71 ms。Rust 编译另计 9.83 秒。该组只含 23 个目标，启动和 Python 模块加载开销占比较高，不推算大模型吞吐量。
