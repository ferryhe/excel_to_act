# Excel 工具对照基准

Issue #93 使用一个自建的两期赔款工作簿。基准针对这份工作簿的六个公式和五个输入案例。项目路径使用现有的模块化生成器和独立模型 API。Formualizer、formulas 和 Pycel 在单独安装的 Python 环境中直接读取相同的工作簿字节。三个外部路径在本基准中只做求值，生成代码质量不适用。

## 运行

从仓库根目录执行。以下 Windows 示例假定已安装项目，并使用桌面版 Excel 和项目的 `excel` extra。输出目录应为 Git 工作树之外尚未创建的目录。先为采样进程安装 `psutil==7.2.2`。复现工作簿字节使用 `openpyxl==3.1.5`。

~~~powershell
py -3.11 -m venv C:/bench/issue93-engines
C:/bench/issue93-engines/Scripts/python.exe -m pip install -r tools/research/issue93/requirements.txt
python -m tools.research.issue93.benchmark --capture --engine-python C:/bench/issue93-engines/Scripts/python.exe --out C:/bench/issue93-capture
~~~

离线重放时，把原生收据和同目录的合成工作簿一起保留。基准会复制原件，验证字节和工作量与收据一致，可用同一命令重放。Linux 虚拟环境可传 `bin/python`。省略 `--engine-python` 时只跑项目，三个外部引擎会列为跳过。

用 `--formualizer-mode targets` 选择有序指定目标求值。默认 `full` 使用全算后逐格读。两种方式的安装、许可和对照见 [#101 试验](../issue101/README.md)。

~~~powershell
python -m tools.research.issue93.benchmark --replay C:/bench/issue93-capture/native-receipt.json --engine-python C:/bench/issue93-engines/Scripts/python.exe --out C:/bench/issue93-replay
~~~

原生捕获沿用项目的隔离 Excel 实例和只读私有副本。宏、事件和外链更新均关闭，每个案例写入并读回全部选定输入，再执行完整重算。离线回放将收据绑定到工作簿 SHA-256、有序案例和目标及数值容差。文件中的公式缓存必须为空。报告标明原生参考是本次新鲜捕获还是此前留存，并单列各引擎独立计算的结果。

## 输入、输出与验证

| 输入 | 位置 | 单位 | 用途 |
| --- | --- | --- | --- |
| `insured_amount` | `Model!B2` | USD | 每张保单的投保金额，可以修改 |
| `stress_scenario` | `Model!B3` | 0 或 1 | 情景开关，可以修改 |
| 基础和压力赔付率 | `Model!B4:B5` | 比例 | 两个分支的固定假设 |
| 第二期留存率 | `Model!B6` | 比例 | 第二期使用的固定假设 |

| 输出 ID | 位置 | 单位 | 依赖 |
| --- | --- | --- | --- |
| `claim_rate` | `Model!D2` | 比例 | 按情景在两份赔付率假设中选一份 |
| `period_one_claim` | `Model!D3` | USD | 保单金额 × 情景赔付率 |
| `period_two_claim` | `Model!D4` | USD | 第一期金额 × 第二期留存率，跨期递推 |
| `total_claim` | `Model!D5` | USD | 两期赔款之和，跨期聚合 |
| `is_stress` | `Model!D6` | 布尔值 | 情景诊断，不按期投影 |
| `diagnostic` | `Model!D7` | 文本或 Excel 错误 | 情景诊断，压力分支故意返回 `#DIV/0!` |

调用方可以用 `fixture.make_workload()` 查看有序目标、溯源边、可达的候选输入和最终可编辑输入。案例依次跑基线、单项改保额、切换压力分支、压力分支单项改保额、恢复基线。保额和情景都是标量调用参数，工作簿中没有批处理并行。对账逐项检查顺序、缺失值、数值、布尔值、文本和错误码。数值绝对和相对容差均为 1e-12。

## 阅读结果

- `comparison.json` 和 `comparison.md` 记录案例计数、失败与跳过原因、逐次样本及范围。支持范围限本工作簿的 `IF`、`SUM`、算术、比较、单元格与范围引用。异常详情关联案例和目标 ID，可在 `workload.json` 找到坐标、公式和依赖。
- 每个引擎默认做六次顺序独立进程测量，按轮换顺序启动。调用时间覆盖应用输入、求值、读取并形成有序结果。端到端额外含新进程、解析或编译及写结果。解析或编译一列列出各路径实际暴露的阶段，项目路径还包含为有限设计生成并写出独立模型。内存取同一轮采样下进程及当前子进程的工作集或 RSS 之和，短暂峰值可能落在采样间隔内。系统文件缓存可以保留，基准只跑 CPU。
- Formualizer 的 `evaluate_all` 或 `evaluate_cells` 和 formulas 的 `calculate` 单列求值 API 时间。`evaluate_cells` 的 API 时间包括原生结果转换。Pycel 和项目路径没有单独暴露纯求值时间。Pycel 读回缓存单列，先检查目标节点已有值且无需重算，再与恢复基线的原生结果核对。倍数只用于原生对账全部通过、工作量与测量边界一致且无回退的调用。Formualizer 和 Pycel 用增量路径，结果用于各自的计时观察。
- `quality.json` 收录生成业务函数名、每个案例实际调用次数、生成文件散列和依赖变更证据。单改输入沿用同一 bundle。另有一个独立的维护试验，只编辑第二期赔款公式、重新生成，并以相同五个案例在标准库环境重跑。它报告直接依赖和输出变动，耗时不计入基准。
- `--catalog CATALOG` 额外输出 `public-comparison.json` 和 `public-comparison.md`。需要 [Issue #92 目录](../issue92/README.md) 对 [本合成样本](https://github.com/ferryhe/excel_to_act/issues/93) 的工作簿字节和 SHA-256 版本有当前的 `aggregates` 批准，审核范围为 `issue93.synthetic_comparison.v1`。公开投影含目录批准的元数据、引擎标识和版本、转换和案例统计、验证公式数、聚合耗时和内存以及符合条件的倍数。本地目录、逐格数据、收据、生成模型、异常、私有路径和原始测量留在工作树之外。
