# Excel 转换后复算实测

2026-12-28 在同一台 Intel Core Ultra 7 265KF、WSL Ubuntu 24.04 主机运行 11 个项目的 12 种配置。使用[原有版本和直接测试](../expanded/README.md)的 23 份有效工作簿，逐份核对去缓存输入 SHA-256。沿用原 Excel 和独立生成器参考结果，未重新捕获。无 AI 调用。仅发布[计数、耗时、内存和错误类型](results.json)。

## 统一口径

- 每份使用新工作目录。首次转换从进程启动计至生成独立代码、模型或计算图。包含工作簿读取、必需的依赖分析和模型编译。事先备好运行库、编译依赖、目标地址和接口声明。未清系统文件缓存。
- 移除工作目录里的原表，新进程载入生成物，固定同一输入执行 6 次并读回目标值。每次都核对，取后 5 次调用的耗时中位数。进程启动、一次性模块加载、写测试日志及结果比对不计入复算。转换和运行各限时 180 秒。完成的 145 组均在 CPU 6 上重新转换和复算，核对两轮正确格数一致后取复测值。
- GNU time 的 %M 除以 1024 得进程峰值 RSS，单位 MiB。榜单用运行进程峰值，包含加载模型和运行库。转换期的峰值另存于 convert_mib，不累加子进程。每行仅汇总独立全对的文件，时间取单份中位数，内存取最高值。不同配置的通过集可能不同。
- Python 3.12.3、Rust 1.101.0、JDK 8、Ruby 3.2.3。Rust 使用 release、离线编译和已编译的共享依赖。原生成程序只替换计时入口。excel_to_act Rust 按固定场景生成，编译器可优化常量。此结果不代表输入变化时的速度。Codcel 使用生成的数据表。Ruby 兼容脚本恢复 File.exists? 别名。
- Pycel 载入图后 recalculate。formulas 用 to_dict 和 from_dict 保存恢复表达式。Formualizer 的自建适配每轮从内存中的公式、常量、日期系统和表重建工作簿，避免只取缓存，重建计入复算。独立运行的实现可与直接求值不同。
- excel2py 在 Linux 缺少 win32com，Windows 逐份启动均因 ExcelToPy.inputs 未初始化失败。formulas 在 shared_formula_loading.xlsx 转换后运行超时。其余情况可点击榜单中的通过率查看。没有可测结果的性能列显示横线。

## 分数和下载

每份占 1/23。直接整本全对得 30 分，正确格数占可核对格数的比例乘 30，独立全对得 20。其余 20 分只在同一份文件独立全对的配置中比较，15 乘最快耗时除以本项耗时，5 乘最小峰值除以本项峰值。未全对的配置该份性能分为零。两份缺外部参考值的文件无法整本通过。首次转换和改值恢复仅展示。

网页 measurements.json 中 ranking 为本次分数与汇总，samples[].engines 下每项的 performance 是新实测，run_ns 含首次调用及随后五次，convert_ms 为转换毫秒数。外层 correct 和 edit 沿用同批直接求值，Rust 的直接和独立结果均取同一固定场景。外层 ms、export 和 rust_trial 等保留早期对照，未用于本次性能分。

## 复测入口

构建页面只需运行[离线预览](../../issue95/README.md)。重新计时还需要未分发的样本和运行环境。在 Linux 工作目录准备 original.json（expanded/measurements.json）、data/原序号/ 下的去缓存工作簿、targets.json、base.json、bindings.tsv、io.toml，以及对应版本依赖。将仓库、src、tests、第三方包加入 PYTHONPATH。eg 和 addon 放第三方源码。工作目录中 codcel 为 Linux 发行程序，excel2py 和 excel_to_code 为源码，rb.sh 调用已配置的 Ruby，CLASSPATH 包括编译好的 StandaloneAfc 和 AFC 库。先准备好 Cargo 缓存，再在空的 runs、verified 和 logs 目录下测量。示例中的 U 指向本目录。

```sh
engines=project,formualizer,formulas,pycel,excel_grapher,modelwright,xl_translator,codcel,afc,excel_to_code,excel2py,rust
taskset -c 6 python3 "$U/measure.py" "$engines"
taskset -c 6 python3 "$U/measure.py" --verify "$engines"
python3 "$U/freeze.py"
```

检查错误日志和结果，确认没有本地路径和原始单元格值，再更新构建脚本中的数据摘要。运行时间和内存与具体主机有关。
