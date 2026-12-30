# Excel 实测榜

[综合榜单](https://ferryhe.github.io/excel_to_act/)、[万单计算](https://ferryhe.github.io/excel_to_act/?view=batch&lang=zh)和[10 万单计算](https://ferryhe.github.io/excel_to_act/?view=scale&lang=zh)共用一份汇总。Pages 仅发布 index.html、board.js、style.css、favicon.svg 和 leaderboard.json。历史档案、过程报告和原始测量留在仓库。

## 离线预览

从干净检出运行，使用 Python 3.11 或更新版本的标准库。以新目录为构建目标。

```sh
python -m unittest discover -s tests -p test_issue95_pages.py
python -m tools.research.issue95.build output/benchmark-pages
python -m http.server 8000 --bind 127.0.0.1 --directory output/benchmark-pages
```

打开[本地排行榜](http://127.0.0.1:8000/)，点击列名排序。23 份工作簿等权，整本通过、平均准确率、独立通过、复算速度和内存分别占 30、30、20、15、5 分。每份文件的独立全对配置中，按最快复算时间和最小内存按比例计分。内存为每份的主机 RSS 峰值加 CUDA 保留峰值，CPU 的设备项为零。保留峰值只计设备缓冲，排除驱动上下文和代码。失败和缺少参考的文件仍占分母。转换时间含编译。

## 23 份工作簿

Python、Rust、Ruby 采用 [#142](https://github.com/ferryhe/excel_to_act/issues/142) 核准回放的[逐样本计时与计数](approved/cpu-workbooks.json)。从交接的 69 份候选运行记录核对文件摘要后，提取六次调用时间、正确目标数、运行 RSS 和转换时间。CPU + CUDA 使用 [#143 的同环境强制 CPU 与自动分配](../samples24/loops/hybrid-results.json)。[原工作簿结果](../samples24/expanded/measurements.json)和[独立运行结果](../samples24/uniform/results.json)继续提供第三方版本和测量。

构建核对同一组 23 份文件、16,478 个目标、16,475 个参考值，以及每份输入、目标和参考摘要。计时依既有[独立复算口径](../samples24/uniform/README.md#统一口径)，在同一台 WSL 主机绑定一个逻辑 CPU，同进程调用六次，比较后五次。混合模式的单次调用计入设备同步和回传，首轮还计设备初始化和编译。只有全六轮均核对正确且每轮设备结果均影响目标，才计一份 GPU 通过。纯 CPU 和部分轮次 GPU 的整本通过纳入策略分。核准证据绑定同机测量来源，独立环境的混合结果只与配对 CPU 比较性能并单列。

## 万单计算

Python、Rust 和 CPU + CUDA 采用 [#144 的六轮整批实测](../samples24/life10k/hybrid-results.json)。第三方和原生 Excel 沿用 [原有整批测试](../samples24/life10k/results.json) 的结果、环境和日期。万单单独按后五轮耗时中位数排名。7 个未完成的工具保留实测失败原因，另列缺少批量选择器的项目 Ruby。它们在任意排序下均留在表尾，不参与计分。

- 同一份去缓存模板使用 10,000 份合成保单和三个情景。每轮新启动计算进程，从启动计至 30,000 行完整写出并退出。按原顺序核对保单号、情景和 750,000 个有限值，逐项绝对误差须 ≤ 0.000001。
- 在相同的 WSL 12 个逻辑 CPU 预算内，Python 和 Rust 各启动 12 个计算进程。混合路径启动 1 个 CPU 进程，设备部分每条记录使用 1 个 CUDA 线程，计时含设备初始化、编译、同步和传输。每轮都须证明 CUDA 输出已进入整批结果。
- 表中主机内存是每轮同时采样的 RSS 总和中六轮的最大值。共享页可能重复计入，短峰可能漏采。设备保留峰值含工作区、输入输出缓冲和常量。原生 Excel 在 Windows 下使用 1 个计算进程，RSS 包含控制程序，内部线程数未测。
- lifelib 使用 [Windows 六轮复测](approved/policy-batches.json)。每个情景拆成 4 组，每组 2,500 单，3 个情景用 12 个进程并行。旧的单进程记录保留在历史汇总。

## 10 万单计算

[扩容实测](approved/policy-batches.json)使用相同的定期寿险模型。保留原始合成组并增加 9 组，每组保额依次增加 1,000 至 9,000。退保率倍数从 0.8 到 1.7，步长 0.1。死亡率倍数从 0.8 到 1.25，步长 0.05。交叉组合共 100 个情景，包含原先的 3 个。

- 在 Windows 同一组 12 个逻辑 CPU 上依次运行。Python、Rust、lifelib 和 Formualizer 0.18.0 各用 12 个进程。混合路径用一个宿主进程，按情景流式处理，每轮共执行 2,500 次 CUDA 内核。每轮写完 1,000 万行 JSON 并退出。Formualizer 按两轮算术平均值排名，含首轮。其余四项各跑 6 轮，取后 5 轮中位数。两张批量榜的操作系统和规模不同。
- Formualizer 复用原万单的导出和计算适配器。一次性从无结果缓存的扩容模板导出单元格快照，运行时从快照恢复工作簿，依次切换 Results!B5、重新计算、写出 Results!C12:AC12。扩容测试每轮时限 1,800 秒。原万单第三方部署时间未记录。
- 以独立 lifelib 为参照，首轮核对保单、情景与 2.5 亿个值，绝对误差上限为 0.000001。后续各轮完整输出分片的 SHA-256 与各自首轮相同。Excel 单独抽验 1,008 条记录、25,200 个值，覆盖全部情景和保单组。
- 两张批量榜均单列一次性导出和 Rust 编译的合计时间。模型、内嵌保单或假设变化后需要重新导出。CUDA 初始化和即时编译计入每轮运行。原生工具无需导出，缺失的部署时间按未记录显示。

独立复验公开汇总使用仓库根目录和标准库。真实复跑需要既有授权输入，按[工作簿](../samples24/loops/README.md#用已有私有输入复跑)、[CPU + CUDA](../samples24/loops/hybrid.md#复核)和[选择器](../samples24/life10k/README.md#私有复跑)的说明运行。

```sh
python -I -S tools/research/samples24/loops/hybrid_replay.py validate tools/research/samples24/loops/hybrid-results.json
python -I -S tools/research/samples24/life10k/hybrid_replay.py validate tools/research/samples24/life10k/hybrid-results.json
```

浏览器自动检查使用 Playwright 1.59 和 Chromium。已安装 Chrome 时可用环境变量 `BENCHMARK_BROWSER_CHANNEL=chrome`。可设置 `BENCHMARK_SCREENSHOTS` 为保存桌面和移动截图的外部目录。

```sh
python -m tools.research.issue95.browser_check
```

## 数据来源与版本

- `approved/catalog-export.json` 采用 #92 的公开导出格式，合并 #93 发布投影的一个合成样本和 #94 的 16 个逐项批准来源。构建将合成样本与 #93 发布投影匹配，将寿险来源与上游的完整提交标识匹配。全部许可为 `aggregates`。
- #93 采用 2026-12-28 UTC 的原生 Excel 捕获公开汇总。原始批准 JSON 的 SHA-256 为 `8a22f72647fa11298e755358ea2392e62dcd3fb2750664581dd51f9d98cd97bb`，批准范围为 `issue93.synthetic_comparison.v1`。代码生成维护评价步骤来自已发布的基准文档。
- #94 采用同日的锁定运行，来源为仓库内经批准的 [公开测量](../issue94/measurements.json)、[报告](../issue94/report.md)和[署名通知](../issue94/NOTICE)，上游源版本为 `7d6bedb9303d727bc4deb33d6c131ed768a46474`。
- 历史站点由 `build.archive_files` 在本地重建并测试。更新公开数据时，在 `APPROVED` 中登记批准文件的 LF 规范化 SHA-256，再更新 `current_results` 和对应测试。

## 发布与回滚

仓库设置中的 Pages 来源选择 **GitHub Actions**。[GitHub Pages 自定义工作流](https://docs.github.com/en/pages/getting-started-with-github-pages/using-custom-workflows-with-github-pages)

[独立发布工作流](../../../.github/workflows/pages.yml)验证影响站点的 PR。仅 `main` 上的通过构建才会上传并部署 Pages 工件。需要手动重新发布当前 `main` 时，从 Actions 运行 **Benchmark Pages**。部署前校验失败时，现有线上版本继续服务。

发布后确认 Pages 部署指向预期提交，核对三张榜单、切换语言并检查旧过程文件不再对外提供。

回滚时通过 PR 恢复上次成功的构建代码与批准数据，部署后重新核对三张表。

首次部署没有上一版。若需撤回，由仓库管理员在 Settings → Pages 的站点地址菜单选择 **Unpublish site**。后续成功运行 Pages 工作流会重新发布；重新对外提供站点前请先修复问题。原工具目录由另一仓库提供。[GitHub Pages 撤回说明](https://docs.github.com/en/pages/getting-started-with-github-pages/unpublishing-a-github-pages-site)
