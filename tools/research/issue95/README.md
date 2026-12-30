# Excel 实测榜

[综合榜单](https://ferryhe.github.io/excel_to_act/)与[万单计算](https://ferryhe.github.io/excel_to_act/?view=batch&lang=zh)共用一份汇总。Pages 仅发布 index.html、board.js、style.css、favicon.svg 和 leaderboard.json。历史档案、过程报告和原始测量留在仓库。

## 离线预览

从干净检出运行，使用 Python 3.11 或更新版本的标准库。以新目录为构建目标。

```sh
python -m unittest discover -s tests -p test_issue95_pages.py
python -m tools.research.issue95.build output/benchmark-pages
python -m http.server 8000 --bind 127.0.0.1 --directory output/benchmark-pages
```

打开[本地排行榜](http://127.0.0.1:8000/)，点击列名排序。23 份工作簿等权，整本通过、平均准确率、独立通过、复算速度、峰值内存分别占 30、30、20、15、5 分。速度和内存以各文件独立全对的最快和最省内存结果为基准，其他通过者按比例计分。耗时展示各自独立通过集的中位数，转换含编译，内存取最高运行峰值。

excel_to_act 的 Python、Rust 和 Ruby 使用 [#132 独立复测](../samples24/loops/backend-comparison.json)，整本与独立通过均按该次结果计算。第三方保留[原工作簿结果](../samples24/expanded/measurements.json)和[独立运行结果](../samples24/uniform/results.json)。所有配置按更新后的逐文件基准重新计分。

万单统计沿用[原有整批测试](../samples24/life10k/results.json)，Python 和 Rust 取 #132 的 selector 结果。仅展示通过全部核对的配置，不计入综合分。

- 使用 [lifelib 固定版本](../issue94/NOTICE)的 10000 份合成保单，分别计算基准、退保率乘 1.50 和死亡率乘 1.15。每行核对保单号、情景、20 年净现金流和 5 项现值。每轮须完整返回 750000 个有限数值，逐项绝对误差 ≤ 0.000001。失败、超时和未完成的项目不排名，不显示部分运行内存。
- 在同一台 Intel Core Ultra 7 265KF 上依次运行。每轮从进程启动计到写出全部结果并退出，包含模型加载，不含转换、编译和外部核对。运行 6 轮，耗时取后 5 轮中位数。每次采样后等待约 1 毫秒，内存取 6 轮各进程同时采样的 RSS 总和峰值。共享页可能重复计入，短峰可能漏采。
- 转换器使用同一份移除公式缓存的 Excel 模板，转换后移走原表。在 WSL 中限定相同 12 个逻辑 CPU，每轮启动 12 个进程，每个按序处理 2500 个保单情景。excel_to_act 用本地修复版导出带整数序号输入的模型。其余项目沿用综合榜版本。转换或整批运行限时 180 秒。
- Excel 和 lifelib 仅参与万单榜。两者采用相同的计时、采样和核对方式，在 Windows 下运行。Excel 使用原生模拟运算表并完整重算，包含启动脚本和 Excel 的内存。lifelib 通过 modelx 在单个进程中按情景整批计算。原生参考与转换器的操作系统和并行方式不同。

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

发布后确认 Pages 部署指向预期提交，核对两张榜单、切换语言并检查旧过程文件不再对外提供。

回滚时通过 PR 恢复上次成功的构建代码与批准数据，部署后重新核对两张表。

首次部署没有上一版。若需撤回，由仓库管理员在 Settings → Pages 的站点地址菜单选择 **Unpublish site**。后续成功运行 Pages 工作流会重新发布；重新对外提供站点前请先修复问题。原工具目录由另一仓库提供。[GitHub Pages 撤回说明](https://docs.github.com/en/pages/getting-started-with-github-pages/unpublishing-a-github-pages-site)
