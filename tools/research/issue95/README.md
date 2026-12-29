# Excel 实测档案

[公开站点](https://ferryhe.github.io/excel_to_act/)展示 [24 份合成样本的四工具比较](../samples24/README.md)、#93 公式求值与代码生成对照，以及 #94 寿险投影。原有的[工具目录](https://ferryhe.github.io/AI-Actuarial-CaseStudy/excel/)仍从独立站点提供，并有明确导航入口。

## 离线预览

从干净检出运行，使用 Python 3.11 或更新版本的标准库。以新目录为构建目标。

```sh
python -m unittest discover -s tests -p test_issue95_pages.py
python -m tools.research.issue95.build output/benchmark-pages
python -m http.server 8000 --bind 127.0.0.1 --directory output/benchmark-pages
```

打开 [本地排行榜](http://127.0.0.1:8000/)，点击列名排序。点击「独立运行」或「未全对」查看失败文件和原因。[统一测试](../samples24/uniform/results.json)包括 11 个项目、12 种配置和 23 份等权样本。整本通过、平均准确率、独立运行、复算速度、峰值内存分别占 30、30、20、15、5 分。首次转换与改值另列。单份转换和复算展示中位数，复算内存取最高峰值。历史四工具版本沿用原有评分。

点击「[万单计算速度](https://ferryhe.github.io/excel_to_act/?view=batch&lang=zh)」可切换到万单榜，点击耗时或内存排序。下载的[逐轮记录](../samples24/life10k/results.json)只包含汇总。该项不影响 23 份文件的综合分。

点击「[Rust 公式分组前后对照](https://ferryhe.github.io/excel_to_act/?view=loops&lang=zh)」查看固定输入与万单的独立复测。详情按需加载 [rust-loops.json 的核准数据源](../samples24/loops/results.json)。[复跑步骤](../samples24/loops/README.md)包含提交号、环境与合成样本命令。

- 使用 [lifelib 固定版本](../issue94/NOTICE)的 10000 份合成保单，分别计算基准、退保率乘 1.50 和死亡率乘 1.15。每行核对保单号、情景、20 年净现金流和 5 项现值。每轮须完整返回 750000 个有限数值，逐项绝对误差 ≤ 0.000001。失败、超时和未完成的项目不排名，不显示部分运行内存。
- 在同一台 Intel Core Ultra 7 265KF 上依次运行。每轮从进程启动计到写出全部结果并退出，包含模型加载，不含转换、编译和外部核对。运行 6 轮，耗时取后 5 轮中位数。每次采样后等待约 1 毫秒，内存取 6 轮各进程同时采样的 RSS 总和峰值。共享页可能重复计入，短峰可能漏采。
- 转换器使用同一份移除公式缓存的 Excel 模板，转换后移走原表。在 WSL 中限定相同 12 个逻辑 CPU，每轮启动 12 个进程，每个按序处理 2500 个保单情景。excel_to_act 用本地修复版导出带整数序号输入的模型。其余项目沿用综合榜版本。转换或整批运行限时 180 秒。
- Excel 和 lifelib 仅参与万单榜。两者采用相同的计时、采样和核对方式，在 Windows 下运行。Excel 使用原生模拟运算表并完整重算，包含启动脚本和 Excel 的内存。lifelib 通过 modelx 在单个进程中按情景整批计算。原生参考与转换器的操作系统和并行方式不同。

从「历史数据」进入[完整实测档案](http://127.0.0.1:8000/?view=details)，可筛选版本、工作量和指标，查看逐文件结果与优化前后对照，下载数据和来源清单。浏览器自动检查使用 Playwright 1.59 和 Chromium。已安装 Chrome 时可用环境变量 `BENCHMARK_BROWSER_CHANNEL=chrome`。可设置 `BENCHMARK_SCREENSHOTS` 为保存桌面和移动截图的外部目录。

```sh
python -m tools.research.issue95.browser_check
```

## 数据来源与版本

- `approved/catalog-export.json` 采用 #92 的公开导出格式，合并 #93 发布投影的一个合成样本和 #94 的 16 个逐项批准来源。构建将合成样本与 #93 发布投影匹配，将寿险来源与上游的完整提交标识匹配。全部许可为 `aggregates`。
- #93 采用 2026-12-28 UTC 的原生 Excel 捕获公开汇总。原始批准 JSON 的 SHA-256 为 `8a22f72647fa11298e755358ea2392e62dcd3fb2750664581dd51f9d98cd97bb`，批准范围为 `issue93.synthetic_comparison.v1`。代码生成维护评价步骤来自已发布的基准文档。
- #94 采用同日的锁定运行，来源为仓库内经批准的 [公开测量](../issue94/measurements.json)、[报告](../issue94/report.md)和[署名通知](../issue94/NOTICE)，上游源版本为 `7d6bedb9303d727bc4deb33d6c131ed768a46474`。
- 从 `2026-12-28.2` 起，新增 24 条已批准汇总和再分发的样本来源，合计 41 条。`2026-12-28.1` 保留 17 条。构建按 LF 规范化核验清单内文件的散列。导出工件只含明确列出的静态站点文件和批准的汇总、目录、报告与许可证。未批准的新字段或不同内容会在写输出前被拒绝。
- 默认版本 `2026-12-28.4` 展示 [#118 合并后的复跑结果](../samples24/after118/README.md)，与 [上一版](../samples24/after108/report.md) 比较。前后对照使用同一批工作簿核对求值、改值与恢复和已测独立包。首次耗时、后五次中位耗时、峰值内存及加速比均按两个版本中四个工具都全对的工作簿计算。
- 保留 `DATASETS` 中已有版本、产出逻辑和批准数据，新增获批版本时追加新的键和构建函数。需要首页显示新版时，将 `DEFAULT_RELEASE` 设为新版本。历史文件的地址为 `datasets/<版本>/benchmarks.json`，站点也可通过 `?release=<版本>` 打开历史数据。保留原有文件字节并重复运行历史版本测试。

## 发布与回滚

仓库设置中的 Pages 来源选择 **GitHub Actions**。[GitHub Pages 自定义工作流](https://docs.github.com/en/pages/getting-started-with-github-pages/using-custom-workflows-with-github-pages)

[独立发布工作流](../../../.github/workflows/pages.yml)验证影响站点的 PR。仅 `main` 上的通过构建才会上传并部署 Pages 工件。需要手动重新发布当前 `main` 时，从 Actions 运行 **Benchmark Pages**。部署前校验失败时，现有线上版本继续服务。

发布后在 Pages 环境确认部署记录指向预期提交。访问 [站点](https://ferryhe.github.io/excel_to_act/)，核对三组结果、版本、同源下载和原工具目录。

数据版本需要回滚时，通过常规 PR 将 `DEFAULT_RELEASE` 改回上次成功的版本。保留 `DATASETS` 中所有已经发布的版本、对应构建函数和批准数据。若同时回滚站点代码，保留对这些版本的读取支持。部署后验证首页与无脚本下载使用旧默认版本，并分别打开新旧版本的 JSON 地址和 `?release=<版本>` 页面。

首次部署没有上一版。若需撤回，由仓库管理员在 Settings → Pages 的站点地址菜单选择 **Unpublish site**。后续成功运行 Pages 工作流会重新发布；重新对外提供站点前请先修复问题。原工具目录由另一仓库提供。[GitHub Pages 撤回说明](https://docs.github.com/en/pages/getting-started-with-github-pages/unpublishing-a-github-pages-site)
