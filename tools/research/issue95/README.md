# Excel 实测档案

[公开站点](https://ferryhe.github.io/excel_to_act/)展示 [24 份合成样本的四工具比较](../samples24/README.md)、#93 公式求值与代码生成对照，以及 #94 寿险投影。原有的[工具目录](https://ferryhe.github.io/AI-Actuarial-CaseStudy/excel/)仍从独立站点提供，并有明确导航入口。

## 离线预览

从干净检出运行，使用 Python 3.11 或更新版本的标准库。以新目录为构建目标。

```sh
python -m unittest discover -s tests -p test_issue95_pages.py
python -m tools.research.issue95.build output/benchmark-pages
python -m http.server 8000 --bind 127.0.0.1 --directory output/benchmark-pages
```

打开 [本地预览](http://127.0.0.1:8000/)，依次选择工作量、指标和工具版本。可打开「查看观察与缺失项」、更改排序，或在「数据来源与复跑」下载汇总与来源清单。浏览器自动检查使用 Playwright 1.59 和 Chromium。已安装 Chrome 时可用环境变量 `BENCHMARK_BROWSER_CHANNEL=chrome`。可设置 `BENCHMARK_SCREENSHOTS` 为保存桌面和移动截图的外部目录。

```sh
python -m tools.research.issue95.browser_check
```

## 数据来源与版本

- `approved/catalog-export.json` 采用 #92 的公开导出格式，合并 #93 发布投影的一个合成样本和 #94 的 16 个逐项批准来源。构建将合成样本与 #93 发布投影匹配，将寿险来源与上游的完整提交标识匹配。全部许可为 `aggregates`。
- #93 采用 2026-12-28 UTC 的原生 Excel 捕获公开汇总。原始批准 JSON 的 SHA-256 为 `8a22f72647fa11298e755358ea2392e62dcd3fb2750664581dd51f9d98cd97bb`，批准范围为 `issue93.synthetic_comparison.v1`。代码生成维护评价步骤来自已发布的基准文档。
- #94 采用同日的锁定运行，来源为仓库内经批准的 [公开测量](../issue94/measurements.json)、[报告](../issue94/report.md)和[署名通知](../issue94/NOTICE)，上游源版本为 `7d6bedb9303d727bc4deb33d6c131ed768a46474`。
- 从 `2026-12-28.2` 起，新增 24 条已批准汇总和再分发的样本来源，合计 41 条。`2026-12-28.1` 保留 17 条。构建按 LF 规范化核验十三个文件的散列。导出工件只含明确列出的静态站点文件和批准的汇总、目录、报告与许可证。未批准的新字段或不同内容会在写输出前被拒绝。
- 默认版本 `2026-12-28.4` 展示 [#118 合并后的复跑结果](../samples24/after118/README.md)，与 [上一版](../samples24/after108/report.md) 比较。前后对照使用同一批工作簿核对求值、改值与恢复和已测独立包。首次耗时、后五次中位耗时、峰值内存及加速比均按两个版本中四个工具都全对的工作簿计算。
- 保留 `DATASETS` 中已有版本、产出逻辑和批准数据，新增获批版本时追加新的键和构建函数。需要首页显示新版时，将 `DEFAULT_RELEASE` 设为新版本。历史文件的地址为 `datasets/<版本>/benchmarks.json`，站点也可通过 `?release=<版本>` 打开历史数据。保留原有文件字节并重复运行历史版本测试。

## 发布与回滚

仓库设置中的 Pages 来源选择 **GitHub Actions**。[GitHub Pages 自定义工作流](https://docs.github.com/en/pages/getting-started-with-github-pages/using-custom-workflows-with-github-pages)

[独立发布工作流](../../../.github/workflows/pages.yml)验证影响站点的 PR。仅 `main` 上的通过构建才会上传并部署 Pages 工件。需要手动重新发布当前 `main` 时，从 Actions 运行 **Benchmark Pages**。部署前校验失败时，现有线上版本继续服务。

发布后在 Pages 环境确认部署记录指向预期提交。访问 [站点](https://ferryhe.github.io/excel_to_act/)，核对三组结果、版本、同源下载和原工具目录。

数据版本需要回滚时，通过常规 PR 将 `DEFAULT_RELEASE` 改回上次成功的版本。保留 `DATASETS` 中所有已经发布的版本、对应构建函数和批准数据。若同时回滚站点代码，保留对这些版本的读取支持。部署后验证首页与无脚本下载使用旧默认版本，并分别打开新旧版本的 JSON 地址和 `?release=<版本>` 页面。

首次部署没有上一版。若需撤回，由仓库管理员在 Settings → Pages 的站点地址菜单选择 **Unpublish site**。后续成功运行 Pages 工作流会重新发布；重新对外提供站点前请先修复问题。原工具目录由另一仓库提供。[GitHub Pages 撤回说明](https://docs.github.com/en/pages/getting-started-with-github-pages/unpublishing-a-github-pages-site)
