# 外部 Excel 样本目录

样本目录用 Python 3.11 或更新版本的标准库运行。目录必须在 Git 工作树外。仓库沿用已有的 [Excel 文件忽略规则](../../../.gitignore) 和[默认依赖许可策略](../../../docs/design/decision_default_dependency_licenses.md)。现有安装、夹具和研究工具无需样本目录。

从仓库根目录运行，示例中的 `CATALOG` 和 `MANIFEST.json` 请换成外部路径。也可用 `EXCEL_SAMPLE_CATALOG` 设置目录。命令都在本机运行。

```text
python -m tools.research.issue92.catalog --catalog CATALOG import MANIFEST.json
python -m tools.research.issue92.catalog --catalog CATALOG verify
python -m tools.research.issue92.catalog --catalog CATALOG query --kind workbook
python -m tools.research.issue92.catalog --catalog CATALOG query --use local
python -m tools.research.issue92.catalog --catalog CATALOG export
```

`import` 接收 JSON 数组。以下自建示例引用尚未取得本地文件的参考代码，因此用途都待核实。

```json
[
  {
    "kind": "reference_code",
    "source": "https://example.com/synthetic-reference",
    "revision": "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa",
    "sha256": "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa",
    "private": {"note": "Synthetic metadata example"}
  }
]
```

- `kind` 可用 `reference_code`、`workbook`、`external_data` 或 `derivative`。分别登记参考代码、工作簿、外部输入和转换物的权限，附上适用该条记录的依据。上游的代码许可只适用于审核确认的范围。
- `source` 是该来源的固定标识，建议采用独立于版本的链接。Git 来源的 `revision` 填完整提交 ID（40 或 64 位小写十六进制），非 Git 来源可填产物的 SHA-256 内容散列（64 位小写十六进制）。版本校验在本地按格式进行。`file` 可用绝对路径或相对于目录的路径。导入会读取文件计算 SHA-256。若同时填 `sha256`，须与实际字节匹配。只有散列时仍可登记来源，`verify` 会报告 `unverified`。
- 样本 ID 由 `kind` 和文件 SHA-256 组成。相同类别和字节共用样本 ID，各来源分别保留。同一 `kind` 和 `source` 再导入时替换当前记录。随记录保留 `private` 中的说明、固定链接和来源材料索引。用 `query --sample-id ID` 查看同内容的来源。
- `verify` 输出本地内容状态。全数通过时退出码为 `0`，存在 `unverified`、`unreadable` 或 `changed` 时为 `1`，导入或命令错误为 `2`。`query` 是私有查询，返回原始登记信息和当前适用的 `permissions`。`query --use` 只返回有对应批准且当前实际字节匹配的来源。

在 `review` 中重复填写 `kind`、`source`、`revision` 和 `sha256`，记录适用 `scope`、`evidence` 链接列表，以及适用的 `attribution` 和 `notice`。`decisions` 可独立给 `local`、`aggregates` 和 `redistribution` 指定 `approved`、`denied` 或 `pending`。缺省待核实。条目变更后，旧审核的类别、来源、版本或散列不再匹配时，相应用途暂停。登记人员依据源材料审核和填写决定。

公开批准还需填写经审核可发布的 `publication` 字段，包含 `title`、`source_url`、`license`、`attribution`、`notice` 和 `modifications`。根据实际许可条件填写正文或所需材料的链接。经确认无额外规定时填明即可。`export` 只输出具有汇总发布或文件再分发权限的样本 ID、类别、获准公开用途及这六项字段。可将该 JSON 用于 Git、公开 CI 产物、报告和后续页面数据。公开汇总值本身由后续对照测试在批准范围内生成。文件再分发还需按许可随文件提供所要求的声明、署名、修改记录和通知。

原件、逐格数据、公式、模型、参考输出、私有路径、审核依据原始记录和研究包留在外部目录。`catalog.sqlite3`、输入清单、私有查询和快照审计文件都属于本地记录。CI 使用自建数据，测试错误和公开投影中的专用标记，并检查实际上传的 Python 分发包。

## 首批筛查快照

有 2026 年 12 月初筛材料时，运行下面的命令。`SNAPSHOT` 是含 `scan.json`、`Excel-samples-20261226.csv`、`research/rights/` 和可选 `blobs/` 的本地研究目录。命令登记快照来源，同时生成私有 `snapshot-audit.json`。同类别、来源、版本及散列的记录保留原审核，并可补齐新提供的本地文件。版本或散列变化后按新记录待核实。需要单独保留旧快照视图时，可使用另一个目录。

```text
python -m tools.research.issue92.snapshot SNAPSHOT --catalog CATALOG
```

初筛覆盖 21 个项目，其中 15 个项目有入选工作簿。433 条原始来源对应 416 个不同散列，重复来源多出的记录有 17 条。筛查权益表覆盖其中 412 个散列，对应 429 条来源。按原筛查规则，426 条来源直接符合格式和范围条件，另外 3 条是留档的压缩包内重复来源。筛查外的 4 个散列包括两个模板格式、一份 Excel 锁文件和一份压缩包内独有文件。分别核对读入状态后，412 份分为 265 份含公式、144 份无公式和 3 份读取失败。24 份有生成器或输入依据的候选均待核实。

新克隆可离线运行 `python -m pytest -q tests/test_issue92_catalog.py tests/test_issue92_snapshot.py`。自建输入由测试创建，无需私有库和外部计算引擎。[首批工具目录](https://ferryhe.github.io/AI-Actuarial-CaseStudy/excel/)
