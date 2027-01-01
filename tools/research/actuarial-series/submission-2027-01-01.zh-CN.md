# Excel-to-Act 国际投稿与 arXiv 操作指南

2027 年 1 月 1 日核对 · [四篇研究修订与英文论文](research-2027-01-01.zh-CN.md) · [书目文件](references-2027-01-01.bib)

**建议先完成验证论文，再发布第一份预印本。** arXiv 公开带编号和版本的研究稿，期刊另行组织同行评审。原技术报告可供读者追溯项目演进。英文论文要有可独立审阅的研究问题、方法、结果与局限。[arXiv 审核标准](https://info.arxiv.org/help/moderation/index.html)明确区分内容审核与同行评审，也可能拒收只提出计划的稿件。

## 1　先定读者和稿型

| 论文 | 目标读者与期刊建议 | 何时值得投 |
|---|---|---|
| A · 第一、三篇合稿 | 精算模型负责人和验证人员。优先考虑 [Annals of Actuarial Science 的 Original Research Papers](https://www.cambridge.org/core/journals/annals-of-actuarial-science/information/author-instructions/preparing-your-materials) | 根据实际条款或可公开的产品规则构造独立事件表。若主张验证器更有效，须完成同源隔离的配对盲测，给出误报、回归、费用和区间 |
| B · 第二、四篇合稿 | 并行算法和计算系统研究者。[Journal of Parallel and Distributed Computing](https://www.sciencedirect.com/science/journal/07437315)收录加速器与并行应用性能研究 | 公开复现全期、分段全期和截断。补齐同预算 CPU、逐轮记录及第二类负载，验证哪些条件下结果保留而运行变慢 |

**AAS 的栏目选择尤其重要。** [期刊说明](https://www.cambridge.org/core/journals/annals-of-actuarial-science/information/author-instructions/preparing-your-materials)区分原创研究与 Actuarial Software。软件栏目要求可复现的实用案例、验证材料和 GPL-2 或 GPL-3 软件许可。此项目[现有声明](../../../pyproject.toml)为 Apache-2.0。建议以可独立评价的精算验证方法作为原创研究贡献。若文章实质是介绍软件，先向编辑澄清栏目与许可适用范围。不要直接改许可或将代码许可套用到论文。

## 2　首篇英文稿的准备顺序

1. 以期末件数相同、给付相差 3,000 元开篇。说明哪些观测从原理上无法识别减员顺序。与 [Almasi 等的迁移测试](https://doi.org/10.1145/3213846.3213861)直接比较，明确新增问题。
2. 给出四种正确性的判据、参考来源和故障分类。把合成反例、历史解析器修复、预先冻结的盲测结果分表。若只写方法论文，结论限于能证明或复现的命题，删去对真实生产收益的推断。
3. 准备可公开的最小工作簿、独立事件表、环境与版本、复算命令、结果表和失败案例。确认读者用同一版本可以运行。原稿 [trace_formula.py](trace_formula.py) 的旧接口问题见[补遗](addendum-2026-12-31.zh-CN.md)，未复验前不要将该命令列作当前版本的可运行示例。注明受限材料的范围和原因，移除真实保单、私人路径、未授权工作簿、编译日志中的机密信息和源文件注释中的内部内容。
4. 按 [AAS 编稿要求](https://www.cambridge.org/core/journals/annals-of-actuarial-science/information/author-instructions/preparing-your-materials)使用英式英语，摘要 150–200 词，正文稿控制在 35 页以内，使用 Harvard 引文、连续编号公式。列关键词、通讯方式、利益冲突、数据可用性、资金来源和参考文献。另查[研究透明度政策](https://www.cambridge.org/core/journals/annals-of-actuarial-science/information/journal-policies/research-transparency)。
5. 按实际使用披露 AI。本文涉及辅助检索、草拟文字和研究设计。若采用生成文字或翻译，在致谢或脚注说明工具与用途。若用于数据收集或分析，在方法中交代过程和核对方式。作为研究对象的 Agent 另列版本、提示、输入隔离、重试和预算。作者应亲自核实原文、数字、资助与署名，AI 不列为作者。见 [AAS 的 AI 条款](https://www.cambridge.org/core/journals/annals-of-actuarial-science/information/author-instructions/preparing-your-materials)和 [arXiv 的 AI 条款](https://info.arxiv.org/help/moderation/index.html)。

## 3　arXiv 从注册到公开

1. **确认预印本政策。** [Cambridge 政策](https://www.cambridge.org/core/open-research/preprint-policy)允许在期刊投稿前公开预投稿版本。A 稿可先放 arXiv，再在期刊稿及投稿信中说明预印本、原报告和新增工作。B 稿投稿前另核对目标刊当时的预印本、匿名评审和许可政策。只上传自己有权公开的版本。
2. **以作者本人账号登录 [arXiv](https://arxiv.org/user)。** 在用户页选 `START NEW SUBMISSION`，核对联系方式、合著者同意和分发权。按[官方操作页](https://info.arxiv.org/help/submit/index.html)逐项填写。
3. **按主要贡献选分类。** A 若以软件测试、共同错误和实证检错为主，首选 `cs.SE`。B 若以 CPU/GPU 并行性能为主，首选 `cs.DC`。主贡献转向编译转换时考虑 `cs.PL`，以金融估值计算方法为主时考虑 `q-fin.CP`。只在与第二个研究群体实质相关时交叉列类，同一稿件只交一次。分类由审核决定。参见[分类定义](https://arxiv.org/category_taxonomy)。
4. **检查背书资格。** 首次投稿或进入新类别时，系统检查 endorsement。机构邮箱本身不能确保通过。已有合著论文可按规则认领。系统若要求个人背书，选择类别后查收邮件，在同领域近期论文的摘要页底部查 `Which authors of this paper are endorsers?`，向熟悉工作的合格作者提供系统链接、稿件和研究说明。背书解决分类投稿资格，论文仍须审核。[官方背书说明](https://info.arxiv.org/help/endorsement.html)
5. **选择文章许可。** 先核对合著者、资助方、第三方图表及期刊条件。可比较 arXiv 永久非独占分发许可与 CC BY 4.0 等选项。已公开版本的许可不可撤回，各版本可选不同许可。代码和数据另行声明。[许可选项](https://info.arxiv.org/help/license/index.html)
6. **上传、编译和预览。** 使用 LaTeX 写作时提交主文件、引用文件、图片和必要样式，打成 zip 或 tar.gz。按[TeX 指南](https://info.arxiv.org/help/submit_tex.html)提供所需的 .bib 或 .bbl，检查主文件与参考文献是否正确。Word 等非 TeX 来源可交[嵌入字体的单个完整 PDF](https://info.arxiv.org/help/submit_pdf.html)。不要只交 LaTeX 导出的 PDF。逐页检查系统生成稿，尤其核对公式、负号、图例、引文和补充材料链接。
7. **核元数据并最终提交。** 题名、作者次序、摘要、主分类和必要备注应与文稿一致。未发表时留空期刊出版信息。完成 `Submit Article` 后跟踪状态。审核可能暂缓或改分类，正式公开后才引用文章编号。按[现行频率规则](https://info.arxiv.org/help/moderation/index.html)，每位作者每个 UTC 自然月最多提交两篇新稿，同时处于活动状态的新稿最多三篇。
8. **维护版本。** 同一研究修订时用 [Replace](https://info.arxiv.org/help/replace.html) 形成 v2 等版本，先前公开版本仍可访问。期刊正式出版后，用[期刊信息与 DOI 更新](https://info.arxiv.org/help/jref.html)关联正式论文，勿将出版社排版版直接当作可自由再发的文件。

## 4　期刊另行提交

AAS 通讯作者需要 ORCID。通过[AAS 投稿页](https://www.cambridge.org/core/journals/annals-of-actuarial-science/information/author-instructions/submitting-your-materials)进入 ScholarOne，或使用其支持的 Overleaf 入口。附上匿名或非匿名材料时以系统提示为准。在投稿信说明已公开稿件、重用数据、研究新增贡献和材料限制。同一稿件不要并投多家期刊。

**当前状态。** 已完成中文修订、[A 稿全文](validation.en.md)、[B 稿全文](execution.en.md)、书目及可复算反例。独立验证器的净检错增益、生产回归率和通用设备切换点均未确定。正式投稿前仍需作者确认署名、所属机构、资助、利益冲突和数据发布权限。本次没有申请背书、上传或投稿。
