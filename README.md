# 公文写作助手 · wow-gongwen-writing

**v0.4.0**　注释更新 `notes.1` · [技能入口](SKILL.md) · [办文任务回归](test/acceptance.md)

为政府办公室、文秘和业务科室提供起草、整理、改稿、核稿和 Word 排版辅助。覆盖 15 种法定公文和 10 类事务性材料。按用途确定重点，按材料能证明的范围落笔。

> **提交材料前**　只使用本单位允许在当前环境处理的资料。不要向非涉密模型提供国家秘密、工作秘密或敏感信息。不能确认时用空白提纲或经单位确认可用的摘要。建议在宿主上传界面提前说明这一边界。

## 常用任务

| 你可以这样说 | 交付范围 |
|---|---|
| 这项工作需要发文吗？请说明谁有权发，能否用现有流程办理。 | 核实必要性和权限，区分条文与惯例 |
| 按以下要点直接拟一份请示，未确定的金额留空。 | 标明待补的申请额，区分估算、缺口、申报和批复 |
| 整理这份去年的会议记录，只写会议概况与议定事项。 | 相对日期以原会议为准，保留未决事项及批准条件 |
| 准备五分钟交流发言，先给提纲，我确认后再展开。 | 聚焦听众值得借鉴的做法，在提纲处停下 |
| 只核稿，不重写。 | 按实质后果指出位置、问题、依据和改法 |
| 这段压到 80 字，只要正文。 | 给可复制的改句，保留原始范围和限定词 |
| 只排版，导出 Word，正文不动。 | 按原文转排，保留原件，说明核对范围和仍需手工处理的要素 |

普通任务按委托直接办理，无需逐项确认。涉及复杂方案取舍、重大口径或用户要求分步时先对齐关键选择。默认不附版式标签和整张自查表。需要完整检查表、逐条改动说明或取数清单时可明确提出。

## 文种与依据

[文种手册](references/wenzhong-handbook.md)覆盖通知、请示、报告、批复、函、意见、通报、纪要、决定、命令、公告、通告、公报、议案、决议，以及讲话、交流与表态发言、工作总结、工作要点、工作方案、汇报材料、调研报告、政务信息与简报、述职报告、情况说明。

正式行文先核对[行文规则](references/xingwen-rules.md)和[格式要求](references/format-gbt9704.md)。主要依据为[《党政机关公文处理工作条例》](https://www.mem.gov.cn/xw/ztzl/2018/cyzd/lxyz/201207/t20120708_228323.shtml)、[GB/T 9704—2012](https://std.samr.gov.cn/gb/search/gbDetailedCNF?id=71F772D7E77CD3A7E05397BE0A0AB82A)和[《整治形式主义为基层减负若干规定》](https://www.samr.gov.cn/jjz/djfg/dnfgzd/art/2025/art_5c3e748c2d27492bb7ad7cd2fb989bf5.html)。涉及政务模型使用时参见[部署应用指引](https://www.cac.gov.cn/2025-10/10/c_1761819469929310.htm)。适用政策、地方细则及单位模板需按实际办理时点核实。

### 办文判断

- [素材分析](references/material-analysis.md)区分原始记录、可复算数据、估算、未核事实和拟议措施。事实缺口写 `【待补：具体事项】`，无据的评价删掉。缺少可比基期，不凭一个本期数字写“大幅提升”。
- [政策核对](references/policy-verification.md)将资格、适用期、范围、比例和例外分别对应到有效条文。未核引文用 `【待核对原文】`，不编造文号。没有原文、查证条件不足时明确限制。
- [读者和场景](references/audience-and-scenario.md)决定详略。[观点和论证](references/argument-and-logic.md)检查关键判断、原因和建议。只有允许代拟的目标、措施、分工、时限等使用 `【示意·待核】`，已发生的事实和决定不能这样填。
- [实质核稿](references/substantive-review.md)检查决定及执行所需条件，再按[交付清单](references/negative-checklist.md)选相应项目。稿件有关键缺口时交讨论稿。机关审核、保密审查、签发、盖章和发布仍须按本单位程序办理。

## 样稿

以下均为教学材料。前四篇使用合成素材，不能作为某地实绩。后两篇分别使用公开资料和政策原文，引用时核对适用时点。

| Word 示例 | 侧重 |
|---|---|
| [老年助餐政务信息](examples/示例-老年助餐政务信息.docx) | 已知新增服务及供餐人次，写动态，不推断覆盖率和满意度 |
| [优化营商环境工作总结](examples/示例-上半年优化营商环境工作总结.docx) | 区分受理与办结、本级与全县、法定时限与实际用时 |
| [乡村振兴交流发言](examples/示例-乡村振兴交流发言稿.docx) | 用合作社分级收购和对账过程讲清具体做法 |
| [新就业形态劳动者权益保障调研报告](examples/示例-新就业形态劳动者权益保障调研报告.docx) | 避免把受访者反映外推为全县结论 |
| [义乌基本公共服务信息专报](examples/示例-义乌市基本公共服务信息专报.docx) | 按[义乌市公开自评报告第 15 页](https://www.yw.gov.cn/module/download/downfile.jsp?classid=0&filename=c76e1d0049de4a14a6407a867b4116df.pdf#page=15)改写，保留年度和统计口径 |
| [“两新”实施方案讨论稿](examples/示例-两新提质增效实施方案.docx) | 区分[年度政策](https://www.ndrc.gov.cn/xxgk/zcfb/tz/202512/t20251230_1402851.html)、[汽车报废和置换细则](https://www.ndrc.gov.cn/xwdt/ztzl/tddgmsbgxhxfpyjhx/gzdt/202601/t20260108_1403127.html)及待核地方安排 |

[法定公文骨架](templates/fading-gongwen-skeletons.md)还提供请示、报告、函、批复、通知等常用写法。[事务材料骨架](templates/shiwu-material-skeletons.md)可按需要裁剪。

<details>
<summary>历史版本操作演示</summary>

[![历史操作视频](assets/演示封面.jpg)](assets/演示-义乌信息专报.mp4)

视频保留旧版交互和示例数据标记，仅展示操作。当前流程与实绩数据处理以本版 [SKILL.md](SKILL.md) 为准。

</details>

## 公文附注、脚注和尾注

`v0.4.0` 的 `notes.1` 构建支持 Word 原生脚注、尾注和已有稿件增注。可核对 `manifest.json` 的 `build` 字段区分同版本构建。

| 使用场景 | 推荐做法 |
|---|---|
| 说明整件公文的印发传达范围 | 用公文附注 `fuzhu`，成文日期下一行左空二字，加圆括号 |
| 解释调研报告中的统计口径、术语或样本边界 | 在对应文字后加脚注，读者可在页底查看说明 |
| 政策研究或审阅稿需要集中列明文件依据 | 在对应结论后加尾注，由 Word 在文末汇集 |

正式新稿默认不加脚注、尾注。依据、适用条件和审批事项在正文交代，内部核查信息不随对外稿发送。详见[注释与引用规则](references/citations-and-notes.md)及[新建、增注两种操作](references/export-docx-notes.md)。

可直接提出“给这份调研报告补充数据口径脚注，把已核实的政策条款作为尾注，保留原有注释，另存为 Word”。缺少出处时留待补，不虚构文件、作者、网址、页码和文号。注释与版记同时存在的新稿将版记另面排，以免重叠。

## Word 导出

写作本身无需安装 Python 库。导出需 `python-docx>=1.0`。先看[操作手册](references/export-docx-notes.md)和[脚本开头的 JSON 契约](scripts/export_docx.py)，示例命令从技能根目录执行，使用未占用的文件名。

```bash
uv run --with python-docx python scripts/export_docx.py --demo demo.json
uv run --with python-docx python scripts/export_docx.py --strict demo.json -o 讨论稿.docx
uv run --with python-docx python scripts/export_docx.py --demo-notes notes.json
uv run --with python-docx python scripts/export_docx.py --strict notes.json -o 注释示例.docx
```

建议使用 `--strict` 拦截误写字段。脚本校验正文块和附件对应关系，核对临时文件中的文字和顺序后才替换目标。只检查输入规格包含的内容，不判断事实真伪或图文是否在转写前遗漏。合订、另附和被印发件分别用 `ordinary`、`external`、`issued`。

导出器按 GB/T 9704 近似排版。单位字体、首页正文、印章空间、附件起页、版记位置和实际分页要在印制环境复核。不生成真实印章、联合行文多标志和多印章、信函及命令专用版头，不自动处理版记前空白页的特殊页码。

## 安装

远程命令安装的是对应渠道已发布的版本。安装后可核对 `SKILL.md` 中的 `metadata.version` 或 `manifest.json` 中的 `version`，本版为 `0.4.0`。

```bash
npx skills add https://github.com/onlyLT/wow-gongwen-writing --skill wow-gongwen-writing
```

**也可以交给有安装权限的助手**

```text
帮我安装一个 Agent Skill：把 https://github.com/onlyLT/wow-gongwen-writing 克隆到你加载技能（SKILL.md）的目录里。如果不确定路径，先确认你的 skills 加载目录再克隆（例如 Claude Code 是 ~/.claude/skills/，其他 Agent Skills 兼容平台用各自的 skills 目录）。克隆完成后检查目录里能看到 SKILL.md，然后告诉我安装位置和怎么触发这个技能。
```

**手动安装**　把技能目录放入平台的技能加载路径，确保目录名为 `wow-gongwen-writing` 且根目录存在 `SKILL.md`。

**作为 DeepSeek Harness（dsh）插件安装**　在 dsh 的**插件 → 添加插件**里输入 npm 包名 `wow-gongwen-writing`，或执行以下命令。

```bash
dsh plugin --profile web add wow-gongwen-writing
```

若 [npm](https://www.npmjs.com/package/wow-gongwen-writing) 仅显示占位版本 `0.0.0-stage`，或需要直接安装仓库最新版，可使用 `dsh plugin --profile web add https://github.com/onlyLT/wow-gongwen-writing`。

安装后重启 `dsh web`，在技能目录中查找 `wow-gongwen-writing`。GitHub 来源的更新提示可能显示提交哈希。两种方式任选其一，无需再复制到 `~/.dsh/skills`，该目录下的同名技能会优先加载。

**dsh 兼容性**　本版 `engines.dsh` 和 `@deepseek-ai/dsh-skill` 的版本要求统一为 `>=0.0.1-rc.1`，不设上限。历史版本的验证记录不代替新版本的实际安装测试。后续版本可以通过版本检查，实际兼容性取决于宿主是否保留技能注册接口。

<details>
<summary>开发者如何复测 dsh 兼容性</summary>

运行 `npm test` 可在不安装依赖的情况下检查插件。集成测试使用本机 dsh 的官方版本检查器和注册器，首个参数为含有 `node_modules/@deepseek-ai/dsh-app-boot` 和 `@deepseek-ai/dsh-skill` 的安装目录。可追加多个旧版测试目录，每个目录分别安装对应版本的 `@deepseek-ai/dsh-skill` 和配套的 Cordis。

```bash
npm run test:dsh -- /path/to/dsh/app /path/to/old-registry
```

</details>

## 复测

```bash
node --test test/plugin.test.js
uv run --with python-docx --with pyyaml python -m unittest discover -s test
```

第一项覆盖插件，第二项检查技能资源与 Word 内容。真实写作另按[办文测试说明](test/acceptance.md)运行。测试中的机构、数字与情境均为合成输入。
