# meeting-notes-expert

把中文转写稿、会议记录和零散笔记整理成可编辑的 Word 纪要。每个议题把讨论依据和决议放在一起，待办表集中列出谁来做、谁协助、何时完成。

[查看完整示例](references/agenda-example.md) · [Word 排版规范](references/reading-layout.md) · [技能说明](SKILL.md) · [v1.29.0 更新记录](CHANGELOG.md) · [MIT 许可](LICENSE)

## 成稿示例

以下节选自虚构会议「样品试制与交付安排」，展示一个议题和整场会议的待办表。

### 样品验收

**核心讨论**　两次看样使用的光源不同，同一块布的颜色看起来有差异。

**决议**　统一在标准光源下对照签样，验收合格后方可寄出。

### 待办事项

| 序号 | 待办任务内容 | 责任人 | 协办人 | 完成时限 | 备注 |
| :---: | --- | :---: | :---: | :---: | :---: |
| 1 | 完成试样 | **林晓** | 周宁 | 12月18日 | 逐色留样 |
| 2 | 核对色差 | **陈雨** | 林晓 | 12月21日 | 记录结果 |
| 3 | 寄出样品 | **周宁** | — | 12月22日 | 回传单号 |

## 快速开始

### 在 AI 助手中整理原始材料

把完整仓库放入所用助手的技能目录，确保 `SKILL.md` 位于下列任一路径下。选一个目录安装即可。

```text
~/.codex/skills/meeting-notes-expert/
~/.agents/skills/meeting-notes-expert/
~/.claude/skills/meeting-notes-expert/
```

进入该目录，运行 `python -m pip install -r requirements.txt` 安装依赖。助手加载技能后，附上材料并说明需要的结果。

> 请用 meeting-notes-expert 把附件整理成 Word 会议纪要。按议题写清讨论依据和最终决定。没定下来的事项说明原因，会上明确安排的工作放进待办表。

可提供纯文本、Markdown、DOCX、SRT、VTT，或含 `segments` 的转写 JSON。保留原文中的时间戳和说话人，方便核对。只有音视频时，请先用转写工具生成文字稿。

### 在命令行复现示例

命令行工具处理已经整理好的底稿。若已安装技能，直接进入技能目录，从安装依赖这一步开始。单独试用可用 Git 和 Python 3.10 及以上版本，在虚拟环境中执行以下命令。

```bash
git clone https://github.com/QIUZHI27/meeting-notes-expert.git
cd meeting-notes-expert
python -m pip install -r requirements.txt
```

在仓库根目录依次校验底稿、生成 Word、检查版式，再从 Word 读回并导出结构化数据。

```bash
python scripts/validate_minutes.py references/agenda-example.md
python scripts/word.py create references/agenda-example.md --kind minutes -o minutes.docx
python scripts/word.py check minutes.docx
python scripts/validate_minutes.py minutes.docx --export minutes.json
```

**预期结果**　`minutes.docx` 包含七项基本信息、六节正文和一张待办表。版式检查返回 `"layout_warnings": []`。`minutes.json` 中的 `document_kind` 为 `agenda`，`document_status` 为 `complete`，共有 3 条决议、3 项待办。

再次运行时请换用新的输出文件名。`word.py create` 会拒绝覆盖已有的 DOCX，`--export` 会覆盖同名 JSON。

## 常规纪要怎么写

v1.29.0 起，新建常规纪要采用办公规范第二版。指定「格式 2」也使用这一版。标题下依次写会议主题、会议时间、会议地点、主持人、记录人、参会人员和缺席人员。缺失的基本信息用「—」保留位置。

| 章节 | 写作要点 |
| --- | --- |
| 一、会议目的 | 用两三句话交代背景和本次要解决的问题。 |
| 二、会议议程 | 按顺序逐条列出议题。 |
| 三、会议内容摘要 | 每个议题先写核心讨论，再写结论或决议。尚未决定时写明「未形成决议」和原因。 |
| 四、待办事项 | 按示例的六列填表，一行一事。责任人或完成时限未定时填「待定」，未提及协办人时填「—」。 |
| 五、下次会议计划 | 分别列出预计时间和预计议题，未确定的项目填「待定」。 |
| 六、其他需要说明的事项 | 记录需协调、上报或延期的事项，没有补充时写「无」。 |

六节都保留。只有会上明确安排的工作才进入待办表。没有任务时保留表头，并在表后写「本次会议未形成待办任务。」未形成决议的内容留在对应议题下，导出时不计入决议。

制作自己的底稿时，可复制[示例 Markdown](references/agenda-example.md)，保留标题层级和表头，按实际情况增减议题和任务。章节和议题编号由 Word 自动生成。详见[写作模板](references/templates.md)和[分工提取规则](references/extraction.md)。

### Word 排版

- **页面与信息栏**　A4 纵向，四边各留 25 毫米。标题和主题居中。时间、地点与主持人、记录人分栏排列，长字段自动改为通栏。
- **议题与决议**　章标题和议题标题分别用 16 磅、14 磅黑体，正文用 12 磅宋体，行距 22 磅。讨论和决议的续行对齐正文，黑白打印也能靠文字区分已定与未定。
- **表格与页脚**　待办表无底色、无竖线，表头和责任人加粗，跨页重复表头。页脚左侧显示会议主题，右侧显示当前页码和总页数。

### 其他文种

正式表决记录、专项复盘、站会简报、访谈、播客、讲座和分层评审可按[各自的模板](references/templates.md)整理。历史纪要支持按原结构读回和校验。需要精简交付时，可明确要求一页版、分工摘要或会前简报。

`word.py create` 支持 `--kind minutes`（纪要）、`--kind summary`（听脑风格总结）和 `--kind document`（普通文档）。总结稿有可靠时间戳时可生成可点击的章节速览。已有文件的批注、修订和预览见 [Word 操作说明](references/formatting.md)。

## 核对原文与导出数据

将下方的 `transcript.txt` 换成与纪要对应的真实原文。`--json` 保存校验报告，`--export` 保存纪要内容，两者可以一起使用。

```bash
python scripts/validate_minutes.py minutes.docx --source transcript.txt --json checks.json --export checked-minutes.json
```

校验器检查章节、议题、表头和字段。提供原文后，还会核对数字、日期、责任人和出处。时间戳会先被剔除，避免把 `[00:12]` 当作「12 件」的依据。是否真正达成共识、是否遗漏关键分歧，仍需对照原文判断。

| `document_status` | 含义 |
| --- | --- |
| `complete` | 没有失败项或警告。 |
| `degraded` | 存在警告，需逐项复核。 |
| `failed` | 存在失败项，需修正后重新校验。 |

自动化流程可加 `--strict`，让警告也触发非零退出码。常规纪要的 `action_items` 每项包含 `id`、`task`、`owner`、`collaborator`、`due`、`note`。完整字段见 [JSON Schema v4](references/minutes-schema.json) 和[章节配置](references/sections.json)。

## 跟踪同一系列会议的待办

同一系列会议共用一个索引，按时间顺序录入，每次会议只追加一次。首次运行建立基线，后续运行把新旧任务的对比结果写入 `follow-up.json` 的 `cross_meeting_report`。

```bash
python scripts/validate_minutes.py minutes.docx --index series.jsonl --compare --export follow-up.json
```

| 字段 | 需要关注的变化 |
| --- | --- |
| `slipped` | 完成时限比上次更晚，列出前后日期和累计延期次数。 |
| `must_act` | 累计延期至少两次且仍未完成，需重新确认分工、时限或范围。 |
| `vanished` | 上次尚未完成，本次未再提及，需确认是否遗漏。 |

任务按责任人和归一化后的任务文字匹配。表格序号只在当次会议内有效。更换责任人或改写任务名称后，同一项工作可能被识别为新增任务。

## 依赖与自检

基础 Markdown 校验只需 Python 标准库。`python-docx` 用于读写 Word 和处理表格，`PyMuPDF` 用于将 PDF 转为逐页预览图，`jsonschema` 用于检查导出结构。未安装 `jsonschema` 时，该检查标记为 `SKIP`，不影响文档状态。

批注、留痕修订和文档渲染可调用另行安装的 Codex Documents。运行 `python scripts/word.py tools` 查看可用工具，也可通过 `DOCUMENTS_SKILL_DIR` 指定安装目录。基础 Word 制作和读回可独立运行。

```bash
python scripts/validate_minutes.py --selftest
python -I tests/test_all.py
python -I tests/test_word.py
```
