---
name: weekly-skill
description: 把真实论文 PDF/科研材料转成学术汇报 PPT：按听众、时长和固定页数重构主线，为每页保留可核验的图/表/章节证据映射，使用给定模板或起始稿生成可编辑演示文件、非复读讲稿和真实渲染预览。适用于论文转学术 PPT、组会/答辩/文献汇报、模板化幻灯片、图表定位与证据追溯任务。
---

# 论文转学术 PPT：先重构论证，再交付证据可追溯的可编辑演示

## 交付目标与硬约束

把一篇论文从“连续叙述”改写为“页级离散表达”：**一页一个主张，主张背后挂着论文里的具体图、表、章节或数据**；在给定模板/起始稿里排得下、讲得通、打开就能放映；交付后能逐页复核。

- **优先级**：实际 `/input/case.json`、`/input/task.md`、真实论文、真实模板/起始稿 ＞ 本 Skill 约定 ＞ 任何默认假设。`case.json` 的 `output_contract` 字段必须逐一出现在 `result.json`。
- **先有成品再打磨**：64 次模型请求 / 900 秒 / 单次回答 16384 tokens。约 450–550 秒前完成第一版 `presentation.pptx` 与结果记录，随后只修具体页和具体字段；不要从头重来。
- **不造事实**：不编造数值、单位、图号、章节号、引文、作者、受众或对比结果；不把示意图/合成数据说成实验测量；不把他人结果说成本文结果。
- **不覆盖模板**：复用真实 master/layout/theme/标题占位符/主题字体与配色/页脚。不得用自绘背景冒充模板，不静默缩小到不可读字号；排不下就精简内容、换布局或如实报告。
- **技术校验 ≠ 科学评审**：构建/审校通过只证明文件与证据链的技术状态；最终仍要打开实际渲染图检查图义、归属、条件和版式。

本 Skill 基准目录记为 `$SKILL_DIR`（Harbor 下 `/skills/weekly-skill`；也可用本文件所在目录）。运行时工作目录是 `/app/work`，最终产物是 `/app/output`。

## 依赖与运行时

需要 Python 3.10+、`python-pptx`、`PyMuPDF`、`Pillow`；`python-docx` 仅在 DOCX 输入时需要；真实预览需要 LibreOffice `soffice`。脚本会从 PATH、环境变量、标准位置和 Windows 注册表自动发现 soffice。没有渲染器时仍保留可编辑 PPTX，但必须标 `partial` 并写明限制，不得声称已完成 Office 渲染。

## 四步流程（只运行 `run_case.py`，不要另起一套旧脚本）

```bash
SKILL_DIR=${SKILL_DIR:-/skills/weekly-skill}
python3 "$SKILL_DIR/resources/run_case.py" prepare \
  --case /input/case.json --task /input/task.md \
  --work /app/work --out /app/output
```

`prepare` 会读取实际输入、抽取 PDF/DOCX/TXT 的逐页文本与定位、自动生成 `figures.json` 候选图表页裁切、盘点真实 PPTX 的 master/layout/占位符/主题，写出 `/app/work/source/source.json`、`brief.md`、`figures.json`，并生成**可构建的逐字证据草稿** `/app/work/outline.json`（带 `meta.draft=true`）。已有作者大纲默认保留；只有明确要丢弃并重建时才加 `--force`。

```bash
# 阅读 brief.md、source.json、figures.json 和实际模板后，改写 /app/work/outline.json
python3 "$SKILL_DIR/resources/run_case.py" render --work /app/work --out /app/output
```

`render` 执行：严格校验大纲 → 用真实模板/起始稿生成可编辑 `presentation.pptx` 与证据/计划/字体/变更记录 → 独立重开并核验 → LibreOffice 导出 PDF、PyMuPDF 生成逐页 PNG 和 `rendered/contact-sheet.png`。`verification.json` 为 `failed` 时先修大纲重跑，不用 `|| true` 吞错。

```bash
# 必须实际打开 rendered/contact-sheet.png 或每一张 rendered/slide-*.png 之后：
python3 "$SKILL_DIR/resources/run_case.py" review --out /app/output --pages all \
  --note "已打开 contact sheet/PNG，检查了页边、图文遮挡、图注完整、单位与来源定位"
python3 "$SKILL_DIR/resources/run_case.py" finish \
  --case /input/case.json --task /input/task.md --work /app/work --out /app/output
```

`review` 只记录你确实做过的视觉检查（没有视觉能力时不要伪造）；`finish` 绑定所有动态 `output_contract` 字段，写入 `result.json`、`speaker-notes.md`、`timing.json` 与 artifact 哈希。结构/页数/真实渲染/契约字段完成即写 `ok`；候选图、未记录视觉检查、部分子检查作为 `exceptions`/warnings 保留但不阻断交付；只有 deck 硬失败、缺少渲染页或契约字段无法解析时才写 `partial`/`failed`。`review` 是质量建议，不是成功交付的硬门。

## 第一步：读材料与模板，不要相信标签

1. 读 `case.json` 全部字段：`case_id`、论文/材料路径、模板/起始稿、受众、语言、时长、**精确页数或页数上限**、字体最小值、输出字段。不要用默认 12 页覆盖案例的精确要求。
2. 打开 `brief.md` 快速定位章节、图注、数字和逐页候选；需要科学判断时回到 `source.json` 的逐页全文和实际 PDF。`figures.json` 是候选而非已确认答案，全部带 `needs_review=true`。
3. 先看模板盘点：真实布局名称、标题/正文占位符、页面尺寸、主题字体和配色。没有模板/起始稿时，builder 会生成 16:9 中性学术主题并如实记录 `neutral_theme`；不要自己画一个“假模板”。

## 第二步：以作者身份重写 `outline.json`

草稿只是底线（逐字原文、证据和通用讲稿），不是成品。必须逐页改写；完成后删除 `meta.draft`（或改成 `false`）。字段规范见 `resources/spec-guide.md`，最小接口示例见 `examples/outline.example.json`。

### 2.1 主线与页序

按论文自身贡献组织，不按段落顺序搬运：

- 页序：封面 → 研究问题/缺口 → 方法或设计 → 关键证据（按支撑关系排序）→ 讨论/边界 → 结论。结果页通常占 35%–45% 的正文页；Related Work 最多一页。
- 每页 `role` 使用 `title|problem|method|results|discussion|limitations|conclusion`（可加 `section`）。草稿的角色/页数分配只是起点，确需调整时保持论证顺序。
- 先写清“主要结论需要哪几页证据”；在页数上限内优先保留支撑主结论的证据，把次要机制写入讲稿或明确标注省略，而不是加页或缩成小字。
- 明确区分：本文结果、他人结果、示意图、合成/模拟数据、仍需验证的解释。屏幕上和讲稿中都要保留条件与边界。

### 2.2 页级主张（最重要）

每页 `title` 和 `claim` 必须是**可独立判断的实质论断**，含对象、方向、量级或条件；不能是栏目名。

| 不合格（占位/标签） | 合格（可判断的主张） |
|---|---|
| `Results 2` / `结果 2` | `干预把模拟潜伏期从 120 ms 降到 80 ms` |
| `Methods` | `单次模拟对照足以检验该汇报链路` |
| `Important findings` | `干预组报告 33.3% 更低的模拟潜伏期` |
| `Limitations` | `结论仅适用于该合成接口示例` |

- `title` 是屏幕上方的短标题（尽量 ≤ 92 字符）；`claim` 是一句完整主张。两者相同或仅差句末标点时，builder 只显示一次；不同时，`claim` 会显示为页面顶部的强调带。
- 一页只承载一个中心主张；不要把三个互不相关的结论塞进同一页。

### 2.3 要点与信息密度

- `bullets` 通常 2–4 条，每条是 1–2 行的可讲短语，不复制长段落；硬上限 6 条。细节、限定和推导放在 `notes`。
- 长句改写为短语时，**数值、单位、方法名、比较方向、结论限定原样保留**。不得四舍五入、换算单位、把“绝对百分点”写成“相对百分比”或反向改写。
- 若 `language`/受众语言与论文原文不同：屏幕标题、claim、要点和讲稿用目标语言写；`verbatim_quote` 仍保留原文（脚本按原文页码核查），数字、单位、专有名词原样保留。不要用机器翻译后的句子充当 `verbatim_quote`，也不要在翻译中改变比较方向或条件。
- 不要把所有页面做成同一张项目符号列表：有真实图时用 `figure`；有 2–4 个关键数字时用 `metrics`；有输入-处理-输出步骤时用 `pipeline`；有明确两组对照时用 `compare`；有多行精确条目时用 `table`。
- 不要把示意/流程图当实验数据；不要把装饰图当论文图；没有真实可用的图时保留文字证据并说明限制，不生成替代图片。

### 2.4 证据映射与图表

每个内容页至少有一个 `evidence` 对象；每个非空 `verbatim_quote` 必须是所引物理 PDF 页上的连续原文（NFKC/空白归一化可以，措辞、数字、符号不可改）：

```json
{
  "page": 4,
  "kind": "figure",
  "section": "Results",
  "figure": "Figure 3",
  "verbatim_quote": "Figure 3. 完整图注原文，包括条件和单位。",
  "source_bbox": [60, 230, 550, 540],
  "status": "verified_visual",
  "figure_id": "F03"
}
```

- `page` 是 1 基物理页，不是印刷页码。`kind` 可用 `text|section|data|figure|table|equation|schematic|experimental_data|image|chart`。
- 图/表的 `figure`/`table` 编号必须真实存在于所引页；不要用“看起来像”的编号。`verbatim_quote` 用于图/表时必须是**完整真实图注**，不是自己复述的句子。
- 显示图片用 `assets`：`{"evidence_index":0,"figure_id":"F03","kind":"experimental_data"}`。`figure_id` 取自 `figures.json`；可覆盖 `crop_bbox`（PDF 点坐标）但必须包含声明的编号和完整图注。
- `figures.json` 里的候选裁剪是自动生成的：先打开 `crop_path`，核对编号、完整图注、坐标轴/单位/图例、是否混入相邻栏。确认后把对应 evidence 的 `status` 改成 `verified_visual`；未人工确认的候选会保留为 `candidate_visual` 并在 `result.json` 的 exceptions 中提示，不阻断已通过像素/标签核验的交付，但不要谎称已人工核对。
- `kind` 必须区分 `experimental_data`、`schematic`、`synthetic_data`、`other_source_visual`。图注/上下文不确定时不要猜成实验数据。
- 图内数值无法从文本层定位时，在对应 evidence 写 `"transcription": "Figure 3 中读到的原值：..."`，并明确这是视觉转录；不要伪造页码引文。由已有数值计算的派生值单独写 `derivations: [{"value":"33.3%","expression":"(120-80)/120"}]`，脚本会做安全算术核验。

### 2.5 讲稿/备注

`notes` 必填，推荐四段结构（缺省时 builder 只要求可讲述内容，但完整结构更利于评审）：

```json
{
  "transition": "这页承接上一页的缺口，并为下一页证据做铺垫。",
  "emphasis": "强调比较对象、单位和适用条件；不要把相关性说成因果。",
  "question": "听众最可能追问：为什么选这个条件？→ 回到 p.4 的图注/方法段核对。",
  "supplemental_evidence": "被追问时补充的样本、基线或误差信息，并给出页码/图号。"
}
```

备注必须提供页面文字**没有**的讲解价值：过渡、强调、条件、边界、可能追问与备用证据。不要复述页面句子，不要只写“过渡/强调”空标签；脚本会检查笔记与可见文字的 4-gram 重合率。

### 2.6 模板与版式字段

- 模板/起始稿的真实 master/layout/theme 由 builder 继承；等页数的起始稿按 index 改写并清除旧示例内容，不等页数时从起始稿的真实布局新建；页数必须与 `target_slide_count` 完全一致。
- 不必手写坐标。用语义字段选择版式：
  - `layout: "cover"`（或 `role: "title"`）：封面，使用标题页/副标题占位符；
  - `layout: "section"`：章节页，大号章节数字 + 标题；
  - `bullets`：3–4 条主张支撑；4 条以上自动双栏卡片；
  - `figure`：`assets` 非空时自动使用；侧栏/上下排版按图像纵横比选择；
  - `metrics`：`metrics: [{"value":"80 ms","label":"..."}]`（2–4 项）；
  - `pipeline`：`steps: ["输入","处理","输出"]`（2–5 步）；
  - `compare`：`compare: {"left":{"heading":"基线","items":[...]},"right":{...}}`；
  - `table`：`table: {"headers":[...],"rows":[[...],...]}`（原生可编辑表格，最多 6 列 8 行；更大用论文表格裁剪）。
- 每个内容页自动带 `role` 小标签、`claim` 强调带、`Source: p.x · Figure y` 页脚和模板占位符继承；不要把 `source`/页码当装饰覆盖模板页脚。
- 字体最小值来自案例或默认 26/18pt；builder 不自动缩小到最小值以下。长标题/要点先精简或换页；“装不下”会返回 `BUILD REJECTED`，不会静默丢内容。

## 第三步：渲染、独立审校与修错

`run_case.py render` 后先读 `verification.json` 与 `render-report.json`：

- `verification.json` 重新打开 ZIP/PPTX、检查页数、master/layout/theme/页尺寸、可编辑标题/主张/要点、字体下限、讲稿与页面文字重合、引文页码、图号、数字/单位、图表像素来源；再真实导出 PDF 并核对逐页文本、替换字形、越界和空白页。
- `BUILD REJECTED`：读错误中的页和字段，修 `outline.json` 后重跑；不要降低证据标准或把失败状态改成成功。
- `verification.json` 为 `failed`：先修对应内容/结构，重跑 `render`。`partial`：若来自 `candidate_visual`、缺渲染器或缺字段，按下一节处理并在 `result.json` 如实保留。
- 真实视觉检查：打开 `rendered/contact-sheet.png`（或每张 `rendered/slide-*.png`），检查文字溢出/被遮挡、图注与坐标轴是否完整、图义是否为该页主张的证据、模板标题/页脚是否保留、颜色对比和留白是否合理。发现版面问题就改大纲并 `render`，不要只改 `verification.json`。
- 只有实际打开后，才运行 `review --pages all --note "..."`；`visual-review.json` 会记录页 PNG 哈希和接触表哈希。

## 第四步：动态契约交付

```bash
python3 "$SKILL_DIR/resources/run_case.py" finish \
  --case /input/case.json --task /input/task.md --work /app/work --out /app/output
```

`finish` 会：
- 用实际 case_id 和 `output_contract` 逐字段绑定演示/PDF/预览/证据/计划/讲稿/变更/验证/渲染/视觉记录；
- 无法从真实产物派生的字段保持 `null` 并列入 `unresolved_contract_fields`；
- 只要结构/页数/真实渲染通过且契约字段均已绑定，就写 `status: "ok"`；候选图、未记录视觉检查、部分子检查写入 `exceptions`/`limitations`。硬失败、缺少渲染页或契约字段无法解析时才写 `partial`/`failed`。
- 不要手写或编造 `result.json` 字段、分数、baseline 对照或未测得的效率数字。

`result.json` 的核心字段：`case_id`、`status`、`pipeline_status`、`presentation_path`、`rendered_pdf`、`preview_pages`、`preview_contact_sheet`、`evidence_map`、`content_map`、`slide_plan`、`font_template`、`changes`、`run`、`verification`、`render_report`、`visual_review`、`speaker_notes`、`sources`、`input_provenance`、`artifacts`、`compliance_checks`、`exceptions`、`limitations`、`unresolved_contract_fields`。

## 异常处理（逐项有分支，禁止静默失败）

| 情形 | 处置 |
|---|---|
| PDF 加密/需要口令 | 记录 `pdf_encrypted`，不猜正文；保留可编辑骨架或明确失败，`status=partial/failed` |
| 扫描件无文本层 | 记录 `no_text_layer`；可用环境 OCR 辅助阅读，但 OCR 猜测不算逐字引文；图注/数值无法确证则不填 |
| 图表裁不出来/矢量图无内嵌图 | 用 `figures.json` 低置信候选或整页裁剪并标 `needs_review`；仍不确定则只保留文字证据并在 `uncertainty` 说明 |
| 图内数值 | 用 `transcription` 显式标注视觉转录；不伪造文本引文和页码 |
| 模板打不开/无布局/无占位符 | 真实模板错误写入 `exceptions`；有可用布局才继续；无模板时使用中性 16:9 主题并记录 `neutral_theme` |
| 设计器说标题/要点/图注装不下 | 精简文本、减少图片或换版式；不自动缩小到下限以下、不丢内容 |
| 字体缺失 | 保留模板主题字体并记录运行时字体告警；关键标题缺字/替换风险写入 `exceptions`，交付状态按实际渲染页是否完整判定 |
| 页数超限/不够 | 在 `target_slide_count` 内重排；结果页优先于背景细节；绝不擅自加页或删证据 |
| 渲染器缺失/转换失败 | 保留 PPTX 与日志，`status=partial` 并写明“未完成 Office 渲染”；不伪造 PNG |
| `output_contract` 有未知字段 | 保持 `null`、列入 unresolved；不要把字段名臆造为成功值 |

## 完成前检查清单

- [ ] 实际阅读了论文全文、限制和 `/input/case.json` 的精确页数/受众/语言/时长；没有按段落顺序搬运。
- [ ] 每页一个可判断主张；结果页有图/表/数据的真实证据；没有占位式标题、空泛要点或示意图冒充实验数据。
- [ ] 每个页级 `verbatim_quote` 在对应物理页可定位；图/表编号真实；所有数字/单位在引用页、转录或派生记录中可核验。
- [ ] `notes` 有过渡、强调、追问/条件/备用证据，且不复述页面。
- [ ] PPTX 使用真实模板/起始稿的 master/layout/theme/footer；页数准确；标题、正文、表格、标签都是可编辑对象；图表是真实论文裁剪。
- [ ] `rendered/presentation.pdf` 与逐页 PNG 来自当前 PPTX；实际打开 `contact-sheet.png` 或全部 PNG 并记录 `visual-review.json`。
- [ ] `run_case.py finish` 返回 `ok` 且 `unresolved_contract_fields` 为空；若有 `partial`，`exceptions` 写清真实原因与限制。
- [ ] 提交包只含文本 Skill/脚本/规范/示例，不含论文原件、模板原件、PPTX/PDF/PNG 成品、正式答案或账号凭证。

自测（只证明接口和异常路径，不替代正式案例成绩）：

```bash
python3 "$SKILL_DIR/tests/selftest.py" --work-dir /tmp/p2d-selftest
```
