# `outline.json` 规范（p2d-outline/2）

`outline.json` 是作者与构建器之间的唯一接口。`prepare` 生成的 `meta.draft=true` 文件只是逐字证据底线；交付前应由写作者重写，去掉 `meta.draft`。

## 顶层字段

```json
{
  "schema": "p2d-outline/2",
  "case_id": "actual-case-id",
  "source_pdf": "/input/paper.pdf",
  "template": "/input/template.pptx",
  "starting_deck": "/input/starting_deck.pptx",
  "target_slide_count": 12,
  "language": "zh",
  "audience": "实验室组会",
  "time_minutes": 10,
  "output_contract": ["editable_presentation", "evidence_map", "rendered_pdf"],
  "font_policy": {"title_pt": 30, "body_pt": 20, "caption_pt": 11, "table_pt": 18, "title_min_pt": 26, "body_min_pt": 18},
  "slides": []
}
```

- `source_pdf`：论文 PDF 或 DOCX/TXT 的绝对路径；相对路径按 outliner 所在目录解析。
- `template` / `starting_deck`：真实模板与起始演示稿，可为空。优先保留起始稿的 master/layout/theme；等页数时按 index 改写原页并清理示例正文，不等页数时用其真实布局新建。
- `target_slide_count`：必须等于 `slides` 长度，必须服从 `case.json`/`task.md` 的精确页数或上限。
- `language`、`audience`、`time_minutes`：来自案例，不得硬编码默认值。
- `font_policy`：像素/字体下限；不写则默认标题 30pt、正文 20pt、图注 11pt、表格 18pt、标题下限 26pt、正文下限 18pt。构建器不会悄悄低于下限缩字。
- `output_contract`：原样保留案例要求，由 `finish` 动态绑定；不要删字段。

## 单页字段

| 字段 | 必填 | 说明 |
|---|---|---|
| `id` | 建议 | 稳定页标识，如 `S01` |
| `role` | 是 | `title`/`problem`/`method`/`results`/`discussion`/`limitations`/`conclusion`，也可 `section` |
| `title` | 是 | 页面上方可独立判断的短标题（建议 ≤ 92 字符），不写“Results”等栏目名 |
| `claim` | 内容页必填 | 一页的中心论断；与 `title` 相同或仅差句末标点时只显示一次，否则显示为强调带 |
| `bullets` | 视版式 | 2–4 条、1–2 行短句，最多 6 条；不得复制长段或与标题重复 |
| `layout` | 否 | `cover|section|bullets|figure|metrics|pipeline|compare|table`；由语义字段自动推断时可不写 |
| `evidence` | 内容页至少 1 条 | 逐页证据对象，见下 |
| `assets` | 图表页 | 真实论文图表裁剪；`evidence_index` 指向本页 `evidence` |
| `metrics` | `metrics` 版式 | `[{"value":"80 ms","label":"干预组"}]`，2–4 项 |
| `steps` | `pipeline` 版式 | 2–5 个短步骤 |
| `compare` | `compare` 版式 | `{"left":{"heading":"","items":[]},"right":{...}}`，每侧 1–4 条 |
| `table` | `table` 版式 | `{"headers":[...],"rows":[[...],...]}`，最多 6 列 8 行；更大用论文表格裁剪 |
| `notes` | 是 | 可为四段对象或可讲述字符串；四段对象更利于评审 |
| `derivations` | 派生数值时 | `[{"value":"33.3%","expression":"(120-80)/120"}]`，表达式只能做安全加、减、乘、除和括号 |
| `transcription` | 仅图内读数时 | 视觉读数说明；不等于文本引文，不省略计量单位 |
| `seconds` | 否 | 建议讲述秒数；不影响页数 |

### `evidence` 对象

```json
{
  "page": 4,
  "kind": "figure",
  "section": "Results",
  "figure": "Figure 3",
  "verbatim_quote": "Figure 3. 完整真实图注原文。",
  "source_bbox": [60, 230, 550, 540],
  "status": "verified_visual",
  "figure_id": "F03"
}
```

- `page`：1 基物理 PDF 页。必须和逐页文本索引一致。
- `kind`：`text|section|data|figure|table|equation|schematic|experimental_data|image|chart`。
- `verbatim_quote`：该页上的连续原文；脚本按 NFKC/空白归一后判断。图/表用完整真实图注，不要改成自己的复述。改述放在 `claim`/`bullets`，来源句保留原文。
- `figure` / `table`：真实存在的编号，如 `Figure 3`、`Table 2` 或 `图 3`、`表 2`；只允许用编号加可选标点，不能写不存在的编号。
- `source_bbox`：PDF 点坐标 `[x0,y0,x1,y1]`，可省略；写了就必须与实际页/图注相交。
- `status`：`text_verified|verified_visual|candidate_visual|needs_review|unavailable`。`candidate_visual`/`needs_review` 会被构建/审校保留为候选并写入 `result.json` 的 `exceptions`；确认裁剪无误后改为 `verified_visual`。候选标记本身不阻断技术通过的 deck 交付，但不要谎称已人工核对。
- `figure_id`：对应 `figures.json` 的 `Fxx`，可选。
- `transcription`：图内读数的显式转录，如 `"Figure 3 bars: control 120 ms, treated 80 ms"`；只能支持对应页上的数字核查，不替代文本引文。
- `derivation`：可在单条 evidence 写安全算术表达式（也支持页级 `derivations` 列表）；结果必须等于 `value`，且所有输入数字必须在所引页可定位或来自同页转录。

### `assets` 对象

```json
{"evidence_index": 0, "figure_id": "F03", "kind": "experimental_data"}
```

- `evidence_index` 指向本页 `evidence` 数组下标。`figure_id` 可直接从 `figures.json` 选；或写 `crop_bbox` 覆盖 bbox（`[x0,y0,x1,y1]` PDF 点坐标）。
- 裁剪必须包含声明的图/表编号与完整图注；`compose_deck.py` 会重新栅格化、读取文字、验证编号/图注，审校再验证 PPTX 内图片像素与裁剪 PNG 一致。
- `kind`：`experimental_data|schematic|synthetic_data|other_source_visual`；会影响页面脚注（如“synthetic data”）和候选状态。自动分类只给提示，作者必须核对上下文。
- 建议一页一张主图；2 张图会自动并排/上下，3 张以上会压得很小，应拆页或只保留主图。

### `notes`

```json
{
  "transition": "承接页：从上一页的缺口转到这一页的证据。",
  "emphasis": "需要强调的条件、单位、比较方向或结论边界。",
  "question": "听众可能追问什么；用哪一页/图回答。",
  "supplemental_evidence": "被追问时的备用证据或页码，不放到屏幕上。"
}
```

也可以写一个非空字符串（builder 会要求至少可讲述且与页面文字不重复）；四段结构更容易通过审校。不要写“过渡/强调/问题/补充”这类空标签，不要照抄页面标题/要点。脚本检查 `notes` 与页面可见文字的 4-gram 重合率（默认上限 62%）。

## 版式选择速查

- `cover`：封面，`subtitle` 用一句话定位；没有副标题时不要残留起始稿正文。标题过长会换行但不得越界；先删减标题。
- `bullets`：没有更好图表时的默认版式；2–3 条用大字号单栏，4 条以上自动双栏卡片。要点要与 `claim` 互补，不要重复标题。
- `figure`：有 `assets` 时优先；一页一图，左/右文或上/下图由纵横比决定；图注在裁剪内可见，不放大的截图占位。
- `metrics`：2–4 个数字卡片，`value` 必须有单位/百分号；`label` 说明指标、条件或比较方向，不能只写“结果”。
- `pipeline`：2–5 个步骤按顺序，用箭头连接；适合方法/流程/实验设计，不放无依据的数字。
- `compare`：两组明确对照（基线 vs 干预、before vs after、本文 vs 已有方法）；每侧 1–4 条，必须保持同一比较轴和同一单位。
- `table`：小而精确的表格，原生可编辑；不要把整段论文表格塞进来，也不要伪造“汇总表”。
- `section`：用于长报告分段，简短占一页，不要挤占结果页页数。

## 常见拒绝原因与修复

| 构建错误关键词 | 含义 | 修复 |
|---|---|---|
| `target_slide_count` / `page count` | 大纲页数与目标不一致 | 按案例精确页数重排；不要改案例数字 |
| `no evidence` | 内容页没有证据 | 加真实页级 evidence；封面可无证据 |
| `quote is not on cited PDF page` | 引文不在所引页/被改写 | 从 `source.json` 复制该页连续原文；图注用完整原文 |
| `number/unit ... cannot be located` | 数字或单位无页级来源 | 检查数字/单位/方向/舍入；补同页证据或 `transcription`/`derivations` |
| `does not contain its declared label` | 裁剪中没有真实图号 | 查 `figures.json` 的 bbox/label；换正确裁剪或删除该图 |
| `figure label ... not found` | 图/表编号不在所引页 | 勿猜编号；只引用实际存在的图表 |
| `notes repeat ...` | 讲稿照抄页面 | 改写成过渡、强调、条件、追问与备用证据 |
| `overflows` / `below ... pt` | 文本放不下或低于字号下限 | 精简到 1–2 行、减少要点、换版式；不要调低下限 |

## `figures.json` 使用

```json
{
  "id": "F02",
  "kind": "figure",
  "label": "Figure 2",
  "caption": "Figure 2. 完整真实图注（已合并相邻续行）。",
  "page": 5,
  "bbox": [44.0, 246.0, 416.0, 525.3],
  "crop_path": "/app/work/source/figure-crops/f02.png",
  "page_preview_path": "/app/work/source/page-previews/page-005.png",
  "confidence": "high",
  "needs_review": true
}
```

- `crop_path` 已包含 caption；先打开它和 `page_preview_path` 核对。图注跨两行时 `source_pack.py` 会尝试合并相邻续行；仍不完整就自行写 `crop_bbox`（PDF 点坐标）或在 source 中扩大 bbox，不要用不完整图注当 evidence。
- `needs_review` 是警告不是通过。把已核对的 evidence `status` 改为 `verified_visual`，才不会被当成候选图。
- 图片不重绘、不做数据数字化再画图；保留论文原始像素，必要时在讲稿中说明。

## `output_contract` 绑定

`finish` 接受常见契约形态：字段名列表、`{"fields":[...]}`、`{"properties":{...}}`、JSON Schema `required`。常见字段映射：

| 字段名 | 绑定产物 |
|---|---|
| `editable_presentation` / `presentation` / `pptx` / `deck` | `presentation.pptx` |
| `rendered_pdf` / `pdf` / `preview_pdf` | `rendered/presentation.pdf` |
| `preview` / `preview_pages` / `slide_images` | `rendered/contact-sheet.png` 或逐页 PNG 列表 |
| `evidence_map` / `content_map` / `slide_evidence` | `evidence-map.json` 的相应列表/对象 |
| `slide_plan` / `outline` | `slide-plan.json` 或 `deck_spec.json` |
| `font_template` / `theme` | `font-template.json` |
| `changes` / `change_log` | `changes.json` |
| `verification` / `qa` | `verification.json` |
| `render_report` | `render-report.json` |
| `visual_review` / `inspection` | `visual-review.json`（或布尔值表示是否全页检查） |
| `speaker_notes` / `notes` | `speaker-notes.md`（数组/对象可返回逐页内容） |
| `sources` / `provenance` | 输入来源列表与 SHA-256 |
| `timing` / `time_log` | `timing.json`（只记录实际时间戳） |
| `artifacts` / `outputs` | 文件清单、bytes、SHA-256 |

未知字段保持 `null` 并列入 `unresolved_contract_fields`，最终状态为 `partial`；不要臆造成功值。
