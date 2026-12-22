# SUBMISSION — 论文转学术 PPT：证据链可追溯的新版 Skill

## 好任务：把“按页排版”变成“页级论证 + 证据追踪”

论文到学术汇报 PPT 的难点不是把段落搬进方框，而是在固定听众、时长、页数和单位模板内重新组织“问题—方法—关键证据—限制”；每页要有一个能独立判断的 claim，屏幕上的数字、单位、图号和结论必须回到原论文的物理页，还要保持可编辑、可放映、可复核。

本作品聚焦这条链路里最容易隐性出错的部分：假图号/错裁剪、改写原文充当引文、数字或单位搬运失真、示意图冒充实验数据、模板 master/layout/theme 被绕过、起始稿旧内容残留、备注复述页面、自动缩成不可读小字、文字溢出、未实际导出却声称渲染完成，以及动态 `output_contract` 字段未绑定却返回成功。这些能力不依赖某一篇正式论文或预制答案。

## 好作品：一条命令链，从真实源文件到诚实结果

1. **`run_case.py prepare`** 读取真实 case/task/PDF/DOCX/TXT 和 PPTX/POTX：抽取逐页文本、block bbox、caption/section candidates 与带页码的数字清单；自动检测图/表 caption 并合并续行，从真实 PDF 页面裁剪候选图到 `figures.json`；同时盘点模板/起始稿的 master、layout、占位符、页面尺寸、主题字体/配色和旧 slide。加密、无文本、打不开、页数异常都显式记录。随后写出 `source.json`、`brief.md` 和带 `meta.draft=true` 的逐字证据草稿 `outline.json`，Agent 不会从空白开始，但必须重写叙事。
2. **作者改写 `outline.json`**：按论文贡献而不是段落顺序安排封面、问题、方法、结果、限制、结论；每页写可判断的标题/claim，2–4 条短要点；每页挂真实页级 `verbatim_quote`、图/表编号或视觉转录；备注写过渡、强调、可能追问和备用证据；统一保留案例语言、受众、时长、精确页数和字体最小值。
3. **`run_case.py render`**：`compose_deck.py` 严格校验引文在所引页连续出现、数字/单位有页级来源、派生值做安全算术、图号真实、裁剪包含编号和图注、备注不照抄页面、页数准确、输入哈希未变。它继承真实模板/起始稿的 master/layout/theme/footer：等页数起始稿按 index 改写并清除旧示例正文，不等页数用真实布局新建，无模板时才使用中性 16:9 主题。标题、claim 强调带、role 小标签、要点卡片、指标卡、流程箭头、对照面板、原生表格、图注和来源定位都是可编辑对象；图是真实论文页面裁剪，不重绘、不生成替代数据图。放不下会 `BUILD REJECTED`，不会静默低于字号下限或删内容。
4. **独立审校与真实渲染**：`audit_deck.py` 不信任构建器，重新打开 ZIP/PPTX 和原始 PDF，检查页数、master/layout/theme/页面尺寸、可编辑标题/claim/要点、字体下限、备注与页面文字重合、引文/图号、数字单位、裁剪像素来源；再调用真实 LibreOffice 导出 `rendered/presentation.pdf`，用 PyMuPDF 生成逐页 PNG 和 `contact-sheet.png`，核对渲染页数、文本、缺字、越界和空白页。`record_review.py` 只有在 Agent 实际打开接触表或每页 PNG 后才写入全页视觉记录。
5. **`run_case.py finish`** 用实际 `case_id` 动态绑定 `output_contract` 的常见字段形态（字段列表、`fields`、JSON Schema `properties/required` 等），记录输入 provenance、artifact 字节数/SHA-256 和真实时间戳；无法派生的字段保持 `null` 并列入 `unresolved_contract_fields`。结构/页数/真实渲染通过且契约字段已绑定时写 `status=ok`；候选图、未记录视觉检查、部分子检查写入 `exceptions`，不阻断已可用 deck 的交付；硬失败、缺少渲染页或契约字段未解析时写 `partial`/`failed`。不编造分数、baseline 对照或未测得的效率数字。

完整调用方式见 `README.md`，`outline.json`/证据/版式/契约规范见 `resources/spec-guide.md`，运行时提示见 `SKILL.md`。

## 好效果：本地已验证的接口与异常路径

随包 `tests/selftest.py` 的 10 项检查已全部通过；本版还在本地 synthetic 数据上实际跑通两条链路：

- **2 页起始稿改写链路**：prepare 自动生成可构建草稿 → 构建 → 独立审校 → LibreOffice PDF → PyMuPDF PNG/接触表 → 打开预览 → 记录 review → finish 返回 `ok` 且动态契约字段全部绑定；起始稿旧示例正文已被清除，hash 未改变。
- **8 页多版式链路**：同一合成论文生成 cover、bullets、pipeline、figure、compare、metrics、native table、limitations 共 8 页；`Figure 1` 候选裁剪同时包含坐标标签与两行完整 caption；审校通过，LibreOffice 实际导出 8 页 PDF 与 PNG，打开完整接触表和 figure 页检查后 finish 返回 `ok`，`change_log` 等动态字段正确落盘。
- **负例实测**：伪造页级引文、把 80 ms 改成 90 ms、声明不存在的 `Figure 9`、内容页删除 evidence、备注照抄页面，均被构建器明确拒绝；候选图 `candidate_visual`、未完成视觉检查会保留为 `exceptions`，契约字段未解析或缺少渲染页时最终状态降为 `partial`，不会被技术通过掩盖。

这些结果只证明本地实现与接口路径可用，**不是正式案例成绩，也不是相对基础 Agent 的对照或科研质量认证**。没有提供或虚构基础 Agent 成绩、正式论文答案或隐藏案例结果。科学主线、图文语义、来源归属和版式仍必须由 Agent 对照全文逐页检查。

## 交付边界与维护

- 提交包只有 UTF-8 文本代码、规范、说明和明确标记的 synthetic 示例；不含 PDF/DOCX/PPTX/PNG、正式 result、正式论文内容或模板二进制。
- synthetic 示例明确标记 `SYNTHETIC / NOT EXPERIMENTAL DATA`；自测只在临时或指定 inspection 目录现场生成二进制输入与渲染产物。
- 运行时只需要列出的 Python 包和 LibreOffice；应用路径通过 PATH、环境变量、标准位置和 Windows 注册表发现，不依赖作者个人绝对路径。
- 对扫描件/加密 PDF、图内读数、无法提取的公式、科学解释和所有审美缺陷不作虚假保证；不能确证就保留 `null`/`partial`/`uncertainty`。
- 公开作品地址见 `GITHUB_URL.txt`；仓库中的合成自测与提交版本一致，不包含组织方正式论文或预制答案。
