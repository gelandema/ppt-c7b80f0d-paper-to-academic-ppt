# SUBMISSION — Evidence-traceable Paper → Academic PPT

## 好任务：解决真实科研汇报中的结构重写与证据追踪

论文到学术 PPT 不是按段落分页。科研汇报需要在固定听众、时长、页数与单位模板内，重新组织“问题—方法—关键证据—限制”的主线；同时，页内数字、单位、图表编号与结论必须能回到原论文，交付后还要能编辑、放映和复核。

本作品针对这条链路中最容易隐性出错的部分：假图表或错图号、错页引文、数字/单位搬运失真、模板占位符被绕过、备注复制页面、文字自动缩成微小字、源文件被改动，以及未实际导出却声称渲染成功。这些能力具有可复用性，而不依赖某篇正式测试论文或预制答案。

## 好作品：四阶段、可复跑、失败不累称成功

1. `inspect_sources.py` 只盘点实际 case/task 引用的 PDF/PPTX/POTX，输出逐页全文和 bbox、caption/section candidates，以及真实 master/layout/placeholders/theme/fonts/starting slides。加密、无文本、打不开或页数读取失败均明确记录。
2. Agent 阅读全文和官方约束后编写 `deck_spec.json`。`build_deck.py` 检查页级精确 quote、数字/单位定位、nontext 状态和图号/crop；以 300 DPI 截取真实 PDF 区域，不生成替代实验图。它使用真实模板/starting deck 的副本、占位符和可编辑文字，保留 master/layout/theme/size/footer，拒绝超页、复制 notes、占位符不足、溢出及字体违规。
3. `verify_deck.py` 独立重开 PPTX/PDF，再次检查结构、可编辑性、证据、数字单位、图表 bbox 和 notes。它自动发现 LibreOffice，真实导出 PDF，并用 PyMuPDF 生成逐页 PNG，核查页数、主要文本、缺字迹象、边界与空白页。字体或渲染不可用时诚实报告 partial/failure。
4. `harbor_case.py finalize` 恢复原 `case_id` 与动态 `output_contract` 字段，记录 artifact hash/provenance，未解决字段保持 null 并使成功态降为 partial。

运行会输出可编辑 `presentation.pptx`、`evidence-map.json`、`slide-plan.json`、`font-template.json`、`changes.json`、`run.json`、冻结 spec 与 `rerun.py`、验证/渲染报告、真实 PDF/PNG 以及诚实的结果合同。完整调用方式见 `README.md`，字段规范见 `resources/spec-guide.md`。

## 好效果：本地接口实测，不冒充正式对比或科研认证

本地 synthetic 集成套件包含 **19 项检查（4 项正向集成、15 项负向拒绝/审计）**。正向实测覆盖真实 master/layout/theme 的 starting deck 按 index 改写、实际 PDF 页 300 DPI 图裁切、逐页 quote/evidence map、数字单位、备注分离、可编辑 shape、精确页数、LibreOffice PDF 导出、两张 PyMuPDF PNG 和最终动态合同完成；原始 starting deck hash 保持不变。

负向覆盖假 quote、错页数字、错误单位、错 figure bbox、示意图冒充实验数据、无 evidence、notes 复制、超页、placeholder 不足、长文溢出、加密 PDF、无文本 PDF、损坏模板、导出文本篡改以及 result 合同缺字段。每项负例必须被明确拒绝或标为 partial，而不是悄悄通过。

这些测试仅证明本地实现的技术接口与异常路径，不是正式案例成绩，也不是相对基础 Agent 的质量/效率增益证明。未提供、未虚构基础 Agent 对照或 benchmark 分数。科学主线、图文语义、来源归属和渲染 PNG 仍需 Agent 对照全文逐页检查；技术通过不认证科研质量。

## 交付边界与维护

- 提交包只有 UTF-8 文本代码/说明/规范示例，不含 PDF/PPTX/PNG、正式 result、正式论文内容或模板二进制。
- synthetic 示例明确标记 `SYNTHETIC / NOT EXPERIMENTAL DATA`；测试在临时或指定 inspection 目录现场生成二进制输入与渲染产物。
- 运行时只需要文档中列出的 Python 包和 LibreOffice；应用路径通过 PATH/环境/标准位置/注册表发现，不依赖作者个人绝对路径。
- 对不可 OCR 确证的图内数值、无法提取公式、科学解释质量和所有审美缺陷不作虚假保证。当前字形测量是版面预检，最终必须看实际 PNG。
- 公开作品地址见 `GITHUB_URL.txt`；合成实测与提交版本一致，不包含组织方正式论文或预制答案。
