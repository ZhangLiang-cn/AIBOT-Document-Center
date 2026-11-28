---
name: aibotdocflow
display_name: AIBOT 文档工厂
display_name_en: AIBOT DocumentFlow
description: AIBOT 文档工厂，支持 PDF、Word、Excel、PPT 的内容识别、格式转换、模板套填、批量生成和质量核验。
description_zh: 一站式处理 PDF、Word、Excel、PPT：智能识别内容、互转格式、自动填写自有模板、批量制作文档。
description_en: Extract, convert, validate and fill PDF, Word, Excel and PowerPoint documents with editable templates.
examples_zh:
  - "把来源文件A.pdf中的文字和表格提取到Excel，标记不能确认的内容。"
  - "将来源文件B.xlsx的数据按照目标Word模板批量生成文档，保留模板布局。"
  - "把PPT转换为PDF，并检查页面是否完整，输出转换验收报告。"
examples_en:
  - "Extract text and tables from source file A PDF into Excel, and flag uncertain content."
  - "Generate Word documents in batches using source file B Excel data and the provided Word template."
  - "Convert a PowerPoint presentation to PDF and provide a page integrity report."
version: 2.1.1
author: AIBOTCN
user-invocable: true
---

# AIBOT 文档工厂

把复杂办公文档转换、整理和填写工作交给 AI。支持 PDF、Word、Excel、PPT 四大办公文档类型，用户上传原始资料后，可以选择直接转换、智能提取、套入自己的模板，或根据数据批量生成成品。

## 可以完成的工作

1. **智能识别**：读取 PDF、Word、Excel、PPT 的正文、表格、字段和结构；可使用中文 OCR 识别扫描 PDF；PPT 支持逐页提取、演讲者备注、合并表格及部分图表数据，常见栅格图片可尝试转入 Word。
2. **内容互转**：提取 PPT 到 Word/Excel；将 Word、Excel、PDF 内容重新排版生成 PPT；将 Office 文档输出 PDF；旧版 Office 文件可经 LibreOffice 转换。
3. **模板自动套填**：支持 Word、Excel、PPTX 用户模板。自动寻找占位符、带标签的空白填写位置，生成字段匹配预览，确认后填写模板副本。
4. **批量制作**：Excel 每行数据可生成独立的 Word、Excel 或 PPT 文件，输出逐份执行结果。
5. **结果核验**：转换后生成验收 JSON 和页面预览，记录文本覆盖、表格结构、可能丢失的特性及需人工复核事项。

## 用法

- 直接告诉 AI 来源文件和目标格式，如“把这个 PPT 整理成 Word”或“把这张 Excel 转成 PPT”。
- 使用个人模板时，同时上传来源资料与目标模板，先展示填写方案，再由用户确认生成。
- 批量任务请提供一份 Excel 数据和一份模板；原文件始终保留，不允许覆盖。

## AI 执行规范

运行前使用 `python scripts/run.py doctor` 检查环境。AI 必须在技能根目录执行，所有文件名请使用用户实际文件路径并正确引用；**不得自动联网安装软件或向外发送资料**。

- **直接转换**：`python scripts/run.py convert --source "来源文件A.pptx" --to docx --out "输出结果.docx"`。其他目标扩展名包括 xlsx、pptx、pdf、doc、xls、ppt。PPT 内图片文字可经用户允许后启用 `--ppt-image-ocr`。
- **模板预览**：`python scripts/run.py plan --sources "来源文件A.docx" --template "目标模板.pptx" --out "字段方案.yaml"`。
- **模板填写**：展示 YAML 与中文 HTML 预览中的目标字段、原文证据、置信度，得到确认后调用：`python scripts/run.py apply --sources "来源文件A.docx" --template "目标模板.pptx" --profile "字段方案.yaml" --out "填写结果.pptx" --confirmed`。
- **批量生成**：`python scripts/run.py batch --source "来源文件A.xlsx" --template "目标模板.pptx" --profile "字段方案.yaml" --outdir "生成结果" --confirmed`。
- **模板升级**：需要复用新版模板时运行 `profile-diff` 与 `profile-upgrade`，核查变化后重新确认。

**交付检查**：必须实际检查成品、预览和验收 JSON。`ok:true` 只代表执行成功，`status:review_required` 必须说明需要复查的内容。缺失、冲突或低置信字段不猜填，不覆盖源文件。不同格式的版式、动画、公式、图表和嵌入对象存在不可逆损耗，不能宣称百分之百无损。

更详细的命令和支持范围：@references/AI命令路由.md、@references/格式能力与损耗边界.md、@references/模板识别与确认.md。
