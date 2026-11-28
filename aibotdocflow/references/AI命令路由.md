# AIBOT 文档工厂｜AI 调用规则

## 初始化

使用 `python scripts/run.py doctor`。解析到文件后再选择任务：普通转换走 `convert`；目标是自有模板时先 `plan` 再 `apply`；多行数据批量生成走 `batch`。所有示例文件名称均为虚构。

## 直接转换

```bash
python scripts/run.py convert --source "来源文件A.pptx" --to docx --out "结果.docx"
python scripts/run.py convert --source "来源文件A.pptx" --to xlsx --out "结果.xlsx"
python scripts/run.py convert --source "来源文件A.pptx" --to pdf --out "结果.pdf"
python scripts/run.py convert --source "来源文件A.xlsx" --to pptx --out "结果.pptx"
python scripts/run.py convert --source "来源文件A.docx" --to pptx --out "结果.pptx"
```

`--ppt-image-ocr` 可尝试识别 PPT 内嵌图片上的文字，执行前需 OCR 环境可用并说明图片识别准确率受原图影响。扫描 PDF 自动尝试中文 OCR，但缺少引擎时不可谎报成功。

## 按目标模板填写

```bash
python scripts/run.py plan --sources "来源文件A.docx" --template "目标模板.pptx" --out "字段方案.yaml"
python scripts/run.py apply --sources "来源文件A.docx" --template "目标模板.pptx" --profile "字段方案.yaml" --out "成品.pptx" --confirmed
python scripts/run.py batch --source "来源文件A.xlsx" --template "目标模板.pptx" --profile "字段方案.yaml" --outdir "批量结果" --confirmed
```

`plan` 同时生成静态中文 HTML 预览；用户必须有机会核对字段映射，`review` 与 `conflict` 需要在 YAML 明确选择证据并 `approved: true`，禁止自动猜填。`apply` 不覆盖原模板，源文件 SHA256 改变时拒绝直接套填。

## 回执解释

`ok` 是执行状态；`status` 为 `passed` 或 `review_required`。务必提供实际成品、JSON 验收报告和 PNG 预览。演讲者备注、动画、媒体对象、图表外观和跨页合并等可能无法在异种格式中还原，必须向用户披露。生成 PPT 是可编辑的内容重新布局，不等于原 PPT 原样复制。单文件失败不可声称整个任务成功。
