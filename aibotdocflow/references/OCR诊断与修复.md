# OCR 诊断与修复（面向 WorkBuddy）

当 `doctor` 返回 `can_ocr: false` 时，表示中文扫描 PDF 功能目前不可用，**不能**说整个插件安装成功就包含扫描件能力。

## 一、先检查本机已有 OCR

调用 `python scripts/run.py doctor`。若输出 `ocr_engines.preferred_engine` 为 `RapidOCR` 或 `Tesseract 中文`，可以进行实际扫描件测试；无需要求用户补装另一引擎。

- `RapidOCR`：需要 rapidocr + onnxruntime（包含小型中文模型的包）。
- `Tesseract 中文`：需要本机已有 Tesseract 程序及 `chi_sim` 或 `chi_tra` 语言包。没有中文语言包的 Tesseract 不算扫描中文可用。
- 不能仅根据依赖存在就断言识别准确；复杂版面和低分辨率扫描件都可能识别错误。

## 二、缺少 OCR 时的正确交互

1. 向用户报告：常规可复制文字的 PDF、Word、Excel 转换仍然可用；中文扫描件 OCR 暂不可用。
2. 询问用户是否同意安装依赖。**未获得明确同意前不得联网安装。**
3. Windows 用户确认后，在技能根目录执行：
   `powershell -NoProfile -File scripts/配置中文OCR.ps1 -ApproveInstall`
4. 脚本优先使用技能自身 `.venv`，如果没有，则创建独立环境；不会修改系统 Python。安装后再次调用 `python scripts/run.py doctor`（入口会自动切换到 `.venv`）。
5. 选择 `-Offline -ApproveInstall` 仅当用户已经拥有本机匹配的离线 wheel 库，目录必须为 `离线组件/Windows-x64`。**当前技能 ZIP 不内置此资源**。没有时立即明确报错，不能伪装离线安装成功。
6. 安装失败时，记录报错并停止，不允许随意修改系统全局配置或下载来源不明的安装器。

## 三、实际验收

先执行 `python scripts/run.py ocr-test` 进行虚构文字的中文 OCR 推理自测，再使用非敏感的中文扫描 PDF 进行 `convert --source ... --to xlsx --out ...`；核验文字内容、行列结构和转换报告。仅 OCR 组件检测通过，不等于实际文档识别通过。
