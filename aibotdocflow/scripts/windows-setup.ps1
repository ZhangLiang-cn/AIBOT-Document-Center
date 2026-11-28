#Requires -Version 5.1
# AIBOT 文档工厂 V2 — consent-first dependency setup (no privilege bypass)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Write-Host 'AIBOT 文档工厂 | 环境配置与自检' -ForegroundColor Cyan
$py = Get-Command py -ErrorAction SilentlyContinue
if ($py) { $exe = $py.Source; $prefix = @('-3') }
else {
  $item = Get-Command python -ErrorAction SilentlyContinue
  if (-not $item) { throw '请先从 Python 官方网站安装 Python 3.10 或更新版本' }
  $exe = $item.Source; $prefix = @()
}
& $exe @prefix -m venv "$root\.venv"
$venvPy = "$root\.venv\Scripts\python.exe"
Write-Host '将只在技能目录的 .venv 内安装依赖，不修改系统 Python。'
$consent = Read-Host '是否联网安装 Office/PDF 解析依赖（输入 YES）'
if ($consent -ceq 'YES') { & $venvPy -m pip install -r "$root\requirements.txt" }
$ocr = Read-Host '是否安装 RapidOCR 中文识别模型及推理引擎（输入 YES）'
if ($ocr -ceq 'YES') { & $venvPy -m pip install -r "$root\requirements-ocr.txt" }
$lo = Get-Command soffice -ErrorAction SilentlyContinue
if (-not $lo) {
  $loPath = 'C:\Program Files\LibreOffice\program\soffice.exe'
  if (-not (Test-Path $loPath)) {
    Write-Warning '尚未发现 LibreOffice；旧格式处理、PDF 输出和渲染验收均依赖它。'
    $agree = Read-Host '是否经 winget 安装官方 LibreOffice（输入 YES）'
    if ($agree -ceq 'YES') { & winget install --exact --id TheDocumentFoundation.LibreOffice --source winget }
  }
}
& $venvPy "$PSScriptRoot\aibot.py" doctor
Write-Host '请在 WorkBuddy 中使用 python scripts/run.py doctor 复检。' -ForegroundColor Green
