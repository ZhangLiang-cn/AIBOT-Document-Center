#Requires -Version 5.1
param([switch]$Offline, [switch]$ApproveInstall)
if (-not $ApproveInstall) { throw '必须先取得用户明确授权，并传入 -ApproveInstall 才能安装依赖。' }
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$root = Split-Path -Parent $PSScriptRoot
$pyVenv = Join-Path $root '.venv\Scripts\python.exe'
$requirements = Join-Path $root 'requirements-ocr.txt'
$wheelhouse = Join-Path $root '离线组件\Windows-x64'
if ($Offline -and -not (Test-Path $wheelhouse)) { throw '离线组件目录不存在。当前 ZIP 不包含 Windows OCR 运行库，无法进行离线安装。' }
Write-Host 'AIBOT 文档工厂 | 中文 OCR 环境配置' -ForegroundColor Cyan
$createdNew = $false
try {
if (Test-Path $pyVenv) {
    Write-Host '检测到本技能的独立 Python 环境，将复用。'
} else {
    $py = Get-Command py -ErrorAction SilentlyContinue
    if ($py) { $pythonExe = $py.Source; $argsPrefix = @('-3') }
    else {
        $found = Get-Command python -ErrorAction SilentlyContinue
        if (-not $found) { throw '本机未检测到 Python；请使用配套的完整离线运行包，或者先安装受支持的 Python。' }
        $pythonExe = $found.Source; $argsPrefix = @()
    }
    Write-Host '将在技能目录内创建隔离环境，不修改系统 Python。'
    $createdNew = $true
    & $pythonExe @argsPrefix -m venv (Join-Path $root '.venv')
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $pyVenv)) { throw '创建隔离 Python 环境失败。' }
}
Write-Host ('当前环境：' + $pyVenv)
if ($Offline) {
    if (-not (Test-Path $wheelhouse)) { throw '离线组件目录不存在。当前 ZIP 不包含 Windows OCR 运行库，不能声称完全离线。' }
    Write-Host '使用本地离线组件安装，不联网。'
    & $pyVenv -m pip install --no-index --find-links $wheelhouse -r $requirements
} else {
    Write-Host '本操作已经用户确认，将下载 OCR 与必要的 Office/PDF Python 库到插件独立环境。'
    & $pyVenv -m pip install -r $requirements
}
if ($LASTEXITCODE -ne 0) { throw '依赖安装失败。请核对网络、磁盘空间与 Python 版本。' }
Write-Host 'OCR 依赖安装完成，重新运行自检：' -ForegroundColor Green
& $pyVenv (Join-Path $PSScriptRoot 'run.py') doctor
if ($LASTEXITCODE -ne 0) { throw '自检失败，请保存错误日志。' }
Write-Host '请在 WorkBuddy 中测试一份虚构的中文扫描 PDF，以确认实际识别能力。' -ForegroundColor Green

} catch {
    if ($createdNew -and (Test-Path (Join-Path $root '.venv'))) {
        Write-Warning '新环境安装未完成，删除未完成的隔离环境，避免影响原有插件。'
        Remove-Item -LiteralPath (Join-Path $root '.venv') -Recurse -Force -ErrorAction SilentlyContinue
    }
    throw
}
