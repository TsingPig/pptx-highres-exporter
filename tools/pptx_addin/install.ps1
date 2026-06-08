$ErrorActionPreference = "Stop"

Write-Host "======================================"
Write-Host " 高保真 PPTX 导出器 - 安装脚本"
Write-Host "======================================"
Write-Host ""

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$addinsDir = Join-Path $env:APPDATA "Microsoft\AddIns"
New-Item -ItemType Directory -Force -Path $addinsDir | Out-Null

Write-Host "正在复制文件到 $addinsDir..."

$exeSrc = Join-Path $scriptDir "export_gui.exe"
$exeDst = Join-Path $addinsDir "export_gui.exe"
if (Test-Path -LiteralPath $exeSrc) {
    Copy-Item -LiteralPath $exeSrc -Destination $exeDst -Force
    Write-Host "  OK: export_gui.exe"
} else {
    Write-Host "  警告：当前目录没有找到 export_gui.exe。"
    Write-Host "  请手动复制到：$addinsDir"
}

$ppamSrc = Join-Path $scriptDir "HighResExport.ppam"
$ppamDst = Join-Path $addinsDir "HighResExport.ppam"
if (Test-Path -LiteralPath $ppamSrc) {
    Copy-Item -LiteralPath $ppamSrc -Destination $ppamDst -Force
    Write-Host "  OK: HighResExport.ppam"
} else {
    Write-Host "  警告：当前目录没有找到 HighResExport.ppam。"
    Write-Host "  请手动复制到：$addinsDir"
}

Write-Host ""
Write-Host "安装文件复制完成！"
Write-Host ""
Write-Host "在 PowerPoint 中启用："
Write-Host "  1. 打开 PowerPoint"
Write-Host "  2. 文件 - 选项 - 加载项"
Write-Host "  3. 底部“管理”选择“PowerPoint 加载项”，点击“转到...”"
Write-Host "  4. 点击“添加新项...”，选择 HighResExport.ppam"
Write-Host "  5. 菜单栏中应出现“高保真导出”"
