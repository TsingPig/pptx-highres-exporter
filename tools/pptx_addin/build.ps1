$ErrorActionPreference = "Stop"

Write-Host "======================================"
Write-Host " 高保真 PPTX 导出器 - 构建脚本"
Write-Host "======================================"
Write-Host ""

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "[1/3] 正在检查依赖..."
if (-not (Get-Command python -ErrorAction SilentlyContinue)) {
    throw "PATH 中找不到 Python。"
}

$pyinstaller = python -m pip show pyinstaller 2>$null
if (-not $pyinstaller) {
    Write-Host "正在安装 PyInstaller..."
    python -m pip install pyinstaller
}

$pyinstaller = python -m pip show pyinstaller 2>$null
if (-not $pyinstaller) {
    throw "PyInstaller 安装失败。"
}

Write-Host "[2/3] 正在使用 PyInstaller 构建 GUI 可执行文件..."
Push-Location $scriptDir
try {
    pyinstaller --noconfirm --clean export_gui.spec
} finally {
    Pop-Location
}

Write-Host ""
Write-Host "[3/3] 构建完成！"
Write-Host ""
Write-Host "输出文件："
Write-Host "  EXE:        $scriptDir\dist\export_gui.exe"
Write-Host "  加载项 VBA: $scriptDir\HighResExport.bas"
Write-Host ""
Write-Host "下一步："
Write-Host "  1. 运行 python create_addin.py 生成并部署 HighResExport.ppam"
Write-Host "  2. 打开 PowerPoint，在加载项中启用 HighResExport.ppam"
Write-Host "  3. 详细步骤见仓库 README.md"
