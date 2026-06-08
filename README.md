# 高保真 PPTX 导出器

这是一个 Windows/PowerPoint 环境下的论文插图导出工具，用于把 `.pptx` 高保真导出为 PDF。

它主要解决三个问题：

- 保留 PowerPoint 文字、线条、形状为 PDF 矢量内容，导出后文字仍可复制。
- 对含图片的幻灯片，混合模式会用 PPTX 原始图片替换 PowerPoint PDF 中被降采样的图片。
- 默认自动裁剪白边，得到适合 LaTeX 论文直接 `\includegraphics` 的 PDF 图片。

## 模式

| 模式 | 用途 |
| --- | --- |
| `hybrid` | 论文插图首选：矢量文字/形状 + 原始高分辨率图片。 |
| `vector` | 纯矢量图首选：使用 PowerPoint 原生 PDF 导出。 |
| `raster` | 栅格兜底：按高 DPI 渲染为 PNG，再无损写入 PDF。 |

## 安装依赖

```powershell
python -m pip install -r requirements.txt
```

基础 CLI 需要 Windows + Microsoft PowerPoint。混合模式和矢量裁剪需要 `PyMuPDF`；图片裁剪/降采样保护建议安装 `Pillow`。加载项构建需要 `pywin32` 和 `pyinstaller`。

## 命令行使用

```powershell
# 论文插图首选：矢量文字 + 原始图片，默认自动裁剪白边
python tools/export_pptx_highres.py figure.pptx figure.pdf --mode hybrid

# 视觉高保真，同时控制 PDF 体积
python tools/export_pptx_highres.py figure.pptx figure.pdf --mode hybrid --max-image-ppi 900

# 纯矢量 PPTX
python tools/export_pptx_highres.py figure.pptx figure.pdf --mode vector

# 高 DPI 栅格兜底
python tools/export_pptx_highres.py figure.pptx figure.pdf --mode raster --dpi 1200

# 不裁剪，保留整张幻灯片尺寸
python tools/export_pptx_highres.py figure.pptx figure.pdf --mode hybrid --no-crop
```

也可以用 `-o` 指定输出路径：

```powershell
python tools/export_pptx_highres.py figure.pptx -o figure.pdf --mode hybrid
```

## PowerPoint 加载项

构建并安装 Ribbon 加载项：

```powershell
cd tools\pptx_addin
.\build.bat
python create_addin.py
```

然后在 PowerPoint 中启用：

1. 打开 `文件 -> 选项 -> 加载项`。
2. 底部“管理”选择 `PowerPoint 加载项`，点击“转到...”。
3. 点击“添加新项...”，选择 `%APPDATA%\Microsoft\AddIns\HighResExport.ppam`。
4. Ribbon 中应出现“高保真导出”菜单。

## 已修复的 PPTX 关闭问题

PowerPoint COM 在 Windows 上经常复用同一个 PowerPoint 实例。直接自动化打开原始 PPTX 并在导出后 `Close()`，可能会关闭用户正在编辑的演示文稿。

当前版本所有 COM 导出路径都会先复制 PPTX 临时副本，再对临时副本执行导出和关闭；如果检测到用户已有 PowerPoint 进程，脚本也不会调用 `Quit()` 关闭 PowerPoint。

加载项会要求先保存当前演示文稿，因为导出器读取的是磁盘上的 `.pptx` 文件。

## 文件结构

```text
tools/
  export_pptx_highres.py        核心 CLI 和导出逻辑
  pptx_addin/
    export_gui.pyw              Tkinter GUI
    HighResExport.bas           PowerPoint VBA 回调
    create_addin.py             生成并部署 .ppam 加载项
    build.bat / build.ps1       构建 GUI exe
    install.bat / install.ps1   手动复制加载项文件
```
