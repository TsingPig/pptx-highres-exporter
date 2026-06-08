# PowerPoint 加载项

本目录提供 PowerPoint Ribbon 加载项，把 `tools/export_pptx_highres.py` 包装成可点击的“高保真导出”菜单。

## 构建

```powershell
cd tools\pptx_addin
.\build.bat
python create_addin.py
```

`build.bat` 是稳定的 Windows wrapper，实际执行中文 `build.ps1`。它会生成 `dist\export_gui.exe`。`create_addin.py` 会生成 `HighResExport.ppam`，并复制到：

```text
%APPDATA%\Microsoft\AddIns\
```

## 启用

1. 打开 PowerPoint。
2. 进入 `文件 -> 选项 -> 加载项`。
3. 底部“管理”选择 `PowerPoint 加载项`，点击“转到...”。
4. 点击“添加新项...”，选择 `HighResExport.ppam`。
5. Ribbon 中应出现“高保真导出”菜单。

## 菜单项

| 菜单项 | 说明 |
| --- | --- |
| 混合 PDF | 矢量文字/形状 + PPTX 原始图片，适合论文插图。 |
| 矢量 PDF | PowerPoint 原生 PDF 导出，适合纯矢量图。 |
| 栅格 PDF | 高 DPI PNG 写入 PDF，适合作为兜底方案。 |
| 打开导出器 | 打开完整 GUI 设置窗口。 |

导出脚本会先复制 PPTX 临时副本再执行 PowerPoint COM 自动化，因此不会关闭你正在编辑的演示文稿。
