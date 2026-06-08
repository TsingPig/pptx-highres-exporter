#!/usr/bin/env python3
"""创建带 Ribbon 菜单的 HighResExport PowerPoint 加载项。

依赖: pywin32 (pip install pywin32)

流程:
  1. 通过 PowerPoint COM 创建包含 VBA 模块的正式 .ppam
  2. 注入 customUI.xml/customUI14.xml，实现 Ribbon 菜单
  3. 将 export_gui.exe 复制到 PowerPoint AddIns 目录
"""
from __future__ import annotations

import shutil
import sys
import tempfile
import time
from pathlib import Path
from zipfile import ZipFile

SCRIPT_DIR = Path(__file__).resolve().parent
ADDINS_DIR = Path.home() / "AppData" / "Roaming" / "Microsoft" / "AddIns"
ADDINS_DIR.mkdir(parents=True, exist_ok=True)

PPAM_NAME = "HighResExport.ppam"
EXE_NAME = "export_gui.exe"

CUSTOM_UI_XML = """\
<?xml version="1.0" encoding="UTF-8"?>
<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">
  <ribbon>
    <tabs>
      <tab id="tabHighResExport" label="高保真导出">
        <group id="grpExport" label="导出">
          <button id="btnHybrid" label="混合 PDF"
                  onAction="OnExportHybrid"
                  screentip="导出混合 PDF"
                  supertip="保留矢量文字和 PPTX 原始图片，适合论文插图。"/>
          <button id="btnVector" label="矢量 PDF"
                  onAction="OnExportVector"
                  screentip="导出矢量 PDF"
                  supertip="使用 PowerPoint 原生矢量 PDF 导出。"/>
          <button id="btnRaster" label="栅格 PDF"
                  onAction="OnExportRaster"
                  screentip="导出栅格 PDF"
                  supertip="将高 DPI PNG 无损写入 PDF。"/>
        </group>
        <group id="grpSettings" label="设置">
          <button id="btnGUI" label="打开导出器..."
                  onAction="OnOpenGUI"
                  screentip="打开导出器界面"
                  supertip="打开完整导出设置窗口。"/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""

CUSTOM_UI_REL_TYPE = "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"
CUSTOM_UI14_REL_TYPE = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
PP_SAVE_AS_OPENXML_ADDIN = 30

CUSTOM_UI14_XML = """\
<?xml version="1.0" encoding="UTF-8"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabHighResExport" label="高保真导出">
        <group id="grpExport" label="导出">
          <button id="btnHybrid" label="混合 PDF"
                  onAction="OnExportHybrid"
                  screentip="导出混合 PDF"
                  supertip="保留矢量文字和 PPTX 原始图片，适合论文插图。"/>
          <button id="btnVector" label="矢量 PDF"
                  onAction="OnExportVector"
                  screentip="导出矢量 PDF"
                  supertip="使用 PowerPoint 原生矢量 PDF 导出。"/>
          <button id="btnRaster" label="栅格 PDF"
                  onAction="OnExportRaster"
                  screentip="导出栅格 PDF"
                  supertip="将高 DPI PNG 无损写入 PDF。"/>
        </group>
        <group id="grpSettings" label="设置">
          <button id="btnGUI" label="打开导出器..."
                  onAction="OnOpenGUI"
                  screentip="打开导出器界面"
                  supertip="打开完整导出设置窗口。"/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"""


def check_pywin32():
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        print("错误：需要 pywin32。请先安装：")
        print("  pip install pywin32")
        sys.exit(1)


def create_ppam_via_com() -> Path:
    import win32com.client

    bas_path = SCRIPT_DIR / "HighResExport.bas"
    if not bas_path.exists():
        print(f"错误：找不到 VBA 模块：{bas_path}")
        sys.exit(1)

    tmp_ppam = Path(tempfile.mktemp(suffix=".ppam"))

    print("  正在通过 PowerPoint COM 创建演示文稿...")
    app = None
    pres = None
    created_app = False
    try:
        try:
            app = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            app = win32com.client.Dispatch("PowerPoint.Application")
            created_app = True
        app.Visible = True

        pres = app.Presentations.Add()

        vb_project = pres.VBProject
        vb_project.Name = "HighResExportProject"

        module = vb_project.VBComponents.Add(1)
        module.Name = "HighResExport"
        bas_code = bas_path.read_text(encoding="utf-8-sig")
        bas_lines = [
            line
            for line in bas_code.splitlines()
            if not line.startswith("Attribute VB_Name")
        ]
        module.CodeModule.AddFromString("\r\n".join(bas_lines))

        try:
            vb_project.Protection = 0
        except Exception:
            pass

        pres.SaveAs(str(tmp_ppam), PP_SAVE_AS_OPENXML_ADDIN)

        try:
            pres.Close()
        except Exception:
            pass
        pres = None

        time.sleep(0.5)

    except Exception as exc:
        print(f"错误：PowerPoint COM 执行失败：{exc}")
        sys.exit(1)
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None and created_app:
            try:
                app.Quit()
            except Exception:
                pass

    return tmp_ppam


def inject_custom_ui(ppam_path: Path, output_path: Path):
    print("  正在注入 Ribbon XML（customUI）...")
    with ZipFile(ppam_path, "r") as src, ZipFile(output_path, "w") as dst:
        for item in src.infolist():
            if item.filename in {"customUI/customUI.xml", "customUI/customUI14.xml"}:
                continue
            data = src.read(item.filename)

            if item.filename == "_rels/.rels":
                text = data.decode("utf-8")
                rels = []
                if 'Target="customUI/customUI.xml"' not in text:
                    rels.append(
                        f'<Relationship Id="rIdCustomUI" '
                        f'Type="{CUSTOM_UI_REL_TYPE}" '
                        f'Target="customUI/customUI.xml"/>'
                    )
                if 'Target="customUI/customUI14.xml"' not in text:
                    rels.append(
                        f'<Relationship Id="rIdCustomUI14" '
                        f'Type="{CUSTOM_UI14_REL_TYPE}" '
                        f'Target="customUI/customUI14.xml"/>'
                    )
                if rels:
                    rel_tag = "".join(rels)
                    text = text.replace("</Relationships>", rel_tag + "</Relationships>")
                data = text.encode("utf-8")

            dst.writestr(item, data)

        dst.writestr("customUI/customUI.xml", CUSTOM_UI_XML)
        dst.writestr("customUI/customUI14.xml", CUSTOM_UI14_XML)


def create_ppam() -> Path:
    ppam_path = ADDINS_DIR / PPAM_NAME
    if ppam_path.exists():
        ppam_path.unlink()

    print("[1/3] 正在创建包含 VBA 模块的 .ppam...")
    tmp_base_ppam = create_ppam_via_com()

    print("[2/3] 正在构建带 Ribbon 菜单的 .ppam...")
    tmp_ppam = tmp_base_ppam.with_name(f"{tmp_base_ppam.stem}_ribbon.ppam")
    inject_custom_ui(tmp_base_ppam, tmp_ppam)

    tmp_base_ppam.unlink(missing_ok=True)

    shutil.move(str(tmp_ppam), str(ppam_path))
    print(f"  已保存：{ppam_path}")

    return ppam_path


def copy_exe() -> bool:
    exe_src = SCRIPT_DIR / "dist" / EXE_NAME
    exe_dst = ADDINS_DIR / EXE_NAME

    if not exe_src.exists():
        print(f"  警告：未找到 {EXE_NAME}：{exe_src}")
        print(f"  请手动复制到：{ADDINS_DIR}")
        return False

    print(f"  正在复制 {EXE_NAME}...")
    shutil.copy2(exe_src, exe_dst)
    print(f"  -> {exe_dst}")
    return True


def main():
    print("=" * 55)
    print("  高保真 PPTX 导出器 - 加载项创建器")
    print("=" * 55)
    print()

    check_pywin32()

    ppam_path = create_ppam()

    print("[3/3] 正在复制 GUI 可执行文件...")
    exe_ok = copy_exe()

    print()
    print("=" * 55)
    if exe_ok:
        print("  安装完成！")
    else:
        print("  加载项已创建。请手动复制 export_gui.exe。")

    print()
    print(f"  加载项：{ppam_path}")
    print(f"  目录：{ADDINS_DIR}")
    print()
    print("在 PowerPoint 中启用：")
    print("  1. 打开 PowerPoint")
    print("  2. 文件 -> 选项 -> 加载项")
    print("  3. 底部“管理”选择 PowerPoint 加载项 -> 转到...")
    print("  4. 添加新项... -> 选择 HighResExport.ppam")
    print("  5. Ribbon 中应出现“高保真导出”菜单")
    print()


if __name__ == "__main__":
    main()
