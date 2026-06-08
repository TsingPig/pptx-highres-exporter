#!/usr/bin/env python3
"""将 PowerPoint 演示文稿导出为论文可用的高保真 PDF。

默认模式使用 PowerPoint 原生 PDF 导出路径，文本、线条和形状会保留为
PDF 矢量内容，嵌入图片会保留为 PDF 图片对象。

PowerPoint 原生 PDF 导出可能会降采样位图。若论文插图同时需要“文字可复制”
和“图片保持 PPTX 原始分辨率”，请使用 ``--mode hybrid``。若需要完全栅格化的
兜底导出或基于像素的白边裁剪，请使用 ``--mode raster``。栅格路径会把幻灯片
渲染成高 DPI PNG，再以无 JPEG 重压缩、无降采样的方式写入 PDF。

示例:
    # 含位图的论文插图首选；默认自动裁剪白边:
    python tools/export_pptx_highres.py path/to/figure.pptx path/to/figure.pdf --mode hybrid

    # 视觉高保真，同时适当控制 PDF 体积:
    python tools/export_pptx_highres.py path/to/figure.pptx path/to/figure.pdf --mode hybrid --max-image-ppi 900

    # 纯矢量幻灯片；默认自动裁剪白边:
    python tools/export_pptx_highres.py path/to/figure.pptx path/to/figure.pdf --mode vector

    # 高 DPI 栅格兜底；该模式中文字不可复制:
    python tools/export_pptx_highres.py path/to/figure.pptx path/to/figure.pdf --mode raster --dpi 1200

    # 保留原始整页尺寸，不裁剪:
    python tools/export_pptx_highres.py path/to/figure.pptx path/to/figure.pdf --mode hybrid --no-crop

    # 输出路径也可以用 -o 指定:
    python tools/export_pptx_highres.py path/to/figure.pptx -o path/to/figure.pdf --mode hybrid
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import textwrap
import zlib
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple
from zipfile import ZipFile
import xml.etree.ElementTree as ET


PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"


class ExportError(RuntimeError):
    pass


class PngError(RuntimeError):
    pass


@dataclass(frozen=True)
class SlideExport:
    index: int
    png_path: Path
    width_px: int
    height_px: int


@dataclass(frozen=True)
class DeckExport:
    slide_width_pt: float
    slide_height_pt: float
    slides: List[SlideExport]


@dataclass(frozen=True)
class PngPixels:
    width: int
    height: int
    mode: str
    pixels: bytes
    alpha: Optional[bytes]


@dataclass(frozen=True)
class CropBox:
    left: int
    top: int
    right: int
    bottom: int

    @property
    def width(self) -> int:
        return self.right - self.left

    @property
    def height(self) -> int:
        return self.bottom - self.top


@dataclass(frozen=True)
class PdfPageInfo:
    slide_index: int
    width_px: int
    height_px: int
    width_pt: float
    height_pt: float
    crop_box: CropBox


def parse_slide_spec(spec: str) -> Optional[List[int]]:
    spec = spec.strip()
    if not spec:
        return None
    result: List[int] = []
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start_s, end_s = part.split("-", 1)
            start = int(start_s)
            end = int(end_s)
            if start <= 0 or end <= 0 or end < start:
                raise ValueError(f"无效页码范围：{part}")
            result.extend(range(start, end + 1))
        else:
            value = int(part)
            if value <= 0:
                raise ValueError(f"无效页码：{part}")
            result.append(value)
    seen = set()
    deduped = []
    for idx in result:
        if idx not in seen:
            deduped.append(idx)
            seen.add(idx)
    return deduped


def copy_pptx_for_powerpoint_com(pptx: Path, work_dir: Path, stem: str) -> Path:
    """Copy the input deck before COM automation opens it.

    PowerPoint is effectively a single-instance COM server on many Windows
    setups. Opening and closing the original deck from automation can close the
    presentation the user is editing. All COM export paths therefore operate on
    a temporary copy and only close that copy.
    """

    work_dir.mkdir(parents=True, exist_ok=True)
    work_pptx = work_dir / f"{stem}{pptx.suffix.lower()}"
    shutil.copy2(pptx, work_pptx)
    return work_pptx


def run_powerpoint_export(
    pptx: Path,
    png_dir: Path,
    dpi: int,
    slides: Optional[Sequence[int]],
    crop_white: bool,
    crop_threshold: int,
    crop_padding_px: int,
) -> DeckExport:
    png_dir.mkdir(parents=True, exist_ok=True)
    config_path = png_dir / "_pptx_export_config.json"
    result_path = png_dir / "_pptx_export_result.json"
    script_path = png_dir / "_pptx_export.ps1"
    work_pptx = copy_pptx_for_powerpoint_com(pptx, png_dir, "_pptx_export_input")

    config = {
        "pptx": str(work_pptx.resolve()),
        "out_dir": str(png_dir.resolve()),
        "dpi": dpi,
        "slides": list(slides) if slides else None,
        "result": str(result_path.resolve()),
        "crop": crop_white,
        "crop_threshold": crop_threshold,
        "crop_padding_px": crop_padding_px,
    }
    config_path.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
    script_path.write_text(
        textwrap.dedent(
            r"""
            param([string]$ConfigPath)
            $ErrorActionPreference = "Stop"
            $cfg = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
            if ([bool]$cfg.crop) {
                Add-Type -AssemblyName System.Drawing
                Add-Type -ReferencedAssemblies @("System.Drawing.dll", "System.dll") -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

public sealed class PptWhiteCropResult {
    public int Left;
    public int Top;
    public int Right;
    public int Bottom;
    public int Width;
    public int Height;
}

public static class PptWhiteCropper {
    public static PptWhiteCropResult Crop(string inputPath, string outputPath, int threshold, int padding) {
        using (Bitmap src = new Bitmap(inputPath)) {
            return CropBitmap(src, outputPath, threshold, padding);
        }
    }

    private static PptWhiteCropResult CropBitmap(Bitmap src, string outputPath, int threshold, int padding) {
        int bits = Image.GetPixelFormatSize(src.PixelFormat);
        if (bits != 24 && bits != 32) {
            using (Bitmap clone = new Bitmap(src.Width, src.Height, PixelFormat.Format32bppArgb)) {
                using (Graphics g = Graphics.FromImage(clone)) {
                    g.Clear(Color.White);
                    g.DrawImageUnscaled(src, 0, 0);
                }
                return CropBitmap(clone, outputPath, threshold, padding);
            }
        }

        int bytesPerPixel = bits / 8;
        Rectangle full = new Rectangle(0, 0, src.Width, src.Height);
        BitmapData data = src.LockBits(full, ImageLockMode.ReadOnly, src.PixelFormat);
        int minX = src.Width;
        int minY = src.Height;
        int maxX = -1;
        int maxY = -1;
        int rowBytes = src.Width * bytesPerPixel;
        byte[] row = new byte[rowBytes];

        try {
            for (int y = 0; y < src.Height; y++) {
                int scanOffset = data.Stride >= 0 ? y * data.Stride : (src.Height - 1 - y) * (-data.Stride);
                Marshal.Copy(IntPtr.Add(data.Scan0, scanOffset), row, 0, rowBytes);

                int rowMin = src.Width;
                int rowMax = -1;
                for (int x = 0; x < src.Width; x++) {
                    if (!IsWhite(row, x * bytesPerPixel, bytesPerPixel, threshold)) {
                        rowMin = x;
                        break;
                    }
                }
                if (rowMin == src.Width) {
                    continue;
                }
                for (int x = src.Width - 1; x >= rowMin; x--) {
                    if (!IsWhite(row, x * bytesPerPixel, bytesPerPixel, threshold)) {
                        rowMax = x;
                        break;
                    }
                }
                if (rowMin < minX) minX = rowMin;
                if (y < minY) minY = y;
                if (rowMax > maxX) maxX = rowMax;
                if (y > maxY) maxY = y;
            }
        } finally {
            src.UnlockBits(data);
        }

        if (maxX < minX || maxY < minY) {
            minX = 0;
            minY = 0;
            maxX = src.Width - 1;
            maxY = src.Height - 1;
        }

        int left = Math.Max(0, minX - padding);
        int top = Math.Max(0, minY - padding);
        int right = Math.Min(src.Width, maxX + 1 + padding);
        int bottom = Math.Min(src.Height, maxY + 1 + padding);
        Rectangle crop = new Rectangle(left, top, right - left, bottom - top);

        using (Bitmap cropped = src.Clone(crop, PixelFormat.Format24bppRgb)) {
            cropped.SetResolution(src.HorizontalResolution, src.VerticalResolution);
            cropped.Save(outputPath, ImageFormat.Png);
        }

        return new PptWhiteCropResult {
            Left = left,
            Top = top,
            Right = right,
            Bottom = bottom,
            Width = crop.Width,
            Height = crop.Height
        };
    }

    private static bool IsWhite(byte[] row, int offset, int bytesPerPixel, int threshold) {
        byte b = row[offset];
        byte g = row[offset + 1];
        byte r = row[offset + 2];
        byte a = bytesPerPixel == 4 ? row[offset + 3] : (byte)255;
        return a == 0 || (r >= threshold && g >= threshold && b >= threshold);
    }
}
'@
            }
            $app = $null
            $pres = $null
            $hadPowerPoint = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
            try {
                $app = New-Object -ComObject PowerPoint.Application
                $app.Visible = -1
                $pres = $app.Presentations.Open($cfg.pptx, $true, $false, $false)

                $slideWidthPt = [double]$pres.PageSetup.SlideWidth
                $slideHeightPt = [double]$pres.PageSetup.SlideHeight
                $pxW = [int][Math]::Round($slideWidthPt / 72.0 * [double]$cfg.dpi)
                $pxH = [int][Math]::Round($slideHeightPt / 72.0 * [double]$cfg.dpi)
                if ($pxW -lt 1 -or $pxH -lt 1) {
                    throw "Computed invalid pixel size ${pxW}x${pxH}"
                }

                if ($null -eq $cfg.slides) {
                    $slideIndexes = 1..$pres.Slides.Count
                } else {
                    $slideIndexes = @($cfg.slides | ForEach-Object { [int]$_ })
                }

                $items = @()
                foreach ($idx in $slideIndexes) {
                    if ($idx -lt 1 -or $idx -gt $pres.Slides.Count) {
                        throw "Slide index $idx is outside deck range 1..$($pres.Slides.Count)"
                    }
                    $png = Join-Path $cfg.out_dir ("slide_{0:D3}.png" -f $idx)
                    if ([bool]$cfg.crop) {
                        $fullPng = Join-Path $cfg.out_dir ("slide_{0:D3}_full.png" -f $idx)
                        $pres.Slides.Item($idx).Export($fullPng, "PNG", $pxW, $pxH) | Out-Null
                        [PptWhiteCropper]::Crop($fullPng, $png, [int]$cfg.crop_threshold, [int]$cfg.crop_padding_px) | Out-Null
                        Remove-Item -LiteralPath $fullPng -Force
                    } else {
                        $pres.Slides.Item($idx).Export($png, "PNG", $pxW, $pxH) | Out-Null
                    }
                    $items += [pscustomobject]@{
                        index = $idx
                        png = $png
                        width_px = $pxW
                        height_px = $pxH
                    }
                }

                $result = [pscustomobject]@{
                    slide_width_pt = $slideWidthPt
                    slide_height_pt = $slideHeightPt
                    slides = $items
                }
                $result | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $cfg.result -Encoding UTF8
            } finally {
                if ($null -ne $pres) {
                    try { $pres.Close() } catch {}
                }
                if ($null -ne $app -and -not $hadPowerPoint) {
                    try { $app.Quit() } catch {}
                }
            }
            """
        ).strip()
        + "\n",
        encoding="utf-8",
    )

    cmd = [
        "powershell",
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script_path),
        str(config_path),
    ]
    proc = subprocess.run(cmd, text=True, capture_output=True, encoding="utf-8", errors="replace")
    if proc.returncode != 0:
        raise ExportError(
            "PowerPoint 导出失败。\n"
            f"命令：{' '.join(cmd)}\n"
            f"标准输出：\n{proc.stdout}\n"
            f"标准错误：\n{proc.stderr}"
        )
    if not result_path.exists():
        raise ExportError("PowerPoint 导出没有生成结果 JSON 文件")

    data = json.loads(result_path.read_text(encoding="utf-8-sig"))
    exported = [
        SlideExport(
            index=int(item["index"]),
            png_path=Path(item["png"]),
            width_px=int(item["width_px"]),
            height_px=int(item["height_px"]),
        )
        for item in data["slides"]
    ]
    return DeckExport(
        slide_width_pt=float(data["slide_width_pt"]),
        slide_height_pt=float(data["slide_height_pt"]),
        slides=exported,
    )


def run_powerpoint_vector_export(
    pptx: Path,
    out_pdf: Path,
    slides: Optional[Sequence[int]],
    crop_white: bool,
    crop_padding_pt: float,
) -> None:
    """通过 PowerPoint 原生 PDF 路径导出，保留矢量形状。

    启用 ``crop_white`` 时，本函数会在 PowerPoint 坐标系中计算可见形状的
    外接框，在临时 PPTX 副本中平移形状并重设页面尺寸，再导出为原生 PDF。
    源 PPTX 不会被修改，裁剪过程也不会栅格化内容。
    """

    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="pptx_vector_") as tmp:
        tmp_dir = Path(tmp)
        config_path = tmp_dir / "_pptx_vector_config.json"
        result_path = tmp_dir / "_pptx_vector_result.json"
        script_path = tmp_dir / "_pptx_vector_export.ps1"
        source_pptx = copy_pptx_for_powerpoint_com(pptx, tmp_dir, "_pptx_vector_input")
        work_pptx = tmp_dir / "_pptx_vector_work.pptx"
        export_pdf = out_pdf

        config = {
            "pptx": str(source_pptx.resolve()),
            "out_pdf": str(out_pdf.resolve()),
            "export_pdf": str(export_pdf.resolve()),
            "work_pptx": str(work_pptx.resolve()),
            "slides": list(slides) if slides else None,
            "crop": crop_white,
            "crop_padding_pt": crop_padding_pt,
            "result": str(result_path.resolve()),
        }
        config_path.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
        script_path.write_text(
            textwrap.dedent(
                r"""
                param([string]$ConfigPath)
                $ErrorActionPreference = "Stop"
                $cfg = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json

                $ppSaveAsPDF = 32
                $msoFalse = 0
                $app = $null
                $src = $null
                $pres = $null
                $hadPowerPoint = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0

                try {
                    $app = New-Object -ComObject PowerPoint.Application
                    $app.Visible = -1

                    $src = $app.Presentations.Open($cfg.pptx, $true, $false, $false)
                    $src.SaveCopyAs($cfg.work_pptx)
                    $src.Close()
                    $src = $null

                    $pres = $app.Presentations.Open($cfg.work_pptx, $false, $false, $false)
                    $originalCount = [int]$pres.Slides.Count

                    if ($null -ne $cfg.slides) {
                        $keep = @{}
                        foreach ($idx in @($cfg.slides)) {
                            $i = [int]$idx
                            if ($i -lt 1 -or $i -gt $originalCount) {
                                throw "Slide index $i is outside deck range 1..$originalCount"
                            }
                            $keep[$i] = $true
                        }
                        for ($i = $pres.Slides.Count; $i -ge 1; $i--) {
                            if (-not $keep.ContainsKey($i)) {
                                $pres.Slides.Item($i).Delete()
                            }
                        }
                    }

                    $slideWidthPt = [double]$pres.PageSetup.SlideWidth
                    $slideHeightPt = [double]$pres.PageSetup.SlideHeight
                    $cropBox = $null
                    if ([bool]$cfg.crop) {
                        if ($pres.Slides.Count -ne 1) {
                            throw "矢量自动裁剪要求只导出一页；多页 PPTX 请传入 --slides N。"
                        }

                        $slide = $pres.Slides.Item(1)
                        $minLeft = [double]::PositiveInfinity
                        $minTop = [double]::PositiveInfinity
                        $maxRight = [double]::NegativeInfinity
                        $maxBottom = [double]::NegativeInfinity

                        foreach ($shape in $slide.Shapes) {
                            if ($shape.Visible -eq $msoFalse) {
                                continue
                            }
                            $left = [double]$shape.Left
                            $top = [double]$shape.Top
                            $width = [double]$shape.Width
                            $height = [double]$shape.Height
                            if ($width -le 0 -or $height -le 0) {
                                continue
                            }
                            $right = $left + $width
                            $bottom = $top + $height
                            if ($left -lt $minLeft) { $minLeft = $left }
                            if ($top -lt $minTop) { $minTop = $top }
                            if ($right -gt $maxRight) { $maxRight = $right }
                            if ($bottom -gt $maxBottom) { $maxBottom = $bottom }
                        }

                        if ([double]::IsInfinity($minLeft) -or [double]::IsInfinity($minTop)) {
                            throw "没有找到可用于矢量裁剪的可见形状。"
                        }

                        $pad = [double]$cfg.crop_padding_pt
                        $minLeft = [Math]::Max(0.0, $minLeft - $pad)
                        $minTop = [Math]::Max(0.0, $minTop - $pad)
                        $maxRight = [Math]::Min($slideWidthPt, $maxRight + $pad)
                        $maxBottom = [Math]::Min($slideHeightPt, $maxBottom + $pad)
                        $newWidth = [Math]::Max(1.0, $maxRight - $minLeft)
                        $newHeight = [Math]::Max(1.0, $maxBottom - $minTop)

                        foreach ($shape in $slide.Shapes) {
                            if ($shape.Visible -eq $msoFalse) {
                                continue
                            }
                            try {
                                $shape.Left = [double]$shape.Left - $minLeft
                                $shape.Top = [double]$shape.Top - $minTop
                            } catch {
                                throw "矢量裁剪时移动可见形状 '$($shape.Name)' 失败：$($_.Exception.Message)"
                            }
                        }

                        $cropBox = [pscustomobject]@{
                            left = $minLeft
                            top = $minTop
                            width = $newWidth
                            height = $newHeight
                        }
                        $pres.PageSetup.SlideWidth = $newWidth
                        $pres.PageSetup.SlideHeight = $newHeight
                        $slideWidthPt = $newWidth
                        $slideHeightPt = $newHeight
                    }

                    if (Test-Path -LiteralPath $cfg.export_pdf) {
                        Remove-Item -LiteralPath $cfg.export_pdf -Force
                    }
                    $pres.SaveAs($cfg.export_pdf, $ppSaveAsPDF)

                    $result = [pscustomobject]@{
                        output = $cfg.export_pdf
                        slide_count = [int]$pres.Slides.Count
                        slide_width_pt = $slideWidthPt
                        slide_height_pt = $slideHeightPt
                        crop = $cropBox
                    }
                    $result | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $cfg.result -Encoding UTF8
                } finally {
                    if ($null -ne $pres) {
                        try { $pres.Close() } catch {}
                    }
                    if ($null -ne $src) {
                        try { $src.Close() } catch {}
                    }
                    if ($null -ne $app -and -not $hadPowerPoint) {
                        try { $app.Quit() } catch {}
                    }
                }
                """
            ).strip()
            + "\n",
            encoding="utf-8",
        )

        cmd = [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(script_path),
            str(config_path),
        ]
        proc = subprocess.run(cmd, text=True, capture_output=True, encoding="utf-8", errors="replace")
        if proc.returncode != 0:
            raise ExportError(
                "PowerPoint 矢量导出失败。\n"
                f"命令：{' '.join(cmd)}\n"
                f"标准输出：\n{proc.stdout}\n"
                f"标准错误：\n{proc.stderr}"
            )
        if not result_path.exists():
            raise ExportError("PowerPoint 矢量导出没有生成结果 JSON 文件")

        data = json.loads(result_path.read_text(encoding="utf-8-sig"))
        raw_pdf = Path(data["output"])
        if not raw_pdf.exists() or raw_pdf.stat().st_size == 0:
            raise ExportError(
                f"PowerPoint 矢量导出没有生成非空 PDF：{raw_pdf}"
            )
        if raw_pdf.resolve() != out_pdf.resolve():
            if out_pdf.exists():
                out_pdf.unlink()
            shutil.copy2(raw_pdf, out_pdf)

        if not out_pdf.exists() or out_pdf.stat().st_size == 0:
            raise ExportError(f"PowerPoint 矢量导出没有生成非空 PDF：{out_pdf}")

        print(f"已写入矢量 PDF：{out_pdf}")
        print(
            "  页数={slide_count} 页面={slide_width_pt:.2f}pt x {slide_height_pt:.2f}pt".format(
                **data
            )
        )
        if data.get("crop"):
            crop = data["crop"]
            print(
                "  已裁剪可见内容框："
                f"left={crop['left']:.2f}pt top={crop['top']:.2f}pt "
                f"width={crop['width']:.2f}pt height={crop['height']:.2f}pt"
            )


def trailing_number(value: str) -> Optional[str]:
    match = re.search(r"(\d+)\s*$", value)
    return match.group(1) if match else None


@dataclass(frozen=True)
class PictureAsset:
    media_path: str
    crop: Dict[str, int]


def parse_slide_picture_assets(pptx: Path, slide_index: int) -> Dict[str, PictureAsset]:
    """将 PowerPoint 图片名称后缀映射到原始媒体和裁剪元数据。"""

    ns = {
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    rel_ns = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    slide_xml = f"ppt/slides/slide{slide_index}.xml"
    rels_xml = f"ppt/slides/_rels/slide{slide_index}.xml.rels"
    with ZipFile(pptx) as archive:
        rel_root = ET.fromstring(archive.read(rels_xml))
        rels = {
            item.attrib["Id"]: item.attrib["Target"]
            for item in rel_root.findall(f"{rel_ns}Relationship")
        }
        slide_root = ET.fromstring(archive.read(slide_xml))
        result: Dict[str, PictureAsset] = {}
        for pic in slide_root.findall(".//p:pic", ns):
            c_nv_pr = pic.find(".//p:cNvPr", ns)
            blip = pic.find(".//a:blip", ns)
            if c_nv_pr is None or blip is None:
                continue
            suffix = trailing_number(c_nv_pr.attrib.get("name", ""))
            rid = blip.attrib.get(f"{{{ns['r']}}}embed")
            target = rels.get(rid or "")
            if not suffix or not target:
                continue
            if target.startswith("../"):
                media_path = "ppt/" + target[3:]
            elif target.startswith("/"):
                media_path = target.lstrip("/")
            else:
                media_path = f"ppt/slides/{target}"
            src_rect = pic.find(".//a:srcRect", ns)
            crop = {
                key: int(src_rect.attrib.get(key, "0")) if src_rect is not None else 0
                for key in ("l", "t", "r", "b")
            }
            result[suffix] = PictureAsset(media_path=media_path, crop=crop)
    return result


def dump_powerpoint_picture_shapes(
    pptx: Path,
    slide_index: int,
    work_dir: Path,
) -> Tuple[float, float, List[dict], dict]:
    result_path = work_dir / "_pptx_picture_shapes.json"
    script_path = work_dir / "_pptx_picture_shapes.ps1"
    config_path = work_dir / "_pptx_picture_shapes_config.json"
    work_pptx = copy_pptx_for_powerpoint_com(pptx, work_dir, "_pptx_picture_shapes_input")
    config = {
        "pptx": str(work_pptx.resolve()),
        "slide": int(slide_index),
        "result": str(result_path.resolve()),
    }
    config_path.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
    script_path.write_text(
        textwrap.dedent(
            r"""
            param([string]$ConfigPath)
            $ErrorActionPreference = "Stop"
            $cfg = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
            $app = $null
            $pres = $null
            $hadPowerPoint = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0

            function WalkShapes($Shapes, $ParentVisible) {
                $pictures = @()
                $bounds = @()
                foreach ($shape in $Shapes) {
                    $visible = $ParentVisible -and ([int]$shape.Visible -ne 0)
                    $left = [double]$shape.Left
                    $top = [double]$shape.Top
                    $width = [double]$shape.Width
                    $height = [double]$shape.Height
                    $type = [int]$shape.Type
                    if ($visible -and $width -gt 0 -and $height -gt 0) {
                        $bounds += [pscustomobject]@{
                            left = $left
                            top = $top
                            right = $left + $width
                            bottom = $top + $height
                        }
                    }
                    if ($type -eq 13 -and $visible) {
                        $pictures += [pscustomobject]@{
                            name = [string]$shape.Name
                            left = $left
                            top = $top
                            width = $width
                            height = $height
                            rotation = [double]$shape.Rotation
                            z_order = [int]$shape.ZOrderPosition
                        }
                    }
                    if ($type -eq 6) {
                        $child = WalkShapes $shape.GroupItems $visible
                        $pictures += @($child.pictures)
                        $bounds += @($child.bounds)
                    }
                }
                return [pscustomobject]@{
                    pictures = @($pictures)
                    bounds = @($bounds)
                }
            }

            try {
                $app = New-Object -ComObject PowerPoint.Application
                $app.Visible = -1
                $pres = $app.Presentations.Open($cfg.pptx, $true, $false, $false)
                $slide = $pres.Slides.Item([int]$cfg.slide)
                $walk = WalkShapes $slide.Shapes $true
                $slideWidth = [double]$pres.PageSetup.SlideWidth
                $slideHeight = [double]$pres.PageSetup.SlideHeight
                $bounds = @($walk.bounds)
                if ($bounds.Count -gt 0) {
                    $minLeft = ($bounds | Measure-Object -Property left -Minimum).Minimum
                    $minTop = ($bounds | Measure-Object -Property top -Minimum).Minimum
                    $maxRight = ($bounds | Measure-Object -Property right -Maximum).Maximum
                    $maxBottom = ($bounds | Measure-Object -Property bottom -Maximum).Maximum
                } else {
                    $minLeft = 0.0
                    $minTop = 0.0
                    $maxRight = $slideWidth
                    $maxBottom = $slideHeight
                }
                $result = [pscustomobject]@{
                    slide_width = $slideWidth
                    slide_height = $slideHeight
                    crop = [pscustomobject]@{
                        left = [double]$minLeft
                        top = [double]$minTop
                        width = [double]($maxRight - $minLeft)
                        height = [double]($maxBottom - $minTop)
                    }
                    pictures = @($walk.pictures)
                }
                $result | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $cfg.result -Encoding UTF8
            } finally {
                if ($null -ne $pres) {
                    try { $pres.Close() } catch {}
                }
                if ($null -ne $app -and -not $hadPowerPoint) {
                    try { $app.Quit() } catch {}
                }
            }
            """
        ).strip()
        + "\n",
        encoding="utf-8",
    )
    cmd = [
        "powershell",
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script_path),
        str(config_path),
    ]
    proc = subprocess.run(cmd, text=True, capture_output=True, encoding="utf-8", errors="replace")
    if proc.returncode != 0:
        raise ExportError(
            "PowerPoint 图片形状扫描失败。\n"
            f"命令：{' '.join(cmd)}\n"
            f"标准输出：\n{proc.stdout}\n"
            f"标准错误：\n{proc.stderr}"
        )
    if not result_path.exists():
        raise ExportError("PowerPoint 图片形状扫描没有生成结果 JSON 文件")
    data = json.loads(result_path.read_text(encoding="utf-8-sig"))
    return (
        float(data["slide_width"]),
        float(data["slide_height"]),
        list(data["pictures"]),
        dict(data["crop"]),
    )


def import_pymupdf():
    try:
        import fitz  # type: ignore
    except ImportError as exc:
        raise ExportError(
            "混合导出和矢量裁剪需要 PyMuPDF (fitz)。"
            "请运行 `pip install pymupdf` 安装。"
        ) from exc
    return fitz


def pdf_rect_match_score(shape: dict, bbox: Sequence[float]) -> float:
    return (
        abs(float(shape["left"]) - float(bbox[0]))
        + abs(float(shape["top"]) - float(bbox[1]))
        + abs(float(shape["left"]) + float(shape["width"]) - float(bbox[2]))
        + abs(float(shape["top"]) + float(shape["height"]) - float(bbox[3]))
    )


def find_matching_pdf_image(shape: dict, image_infos: Sequence[dict]) -> dict:
    candidates = [info for info in image_infos if int(info.get("xref", 0)) > 0]
    if not candidates:
        raise ExportError("PowerPoint PDF 中没有可替换的图片对象")

    best = min(candidates, key=lambda info: pdf_rect_match_score(shape, info["bbox"]))
    score = pdf_rect_match_score(shape, best["bbox"])
    tolerance = max(5.0, 0.03 * (float(shape["width"]) + float(shape["height"])))
    if score > tolerance:
        raise ExportError(
            "无法将 PPTX 图片形状匹配到 PDF 图片对象："
            f"{shape.get('name')} score={score:.2f} tolerance={tolerance:.2f}"
        )
    return best


def has_picture_crop(crop: Dict[str, int]) -> bool:
    return any(int(crop.get(key, 0)) for key in ("l", "t", "r", "b"))


def prepare_picture_replacement(
    archive: ZipFile,
    asset: PictureAsset,
    out_path: Path,
    display_width_pt: float,
    display_height_pt: float,
    max_image_ppi: int,
) -> Path:
    """提取 PPTX 图片，并应用 PowerPoint srcRect 裁剪和 PPI 上限。"""

    if not has_picture_crop(asset.crop) and max_image_ppi <= 0:
        out_path.write_bytes(archive.read(asset.media_path))
        return out_path

    try:
        from PIL import Image
    except ImportError as exc:
        raise ExportError(
            "混合导出发现 PPTX 中存在被裁剪的图片，需要 Pillow 才能保留裁剪效果。"
            "请运行 `pip install pillow` 安装。"
        ) from exc

    import io

    with Image.open(io.BytesIO(archive.read(asset.media_path))) as image:
        replacement = image.copy()

    if has_picture_crop(asset.crop):
        width, height = replacement.size
        left = round(width * int(asset.crop.get("l", 0)) / 100000)
        top = round(height * int(asset.crop.get("t", 0)) / 100000)
        right = width - round(width * int(asset.crop.get("r", 0)) / 100000)
        bottom = height - round(height * int(asset.crop.get("b", 0)) / 100000)
        left = max(0, min(left, width - 1))
        top = max(0, min(top, height - 1))
        right = max(left + 1, min(right, width))
        bottom = max(top + 1, min(bottom, height))
        replacement = replacement.crop((left, top, right, bottom))

    if max_image_ppi > 0:
        target_width = max(1, round(display_width_pt / 72.0 * max_image_ppi))
        target_height = max(1, round(display_height_pt / 72.0 * max_image_ppi))
        width, height = replacement.size
        if width > target_width or height > target_height:
            resampling = getattr(Image, "Resampling", Image).LANCZOS
            replacement = replacement.resize((min(width, target_width), min(height, target_height)), resampling)

    if replacement.mode not in ("RGB", "RGBA", "L", "LA"):
        replacement = replacement.convert("RGBA" if "A" in replacement.getbands() else "RGB")
    replacement_path = out_path.with_suffix(".png")
    replacement.save(replacement_path, "PNG", optimize=True)
    return replacement_path


def replace_pdf_images_with_originals(
    pdf_path: Path,
    pptx: Path,
    slide_index: int,
    picture_shapes: Sequence[dict],
    assets_by_suffix: Dict[str, PictureAsset],
    work_dir: Path,
    max_image_ppi: int,
) -> int:
    """用 PPTX 原始图片就地替换 PowerPoint 降采样后的 PDF 图片。"""

    if not picture_shapes or not assets_by_suffix:
        return 0

    fitz = import_pymupdf()
    doc = fitz.open(pdf_path)
    try:
        page = doc[0]
        image_infos = page.get_image_info(xrefs=True)
        replaced_by_xref: Dict[int, str] = {}
        replacements = 0

        with ZipFile(pptx) as archive:
            for shape in picture_shapes:
                suffix = trailing_number(str(shape.get("name", "")))
                if suffix is None:
                    continue
                asset = assets_by_suffix.get(suffix)
                if asset is None:
                    continue

                match = find_matching_pdf_image(shape, image_infos)
                xref = int(match["xref"])
                previous = replaced_by_xref.get(xref)
                if previous is not None:
                    if previous != asset.media_path:
                        raise ExportError(
                            "同一个 PDF 图片对象匹配到了多个 PPTX 媒体文件："
                            f"xref={xref} {previous} vs {asset.media_path}"
                        )
                    continue

                replacement = prepare_picture_replacement(
                    archive,
                    asset,
                    work_dir / f"{xref}_{Path(asset.media_path).name}",
                    float(shape["width"]),
                    float(shape["height"]),
                    max_image_ppi,
                )
                page.replace_image(xref, filename=str(replacement))
                replaced_by_xref[xref] = asset.media_path
                replacements += 1

        if replacements:
            tmp_pdf = pdf_path.with_name(f"{pdf_path.stem}_replaced.pdf")
            doc.save(tmp_pdf, garbage=4, deflate=True, deflate_images=True)
            doc.close()
            shutil.move(str(tmp_pdf), pdf_path)
            doc = None
        return replacements
    finally:
        if doc is not None:
            doc.close()


def crop_pdf_page(
    pdf_path: Path,
    crop_box: dict,
    crop_padding_pt: float,
    slide_width_pt: float,
    slide_height_pt: float,
) -> Tuple[float, float, float, float]:
    fitz = import_pymupdf()
    crop_left_pt = max(0.0, float(crop_box["left"]) - crop_padding_pt)
    crop_top_pt = max(0.0, float(crop_box["top"]) - crop_padding_pt)
    crop_right_pt = min(
        slide_width_pt,
        float(crop_box["left"]) + float(crop_box["width"]) + crop_padding_pt,
    )
    crop_bottom_pt = min(
        slide_height_pt,
        float(crop_box["top"]) + float(crop_box["height"]) + crop_padding_pt,
    )

    doc = fitz.open(pdf_path)
    out_doc = None
    try:
        page = doc[0]
        page_rect = page.rect
        crop_right_pt = min(crop_right_pt, float(page_rect.width))
        crop_bottom_pt = min(crop_bottom_pt, float(page_rect.height))
        page_width_pt = max(1.0, crop_right_pt - crop_left_pt)
        page_height_pt = max(1.0, crop_bottom_pt - crop_top_pt)

        out_doc = fitz.open()
        out_page = out_doc.new_page(width=page_width_pt, height=page_height_pt)
        out_page.show_pdf_page(
            fitz.Rect(0, 0, page_width_pt, page_height_pt),
            doc,
            0,
            clip=fitz.Rect(crop_left_pt, crop_top_pt, crop_right_pt, crop_bottom_pt),
        )
        tmp_pdf = pdf_path.with_name(f"{pdf_path.stem}_cropped.pdf")
        out_doc.save(tmp_pdf, garbage=4, deflate=True, deflate_images=True)
        out_doc.close()
        out_doc = None
        doc.close()
        shutil.move(str(tmp_pdf), pdf_path)
        doc = None
    finally:
        if out_doc is not None:
            out_doc.close()
        if doc is not None:
            doc.close()

    return crop_left_pt, crop_top_pt, crop_right_pt, crop_bottom_pt


def run_powerpoint_hybrid_export(
    pptx: Path,
    out_pdf: Path,
    slides: Optional[Sequence[int]],
    crop_white: bool,
    crop_padding_pt: float,
    preserve_original_images: bool = True,
    max_image_ppi: int = 0,
) -> None:
    """导出矢量文字/形状，并替换 PowerPoint 降采样后的图片。

    PowerPoint 原生 PDF 导出会保留文字和形状的矢量内容，但常把嵌入位图降到
    约 200 PPI。本模式先导出原生矢量 PDF，再从 PPTX 包中提取原始图片文件，
    并替换 PDF 中对应图片对象。这样可以保留 PowerPoint 原始 z-order，让标签
    和标注仍以矢量内容覆盖在高分辨率图片之上。
    """

    selected = list(slides) if slides else [1]
    if len(selected) != 1:
        raise ExportError("hybrid 模式当前一次只支持一页；请传入 --slides N")
    slide_index = int(selected[0])

    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="pptx_hybrid_") as tmp:
        tmp_dir = Path(tmp)
        base_pdf = tmp_dir / "base_vector.pdf"

        run_powerpoint_vector_export(
            pptx,
            base_pdf,
            slides=[slide_index],
            crop_white=False,
            crop_padding_pt=0.0,
        )

        slide_width_pt, slide_height_pt, picture_shapes, crop_box = dump_powerpoint_picture_shapes(
            pptx, slide_index, tmp_dir
        )
        assets_by_suffix = parse_slide_picture_assets(pptx, slide_index) if preserve_original_images else {}

        replacements = 0
        if preserve_original_images:
            replacements = replace_pdf_images_with_originals(
                base_pdf,
                pptx,
                slide_index,
                picture_shapes,
                assets_by_suffix,
                tmp_dir,
                max_image_ppi,
            )

        if crop_white:
            crop_left_pt, crop_top_pt, crop_right_pt, crop_bottom_pt = crop_pdf_page(
                base_pdf,
                crop_box,
                crop_padding_pt,
                slide_width_pt,
                slide_height_pt,
            )
        else:
            crop_left_pt = 0.0
            crop_top_pt = 0.0
            crop_right_pt = slide_width_pt
            crop_bottom_pt = slide_height_pt

        page_width_pt = max(1.0, crop_right_pt - crop_left_pt)
        page_height_pt = max(1.0, crop_bottom_pt - crop_top_pt)

        if out_pdf.exists():
            out_pdf.unlink()
        shutil.copy2(base_pdf, out_pdf)
        mode_label = (
            "混合矢量/高分辨率图片"
            if replacements
            else "裁剪矢量"
        )
        print(f"已写入{mode_label} PDF：{out_pdf}")
        print(
            f"  页数=1 页面={page_width_pt:.2f}pt x {page_height_pt:.2f}pt "
            f"裁剪=left {crop_left_pt:.2f}pt top {crop_top_pt:.2f}pt "
            f"替换图片数={replacements}"
        )


def read_png_chunks(data: bytes) -> Iterable[Tuple[bytes, bytes]]:
    if not data.startswith(PNG_SIGNATURE):
        raise PngError("输入文件不是 PNG")
    pos = len(PNG_SIGNATURE)
    while pos + 8 <= len(data):
        length = struct.unpack(">I", data[pos : pos + 4])[0]
        ctype = data[pos + 4 : pos + 8]
        start = pos + 8
        end = start + length
        if end + 4 > len(data):
            raise PngError(f"PNG 数据块不完整：{ctype!r}")
        yield ctype, data[start:end]
        pos = end + 4
        if ctype == b"IEND":
            break


def paeth(a: int, b: int, c: int) -> int:
    p = a + b - c
    pa = abs(p - a)
    pb = abs(p - b)
    pc = abs(p - c)
    if pa <= pb and pa <= pc:
        return a
    if pb <= pc:
        return b
    return c


def unfilter_png(raw: bytes, width: int, height: int, channels: int) -> List[bytes]:
    stride = width * channels
    bpp = channels
    rows: List[bytes] = []
    pos = 0
    prev = bytearray(stride)
    for row_idx in range(height):
        if pos >= len(raw):
            raise PngError(f"缺少 PNG 行数据：{row_idx}")
        filter_type = raw[pos]
        pos += 1
        row = bytearray(raw[pos : pos + stride])
        pos += stride
        if len(row) != stride:
            raise PngError(f"PNG 行数据不完整：{row_idx}")
        if filter_type == 0:
            pass
        elif filter_type == 1:
            for i in range(stride):
                left = row[i - bpp] if i >= bpp else 0
                row[i] = (row[i] + left) & 0xFF
        elif filter_type == 2:
            for i in range(stride):
                row[i] = (row[i] + prev[i]) & 0xFF
        elif filter_type == 3:
            for i in range(stride):
                left = row[i - bpp] if i >= bpp else 0
                up = prev[i]
                row[i] = (row[i] + ((left + up) >> 1)) & 0xFF
        elif filter_type == 4:
            for i in range(stride):
                left = row[i - bpp] if i >= bpp else 0
                up = prev[i]
                up_left = prev[i - bpp] if i >= bpp else 0
                row[i] = (row[i] + paeth(left, up, up_left)) & 0xFF
        else:
            raise PngError(f"不支持的 PNG 过滤类型：{filter_type}")
        rows.append(bytes(row))
        prev = row
    return rows


def load_png(path: Path) -> PngPixels:
    chunks = list(read_png_chunks(path.read_bytes()))
    ihdr = next((payload for ctype, payload in chunks if ctype == b"IHDR"), None)
    if ihdr is None:
        raise PngError("PNG 缺少 IHDR")
    width, height, bit_depth, color_type, compression, filtering, interlace = struct.unpack(
        ">IIBBBBB", ihdr
    )
    if compression != 0 or filtering != 0 or interlace != 0:
        raise PngError("不支持的 PNG 压缩/过滤/隔行模式")
    if bit_depth != 8:
        raise PngError(f"只支持 8-bit PNG，当前为 {bit_depth}")

    channels_by_type = {0: 1, 2: 3, 4: 2, 6: 4}
    if color_type not in channels_by_type:
        raise PngError(f"不支持的 PNG 颜色类型 {color_type}；请使用 RGB/RGBA PNG")
    channels = channels_by_type[color_type]
    idat = b"".join(payload for ctype, payload in chunks if ctype == b"IDAT")
    if not idat:
        raise PngError("PNG 缺少 IDAT")
    rows = unfilter_png(zlib.decompress(idat), width, height, channels)

    if color_type == 0:
        return PngPixels(width, height, "gray", b"".join(rows), None)
    if color_type == 2:
        return PngPixels(width, height, "rgb", b"".join(rows), None)
    if color_type == 4:
        gray = bytearray()
        alpha = bytearray()
        for row in rows:
            for i in range(0, len(row), 2):
                gray.append(row[i])
                alpha.append(row[i + 1])
        return PngPixels(width, height, "gray", bytes(gray), bytes(alpha))
    if color_type == 6:
        rgb = bytearray()
        alpha = bytearray()
        for row in rows:
            for i in range(0, len(row), 4):
                rgb.extend(row[i : i + 3])
                alpha.append(row[i + 3])
        return PngPixels(width, height, "rgb", bytes(rgb), bytes(alpha))
    raise AssertionError("不可达代码")


def pixel_is_white(
    pixels: bytes,
    alpha: Optional[bytes],
    offset: int,
    alpha_offset: int,
    mode: str,
    threshold: int,
) -> bool:
    if alpha is not None and alpha[alpha_offset] == 0:
        return True
    if mode == "gray":
        return pixels[offset] >= threshold
    return (
        pixels[offset] >= threshold
        and pixels[offset + 1] >= threshold
        and pixels[offset + 2] >= threshold
    )


def find_content_bbox(png: PngPixels, threshold: int, padding_px: int) -> CropBox:
    channels = 3 if png.mode == "rgb" else 1
    min_x = png.width
    min_y = png.height
    max_x = -1
    max_y = -1

    for y in range(png.height):
        row_offset = y * png.width * channels
        alpha_row_offset = y * png.width
        row_min = png.width
        row_max = -1
        for x in range(png.width):
            pixel_offset = row_offset + x * channels
            alpha_offset = alpha_row_offset + x
            if not pixel_is_white(
                png.pixels,
                png.alpha,
                pixel_offset,
                alpha_offset,
                png.mode,
                threshold,
            ):
                row_min = x
                break
        if row_min == png.width:
            continue
        for x in range(png.width - 1, row_min - 1, -1):
            pixel_offset = row_offset + x * channels
            alpha_offset = alpha_row_offset + x
            if not pixel_is_white(
                png.pixels,
                png.alpha,
                pixel_offset,
                alpha_offset,
                png.mode,
                threshold,
            ):
                row_max = x
                break
        min_x = min(min_x, row_min)
        min_y = min(min_y, y)
        max_x = max(max_x, row_max)
        max_y = max(max_y, y)

    if max_x < min_x or max_y < min_y:
        return CropBox(0, 0, png.width, png.height)
    return CropBox(
        max(0, min_x - padding_px),
        max(0, min_y - padding_px),
        min(png.width, max_x + 1 + padding_px),
        min(png.height, max_y + 1 + padding_px),
    )


def crop_plane(data: bytes, width: int, channels: int, box: CropBox) -> bytes:
    stride = width * channels
    cropped_row_len = box.width * channels
    rows = []
    for y in range(box.top, box.bottom):
        start = y * stride + box.left * channels
        rows.append(data[start : start + cropped_row_len])
    return b"".join(rows)


def crop_png_pixels(png: PngPixels, box: CropBox) -> PngPixels:
    if box.left == 0 and box.top == 0 and box.right == png.width and box.bottom == png.height:
        return png
    channels = 3 if png.mode == "rgb" else 1
    alpha = crop_plane(png.alpha, png.width, 1, box) if png.alpha is not None else None
    return PngPixels(
        box.width,
        box.height,
        png.mode,
        crop_plane(png.pixels, png.width, channels, box),
        alpha,
    )


def pdf_string(value: str) -> bytes:
    escaped = value.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
    return f"({escaped})".encode("utf-8")


def write_lossless_pdf(
    slides: Sequence[SlideExport],
    out_pdf: Path,
    page_width_pt: float,
    page_height_pt: float,
    title: str,
    crop_white: bool,
    crop_threshold: int,
    crop_padding_px: int,
    image_compression: str,
) -> List[PdfPageInfo]:
    objects: List[bytes] = [b"", b""]
    page_ids: List[int] = []
    page_infos: List[PdfPageInfo] = []

    def add(obj: bytes) -> int:
        objects.append(obj)
        return len(objects)

    for slide in slides:
        png = load_png(slide.png_path)
        crop_box = (
            find_content_bbox(png, crop_threshold, crop_padding_px)
            if crop_white
            else CropBox(0, 0, png.width, png.height)
        )
        png = crop_png_pixels(png, crop_box)
        slide_pixel_width_pt = page_width_pt / slide.width_px
        slide_pixel_height_pt = page_height_pt / slide.height_px
        cropped_page_width_pt = png.width * slide_pixel_width_pt
        cropped_page_height_pt = png.height * slide_pixel_height_pt
        page_infos.append(
            PdfPageInfo(
                slide.index,
                png.width,
                png.height,
                cropped_page_width_pt,
                cropped_page_height_pt,
                crop_box,
            )
        )
        color_space = b"/DeviceRGB" if png.mode == "rgb" else b"/DeviceGray"
        if image_compression == "flate":
            image_stream = zlib.compress(png.pixels, level=9)
            image_filter = " /Filter /FlateDecode"
            alpha_stream = zlib.compress(png.alpha, level=9) if png.alpha is not None else None
            alpha_filter = " /Filter /FlateDecode"
        elif image_compression == "none":
            image_stream = png.pixels
            image_filter = ""
            alpha_stream = png.alpha
            alpha_filter = ""
        else:
            raise ExportError(f"不支持的 PDF 图片压缩方式：{image_compression}")

        smask_id: Optional[int] = None
        if alpha_stream is not None:
            smask_id = len(objects) + 2

        smask_ref = f" /SMask {smask_id} 0 R".encode("ascii") if smask_id else b""
        image_obj = (
            (
                f"<< /Type /XObject /Subtype /Image /Width {png.width} /Height {png.height} "
                f"/ColorSpace {color_space.decode('ascii')} /BitsPerComponent 8 "
                f"/Interpolate false{image_filter} /Length {len(image_stream)}"
            ).encode("ascii")
            + smask_ref
            + b" >>\nstream\n"
            + image_stream
            + b"\nendstream"
        )
        image_id = add(image_obj)

        if alpha_stream is not None:
            smask_obj = (
                (
                    f"<< /Type /XObject /Subtype /Image /Width {png.width} /Height {png.height} "
                    f"/ColorSpace /DeviceGray /BitsPerComponent 8 /Interpolate false "
                    f"{alpha_filter} /Length {len(alpha_stream)} >>\nstream\n"
                ).encode("ascii")
                + alpha_stream
                + b"\nendstream"
            )
            actual_smask_id = add(smask_obj)
            if actual_smask_id != smask_id:
                raise AssertionError("内部 PDF 对象编号错误")

        contents = (
            f"q {cropped_page_width_pt:.6f} 0 0 {cropped_page_height_pt:.6f} 0 0 cm "
            f"/Im0 Do Q\n"
        ).encode(
            "ascii"
        )
        contents_id = add(
            b"<< /Length "
            + str(len(contents)).encode("ascii")
            + b" >>\nstream\n"
            + contents
            + b"endstream"
        )
        page_id = add(
            (
                f"<< /Type /Page /Parent 2 0 R "
                f"/MediaBox [0 0 {cropped_page_width_pt:.6f} {cropped_page_height_pt:.6f}] "
                f"/Resources << /XObject << /Im0 {image_id} 0 R >> >> "
                f"/Contents {contents_id} 0 R >>"
            ).encode("ascii")
        )
        page_ids.append(page_id)

    kids = " ".join(f"{page_id} 0 R" for page_id in page_ids)
    objects[0] = b"<< /Type /Catalog /Pages 2 0 R >>"
    objects[1] = f"<< /Type /Pages /Kids [{kids}] /Count {len(page_ids)} >>".encode("ascii")
    info_id = add(
        b"<< /Title "
        + pdf_string(title)
        + b" /Creator "
        + pdf_string("MuFuzz pptx high-res exporter")
        + b" >>"
    )

    out = bytearray(b"%PDF-1.7\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
    for obj_id, obj in enumerate(objects, start=1):
        offsets.append(len(out))
        out += f"{obj_id} 0 obj\n".encode("ascii") + obj + b"\nendobj\n"
    xref_offset = len(out)
    out += f"xref\n0 {len(objects) + 1}\n".encode("ascii")
    out += b"0000000000 65535 f \n"
    for off in offsets[1:]:
        out += f"{off:010d} 00000 n \n".encode("ascii")
    out += (
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R /Info {info_id} 0 R >>\n"
        f"startxref\n{xref_offset}\n%%EOF\n"
    ).encode("ascii")
    out_pdf.write_bytes(out)
    return page_infos


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path, help="输入 .pptx 文件")
    parser.add_argument(
        "output_pos",
        nargs="?",
        type=Path,
        help="输出 PDF 路径，等价于 -o/--output。",
    )
    parser.add_argument("-o", "--output", type=Path, help="输出 PDF 路径")
    parser.add_argument(
        "--mode",
        choices=("vector", "hybrid", "raster"),
        default="vector",
        help=(
            "导出模式。vector 使用 PowerPoint 原生 PDF；"
            "hybrid 保留矢量文字/形状，并用 PPTX 原始图片替换 PDF 中被降采样的图片；"
            "raster 使用高 DPI PNG 写入 PDF。默认：vector"
        ),
    )
    parser.add_argument("--dpi", type=int, default=1200, help="栅格渲染 DPI，默认：1200")
    parser.add_argument(
        "--slides",
        default="",
        help="要导出的页码，例如 '1'、'1,3' 或 '1-3'。默认：全部幻灯片",
    )
    parser.add_argument(
        "--png-dir",
        type=Path,
        help="栅格渲染 PNG 的保存目录。省略时使用临时目录",
    )
    parser.add_argument("--keep-png", action="store_true", help="保留临时 PNG 文件")
    parser.add_argument("--png-only", action="store_true", help="只渲染 PNG，不生成 PDF")
    parser.add_argument(
        "--no-crop",
        dest="crop",
        action="store_false",
        help="不自动裁剪幻灯片白边",
    )
    parser.add_argument(
        "--crop-threshold",
        type=int,
        default=250,
        help="白边裁剪阈值，默认：250",
    )
    parser.add_argument(
        "--crop-padding-px",
        type=int,
        default=0,
        help="像素裁剪时额外保留的边距，默认：0",
    )
    parser.add_argument(
        "--crop-padding-pt",
        type=float,
        default=2.0,
        help="矢量/混合裁剪时额外保留的 pt 边距，默认：2",
    )
    parser.add_argument(
        "--max-image-ppi",
        type=int,
        default=0,
        help=(
            "hybrid 模式下嵌入位图的最高 PPI。"
            "0 表示保留 PPTX 原始像素；论文插图通常 600-900 已无明显视觉差异。默认：0"
        ),
    )
    parser.add_argument(
        "--pdf-image-compression",
        choices=("flate", "none"),
        default="flate",
        help="栅格 PDF 图片流压缩方式。flate 为无损且体积更小；none 写入未压缩原始流。默认：flate",
    )
    args = parser.parse_args(argv)

    pptx = args.pptx.resolve()
    if not pptx.exists():
        parser.error(f"输入文件不存在：{pptx}")
    if pptx.suffix.lower() != ".pptx":
        parser.error("输入文件必须是 .pptx")
    if args.dpi < 72 or args.dpi > 2400:
        parser.error("--dpi 必须在 72 到 2400 之间")
    if args.crop_threshold < 0 or args.crop_threshold > 255:
        parser.error("--crop-threshold 必须在 0 到 255 之间")
    if args.crop_padding_px < 0:
        parser.error("--crop-padding-px 不能为负数")
    if args.crop_padding_pt < 0:
        parser.error("--crop-padding-pt 不能为负数")
    if args.max_image_ppi < 0:
        parser.error("--max-image-ppi 不能为负数")
    if args.output is not None and args.output_pos is not None:
        parser.error("输出路径请使用 -o/--output 或第二个位置参数二选一，不能同时提供")

    slides = parse_slide_spec(args.slides)
    output_pdf = args.output or args.output_pos or (
        pptx.with_suffix(".pdf")
        if args.mode in ("vector", "hybrid")
        else pptx.with_name(f"{pptx.stem}_highres_{args.dpi}dpi.pdf")
    )
    if args.mode == "hybrid":
        run_powerpoint_hybrid_export(
            pptx,
            output_pdf,
            slides,
            crop_white=args.crop,
            crop_padding_pt=args.crop_padding_pt,
            preserve_original_images=True,
            max_image_ppi=args.max_image_ppi,
        )
        return 0

    if args.mode == "vector":
        if args.crop:
            run_powerpoint_hybrid_export(
                pptx,
                output_pdf,
                slides,
                crop_white=True,
                crop_padding_pt=args.crop_padding_pt,
                preserve_original_images=False,
                max_image_ppi=0,
            )
            return 0
        run_powerpoint_vector_export(
            pptx,
            output_pdf,
            slides,
            crop_white=False,
            crop_padding_pt=args.crop_padding_pt,
        )
        return 0

    png_dir = args.png_dir
    temp_dir_obj: Optional[tempfile.TemporaryDirectory[str]] = None
    if png_dir is None:
        temp_dir_obj = tempfile.TemporaryDirectory(prefix="pptx_highres_")
        png_dir = Path(temp_dir_obj.name)
    else:
        png_dir = png_dir.resolve()

    try:
        deck = run_powerpoint_export(
            pptx,
            png_dir,
            args.dpi,
            slides,
            crop_white=args.crop,
            crop_threshold=args.crop_threshold,
            crop_padding_px=args.crop_padding_px,
        )
        print(f"已按 {args.dpi} DPI 渲染 {len(deck.slides)} 张幻灯片，输出到：{png_dir}")
        for slide in deck.slides:
            print(f"  第 {slide.index} 页：{slide.width_px}x{slide.height_px} -> {slide.png_path}")

        if not args.png_only:
            page_infos = write_lossless_pdf(
                deck.slides,
                output_pdf,
                deck.slide_width_pt,
                deck.slide_height_pt,
                title=pptx.name,
                crop_white=args.crop,
                crop_threshold=args.crop_threshold,
                crop_padding_px=args.crop_padding_px,
                image_compression=args.pdf_image_compression,
            )
            compression_note = (
                "无损 Flate 压缩"
                if args.pdf_image_compression == "flate"
                else "未压缩原始流"
            )
            print(f"已写入{compression_note} PDF：{output_pdf}")
            slides_by_index = {slide.index: slide for slide in deck.slides}
            for info in page_infos:
                if args.crop:
                    original_slide = slides_by_index[info.slide_index]
                    removed_x = original_slide.width_px - info.crop_box.width
                    removed_y = original_slide.height_px - info.crop_box.height
                    print(
                        f"  第 {info.slide_index} 页：裁剪到 {info.width_px}x{info.height_px} "
                        f"（移除 {removed_x}px x {removed_y}px）"
                    )
            effective_ppi_x = page_infos[0].width_px / (page_infos[0].width_pt / 72.0)
            effective_ppi_y = page_infos[0].height_px / (page_infos[0].height_pt / 72.0)
            print(f"PDF 内有效图片 PPI：{effective_ppi_x:.1f} x {effective_ppi_y:.1f}")
    finally:
        if temp_dir_obj is not None and (args.keep_png or args.png_only):
            keep_dir = pptx.with_name(f"{pptx.stem}_png_{args.dpi}dpi")
            if keep_dir.exists():
                shutil.rmtree(keep_dir)
            shutil.copytree(png_dir, keep_dir)
            print(f"已保留 PNG 文件：{keep_dir}")
        if temp_dir_obj is not None:
            temp_dir_obj.cleanup()
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (ExportError, PngError, ValueError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        raise SystemExit(2)
