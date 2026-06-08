#!/usr/bin/env python3
"""高保真 PPTX 导出器 GUI。

可从 PowerPoint Ribbon 加载项启动，也可以独立运行。
"""
from __future__ import annotations

import json
import os
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

SCRIPT_DIR = Path(__file__).resolve().parent
TOOLS_DIR = SCRIPT_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

from export_pptx_highres import (
    ExportError,
    run_powerpoint_hybrid_export,
    run_powerpoint_vector_export,
)


class ExportApp:
    def __init__(self, root: tk.Tk, initial_pptx: str = "", initial_mode: str = "hybrid"):
        self.root = root
        self.root.title("高保真 PPTX 导出器")
        self.root.resizable(False, False)
        self.root.configure(bg="#f5f5f5")

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TLabel", background="#f5f5f5", font=("Segoe UI", 10))
        style.configure("TButton", font=("Segoe UI", 10))
        style.configure("TRadiobutton", background="#f5f5f5", font=("Segoe UI", 10))
        style.configure("TCheckbutton", background="#f5f5f5", font=("Segoe UI", 10))
        style.configure("TEntry", font=("Segoe UI", 10))
        style.configure("Header.TLabel", font=("Segoe UI", 13, "bold"))
        style.configure("Status.TLabel", font=("Segoe UI", 9), foreground="#555")

        main = ttk.Frame(root, padding=16)
        main.grid(row=0, column=0, sticky="nsew")

        ttk.Label(main, text="高保真 PPTX 导出器", style="Header.TLabel").grid(
            row=0, column=0, columnspan=3, pady=(0, 12)
        )

        ttk.Label(main, text="PPTX 文件：").grid(row=1, column=0, sticky="w")
        self.pptx_var = tk.StringVar(value=initial_pptx)
        pptx_entry = ttk.Entry(main, textvariable=self.pptx_var, width=52)
        pptx_entry.grid(row=1, column=1, sticky="ew", padx=(4, 4))
        ttk.Button(main, text="浏览...", command=self._browse_pptx).grid(row=1, column=2)

        ttk.Label(main, text="输出 PDF：").grid(row=2, column=0, sticky="w", pady=(6, 0))
        self.output_var = tk.StringVar()
        output_entry = ttk.Entry(main, textvariable=self.output_var, width=52)
        output_entry.grid(row=2, column=1, sticky="ew", padx=(4, 4), pady=(6, 0))
        ttk.Button(main, text="浏览...", command=self._browse_output).grid(row=2, column=2, pady=(6, 0))

        mode_frame = ttk.LabelFrame(main, text="导出模式", padding=8)
        mode_frame.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(12, 4))

        if initial_mode not in {"hybrid", "vector", "raster"}:
            initial_mode = "hybrid"
        self.mode_var = tk.StringVar(value=initial_mode)
        modes = [
            ("混合模式（矢量文字 + 原始图片，论文插图首选）", "hybrid"),
            ("矢量模式（PowerPoint 原生 PDF）", "vector"),
            ("栅格模式（高 DPI PNG 写入 PDF）", "raster"),
        ]
        for i, (text, value) in enumerate(modes):
            ttk.Radiobutton(
                mode_frame, text=text, variable=self.mode_var, value=value,
                command=self._on_mode_change,
            ).grid(row=i, column=0, sticky="w", pady=1)

        opt_frame = ttk.LabelFrame(main, text="选项", padding=8)
        opt_frame.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(8, 4))

        ttk.Label(opt_frame, text="DPI（栅格模式）：").grid(row=0, column=0, sticky="w")
        self.dpi_var = tk.StringVar(value="1200")
        dpi_spin = ttk.Spinbox(opt_frame, from_=72, to=2400, textvariable=self.dpi_var, width=8)
        dpi_spin.grid(row=0, column=1, sticky="w", padx=(4, 0))

        ttk.Label(opt_frame, text="图片最高 PPI（混合模式，0=原始）：").grid(row=1, column=0, sticky="w", pady=(4, 0))
        self.max_ppi_var = tk.StringVar(value="0")
        ppi_spin = ttk.Spinbox(opt_frame, from_=0, to=2400, textvariable=self.max_ppi_var, width=8)
        ppi_spin.grid(row=1, column=1, sticky="w", padx=(4, 0), pady=(4, 0))

        ttk.Label(opt_frame, text="裁剪边距（pt）：").grid(row=2, column=0, sticky="w", pady=(4, 0))
        self.crop_pad_var = tk.StringVar(value="2.0")
        pad_spin = ttk.Spinbox(opt_frame, from_=0, to=100, increment=0.5, textvariable=self.crop_pad_var, width=8)
        pad_spin.grid(row=2, column=1, sticky="w", padx=(4, 0), pady=(4, 0))

        ttk.Label(opt_frame, text="页码（留空=全部）：").grid(row=3, column=0, sticky="w", pady=(4, 0))
        self.slides_var = tk.StringVar(value="")
        slides_entry = ttk.Entry(opt_frame, textvariable=self.slides_var, width=12)
        slides_entry.grid(row=3, column=1, sticky="w", padx=(4, 0), pady=(4, 0))

        self.crop_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt_frame, text="自动裁剪白边", variable=self.crop_var).grid(
            row=4, column=0, columnspan=2, sticky="w", pady=(4, 0)
        )

        btn_frame = ttk.Frame(main)
        btn_frame.grid(row=5, column=0, columnspan=3, pady=(16, 0))

        self.export_btn = ttk.Button(btn_frame, text="导出 PDF", command=self._start_export)
        self.export_btn.grid(row=0, column=0, padx=(0, 8))

        ttk.Button(btn_frame, text="退出", command=root.destroy).grid(row=0, column=1)

        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(main, textvariable=self.status_var, style="Status.TLabel").grid(
            row=6, column=0, columnspan=3, sticky="w", pady=(12, 0)
        )

        self.progress = ttk.Progressbar(main, mode="indeterminate", length=400)
        self.progress.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(4, 0))

        self._on_mode_change()

        if initial_pptx:
            self._auto_output_path()

    def _browse_pptx(self):
        path = filedialog.askopenfilename(
            title="选择 PPTX 文件",
            filetypes=[("PowerPoint 文件", "*.pptx"), ("所有文件", "*.*")],
        )
        if path:
            self.pptx_var.set(path)
            self._auto_output_path()

    def _browse_output(self):
        path = filedialog.asksaveasfilename(
            title="保存 PDF",
            defaultextension=".pdf",
            filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
        )
        if path:
            self.output_var.set(path)

    def _auto_output_path(self):
        pptx = self.pptx_var.get().strip()
        if not pptx:
            return
        p = Path(pptx)
        if p.suffix.lower() == ".pptx":
            self.output_var.set(str(p.with_suffix(".pdf")))

    def _on_mode_change(self):
        mode = self.mode_var.get()
        state_dpi = "normal" if mode == "raster" else "disabled"
        state_ppi = "normal" if mode == "hybrid" else "disabled"

    def _start_export(self):
        pptx = self.pptx_var.get().strip()
        output = self.output_var.get().strip()

        if not pptx:
            messagebox.showerror("错误", "请选择 PPTX 文件。")
            return
        if not Path(pptx).exists():
            messagebox.showerror("错误", f"文件不存在：{pptx}")
            return
        if not output:
            messagebox.showerror("错误", "请指定输出 PDF 路径。")
            return

        try:
            dpi = int(self.dpi_var.get())
            if dpi < 72 or dpi > 2400:
                raise ValueError
        except ValueError:
            messagebox.showerror("错误", "DPI 必须在 72 到 2400 之间。")
            return

        try:
            max_ppi = int(self.max_ppi_var.get())
            if max_ppi < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("错误", "图片最高 PPI 必须是非负整数。")
            return

        try:
            crop_pad = float(self.crop_pad_var.get())
            if crop_pad < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("错误", "裁剪边距必须是非负数。")
            return

        self.export_btn.configure(state="disabled")
        self.progress.start(12)
        self.status_var.set("正在导出，请稍候...")
        self.root.update_idletasks()

        thread = threading.Thread(
            target=self._do_export,
            args=(pptx, output, dpi, max_ppi, crop_pad),
            daemon=True,
        )
        thread.start()

    def _do_export(self, pptx: str, output: str, dpi: int, max_ppi: int, crop_pad: float):
        mode = self.mode_var.get()
        crop = self.crop_var.get()
        slides_str = self.slides_var.get().strip()

        slides = None
        if slides_str:
            from export_pptx_highres import parse_slide_spec
            try:
                slides = parse_slide_spec(slides_str)
            except ValueError as exc:
                self.root.after(0, lambda: self._export_error(f"页码格式无效：{exc}"))
                return

        try:
            if mode == "hybrid":
                run_powerpoint_hybrid_export(
                    Path(pptx), Path(output), slides,
                    crop_white=crop, crop_padding_pt=crop_pad,
                    preserve_original_images=True, max_image_ppi=max_ppi,
                )
            elif mode == "vector":
                if crop:
                    run_powerpoint_hybrid_export(
                        Path(pptx), Path(output), slides,
                        crop_white=True, crop_padding_pt=crop_pad,
                        preserve_original_images=False, max_image_ppi=0,
                    )
                else:
                    run_powerpoint_vector_export(
                        Path(pptx), Path(output), slides,
                        crop_white=False, crop_padding_pt=crop_pad,
                    )
            elif mode == "raster":
                self.root.after(0, lambda: self._do_raster_export(pptx, output, dpi, slides, crop, crop_pad))
                return
        except ExportError as exc:
            self.root.after(0, lambda: self._export_error(str(exc)))
            return
        except Exception as exc:
            self.root.after(0, lambda: self._export_error(f"未预期错误：{exc}"))
            return

        self.root.after(0, lambda: self._export_done(output))

    def _do_raster_export(self, pptx: str, output: str, dpi: int, slides, crop: bool, crop_pad: float):
        try:
            from export_pptx_highres import run_powerpoint_export, write_lossless_pdf
            import tempfile

            with tempfile.TemporaryDirectory(prefix="pptx_highres_gui_") as tmp:
                from pathlib import Path
                png_dir = Path(tmp)
                deck = run_powerpoint_export(
                    Path(pptx), png_dir, dpi, slides,
                    crop_white=crop, crop_threshold=250, crop_padding_px=0,
                )
                write_lossless_pdf(
                    deck.slides, Path(output),
                    deck.slide_width_pt, deck.slide_height_pt,
                    title=Path(pptx).name,
                    crop_white=crop, crop_threshold=250, crop_padding_px=0,
                    image_compression="flate",
                )
        except ExportError as exc:
            self._export_error(str(exc))
            return
        except Exception as exc:
            self._export_error(f"未预期错误：{exc}")
            return
        self._export_done(output)

    def _export_done(self, output: str):
        self.progress.stop()
        self.export_btn.configure(state="normal")
        self.status_var.set(f"完成，已保存：{output}")
        messagebox.showinfo("导出完成", f"PDF 已成功导出：\n{output}")

    def _export_error(self, msg: str):
        self.progress.stop()
        self.export_btn.configure(state="normal")
        self.status_var.set("导出失败。")
        messagebox.showerror("导出错误", msg)


def main():
    initial = ""
    initial_mode = "hybrid"
    if len(sys.argv) > 1:
        for arg in sys.argv[1:]:
            if arg.startswith("--pptx="):
                initial = arg[len("--pptx="):]
            elif arg.startswith("--mode="):
                initial_mode = arg[len("--mode="):]
            elif not arg.startswith("-"):
                initial = arg

    if not initial:
        config_path = SCRIPT_DIR / "_last_pptx.json"
        if config_path.exists():
            try:
                data = json.loads(config_path.read_text(encoding="utf-8"))
                last = data.get("pptx", "")
                if last and Path(last).exists():
                    initial = last
            except Exception:
                pass

    root = tk.Tk()
    app = ExportApp(root, initial_pptx=initial, initial_mode=initial_mode)

    def on_closing():
        try:
            pptx = app.pptx_var.get().strip()
            if pptx:
                (SCRIPT_DIR / "_last_pptx.json").write_text(
                    json.dumps({"pptx": pptx}, ensure_ascii=False), encoding="utf-8"
                )
        except Exception:
            pass
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_closing)
    root.mainloop()


if __name__ == "__main__":
    main()
