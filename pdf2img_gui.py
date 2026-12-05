"""PDF 工具箱 GUI：转图片 / 转 Word / 插入签名盖章 / 原位改字。

界面只调 core，core 不 import tkinter（保证可 CLI 批处理、可单测）。
并发沿用已在旧版验证过的 threading + queue + after(100) 轮询，不改成 asyncio。
"""
from __future__ import annotations

import json
import os
import queue
import sys
import threading
import traceback

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from pdf2img_core import convert_pdf, parse_patterns
from pdf_convert_core import ConversionCancelled, ConvertOptions, ScannedPDFError, convert_pdf_to_docx
from pdf_edit_core import (
    ANCHOR_LABELS,
    Overlay,
    apply_overlays,
    apply_overlays_batch,
    apply_perforation_seal,
    get_page_size,
    mm_to_pt,
    render_page_image,
)
from pdf_probe import probe_pdf
from pdf_text_edit import apply_text_map, extract_fields, fields_to_dict

try:
    import windnd
except Exception:
    windnd = None  # 拖放不可用时，其余功能照常工作


def default_output_dir() -> str:
    """优先用真实桌面路径，兼容 OneDrive 重定向。"""
    candidates = [
        os.path.join(os.path.expanduser("~"), "OneDrive", "Desktop"),
        os.path.join(os.environ.get("OneDrive", ""), "Desktop"),
        os.path.join(os.path.expanduser("~"), "Desktop"),
    ]
    for path in candidates:
        if path and os.path.isdir(path):
            return path
    return candidates[-1]


# --------------------------------------------------------------------------
# 基础 Tab
# --------------------------------------------------------------------------
class BaseTab(ttk.Frame):
    tab_id = "base"
    title = "Tab"

    def __init__(self, master, app: "App"):
        super().__init__(master, padding=8)
        self.app = app
        self.q = app.q
        self.running = False
        self.cancel_event = threading.Event()
        self._build()
        self._register_drop()

    # --- 子类实现 ---
    def _build(self) -> None:  # pragma: no cover - GUI
        raise NotImplementedError

    def _drop_targets(self) -> list:
        return [self]

    def _on_drop(self, paths) -> None:
        raise NotImplementedError

    # --- 公共 ---
    def _register_drop(self) -> None:
        if windnd is None:
            return
        for widget in self._drop_targets():
            try:
                windnd.hook_dropfiles(widget, func=self._on_drop, force_unicode=True)
            except Exception:
                pass

    def post(self, kind: str, payload) -> None:
        self.q.put((self.tab_id, kind, payload))

    def handle(self, kind: str, payload) -> None:
        if kind == "log":
            self.log(payload)
        elif kind == "progress":
            self.progress["value"] = payload
        elif kind == "error":
            self.log("失败：\n" + str(payload))
            self.finish()
            messagebox.showerror("失败", str(payload).splitlines()[-1] if payload else "未知错误")
        elif kind == "done":
            self.log(str(payload))
            self.finish()

    def start_task(self, worker, args: tuple) -> None:
        if self.running:
            return
        self.running = True
        self.cancel_event.clear()
        self._set_busy(True)
        self.progress["value"] = 0
        threading.Thread(target=worker, args=args, daemon=True).start()

    def finish(self) -> None:
        self.running = False
        self._set_busy(False)

    def _set_busy(self, busy: bool) -> None:
        for btn in getattr(self, "_busy_buttons", []):
            try:
                btn.configure(state="disabled" if busy else "normal")
            except tk.TclError:
                pass

    def make_log(self, parent) -> tk.Text:
        box = ttk.LabelFrame(parent, text="运行日志")
        box.pack(fill="both", expand=True, pady=(6, 0))
        widget = tk.Text(box, height=8, wrap="word")
        widget.pack(fill="both", expand=True, padx=4, pady=4)
        widget.configure(state="disabled")
        return widget

    def log(self, text: str) -> None:
        widget = getattr(self, "log_widget", None)
        if widget is None:
            return
        widget.configure(state="normal")
        widget.insert("end", str(text) + "\n")
        widget.see("end")
        widget.configure(state="disabled")

    @staticmethod
    def _as_path(raw) -> str:
        return os.fsdecode(raw) if isinstance(raw, bytes) else str(raw)


# --------------------------------------------------------------------------
# Tab 1：转图片（保持旧行为）
# --------------------------------------------------------------------------
class ImageTab(BaseTab):
    tab_id = "image"
    title = "转图片"

    def _build(self) -> None:
        pad = {"padx": 8, "pady": 6}

        f1 = ttk.LabelFrame(self, text="1. 选择 PDF（可多选，也可直接拖进窗口）")
        f1.pack(fill="both", expand=False)
        self.listbox = tk.Listbox(f1, height=5)
        self.listbox.pack(side="left", fill="both", expand=True, **pad)
        btns = ttk.Frame(f1)
        btns.pack(side="right", fill="y", padx=(0, 8), pady=6)
        self._busy_buttons = [
            ttk.Button(btns, text="添加文件", command=self.add_files, width=12),
            ttk.Button(btns, text="移除选中", command=self.remove_selected, width=12),
            ttk.Button(btns, text="清空", command=self.clear_files, width=12),
        ]
        for btn in self._busy_buttons:
            btn.pack(pady=2)
        self.files: list[str] = []

        f2 = ttk.LabelFrame(self, text="2. 输出设置")
        f2.pack(fill="x", pady=(6, 0))
        f2.columnconfigure(1, weight=1)

        ttk.Label(f2, text="输出目录：").grid(row=0, column=0, sticky="w", **pad)
        self.out_var = tk.StringVar(value=default_output_dir())
        self.out_entry = ttk.Entry(f2, textvariable=self.out_var)
        self.out_entry.grid(row=0, column=1, sticky="ew", **pad)
        self.btn_out_browse = ttk.Button(f2, text="浏览", command=self.choose_out, width=10)
        self.btn_out_browse.grid(row=0, column=2, **pad)

        self.source_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            f2, text="输出到源 PDF 所在目录", variable=self.source_var, command=self._toggle_source
        ).grid(row=0, column=3, sticky="w", padx=(16, 8), pady=6)

        ttk.Label(f2, text="DPI：").grid(row=1, column=0, sticky="w", **pad)
        self.dpi_var = tk.StringVar(value="300")
        ttk.Spinbox(f2, from_=72, to=900, increment=10, textvariable=self.dpi_var, width=10).grid(
            row=1, column=1, sticky="w", **pad
        )

        ttk.Label(f2, text="格式：").grid(row=1, column=2, sticky="w", padx=(16, 4), pady=6)
        self.fmt_var = tk.StringVar(value="PNG")
        fmt_box = ttk.Combobox(f2, textvariable=self.fmt_var, values=["PNG", "JPG"], width=8, state="readonly")
        fmt_box.grid(row=1, column=3, sticky="w", **pad)
        fmt_box.bind("<<ComboboxSelected>>", lambda _: self._toggle_quality())

        ttk.Label(f2, text="JPG 质量：").grid(row=1, column=4, sticky="w", **pad)
        self.quality_var = tk.StringVar(value="95")
        self.quality_spin = ttk.Spinbox(f2, from_=50, to=100, textvariable=self.quality_var, width=8)
        self.quality_spin.grid(row=1, column=5, sticky="w", **pad)
        self._toggle_quality()

        ttk.Label(
            f2,
            text="DPI = 每英寸像素数：150 屏幕够用，300 打印/存档，600 更清晰但文件很大。A4 300 DPI ≈ 2480×3508 像素。",
            foreground="#888888",
        ).grid(row=2, column=0, columnspan=6, sticky="w", padx=10, pady=(0, 8))

        f3 = ttk.LabelFrame(self, text="3. 可选：去文字水印")
        f3.pack(fill="x", pady=(6, 0))
        self.wm_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(f3, text="启用去水印", variable=self.wm_var, command=self._toggle_watermark).grid(
            row=0, column=0, sticky="w", **pad
        )
        self.wm_text = tk.StringVar()
        self.wm_entry = ttk.Entry(f3, textvariable=self.wm_text, state="disabled")
        self.wm_entry.grid(row=0, column=1, sticky="ew", **pad)
        f3.columnconfigure(1, weight=1)
        ttk.Label(
            f3,
            text="多个关键词用 | 分隔，支持正则；只删命中的文字，不动图片/矢量公章。图片水印无法可靠去除。",
            foreground="#888888",
        ).grid(row=1, column=0, columnspan=2, sticky="w", padx=10, pady=(0, 8))

        f4 = ttk.Frame(self)
        f4.pack(fill="x", pady=8)
        self.btn_start = ttk.Button(f4, text="开始转换", command=self.start, width=16)
        self.btn_start.pack(side="left", padx=(0, 8))
        self.btn_cancel = ttk.Button(f4, text="取消", command=self.cancel, width=8, state="disabled")
        self.btn_cancel.pack(side="left", padx=(0, 8))
        ttk.Button(f4, text="打开输出目录", command=self.open_out, width=14).pack(side="left")
        self.progress = ttk.Progressbar(f4, mode="determinate", length=240)
        self.progress.pack(side="right")

        self.log_widget = self.make_log(self)

    # --- 交互 ---
    def _drop_targets(self):
        return [self, self.listbox, self.log_widget]

    def _on_drop(self, paths) -> None:
        added = skipped = 0
        for raw in paths:
            path = os.path.abspath(self._as_path(raw).strip('"'))
            if not os.path.isfile(path) or not path.lower().endswith(".pdf"):
                skipped += 1
                continue
            if path in self.files:
                continue
            self.files.append(path)
            self.listbox.insert("end", path)
            added += 1
        if added:
            self.log(f"拖入 {added} 个 PDF" + (f"，忽略 {skipped} 个非 PDF 文件" if skipped else ""))
        elif skipped:
            self.log("拖入的文件中没有 PDF，已忽略。")

    def _toggle_quality(self) -> None:
        self.quality_spin.configure(state="normal" if self.fmt_var.get() == "JPG" else "disabled")

    def _toggle_watermark(self) -> None:
        self.wm_entry.configure(state="normal" if self.wm_var.get() else "disabled")

    def _toggle_source(self) -> None:
        state = "disabled" if self.source_var.get() else "normal"
        self.out_entry.configure(state=state)
        self.btn_out_browse.configure(state=state)

    def add_files(self) -> None:
        for path in filedialog.askopenfilenames(
            title="选择 PDF", filetypes=[("PDF 文件", "*.pdf;*.PDF"), ("所有文件", "*.*")]
        ):
            if path not in self.files:
                self.files.append(path)
                self.listbox.insert("end", path)

    def remove_selected(self) -> None:
        for idx in reversed(self.listbox.curselection()):
            self.listbox.delete(idx)
            del self.files[idx]

    def clear_files(self) -> None:
        self.listbox.delete(0, "end")
        self.files.clear()

    def choose_out(self) -> None:
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.out_var.set(path)

    def open_out(self) -> None:
        if self.source_var.get() and self.files:
            path = os.path.dirname(self.files[0])
        else:
            path = self.out_var.get().strip()
        if os.path.isdir(path):
            os.startfile(path)
        else:
            messagebox.showinfo("提示", "输出目录还不存在。")

    # --- 任务 ---
    def start(self) -> None:
        if self.running:
            return
        if not self.files:
            messagebox.showwarning("提示", "请先添加 PDF 文件。")
            return
        out_dir = self.out_var.get().strip()
        use_source = self.source_var.get()
        if not use_source and not out_dir:
            messagebox.showwarning("提示", "请填写输出目录，或勾选输出到源 PDF 所在目录。")
            return
        try:
            dpi = int(self.dpi_var.get())
            quality = int(self.quality_var.get())
        except ValueError:
            messagebox.showwarning("提示", "DPI 和质量必须是整数。")
            return

        patterns = parse_patterns(self.wm_text.get()) if self.wm_var.get() else []
        if self.wm_var.get() and not patterns:
            messagebox.showwarning("提示", "已勾选去水印，但关键词为空。")
            return

        self.log_widget.configure(state="normal")
        self.log_widget.delete("1.0", "end")
        self.log_widget.configure(state="disabled")
        self.log(f"开始转换：{len(self.files)} 个 PDF，DPI={dpi}，格式={self.fmt_var.get()}")

        self.btn_cancel.configure(state="normal")
        self.start_task(
            self._worker,
            (list(self.files), out_dir, use_source, dpi, self.fmt_var.get(), quality, patterns),
        )

    def cancel(self) -> None:
        self.cancel_event.set()
        self.log("已请求取消，正在结束当前页…")

    def _worker(self, files, out_dir, use_source, dpi, fmt, quality, patterns) -> None:
        try:
            total_pages = 0
            for file_idx, path in enumerate(files):
                if self.cancel_event.is_set():
                    raise ConversionCancelled("已取消")
                file_out_dir = os.path.dirname(path) if use_source else out_dir

                def cb(page_no, page_total, name, removed, file_idx=file_idx):
                    self.post("progress", (file_idx + page_no / max(page_total, 1)) / len(files) * 100)
                    extra = f" | 去水印 {removed} 处" if removed else ""
                    self.post("log", f"[{file_idx + 1}/{len(files)}] {name} ({page_no}/{page_total}){extra}")

                outputs = convert_pdf(
                    path,
                    file_out_dir,
                    dpi,
                    fmt,
                    quality,
                    patterns,
                    cb,
                    cancel_flag=self.cancel_event.is_set,
                )
                total_pages += len(outputs)
            self.post("done", f"转换完成，共输出 {total_pages} 张图片。")
        except ConversionCancelled:
            self.post("done", "已取消（已输出的图片保留）。")
        except Exception:
            self.post("error", traceback.format_exc())

    def _set_busy(self, busy: bool) -> None:
        super()._set_busy(busy)
        self.btn_start.configure(state="disabled" if busy else "normal")
        self.btn_cancel.configure(state="normal" if busy else "disabled")


# --------------------------------------------------------------------------
# Tab 2：转 Word
# --------------------------------------------------------------------------
class WordTab(BaseTab):
    tab_id = "word"
    title = "转 Word"

    def _build(self) -> None:
        pad = {"padx": 8, "pady": 6}

        f1 = ttk.LabelFrame(self, text="1. 选择 PDF（可多选 / 拖入）")
        f1.pack(fill="both", expand=False)
        self.listbox = tk.Listbox(f1, height=5)
        self.listbox.pack(side="left", fill="both", expand=True, **pad)
        btns = ttk.Frame(f1)
        btns.pack(side="right", fill="y", padx=(0, 8), pady=6)
        ttk.Button(btns, text="添加文件", command=self.add_files, width=12).pack(pady=2)
        ttk.Button(btns, text="清空", command=self.clear_files, width=12).pack(pady=2)
        self.files: list[str] = []

        f2 = ttk.LabelFrame(self, text="2. 输出设置")
        f2.pack(fill="x", pady=(6, 0))
        f2.columnconfigure(1, weight=1)
        ttk.Label(f2, text="输出目录：").grid(row=0, column=0, sticky="w", **pad)
        self.out_var = tk.StringVar(value=default_output_dir())
        self.out_entry = ttk.Entry(f2, textvariable=self.out_var)
        self.out_entry.grid(row=0, column=1, sticky="ew", **pad)
        self.btn_browse = ttk.Button(f2, text="浏览", command=self.choose_out, width=10)
        self.btn_browse.grid(row=0, column=2, **pad)
        self.source_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            f2, text="输出到源 PDF 所在目录", variable=self.source_var, command=self._toggle_source
        ).grid(row=0, column=3, sticky="w", padx=(16, 8), pady=6)

        ttk.Label(f2, text="印章/矢量清晰度：").grid(row=1, column=0, sticky="w", **pad)
        self.dpi_var = tk.StringVar(value="300")
        ttk.Spinbox(f2, from_=150, to=600, increment=50, textvariable=self.dpi_var, width=8).grid(
            row=1, column=1, sticky="w", **pad
        )
        self.tables_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(f2, text="有边框表格转为真表格", variable=self.tables_var).grid(
            row=1, column=2, columnspan=2, sticky="w", padx=(16, 8), pady=6
        )
        self.scanned_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(f2, text="扫描件也按整页图片输出（建议先 OCR）", variable=self.scanned_var).grid(
            row=2, column=0, columnspan=3, sticky="w", padx=10, pady=(0, 4)
        )
        ttk.Label(
            f2,
            text="转换结果是「版式锁定」的：位置与原件一致，但改字不会自动换行重排。这是为了不跑版付出的代价。",
            foreground="#888888",
        ).grid(row=3, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 8))

        f4 = ttk.Frame(self)
        f4.pack(fill="x", pady=8)
        self.btn_start = ttk.Button(f4, text="开始转换", command=self.start, width=16)
        self.btn_start.pack(side="left", padx=(0, 8))
        self.btn_cancel = ttk.Button(f4, text="取消", command=self.cancel, width=8, state="disabled")
        self.btn_cancel.pack(side="left", padx=(0, 8))
        ttk.Button(f4, text="打开输出目录", command=self.open_out, width=14).pack(side="left")
        self.progress = ttk.Progressbar(f4, mode="determinate", length=240)
        self.progress.pack(side="right")

        self.log_widget = self.make_log(self)
        self._busy_buttons = [self.btn_start]

    def _drop_targets(self):
        return [self, self.listbox, self.log_widget]

    def _on_drop(self, paths) -> None:
        for raw in paths:
            path = os.path.abspath(self._as_path(raw).strip('"'))
            if os.path.isfile(path) and path.lower().endswith(".pdf") and path not in self.files:
                self.files.append(path)
                self.listbox.insert("end", path)

    def _toggle_source(self) -> None:
        state = "disabled" if self.source_var.get() else "normal"
        self.out_entry.configure(state=state)
        self.btn_browse.configure(state=state)

    def add_files(self) -> None:
        for path in filedialog.askopenfilenames(
            title="选择 PDF", filetypes=[("PDF 文件", "*.pdf;*.PDF"), ("所有文件", "*.*")]
        ):
            if path not in self.files:
                self.files.append(path)
                self.listbox.insert("end", path)

    def clear_files(self) -> None:
        self.listbox.delete(0, "end")
        self.files.clear()

    def choose_out(self) -> None:
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.out_var.set(path)

    def open_out(self) -> None:
        path = os.path.dirname(self.files[0]) if self.source_var.get() and self.files else self.out_var.get().strip()
        if os.path.isdir(path):
            os.startfile(path)
        else:
            messagebox.showinfo("提示", "输出目录还不存在。")

    def start(self) -> None:
        if self.running or not self.files:
            if not self.files:
                messagebox.showwarning("提示", "请先添加 PDF 文件。")
            return
        try:
            dpi = int(self.dpi_var.get())
        except ValueError:
            messagebox.showwarning("提示", "清晰度必须是整数。")
            return

        self.log_widget.configure(state="normal")
        self.log_widget.delete("1.0", "end")
        self.log_widget.configure(state="disabled")
        self.btn_cancel.configure(state="normal")
        self.log(f"开始转换：{len(self.files)} 个 PDF")

        self.start_task(
            self._worker,
            (
                list(self.files),
                self.out_var.get().strip(),
                self.source_var.get(),
                dpi,
                self.tables_var.get(),
                self.scanned_var.get(),
            ),
        )

    def cancel(self) -> None:
        self.cancel_event.set()
        self.log("已请求取消…")

    def _worker(self, files, out_dir, use_source, dpi, tables, allow_scanned) -> None:
        try:
            ok = failed = 0
            for idx, path in enumerate(files):
                if self.cancel_event.is_set():
                    raise ConversionCancelled("已取消")
                target_dir = os.path.dirname(path) if use_source else out_dir
                if not target_dir:
                    self.post("log", "未设置输出目录，已跳过。")
                    failed += 1
                    continue
                os.makedirs(target_dir, exist_ok=True)
                out_path = os.path.join(target_dir, os.path.splitext(os.path.basename(path))[0] + ".docx")
                probe = probe_pdf(path)
                self.post("log", f"[{idx + 1}/{len(files)}] {os.path.basename(path)} —— {probe.describe()}")

                opts = ConvertOptions(
                    raster_dpi=dpi,
                    tables_as_real=tables,
                    allow_scanned=allow_scanned,
                )
                try:
                    report = convert_pdf_to_docx(
                        path,
                        out_path,
                        opts,
                        progress=lambda i, n, msg, idx=idx: self.post(
                            "progress", (idx + i / max(n, 1)) / len(files) * 100
                        ),
                        cancel_flag=self.cancel_event.is_set,
                    )
                except ScannedPDFError as exc:
                    self.post("log", f"  跳过：{exc}")
                    failed += 1
                    continue
                ok += 1
                note = ""
                if report["font_substitutions"]:
                    note += f"，字体替换 {len(report['font_substitutions'])} 种"
                if report["rasterized_regions"]:
                    note += f"，光栅块 {report['rasterized_regions']} 处"
                if report["tables"]:
                    note += f"，表格 {report['tables']} 个"
                self.post(
                    "log",
                    f"  完成：文本框 {report['frame_count']} 个{note}，用时 {report['elapsed_ms'] / 1000:.1f}s",
                )
                for warn in report["notes"][:4]:
                    self.post("log", f"  提示：{warn}")
            self.post("done", f"转换结束：成功 {ok} 份，跳过/失败 {failed} 份。")
        except ConversionCancelled:
            self.post("done", "已取消。")
        except Exception:
            self.post("error", traceback.format_exc())

    def _set_busy(self, busy: bool) -> None:
        super()._set_busy(busy)
        self.btn_start.configure(state="disabled" if busy else "normal")
        self.btn_cancel.configure(state="normal" if busy else "disabled")


# --------------------------------------------------------------------------
# Tab 3：插入签名 / 盖章（画布编辑）
# --------------------------------------------------------------------------
class SealTab(BaseTab):
    tab_id = "seal"
    title = "插入签名/盖章"

    def _build(self) -> None:
        self.pdf_path: str | None = None
        self.page_no = 0
        self.overlays: list[dict] = []
        self.selected: int | None = None
        self.image_path: str | None = None
        self._img_cache: dict[str, object] = {}
        self._photo = None
        self._page_img = None
        self._geom = None           # (origin_x, origin_y, px_per_pt_display)
        self._drag = None
        self._page_cache: dict[int, object] = {}

        top = ttk.Frame(self)
        top.pack(fill="x")
        ttk.Button(top, text="选择 PDF", command=self.choose_pdf, width=12).pack(side="left")
        self.pdf_label = ttk.Label(top, text="未选择 PDF", foreground="#666666")
        self.pdf_label.pack(side="left", padx=8)
        ttk.Button(top, text="选择图片", command=self.choose_image, width=12).pack(side="left", padx=(12, 0))
        self.img_label = ttk.Label(top, text="未选择图片", foreground="#666666")
        self.img_label.pack(side="left", padx=8)
        ttk.Label(top, text="（左键点击画布落图，拖动移动，滚轮缩放，右键删除）", foreground="#888888").pack(
            side="left", padx=8
        )

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, pady=(8, 0))
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        left = ttk.LabelFrame(body, text="页面")
        left.grid(row=0, column=0, sticky="ns", padx=(0, 8))
        self.page_list = tk.Listbox(left, width=14, exportselection=False)
        self.page_list.pack(fill="both", expand=True, padx=4, pady=4)
        self.page_list.bind("<<ListboxSelect>>", self._on_page_select)

        center = ttk.Frame(body)
        center.grid(row=0, column=1, sticky="nsew")
        self.canvas = tk.Canvas(center, bg="#9a9a9a", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Configure>", lambda _e: self._redraw())
        self.canvas.bind("<Button-1>", self._on_press)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self.canvas.bind("<Button-3>", self._on_right_click)

        right = ttk.LabelFrame(body, text="属性")
        right.grid(row=0, column=2, sticky="ns", padx=(8, 0))

        self.width_var = tk.StringVar(value="40")
        self.height_var = tk.StringVar(value="40")
        self.rot_var = tk.StringVar(value="0")
        self.opacity_var = tk.StringVar(value="100")
        self.anchor_var = tk.StringVar(value="右下")
        self.margin_var = tk.StringVar(value="20")
        self.dewhite_var = tk.BooleanVar(value=True)

        grid = ttk.Frame(right)
        grid.pack(fill="x", padx=8, pady=6)
        rows = [
            ("宽 (mm)：", self.width_var),
            ("高 (mm)：", self.height_var),
            ("角度：", self.rot_var),
            ("不透明度 %：", self.opacity_var),
        ]
        for idx, (label, var) in enumerate(rows):
            ttk.Label(grid, text=label).grid(row=idx, column=0, sticky="w", pady=3)
            ttk.Entry(grid, textvariable=var, width=10).grid(row=idx, column=1, sticky="w", pady=3)

        ttk.Label(grid, text="锚点：").grid(row=4, column=0, sticky="w", pady=3)
        anchor_box = ttk.Combobox(
            grid,
            textvariable=self.anchor_var,
            values=[ANCHOR_LABELS[k] for k in ("top-left", "top-center", "top-right", "middle-left", "center", "middle-right", "bottom-left", "bottom-center", "bottom-right")],
            width=8,
            state="readonly",
        )
        anchor_box.grid(row=4, column=1, sticky="w", pady=3)

        ttk.Label(grid, text="边距 (mm)：").grid(row=5, column=0, sticky="w", pady=3)
        ttk.Entry(grid, textvariable=self.margin_var, width=10).grid(row=5, column=1, sticky="w", pady=3)

        ttk.Checkbutton(grid, text="白底自动去背", variable=self.dewhite_var).grid(
            row=6, column=0, columnspan=2, sticky="w", pady=3
        )

        ttk.Button(right, text="应用属性到选中图", command=self.apply_props).pack(fill="x", padx=8, pady=(4, 2))
        ttk.Button(right, text="按锚点+边距摆放", command=self.apply_anchor).pack(fill="x", padx=8, pady=2)
        ttk.Button(right, text="复制到所有页", command=self.copy_to_all).pack(fill="x", padx=8, pady=2)
        ttk.Button(right, text="删除选中图", command=self.delete_selected).pack(fill="x", padx=8, pady=2)

        perf = ttk.LabelFrame(right, text="骑缝章")
        perf.pack(fill="x", padx=8, pady=(10, 6))
        self.perf_pages_var = tk.StringVar(value="3")
        ttk.Label(perf, text="跨页数：").grid(row=0, column=0, sticky="w", padx=4, pady=3)
        ttk.Spinbox(perf, from_=2, to=20, textvariable=self.perf_pages_var, width=6).grid(
            row=0, column=1, sticky="w", pady=3
        )
        ttk.Button(perf, text="生成骑缝章", command=self.make_perforation).grid(
            row=1, column=0, columnspan=2, sticky="ew", padx=4, pady=(2, 6)
        )

        bottom = ttk.Frame(self)
        bottom.pack(fill="x", pady=8)
        self.btn_save = ttk.Button(bottom, text="保存为副本", command=self.save_copy, width=16)
        self.btn_save.pack(side="left", padx=(0, 8))
        ttk.Button(bottom, text="批量套用到多份 PDF", command=self.batch_apply, width=20).pack(side="left")
        self.progress = ttk.Progressbar(bottom, mode="determinate", length=220)
        self.progress.pack(side="right")
        self._busy_buttons = [self.btn_save]

        self.log_widget = self.make_log(self)

    def _drop_targets(self):
        return [self, self.canvas, self.log_widget]

    def _on_drop(self, paths) -> None:
        pdfs = [p for p in (os.path.abspath(self._as_path(x).strip('"')) for x in paths) if p.lower().endswith(".pdf")]
        if pdfs:
            self._load_pdf(pdfs[0])
        images = [
            p
            for p in (os.path.abspath(self._as_path(x).strip('"')) for x in paths)
            if p.lower().endswith((".png", ".jpg", ".jpeg", ".bmp"))
        ]
        if images:
            self._load_image(images[0])

    # --- 载入 ---
    def choose_pdf(self) -> None:
        path = filedialog.askopenfilename(title="选择 PDF", filetypes=[("PDF 文件", "*.pdf")])
        if path:
            self._load_pdf(path)

    def _load_pdf(self, path: str) -> None:
        try:
            probe = probe_pdf(path)
        except Exception as exc:
            messagebox.showerror("打不开", str(exc))
            return
        self.pdf_path = path
        self.page_no = 0
        self.overlays.clear()
        self.selected = None
        self._page_cache.clear()
        self.pdf_label.configure(text=f"{os.path.basename(path)}（{probe.pages} 页）")
        self.page_list.delete(0, "end")
        for i in range(probe.pages):
            self.page_list.insert("end", f"第 {i + 1} 页")
        if probe.pages:
            self.page_list.selection_set(0)
        self.log(f"已载入 {os.path.basename(path)}：{probe.describe()}")
        self._redraw()

    def choose_image(self) -> None:
        path = filedialog.askopenfilename(
            title="选择签名/印章图片",
            filetypes=[("图片", "*.png;*.jpg;*.jpeg;*.bmp"), ("所有文件", "*.*")],
        )
        if path:
            self._load_image(path)

    def _load_image(self, path: str) -> None:
        self.image_path = path
        self.img_label.configure(text=os.path.basename(path))
        self.log(f"已选图片：{os.path.basename(path)}（在画布上点击即可放置）")

    # --- 画布 ---
    def _on_page_select(self, _event=None) -> None:
        selection = self.page_list.curselection()
        if selection:
            self.page_no = int(selection[0])
            self.selected = None
            self._redraw()

    def _load_pil(self, path: str):
        from PIL import Image

        if path not in self._img_cache:
            self._img_cache[path] = Image.open(path).convert("RGBA")
        return self._img_cache[path]

    @staticmethod
    def _safe_composite(dst, im, x: int, y: int) -> None:
        """把图贴到底图上；超出边界时先裁剪，避免 alpha_composite 抛错。"""
        if x >= dst.width or y >= dst.height or x + im.width <= 0 or y + im.height <= 0:
            return
        clip_x0, clip_y0 = max(0, -x), max(0, -y)
        clip_x1 = min(im.width, dst.width - x)
        clip_y1 = min(im.height, dst.height - y)
        if clip_x1 <= clip_x0 or clip_y1 <= clip_y0:
            return
        piece = im.crop((clip_x0, clip_y0, clip_x1, clip_y1))
        dst.alpha_composite(piece, (max(0, x), max(0, y)))

    def _page_overlays(self) -> list[dict]:
        return [ov for ov in self.overlays if ov["page"] == self.page_no]

    def _redraw(self) -> None:
        from PIL import Image, ImageTk

        self.canvas.delete("all")
        if not self.pdf_path:
            self.canvas.create_text(
                max(self.canvas.winfo_width() // 2, 200),
                max(self.canvas.winfo_height() // 2, 100),
                text="先选择 PDF，再选一张签名/印章图",
                fill="#f0f0f0",
                font=("Microsoft YaHei", 11),
            )
            return

        if self.page_no not in self._page_cache:
            self._page_cache[self.page_no] = render_page_image(self.pdf_path, self.page_no, max_px=1100)
        base = self._page_cache[self.page_no].convert("RGBA")

        page_w, page_h = get_page_size(self.pdf_path, self.page_no)

        px_per_pt = base.width / max(page_w, 1.0)
        composite = base.copy()
        for ov in self._page_overlays():
            try:
                img = self._load_pil(ov["path"])
            except Exception:
                continue
            tw = max(1, int(ov["w"] * px_per_pt))
            th = max(1, int(ov["h"] * px_per_pt))
            try:
                im = img.resize((tw, th), Image.LANCZOS)
            except Exception:
                continue
            if ov["rotation"]:
                im = im.rotate(-ov["rotation"], expand=True, resample=Image.BICUBIC)
            if ov["opacity"] < 1.0:
                alpha = im.getchannel("A").point(lambda v: int(v * ov["opacity"]))
                im.putalpha(alpha)
            x = int((ov["x"] - ov["w"] / 2) * px_per_pt)
            y = int((ov["y"] - ov["h"] / 2) * px_per_pt)
            self._safe_composite(composite, im, x, y)

        cw = max(self.canvas.winfo_width(), 200)
        ch = max(self.canvas.winfo_height(), 200)
        scale = min((cw - 12) / composite.width, (ch - 12) / composite.height)
        disp_w = max(1, int(composite.width * scale))
        disp_h = max(1, int(composite.height * scale))
        self._photo = ImageTk.PhotoImage(composite.convert("RGB").resize((disp_w, disp_h), Image.LANCZOS))
        ox = (cw - disp_w) // 2
        oy = (ch - disp_h) // 2
        self.canvas.create_image(ox, oy, anchor="nw", image=self._photo)
        self._geom = (ox, oy, px_per_pt * scale, page_w, page_h)

        # 选中框
        if self.selected is not None and 0 <= self.selected < len(self.overlays):
            ov = self.overlays[self.selected]
            if ov["page"] == self.page_no:
                ppp = px_per_pt * scale
                x0 = ox + (ov["x"] - ov["w"] / 2) * ppp
                y0 = oy + (ov["y"] - ov["h"] / 2) * ppp
                x1 = ox + (ov["x"] + ov["w"] / 2) * ppp
                y1 = oy + (ov["y"] + ov["h"] / 2) * ppp
                self.canvas.create_rectangle(x0, y0, x1, y1, outline="#ff3b30", width=2, dash=(4, 3))

    def _hit_test(self, cx: float, cy: float):
        if not self._geom:
            return None
        ox, oy, ppp, _pw, _ph = self._geom
        for idx in range(len(self.overlays) - 1, -1, -1):
            ov = self.overlays[idx]
            if ov["page"] != self.page_no:
                continue
            x0 = ox + (ov["x"] - ov["w"] / 2) * ppp
            y0 = oy + (ov["y"] - ov["h"] / 2) * ppp
            x1 = ox + (ov["x"] + ov["w"] / 2) * ppp
            y1 = oy + (ov["y"] + ov["h"] / 2) * ppp
            if x0 <= cx <= x1 and y0 <= cy <= y1:
                return idx
        return None

    def _on_press(self, event) -> None:
        if not self.pdf_path:
            return
        hit = self._hit_test(event.x, event.y)
        if hit is not None:
            self.selected = hit
            ov = self.overlays[hit]
            ox, oy, ppp, _pw, _ph = self._geom
            self._drag = (hit, (event.x - ox) / ppp - ov["x"], (event.y - oy) / ppp - ov["y"])
            self._sync_props(ov)
            self._redraw()
            return
        if not self.image_path:
            self.log("先点「选择图片」，再在页面上点击落图。")
            return
        ox, oy, ppp, pw, ph = self._geom
        x = min(max((event.x - ox) / ppp, 0), pw)
        y = min(max((event.y - oy) / ppp, 0), ph)
        width = mm_to_pt(float(self.width_var.get() or 40))
        height = mm_to_pt(float(self.height_var.get() or 40))
        self.overlays.append(
            {
                "path": self.image_path,
                "page": self.page_no,
                "x": x,
                "y": y,
                "w": width,
                "h": height,
                "rotation": float(self.rot_var.get() or 0),
                "opacity": float(self.opacity_var.get() or 100) / 100.0,
                "remove_white": bool(self.dewhite_var.get()),
            }
        )
        self.selected = len(self.overlays) - 1
        # 落图后立刻可拖，不用再点一次
        self._drag = (self.selected, 0.0, 0.0)
        self._redraw()

    def _on_drag(self, event) -> None:
        if not self._drag or not self._geom:
            return
        idx, dx, dy = self._drag
        ox, oy, ppp, pw, ph = self._geom
        ov = self.overlays[idx]
        ov["x"] = min(max((event.x - ox) / ppp - dx, 0), pw)
        ov["y"] = min(max((event.y - oy) / ppp - dy, 0), ph)
        self._redraw()

    def _on_release(self, _event) -> None:
        self._drag = None

    def _on_wheel(self, event) -> None:
        if self.selected is None or not self.overlays:
            return
        ov = self.overlays[self.selected]
        factor = 1.06 if event.delta > 0 else 0.94
        ov["w"] = max(6.0, ov["w"] * factor)
        ov["h"] = max(6.0, ov["h"] * factor)
        self.width_var.set(f"{ov['w'] / 72 * 25.4:.1f}")
        self.height_var.set(f"{ov['h'] / 72 * 25.4:.1f}")
        self._redraw()

    def _on_right_click(self, event) -> None:
        hit = self._hit_test(event.x, event.y)
        if hit is not None:
            self.overlays.pop(hit)
            self.selected = None
            self._redraw()

    def _sync_props(self, ov: dict) -> None:
        self.width_var.set(f"{ov['w'] / 72 * 25.4:.1f}")
        self.height_var.set(f"{ov['h'] / 72 * 25.4:.1f}")
        self.rot_var.set(f"{ov['rotation']:.0f}")
        self.opacity_var.set(f"{ov['opacity'] * 100:.0f}")
        self.dewhite_var.set(ov["remove_white"])

    # --- 属性 ---
    def _selected_overlay(self) -> dict | None:
        if self.selected is None or not (0 <= self.selected < len(self.overlays)):
            return None
        return self.overlays[self.selected]

    def apply_props(self) -> None:
        ov = self._selected_overlay()
        if not ov:
            messagebox.showinfo("提示", "先在页面上选中一张图。")
            return
        try:
            ov["w"] = mm_to_pt(float(self.width_var.get()))
            ov["h"] = mm_to_pt(float(self.height_var.get()))
            ov["rotation"] = float(self.rot_var.get())
            ov["opacity"] = max(0.0, min(1.0, float(self.opacity_var.get()) / 100.0))
        except ValueError:
            messagebox.showwarning("提示", "宽/高/角度/不透明度请填数字。")
            return
        ov["remove_white"] = bool(self.dewhite_var.get())
        self._img_cache.pop(ov["path"], None)  # 去背参数变了要重读
        self._redraw()

    def apply_anchor(self) -> None:
        ov = self._selected_overlay()
        if not ov or not self._geom:
            messagebox.showinfo("提示", "先选中一张图。")
            return
        _ox, _oy, _ppp, pw, ph = self._geom
        label = self.anchor_var.get()
        key = next((k for k, v in ANCHOR_LABELS.items() if v == label), "bottom-right")
        margin = mm_to_pt(float(self.margin_var.get() or 0))
        w, h = ov["w"], ov["h"]
        x0 = margin if "left" in key else (pw - margin - w if "right" in key else (pw - w) / 2)
        y0 = margin if "top" in key else (ph - margin - h if "bottom" in key else (ph - h) / 2)
        ov["x"], ov["y"] = x0 + w / 2, y0 + h / 2
        self._redraw()

    def copy_to_all(self) -> None:
        ov = self._selected_overlay()
        if not ov or not self.pdf_path:
            messagebox.showinfo("提示", "先选中一张图。")
            return
        total = self.page_list.size()
        for page in range(total):
            if page == ov["page"]:
                continue
            clone = dict(ov)
            clone["page"] = page
            self.overlays.append(clone)
        self.log(f"已复制到其余 {total - 1} 页。")

    def delete_selected(self) -> None:
        if self.selected is not None and 0 <= self.selected < len(self.overlays):
            self.overlays.pop(self.selected)
            self.selected = None
            self._redraw()

    # --- 输出 ---
    def _build_overlays(self) -> list[Overlay]:
        items = []
        for ov in self.overlays:
            items.append(
                Overlay(
                    path=ov["path"],
                    page=ov["page"],
                    anchor="point",
                    x=ov["x"],
                    y=ov["y"],
                    width=ov["w"],
                    height=ov["h"],
                    rotation=ov["rotation"],
                    opacity=ov["opacity"],
                    remove_white=ov["remove_white"],
                    keep_aspect=False,
                )
            )
        return items

    def save_copy(self) -> None:
        if not self.pdf_path:
            messagebox.showwarning("提示", "请先选择 PDF。")
            return
        if not self.overlays:
            messagebox.showwarning("提示", "还没有放置任何图片。")
            return
        default = os.path.splitext(os.path.basename(self.pdf_path))[0] + "_盖章.pdf"
        dst = filedialog.asksaveasfilename(
            title="另存为副本", defaultextension=".pdf", initialfile=default, filetypes=[("PDF", "*.pdf")]
        )
        if not dst:
            return
        self.start_task(self._save_worker, (self.pdf_path, dst, self._build_overlays()))

    def _save_worker(self, src: str, dst: str, overlays: list[Overlay]) -> None:
        try:
            report = apply_overlays(src, overlays, dst)
            self.post(
                "done",
                f"已保存：{report.output}\n插入 {report.inserted} 处，校验{'通过' if report.verified else '未通过'}，"
                f"原文件未改动（备份：{os.path.basename(report.backup)}）",
            )
        except Exception:
            self.post("error", traceback.format_exc())

    def batch_apply(self) -> None:
        if not self.overlays:
            messagebox.showwarning("提示", "先放置至少一张图，再批量套用。")
            return
        files = filedialog.askopenfilenames(title="选择要套用的 PDF（可多选）", filetypes=[("PDF 文件", "*.pdf")])
        if not files:
            return
        out_dir = filedialog.askdirectory(title="选择输出目录（留空则与各源文件同目录）")
        overlays = self._build_overlays()
        self.start_task(
            self._batch_worker,
            (list(files), overlays, out_dir or None, self.pdf_path),
        )

    def _batch_worker(self, files, overlays, out_dir, first_src) -> None:
        try:
            # 套用到其它文件时，把第一份的坐标直接搬过去（页面尺寸不同会按左上角相对位置偏移）
            reports = apply_overlays_batch(
                files,
                overlays,
                out_dir,
                progress=lambda i, n, msg: self.post("progress", i / max(n, 1) * 100),
            )
            ok = sum(1 for r in reports if r.verified)
            for report in reports:
                if report.verified:
                    self.post("log", f"OK {os.path.basename(report.output)}")
                else:
                    self.post("log", f"跳过 {os.path.basename(report.source)}：{'；'.join(report.notes) or '未通过校验'}")
            self.post("done", f"批量完成：{ok}/{len(reports)} 份通过校验。")
        except Exception:
            self.post("error", traceback.format_exc())

    def make_perforation(self) -> None:
        if not self.pdf_path or not self.image_path:
            messagebox.showwarning("提示", "骑缝章需要先选 PDF 和印章图。")
            return
        try:
            parts = int(self.perf_pages_var.get())
        except ValueError:
            messagebox.showwarning("提示", "跨页数必须是整数。")
            return
        total = self.page_list.size()
        if parts < 2 or parts > total:
            messagebox.showwarning("提示", f"跨页数需在 2～{total} 之间。")
            return
        dst = filedialog.asksaveasfilename(
            title="骑缝章另存为",
            defaultextension=".pdf",
            initialfile=os.path.splitext(os.path.basename(self.pdf_path))[0] + "_骑缝章.pdf",
            filetypes=[("PDF", "*.pdf")],
        )
        if not dst:
            return
        height = mm_to_pt(float(self.height_var.get() or 40))
        self.start_task(
            self._perf_worker,
            (self.pdf_path, dst, self.image_path, list(range(parts)), height, bool(self.dewhite_var.get())),
        )

    def _perf_worker(self, src, dst, image, pages, height, dewhite) -> None:
        try:
            report = apply_perforation_seal(
                src,
                dst,
                image,
                pages=pages,
                height_pt=height,
                remove_white=dewhite,
            )
            self.post(
                "done",
                f"骑缝章已生成：{report.output}（校验{'通过' if report.verified else '未通过'}）。\n"
                "请放大查看页边章纹是否连贯——自动判定不可靠，需要肉眼确认。",
            )
        except Exception:
            self.post("error", traceback.format_exc())


# --------------------------------------------------------------------------
# Tab 4：原位改字
# --------------------------------------------------------------------------
class TextTab(BaseTab):
    tab_id = "text"
    title = "原位改字"

    def _build(self) -> None:
        self.pdf_path: str | None = None
        self.fields = []
        self.mapping: dict[str, str] = {}

        top = ttk.Frame(self)
        top.pack(fill="x")
        ttk.Button(top, text="选择 PDF", command=self.choose_pdf, width=12).pack(side="left")
        self.pdf_label = ttk.Label(top, text="未选择 PDF", foreground="#666666")
        self.pdf_label.pack(side="left", padx=8)
        ttk.Button(top, text="提取文字字段", command=self.extract, width=14).pack(side="left", padx=(12, 0))
        ttk.Label(top, text="（双击某行可编辑译文；只删文字层，公章与图形不动）", foreground="#888888").pack(
            side="left", padx=8
        )

        table_frame = ttk.Frame(self)
        table_frame.pack(fill="both", expand=True, pady=(8, 0))

        columns = ("page", "text", "trans")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=12)
        self.tree.heading("page", text="页")
        self.tree.heading("text", text="原文")
        self.tree.heading("trans", text="译文")
        self.tree.column("page", width=50, anchor="center", stretch=False)
        self.tree.column("text", width=420)
        self.tree.column("trans", width=320)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        scroll.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.bind("<Double-1>", self._on_double_click)

        edit = ttk.LabelFrame(self, text="改这一条")
        edit.pack(fill="x", pady=(8, 0))
        edit.columnconfigure(1, weight=1)
        self.src_var = tk.StringVar()
        self.dst_var = tk.StringVar()
        ttk.Label(edit, text="原文：").grid(row=0, column=0, sticky="w", padx=8, pady=4)
        ttk.Entry(edit, textvariable=self.src_var, state="readonly").grid(row=0, column=1, sticky="ew", padx=8, pady=4)
        ttk.Label(edit, text="改成：").grid(row=1, column=0, sticky="w", padx=8, pady=4)
        ttk.Entry(edit, textvariable=self.dst_var).grid(row=1, column=1, sticky="ew", padx=8, pady=4)
        ttk.Button(edit, text="写入译文", command=self.commit_translation, width=12).grid(
            row=1, column=2, padx=8, pady=4
        )

        bulk = ttk.LabelFrame(self, text="批量替换（整段文字完全一致才命中）")
        bulk.pack(fill="x", pady=(6, 0))
        bulk.columnconfigure(1, weight=1)
        bulk.columnconfigure(3, weight=1)
        self.find_var = tk.StringVar()
        self.rep_var = tk.StringVar()
        ttk.Label(bulk, text="查找：").grid(row=0, column=0, sticky="w", padx=8, pady=4)
        ttk.Entry(bulk, textvariable=self.find_var).grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=4)
        ttk.Label(bulk, text="替换为：").grid(row=0, column=2, sticky="w", padx=8, pady=4)
        ttk.Entry(bulk, textvariable=self.rep_var).grid(row=0, column=3, sticky="ew", padx=(0, 8), pady=4)
        ttk.Button(bulk, text="套用到列表", command=self.bulk_replace, width=12).grid(
            row=0, column=4, padx=8, pady=4
        )

        bottom = ttk.Frame(self)
        bottom.pack(fill="x", pady=8)
        self.btn_run = ttk.Button(bottom, text="生成 PDF（另存）", command=self.generate, width=18)
        self.btn_run.pack(side="left", padx=(0, 8))
        ttk.Button(bottom, text="导出 JSON", command=self.export_json, width=12).pack(side="left", padx=(0, 6))
        ttk.Button(bottom, text="导入 JSON", command=self.import_json, width=12).pack(side="left")
        self.progress = ttk.Progressbar(bottom, mode="determinate", length=200)
        self.progress.pack(side="right")
        self._busy_buttons = [self.btn_run]

        self.log_widget = self.make_log(self)

    def _drop_targets(self):
        return [self, self.tree, self.log_widget]

    def _on_drop(self, paths) -> None:
        for raw in paths:
            path = os.path.abspath(self._as_path(raw).strip('"'))
            if path.lower().endswith(".pdf"):
                self._load_pdf(path)
                return

    def choose_pdf(self) -> None:
        path = filedialog.askopenfilename(title="选择 PDF", filetypes=[("PDF 文件", "*.pdf")])
        if path:
            self._load_pdf(path)

    def _load_pdf(self, path: str) -> None:
        self.pdf_path = path
        self.pdf_label.configure(text=os.path.basename(path))
        self.tree.delete(*self.tree.get_children())
        self.fields = []
        self.mapping.clear()
        try:
            self.log(probe_pdf(path).describe())
        except Exception:
            pass

    def extract(self) -> None:
        if not self.pdf_path:
            messagebox.showwarning("提示", "请先选择 PDF。")
            return
        try:
            self.fields = extract_fields(self.pdf_path)
        except Exception:
            messagebox.showerror("提取失败", traceback.format_exc())
            return
        self.tree.delete(*self.tree.get_children())
        for item in self.fields:
            self.tree.insert("", "end", iid=item.key, values=(item.page + 1, item.text, item.text))
        self.log(f"提取到 {len(self.fields)} 个文字字段；双击行即可改。")

    def _on_double_click(self, _event) -> None:
        selection = self.tree.selection()
        if not selection:
            return
        key = selection[0]
        values = self.tree.item(key, "values")
        self.src_var.set(values[1])
        self.dst_var.set(self.mapping.get(key, values[1]))

    def commit_translation(self) -> None:
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo("提示", "先在列表里选中一行。")
            return
        key = selection[0]
        text = self.dst_var.get()
        values = list(self.tree.item(key, "values"))
        values[2] = text
        self.tree.item(key, values=values)
        if text.strip() and text != values[1]:
            self.mapping[key] = text.strip()
        else:
            self.mapping.pop(key, None)

    def bulk_replace(self) -> None:
        old, new = self.find_var.get().strip(), self.rep_var.get()
        if not old:
            messagebox.showwarning("提示", "请填写查找内容。")
            return
        hits = 0
        for item in self.fields:
            if item.text.strip() == old:
                self.mapping[item.key] = new
                self.tree.item(item.key, values=(item.page + 1, item.text, new))
                hits += 1
        self.log(f"命中 {hits} 处完全一致的字段。" + ("" if hits else "可试试更短的查找词。"))

    def export_json(self) -> None:
        if not self.mapping:
            messagebox.showinfo("提示", "还没有译文可导出。")
            return
        path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON", "*.json")])
        if not path:
            return
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(self.mapping, fh, ensure_ascii=False, indent=2)
        self.log(f"已导出 {len(self.mapping)} 条译文 → {path}")

    def import_json(self) -> None:
        path = filedialog.askopenfilename(filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
        except Exception:
            messagebox.showerror("导入失败", traceback.format_exc())
            return
        if not isinstance(data, dict):
            messagebox.showerror("导入失败", "JSON 必须是 {字段key: 译文} 的结构。")
            return
        self.mapping.update({str(k): str(v) for k, v in data.items()})
        for key, text in self.mapping.items():
            if self.tree.exists(key):
                values = list(self.tree.item(key, "values"))
                values[2] = text
                self.tree.item(key, values=values)
        self.log(f"已导入 {len(data)} 条。")

    def generate(self) -> None:
        if not self.pdf_path:
            messagebox.showwarning("提示", "请先选择 PDF。")
            return
        if not self.mapping:
            messagebox.showwarning("提示", "还没有任何译文。")
            return
        dst = filedialog.asksaveasfilename(
            title="另存为",
            defaultextension=".pdf",
            initialfile=os.path.splitext(os.path.basename(self.pdf_path))[0] + "_改字.pdf",
            filetypes=[("PDF", "*.pdf")],
        )
        if not dst:
            return
        self.start_task(self._worker, (self.pdf_path, dst, dict(self.mapping)))

    def _worker(self, src, dst, mapping) -> None:
        try:
            report = apply_text_map(src, dst, mapping)
            warn = ""
            if report["shrunk"]:
                warn += f"\n{len(report['shrunk'])} 处字号被压缩（原字段宽度放不下中文）。"
            if report["overflow"]:
                warn += f"\n{len(report['overflow'])} 处缩到最小仍超出字段宽度，请检查排版。"
            if report["missing_keys"]:
                warn += f"\n{len(report['missing_keys'])} 个 key 未匹配（可能选错了 PDF）。"
            self.post(
                "done",
                f"完成：替换 {report['replaced']}/{report['requested']} 处，"
                f"图形保留={'是' if report['graphics_preserved'] else '否'}。{warn}\n输出：{report['output']}",
            )
        except Exception:
            self.post("error", traceback.format_exc())


# --------------------------------------------------------------------------
# 主窗口
# --------------------------------------------------------------------------
class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("PDF 工具箱 — 转图片 / 转Word / 盖章签名 / 原位改字")
        self.root.geometry("1180x760")
        self.root.minsize(1040, 660)
        self.q: queue.Queue = queue.Queue()

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=8)

        self.tabs = [ImageTab(self.notebook, self), WordTab(self.notebook, self), SealTab(self.notebook, self), TextTab(self.notebook, self)]
        self.tab_map = {tab.tab_id: tab for tab in self.tabs}
        for tab in self.tabs:
            self.notebook.add(tab, text=tab.title)

        self.root.after(100, self._poll)

    def _poll(self) -> None:
        busy = False
        try:
            while True:
                tab_id, kind, payload = self.q.get_nowait()
                tab = self.tab_map.get(tab_id)
                if tab is not None:
                    tab.handle(kind, payload)
        except queue.Empty:
            pass
        busy = any(tab.running for tab in self.tabs)
        self.root.after(100, self._poll)

    def shutdown(self) -> None:
        for tab in self.tabs:
            tab.cancel_event.set()
        self.root.destroy()


def main() -> None:
    if "--ping" in sys.argv:
        result_path = os.path.join(os.path.dirname(sys.executable), "ping_result.txt")
        with open(result_path, "w", encoding="utf-8") as fh:
            fh.write("PING windnd=" + str(windnd is not None))
        os._exit(0)

    if "--selftest" in sys.argv:
        import selftest

        try:
            selftest.main()
            result = "SELFTEST OK"
        except Exception:
            result = traceback.format_exc()
        result_path = os.path.join(os.path.dirname(sys.executable), "selftest_result.txt")
        with open(result_path, "w", encoding="utf-8") as fh:
            fh.write(result)
        os._exit(0)

    try:
        from ctypes import windll

        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    root = tk.Tk()
    App(root)
    root.mainloop()
    # PyMuPDF 的部分运行时线程会拖住解释器退出，GUI 关闭后强制结束
    os._exit(0)


if __name__ == "__main__":
    main()
