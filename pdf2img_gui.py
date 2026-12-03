"""本地桌面 GUI：PDF 每页转一张图片，保留公章，可选按文字关键词去水印。"""
from __future__ import annotations

import os
import queue
import sys
import threading
import traceback

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from pdf2img_core import convert_pdf, parse_patterns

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


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("PDF 转图片工具")
        self.root.geometry("1000x640")
        self.root.minsize(900, 560)

        self.files: list[str] = []
        self.q: queue.Queue = queue.Queue()
        self.running = False

        self._build_ui()

    # ---------- UI ----------
    def _build_ui(self) -> None:
        pad = {"padx": 8, "pady": 6}

        # PDF 列表
        f1 = ttk.LabelFrame(self.root, text="1. 选择 PDF（可多选，也可直接拖进窗口）")
        f1.pack(fill="both", expand=False, padx=10, pady=(10, 4))

        self.listbox = tk.Listbox(f1, height=6)
        self.listbox.pack(side="left", fill="both", expand=True, **pad)

        btns = ttk.Frame(f1)
        btns.pack(side="right", fill="y", padx=(0, 8), pady=6)
        ttk.Button(btns, text="添加文件", command=self.add_files, width=12).pack(pady=2)
        ttk.Button(btns, text="移除选中", command=self.remove_selected, width=12).pack(pady=2)
        ttk.Button(btns, text="清空", command=self.clear_files, width=12).pack(pady=2)

        # 输出目录
        f2 = ttk.LabelFrame(self.root, text="2. 输出设置")
        f2.pack(fill="x", padx=10, pady=4)
        f2.columnconfigure(1, weight=1)

        ttk.Label(f2, text="输出目录：").grid(row=0, column=0, sticky="w", **pad)
        self.out_var = tk.StringVar(value=default_output_dir())
        self.out_entry = ttk.Entry(f2, textvariable=self.out_var, width=50)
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

        # 去水印
        f3 = ttk.LabelFrame(self.root, text="3. 可选：去文字水印")
        f3.pack(fill="x", padx=10, pady=4)

        self.wm_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(f3, text="启用去水印", variable=self.wm_var, command=self._toggle_watermark).grid(
            row=0, column=0, sticky="w", **pad
        )
        self.wm_text = tk.StringVar()
        self.wm_entry = ttk.Entry(f3, textvariable=self.wm_text, width=58, state="disabled")
        self.wm_entry.grid(row=0, column=1, sticky="ew", **pad)
        ttk.Label(
            f3,
            text="多个关键词用 | 分隔，支持正则；只删命中的文字，不动图片/矢量公章。图片水印无法可靠去除。",
            foreground="#888888",
        ).grid(row=1, column=0, columnspan=2, sticky="w", padx=10, pady=(0, 8))

        # 操作区
        f4 = ttk.Frame(self.root)
        f4.pack(fill="x", padx=10, pady=8)
        self.btn_start = ttk.Button(f4, text="开始转换", command=self.start, width=16)
        self.btn_start.pack(side="left", padx=(0, 8))
        ttk.Button(f4, text="打开输出目录", command=self.open_out, width=16).pack(side="left")
        self.progress = ttk.Progressbar(f4, mode="determinate", length=240)
        self.progress.pack(side="right")

        # 日志
        f5 = ttk.LabelFrame(self.root, text="运行日志")
        f5.pack(fill="both", expand=True, padx=10, pady=(4, 10))
        self.log = tk.Text(f5, height=10, wrap="word")
        self.log.pack(fill="both", expand=True, padx=6, pady=6)
        self.log.configure(state="disabled")

        if windnd is not None:
            # 主窗口和几个主要子窗口都注册，拖到列表/设置区也能接收
            for widget in (self.root, f1, self.listbox, f2, f3, f4, f5, self.log):
                try:
                    windnd.hook_dropfiles(widget, func=self._on_drop, force_unicode=True)
                except Exception:
                    pass

    def _toggle_quality(self) -> None:
        state = "normal" if self.fmt_var.get() == "JPG" else "disabled"
        self.quality_spin.configure(state=state)

    def _toggle_watermark(self) -> None:
        self.wm_entry.configure(state="normal" if self.wm_var.get() else "disabled")

    def _toggle_source(self) -> None:
        state = "disabled" if self.source_var.get() else "normal"
        self.out_entry.configure(state=state)
        self.btn_out_browse.configure(state=state)

    def _on_drop(self, paths) -> None:
        """拖入文件：只收 PDF，自动去重。"""
        added = 0
        skipped = 0
        for raw in paths:
            if isinstance(raw, bytes):
                path = os.fsdecode(raw)
            else:
                path = str(raw)
            path = os.path.abspath(path.strip('"'))
            if not os.path.isfile(path) or not path.lower().endswith(".pdf"):
                skipped += 1
                continue
            if path in self.files:
                continue
            self.files.append(path)
            self.listbox.insert("end", path)
            added += 1

        if added:
            self._log(f"拖入 {added} 个 PDF" + (f"，忽略 {skipped} 个非 PDF 文件" if skipped else ""))
        elif skipped:
            self._log("拖入的文件中没有 PDF，已忽略。")

    # ---------- 文件操作 ----------
    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="选择 PDF", filetypes=[("PDF 文件", "*.pdf;*.PDF"), ("所有文件", "*.*")]
        )
        for p in paths:
            if p not in self.files:
                self.files.append(p)
                self.listbox.insert("end", p)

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

    def _log(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    # ---------- 转换 ----------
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

        self.running = True
        self.btn_start.configure(state="disabled")
        self.progress["value"] = 0
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self._log(f"开始转换：{len(self.files)} 个 PDF，DPI={dpi}，格式={self.fmt_var.get()}")

        worker = threading.Thread(
            target=self._worker,
            args=(list(self.files), out_dir, use_source, dpi, self.fmt_var.get(), quality, patterns),
            daemon=True,
        )
        worker.start()
        self.root.after(100, self._poll)

    def _worker(self, files, out_dir, use_source, dpi, fmt, quality, patterns) -> None:
        try:
            total_pages = 0
            for file_idx, path in enumerate(files):
                file_out_dir = os.path.dirname(path) if use_source else out_dir
                def cb(page_no, page_total, name, removed, file_idx=file_idx):
                    self.q.put(("progress", (file_idx + page_no / max(page_total, 1)) / len(files) * 100))
                    extra = f" | 去水印 {removed} 处" if removed else ""
                    self.q.put(("log", f"[{file_idx + 1}/{len(files)}] {name} ({page_no}/{page_total}){extra}"))

                outputs = convert_pdf(path, file_out_dir, dpi, fmt, quality, patterns, cb)
                total_pages += len(outputs)

            self.q.put(("done", total_pages))
        except Exception:
            self.q.put(("error", traceback.format_exc()))

    def _poll(self) -> None:
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "progress":
                    self.progress["value"] = payload
                elif kind == "done":
                    self._log(f"转换完成，共输出 {payload} 张图片。")
                    self.running = False
                    self.btn_start.configure(state="normal")
                elif kind == "error":
                    self._log("转换失败：\n" + payload)
                    self.running = False
                    self.btn_start.configure(state="normal")
                    messagebox.showerror("转换失败", payload.splitlines()[-1] if payload else "未知错误")
        except queue.Empty:
            pass

        if self.running:
            self.root.after(100, self._poll)


def main() -> None:
    if "--ping" in sys.argv:
        result_path = os.path.join(os.path.dirname(sys.executable), "ping_result.txt")
        with open(result_path, "w", encoding="utf-8") as f:
            f.write("PING windnd=" + str(windnd is not None))
        os._exit(0)

    if "--selftest" in sys.argv:
        # 打包后可用 `PDF转图片.exe --selftest` 做无界面自检
        import selftest
        try:
            selftest.main()
            result = "SELFTEST OK"
        except Exception:
            result = traceback.format_exc()
        result_path = os.path.join(os.path.dirname(sys.executable), "selftest_result.txt")
        with open(result_path, "w", encoding="utf-8") as f:
            f.write(result)
        os._exit(0)

    root = tk.Tk()
    App(root)
    root.mainloop()
    # PyMuPDF 的部分运行时线程会拖住解释器退出，GUI 关闭后强制结束
    os._exit(0)


if __name__ == "__main__":
    main()
