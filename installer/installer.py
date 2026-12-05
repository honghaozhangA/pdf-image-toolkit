"""PDF 工具箱 安装程序。

设计取向：
- 装到当前用户目录（%LOCALAPPDATA%\\Programs），**不请求管理员权限**，双击即装；
  用户若执意选 Program Files，会自动走 UAC 提权重来。
- 安装内容与卸载信息全部自带，不依赖 Inno Setup / NSIS 等外部打包工具。
- 支持静默：`安装程序.exe /S /DIR=路径 /NODESKTOP /NORUN`
- 卸载：安装目录里的 uninstall.exe（或本程序 `/uninstall` 转发过去）。

打包见 build_installer.bat：payload 目录里就是「要装进目标目录的全部文件」。
"""

from __future__ import annotations

import ctypes
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
import winreg

import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, ttk

APP_NAME = "PDF 工具箱"
APP_EXE = "pdf2img_fast.exe"
APP_VERSION = "2.0.0"
PUBLISHER = "Honghao Zhang"
# 注册表键名用英文：中文键名在部分老工具里会显示成乱码
UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\PDFToolbox"

CREATE_NO_WINDOW = 0x08000000
CSIDL_PROGRAMS = 0x0002
CSIDL_DESKTOPDIRECTORY = 0x0010

ACCENT = "#2563EB"
TEXT = "#111827"
MUTED = "#6B7280"
BORDER = "#E5E7EB"

USAGE_TEXT = f"""{APP_NAME} {APP_VERSION} 使用说明
{'=' * 40}

双击桌面或开始菜单里的「{APP_NAME}」启动。窗口顶部有四个页签：

【转图片】
   添加 PDF（可多选，也可直接把文件拖进窗口），设输出目录 / DPI，点「开始转换」。
   - 输出目录默认是桌面；勾「输出到源 PDF 所在目录」则各回各家
   - 默认 300 DPI：150 屏幕看，300 打印存档，600 更清晰但文件大
   - 去水印只删命中的文字层，不碰公章与图片

【转 Word】
   添加 PDF 后点「开始转换」，产出 .docx 和同名 .report.json。
   - 结果是「版式锁定」：位置与原件一致，但改字不会自动换行重排
   - 扫描件（整页只有图、没有文字层）会被拦下提示，不会产出空文档
   - 有边框的表格会转成真正的 Word 表格，可加行、可调列宽

【插入签名/盖章】
   选 PDF、选图片（白底可自动去背），在页面预览上点一下落图，
   拖动移动、滚轮缩放、右键删除。
   - 原文件不改动：自动生成 .bak，四项校验通过才保存副本
   - 支持任意角度、不透明度、九宫格锚点、复制到所有页、批量套用、骑缝章

【原位改字】
   选 PDF → 提取文字字段 → 双击行改译文 → 生成 PDF（另存）。
   - 只删文字层，公章与图形不动
   - 中文单行不换行，放不下自动缩字号

卸载：开始菜单 → {APP_NAME} → 卸载 {APP_NAME}，或设置 → 应用 → 卸载。
"""


# ---------------------------------------------------------------- 路径与资源


def payload_dir() -> str:
    """要装进目标目录的文件所在处。"""
    if getattr(sys, "frozen", False):
        base = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
        return os.path.join(base, "payload")
    return os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "dist", "pdf2img_fast")


def default_install_dir() -> str:
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, "Programs", APP_NAME)


def known_folder(csidl: int) -> str:
    """用 SHGetFolderPathW 取真实路径（桌面在 OneDrive 重定向时也准）。"""
    buf = ctypes.create_unicode_buffer(260)
    ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf)
    return buf.value


def human_size(num: int) -> str:
    return f"{num / (1024 * 1024):.0f} MB" if num >= 1024 * 1024 else f"{num / 1024:.0f} KB"


def dir_size(path: str) -> int:
    total = 0
    for root, _dirs, files in os.walk(path):
        for name in files:
            try:
                total += os.path.getsize(os.path.join(root, name))
            except OSError:
                pass
    return total


def copy_tree(src_root: str, install_dir: str, total: int, progress=None) -> None:
    """把 payload 铺到目标目录。

    优先 robocopy：这个包有 1000+ 个小文件，`shutil.copy2` 逐个写会被杀软
    逐个扫描，实测 118MB 要 58s；robocopy /MT:16 只要 17s。
    """
    robocopy = shutil.which("robocopy")
    if robocopy:
        args = [
            robocopy,
            src_root,
            install_dir,
            "/E",
            "/MT:16",
            "/NFL",
            "/NDL",
            "/NJH",
            "/NJS",
            "/NP",
            "/R:1",
            "/W:1",
        ]
        proc = subprocess.Popen(
            args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=CREATE_NO_WINDOW
        )
        while proc.poll() is None:
            if progress:
                progress(min(dir_size(install_dir), total), total, "正在复制程序文件")
            time.sleep(0.3)
        # robocopy 退出码 < 8 都算成功（0 无变化、1 有复制、2 有多余文件…）
        if proc.returncode < 8:
            if progress:
                progress(total, total, "复制完成")
            return

    # 兜底：逐文件复制（进度更细，但慢）
    done = 0
    for root, _dirs, names in os.walk(src_root):
        for name in names:
            src = os.path.join(root, name)
            rel = os.path.relpath(src, src_root)
            dst = os.path.join(install_dir, rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
            try:
                done += os.path.getsize(src)
            except OSError:
                pass
            if progress:
                progress(min(done, total), total, rel)


# ---------------------------------------------------------------- 快捷方式


def _ps_quote(text: str) -> str:
    return "'" + str(text).replace("'", "''") + "'"


def create_shortcuts(items: list[dict]) -> None:
    """用 WScript.Shell 建 .lnk。走 PowerShell 是为了不引入 pywin32。"""
    parts = ["$ErrorActionPreference='Stop'", "$W=New-Object -ComObject WScript.Shell"]
    for item in items:
        parts.append(f"$s=$W.CreateShortcut({_ps_quote(item['path'])})")
        parts.append(f"$s.TargetPath={_ps_quote(item['target'])}")
        parts.append(f"$s.WorkingDirectory={_ps_quote(item.get('workdir') or os.path.dirname(item['target']))}")
        if item.get("icon"):
            parts.append(f"$s.IconLocation={_ps_quote(item['icon'])}")
        if item.get("desc"):
            parts.append(f"$s.Description={_ps_quote(item['desc'])}")
        parts.append("$s.Save()")
    # 用换行分隔，别用分号：分号拼串时任何一处引号问题都会连带后面的语句
    script = "\n".join(parts)
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script],
        capture_output=True,
        creationflags=CREATE_NO_WINDOW,
    )
    missing = [item["path"] for item in items if not os.path.exists(item["path"])]
    if missing:
        err = (proc.stderr or proc.stdout).decode("mbcs", "ignore").strip()
        raise RuntimeError(f"创建快捷方式失败：{err[:200] or missing[0]}")


# ---------------------------------------------------------------- 安装逻辑


def shortcut_targets(install_dir: str) -> dict:
    return {
        "start_menu_dir": os.path.join(known_folder(CSIDL_PROGRAMS), APP_NAME),
        "desktop": os.path.join(known_folder(CSIDL_DESKTOPDIRECTORY), f"{APP_NAME}.lnk"),
    }


def is_installed(install_dir: str) -> bool:
    return os.path.exists(os.path.join(install_dir, APP_EXE))


def app_is_running(install_dir: str) -> bool:
    exe = os.path.join(install_dir, APP_EXE)
    if not os.path.exists(exe):
        return False
    try:
        with open(exe, "ab"):
            return False
    except OSError:
        return True


def is_writable(target: str) -> bool:
    """能不能往这个目录写（逐级向上找到存在的父目录试写）。"""
    probe = os.path.abspath(target)
    while probe and not os.path.exists(probe):
        parent = os.path.dirname(probe)
        if parent == probe:
            break
        probe = parent
    test = os.path.join(probe, ".pdf2img_write_test")
    try:
        with open(test, "wb") as fh:
            fh.write(b"1")
        os.remove(test)
        return True
    except OSError:
        return False


def install(
    install_dir: str,
    desktop: bool = True,
    progress=None,
) -> dict:
    """把 payload 全量复制到 install_dir，再建快捷方式、写卸载信息。"""
    install_dir = os.path.abspath(install_dir)
    src_root = payload_dir()
    if not os.path.isdir(src_root):
        raise RuntimeError(f"安装包内缺少文件目录：{src_root}")

    files: list[tuple[str, str, int]] = []
    for root, _dirs, names in os.walk(src_root):
        for name in names:
            src = os.path.join(root, name)
            rel = os.path.relpath(src, src_root)
            files.append((src, os.path.join(install_dir, rel), os.path.getsize(src)))
    total = sum(f[2] for f in files) or 1

    os.makedirs(install_dir, exist_ok=True)
    copy_tree(src_root, install_dir, total, progress)

    # 校验：robocopy 偶发漏文件不能静默通过
    missing = [dst for _src, dst, _size in files if not os.path.exists(dst)]
    if missing:
        raise RuntimeError(f"有 {len(missing)} 个文件没能复制到目标目录，例如：{os.path.basename(missing[0])}")

    # 使用说明
    readme = os.path.join(install_dir, "使用说明.txt")
    with open(readme, "w", encoding="utf-8") as fh:
        fh.write(USAGE_TEXT)

    exe = os.path.join(install_dir, APP_EXE)
    ico = os.path.join(install_dir, "app.ico")
    uninst = os.path.join(install_dir, "uninstall.exe")
    targets = shortcut_targets(install_dir)

    items = []
    if os.path.isdir(targets["start_menu_dir"]) is False:
        os.makedirs(targets["start_menu_dir"], exist_ok=True)
    items.append(
        {
            "path": os.path.join(targets["start_menu_dir"], f"{APP_NAME}.lnk"),
            "target": exe,
            "workdir": install_dir,
            "icon": ico if os.path.exists(ico) else exe,
            "desc": f"{APP_NAME} — 转图片 / 转 Word / 盖章签名 / 原位改字",
        }
    )
    if os.path.exists(uninst):
        items.append(
            {
                "path": os.path.join(targets["start_menu_dir"], f"卸载 {APP_NAME}.lnk"),
                "target": uninst,
                "workdir": install_dir,
                "icon": ico if os.path.exists(ico) else uninst,
                "desc": f"卸载 {APP_NAME}",
            }
        )
    if desktop:
        items.append(
            {
                "path": targets["desktop"],
                "target": exe,
                "workdir": install_dir,
                "icon": ico if os.path.exists(ico) else exe,
                "desc": f"{APP_NAME}",
            }
        )
    create_shortcuts(items)

    _write_uninstall_entry(install_dir, dir_size(install_dir))
    return {"dir": install_dir, "files": len(files), "bytes": dir_size(install_dir)}


def _write_uninstall_entry(install_dir: str, size_bytes: int) -> None:
    exe = os.path.join(install_dir, APP_EXE)
    ico = os.path.join(install_dir, "app.ico")
    uninst = os.path.join(install_dir, "uninstall.exe")
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY) as key:
        values = [
            ("DisplayName", APP_NAME),
            ("DisplayVersion", APP_VERSION),
            ("Publisher", PUBLISHER),
            ("DisplayIcon", ico if os.path.exists(ico) else exe),
            ("InstallLocation", install_dir),
            ("UninstallString", f'"{uninst}"'),
            ("QuietUninstallString", f'"{uninst}" /S'),
            ("InstallDate", time.strftime("%Y%m%d")),
            ("Comments", "PDF 转图片 / 转 Word / 盖章签名 / 原位改字"),
        ]
        for name, value in values:
            winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)
        winreg.SetValueEx(key, "EstimatedSize", 0, winreg.REG_DWORD, max(1, size_bytes // 1024))
        winreg.SetValueEx(key, "NoModify", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(key, "NoRepair", 0, winreg.REG_DWORD, 1)


def remove_uninstall_entry() -> None:
    for sub in (UNINSTALL_KEY,):
        try:
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, sub)
        except FileNotFoundError:
            pass
        except OSError:
            pass


def request_elevation(extra_args: list[str]) -> bool:
    """以管理员身份重开自己；用户点「否」返回 False。"""
    params = " ".join(f'"{a}"' for a in extra_args)
    rc = ctypes.windll.shell32.ShellExecuteW(None, "runas", sys.executable, params, os.getcwd(), 1)
    return rc > 32


def close_splash() -> None:
    """关掉 PyInstaller 启动闪屏（源码运行时没有这个模块，忽略即可）。"""
    try:
        import pyi_splash  # type: ignore

        pyi_splash.close()
    except Exception:
        pass


# ---------------------------------------------------------------- 界面


class Wizard(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"{APP_NAME} {APP_VERSION} 安装程序")
        self.configure(bg="white")
        self.resizable(False, False)
        self.install_dir = tk.StringVar(value=default_install_dir())
        self.desktop_var = tk.BooleanVar(value=True)
        self.run_var = tk.BooleanVar(value=True)
        self.step = 0
        self.installing = False
        self.result: dict | None = None
        self._q: queue.Queue = queue.Queue()
        self._build()
        self._center(700, 470)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._show_step(0)

    # ---- 布局
    def _center(self, w: int, h: int) -> None:
        self.update_idletasks()
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 3
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build(self) -> None:
        head = tk.Frame(self, bg=ACCENT, height=96)
        head.pack(fill="x")
        head.pack_propagate(False)

        icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "app_icon.png")
        if not os.path.exists(icon_path):
            icon_path = os.path.join(getattr(sys, "_MEIPASS", ""), "app_icon.png")
        try:
            self._icon_img = tk.PhotoImage(file=icon_path).subsample(4, 4)
            tk.Label(head, image=self._icon_img, bg=ACCENT).pack(side="left", padx=(22, 14), pady=14)
        except Exception:
            self._icon_img = None

        box = tk.Frame(head, bg=ACCENT)
        box.pack(side="left", pady=(22, 0), anchor="n")
        tk.Label(box, text=APP_NAME, bg=ACCENT, fg="white", font=("Microsoft YaHei UI", 16, "bold")).pack(anchor="w")
        tk.Label(box, text=f"版本 {APP_VERSION} · 安装程序", bg=ACCENT, fg="#DBEAFE", font=("Microsoft YaHei UI", 9)).pack(anchor="w", pady=(2, 0))

        self.body = tk.Frame(self, bg="white")
        self.body.pack(fill="both", expand=True, padx=26, pady=(18, 0))

        foot = tk.Frame(self, bg="white")
        foot.pack(fill="x", side="bottom")
        tk.Frame(foot, bg=BORDER, height=1).pack(fill="x")
        bar = tk.Frame(foot, bg="white")
        bar.pack(fill="x", padx=22, pady=14)
        self.btn_cancel = ttk.Button(bar, text="取消", width=9, command=self._on_close)
        self.btn_cancel.pack(side="right", padx=(8, 0))
        self.btn_next = ttk.Button(bar, text="下一步", width=11, command=self._on_next)
        self.btn_next.pack(side="right")
        self.btn_back = ttk.Button(bar, text="上一步", width=9, command=self._on_back)
        self.btn_back.pack(side="right", padx=(0, 8))

    def _clear_body(self) -> None:
        for child in self.body.winfo_children():
            child.destroy()

    # ---- 三个页面
    def _show_step(self, step: int) -> None:
        self.step = step
        self._clear_body()
        if step == 0:
            self._page_location()
        elif step == 1:
            self._page_progress()
        else:
            self._page_done()

    def _page_location(self) -> None:
        tk.Label(self.body, text="选择安装位置", bg="white", fg=TEXT, font=("Microsoft YaHei UI", 12, "bold")).pack(anchor="w")

        row = tk.Frame(self.body, bg="white")
        row.pack(fill="x", pady=(12, 4))
        self.entry = ttk.Entry(row, textvariable=self.install_dir, width=58)
        self.entry.pack(side="left", fill="x", expand=True, ipady=3)
        ttk.Button(row, text="浏览…", width=8, command=self._browse).pack(side="left", padx=(8, 0))

        hint = tk.Label(
            self.body,
            text="仅安装到当前用户，不需要管理员权限。占用约 120 MB。",
            bg="white",
            fg=MUTED,
            font=("Microsoft YaHei UI", 9),
        )
        hint.pack(anchor="w")

        self.warn = tk.Label(self.body, text="", bg="white", fg="#B45309", font=("Microsoft YaHei UI", 9))
        self.warn.pack(anchor="w", pady=(6, 0))
        self.install_dir.trace_add("write", lambda *_: self._refresh_warn())
        self._refresh_warn()

        opts = tk.Frame(self.body, bg="white")
        opts.pack(fill="x", pady=(18, 0))
        ttk.Checkbutton(opts, text="创建桌面快捷方式", variable=self.desktop_var).pack(anchor="w")
        ttk.Checkbutton(opts, text="安装完成后立即启动", variable=self.run_var).pack(anchor="w", pady=(8, 0))

        tips = tk.Frame(self.body, bg="#F8FAFC", highlightthickness=1, highlightbackground=BORDER)
        tips.pack(fill="x", pady=(20, 0))
        tk.Label(
            tips,
            text="安装后包含四个页签：转图片 · 转Word · 插入签名盖章 · 原位改字\n"
            "卸载可在「设置 → 应用」或开始菜单里找到。",
            bg="#F8FAFC",
            fg=MUTED,
            justify="left",
            font=("Microsoft YaHei UI", 9),
        ).pack(anchor="w", padx=14, pady=12)

        self.btn_back.configure(state="disabled")
        self.btn_next.configure(text="安装", command=self._start_install)

    def _refresh_warn(self) -> None:
        path = self.install_dir.get().strip()
        if not path:
            self.warn.configure(text="")
            return
        if is_installed(path):
            self.warn.configure(text="该位置已有安装，将覆盖更新（原文件不删除）。")
        elif os.path.exists(path) and os.listdir(path):
            self.warn.configure(text="目标文件夹已存在且非空，同名文件会被覆盖。")
        else:
            self.warn.configure(text="")

    def _browse(self) -> None:
        chosen = filedialog.askdirectory(title="选择安装位置", initialdir=default_install_dir())
        if chosen:
            # 统一装成子文件夹，避免用户直接选中 C:\Program Files 之类的大目录
            base = os.path.basename(chosen.rstrip("\\/"))
            self.install_dir.set(chosen if base == APP_NAME else os.path.join(chosen, APP_NAME))

    def _page_progress(self) -> None:
        tk.Label(self.body, text="正在安装…", bg="white", fg=TEXT, font=("Microsoft YaHei UI", 12, "bold")).pack(anchor="w")
        self.detail = tk.Label(self.body, text="准备中", bg="white", fg=MUTED, font=("Microsoft YaHei UI", 9))
        self.detail.pack(anchor="w", pady=(10, 8))
        self.bar = ttk.Progressbar(self.body, mode="determinate", maximum=100)
        self.bar.pack(fill="x")
        self.pct = tk.Label(self.body, text="0%", bg="white", fg=MUTED, font=("Microsoft YaHei UI", 9))
        self.pct.pack(anchor="w", pady=(6, 0))
        self.btn_back.configure(state="disabled")
        self.btn_next.configure(state="disabled", text="安装")

    def _page_done(self) -> None:
        tk.Label(self.body, text="安装完成", bg="white", fg="#15803D", font=("Microsoft YaHei UI", 14, "bold")).pack(anchor="w", pady=(6, 0))
        tk.Label(
            self.body,
            text=f"{APP_NAME} 已安装到：",
            bg="white",
            fg=TEXT,
            font=("Microsoft YaHei UI", 9),
        ).pack(anchor="w", pady=(14, 2))
        tk.Label(
            self.body,
            text=self.install_dir.get().strip(),
            bg="white",
            fg=ACCENT,
            wraplength=620,
            justify="left",
            font=("Microsoft YaHei UI", 9, "bold"),
        ).pack(anchor="w")

        tip = tk.Frame(self.body, bg="#F0FDF4", highlightthickness=1, highlightbackground="#BBF7D0")
        tip.pack(fill="x", pady=(20, 0))
        tk.Label(
            tip,
            text="桌面或开始菜单里双击「PDF 工具箱」即可使用。\n"
            "装完可直接把它拖到任务栏常驻。",
            bg="#F0FDF4",
            fg="#166534",
            justify="left",
            font=("Microsoft YaHei UI", 9),
        ).pack(anchor="w", padx=14, pady=12)

        self.btn_back.configure(state="disabled")
        self.btn_cancel.configure(text="关闭", command=self._on_close)
        self.btn_next.configure(text="完成", command=self._finish)
        self.finish_btn_row = tk.Frame(self.body, bg="white")
        self.finish_btn_row.pack(anchor="w", pady=(16, 0))
        ttk.Button(self.finish_btn_row, text="打开安装目录", width=14, command=self._open_dir).pack(side="left")

    # ---- 导航
    def _on_back(self) -> None:
        if self.step == 0 or self.installing:
            return

    def _on_next(self) -> None:
        if self.step == 0:
            self._start_install()

    def _on_close(self) -> None:
        if self.installing:
            if not messagebox.askyesno("取消安装", "正在安装，确定要中止吗？\n已复制的文件会留在目标目录。"):
                return
        self.destroy()

    def _finish(self) -> None:
        self.destroy()

    def _open_dir(self) -> None:
        path = self.install_dir.get().strip()
        if os.path.isdir(path):
            os.startfile(path)

    # ---- 安装
    def _start_install(self) -> None:
        target = self.install_dir.get().strip().strip('"')
        if not target:
            messagebox.showwarning("安装位置", "请先选择安装位置。")
            return
        try:
            os.makedirs(target, exist_ok=True)
        except OSError as exc:
            messagebox.showerror("安装位置", f"无法创建目录：\n{exc}")
            return

        if not is_writable(target):
            if messagebox.askyesno(
                "需要管理员权限",
                "这个位置需要管理员权限才能写入。\n是否以管理员身份重新启动安装程序？",
            ):
                if request_elevation(["/DIR=" + target] + ([] if self.desktop_var.get() else ["/NODESKTOP"])):
                    self.destroy()
                else:
                    messagebox.showerror("已取消", "未获得管理员权限，请换一个安装位置后重试。")
            return

        if app_is_running(target):
            messagebox.showwarning(
                "请先关闭程序",
                f"{APP_NAME} 正在运行，无法覆盖安装。\n请先退出它，再点「安装」。",
            )
            return

        self.installing = True
        self._show_step(1)
        threading.Thread(target=self._worker, args=(target,), daemon=True).start()
        self.after(60, self._drain)

    def _worker(self, target: str) -> None:
        try:
            def progress(done: int, total: int, name: str) -> None:
                self._q.put(("progress", int(done * 100 / total), name))

            self._q.put(("stage", "复制程序文件"))
            result = install(target, desktop=self.desktop_var.get(), progress=progress)
            self._q.put(("stage", "创建快捷方式并登记卸载信息"))
            self._q.put(("done", result))
        except Exception as exc:  # noqa: BLE001 - 面向用户，任何异常都要显示
            self._q.put(("error", f"{type(exc).__name__}: {exc}"))

    def _drain(self) -> None:
        try:
            while True:
                kind, *rest = self._q.get_nowait()
                if kind == "progress":
                    pct, name = rest
                    self.bar["value"] = pct
                    self.pct.configure(text=f"{pct}%")
                    self.detail.configure(text=f"正在复制：{name}")
                elif kind == "stage":
                    self.detail.configure(text=rest[0])
                elif kind == "done":
                    self.installing = False
                    self.result = rest[0]
                    self._show_step(2)
                    return
                elif kind == "error":
                    self.installing = False
                    messagebox.showerror("安装失败", rest[0])
                    self.btn_cancel.configure(text="取消", command=self._on_close)
                    self._show_step(0)
                    return
        except queue.Empty:
            pass
        if self.installing:
            self.after(60, self._drain)


# ---------------------------------------------------------------- 命令行


def parse_args(argv: list[str]) -> dict:
    opts = {"silent": False, "dir": None, "desktop": True, "run": True, "uninstall": False}
    for arg in argv:
        low = arg.lower()
        if low in ("/s", "-s", "--silent"):
            opts["silent"] = True
        elif low.startswith("/dir=") or low.startswith("/d="):
            opts["dir"] = arg.split("=", 1)[1].strip('"')
        elif low in ("/nodesktop", "--no-desktop"):
            opts["desktop"] = False
        elif low in ("/norun", "--no-run"):
            opts["run"] = False
        elif low in ("/uninstall", "--uninstall", "/u"):
            opts["uninstall"] = True
    return opts


def main(argv: list[str]) -> int:
    opts = parse_args(argv)
    if opts["uninstall"]:
        close_splash()
        for candidate in (opts["dir"], default_install_dir()):
            if candidate:
                uninst = os.path.join(candidate, "uninstall.exe")
                if os.path.exists(uninst):
                    subprocess.Popen([uninst] + (["/S"] if opts["silent"] else []))
                    return 0
        print("未找到 uninstall.exe")
        return 1

    if opts["silent"]:
        close_splash()
        target = opts["dir"] or default_install_dir()
        try:
            result = install(target, desktop=opts["desktop"])
        except Exception as exc:  # noqa: BLE001
            print(f"INSTALL FAILED: {exc}")
            return 1
        print(f"INSTALLED {result['dir']} files={result['files']} size={human_size(result['bytes'])}")
        if opts["run"]:
            subprocess.Popen([os.path.join(result["dir"], APP_EXE)], cwd=result["dir"])
        return 0

    app = Wizard()
    if opts["dir"]:
        app.install_dir.set(opts["dir"])
    app.update_idletasks()
    app.update()
    close_splash()  # 窗口已经画出来了，撤掉闪屏，避免两个窗口并存
    app.mainloop()
    if app.result and opts["run"] and app.run_var.get():
        exe = os.path.join(app.result["dir"], APP_EXE)
        if os.path.exists(exe):
            os.startfile(exe)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
