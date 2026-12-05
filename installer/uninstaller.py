"""PDF 工具箱 卸载程序（随安装包投放到安装目录）。

自己就躺在安装目录里，因此：先按注册表里的 InstallLocation 定位（更准），
定位不到才退回「自己所在目录」。删完文件后靠一个临时批处理把自身和空目录清掉。
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import time
import winreg

import tkinter as tk
from tkinter import messagebox

APP_NAME = "PDF 工具箱"
APP_EXE = "pdf2img_fast.exe"
UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\PDFToolbox"
CREATE_NO_WINDOW = 0x08000000
DETACHED_PROCESS = 0x00000008

CSIDL_PROGRAMS = 0x0002
CSIDL_DESKTOPDIRECTORY = 0x0010


def known_folder(csidl: int) -> str:
    import ctypes

    buf = ctypes.create_unicode_buffer(260)
    ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf)
    return buf.value


def install_dir() -> str:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY) as key:
            path, _ = winreg.QueryValueEx(key, "InstallLocation")
            if path and os.path.isdir(path):
                return path
    except OSError:
        pass
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.getcwd()


def app_is_running(folder: str) -> bool:
    exe = os.path.join(folder, APP_EXE)
    if not os.path.exists(exe):
        return False
    try:
        with open(exe, "ab"):
            return False
    except OSError:
        return True


def remove_shortcuts() -> list[str]:
    removed = []
    menu_dir = os.path.join(known_folder(CSIDL_PROGRAMS), APP_NAME)
    targets = [
        os.path.join(known_folder(CSIDL_DESKTOPDIRECTORY), f"{APP_NAME}.lnk"),
        menu_dir,
    ]
    for path in targets:
        try:
            if os.path.isdir(path):
                shutil.rmtree(path, ignore_errors=True)
                removed.append(path)
            elif os.path.exists(path):
                os.remove(path)
                removed.append(path)
        except OSError:
            pass
    return removed


def remove_registry() -> None:
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY)
    except FileNotFoundError:
        pass
    except OSError:
        pass


def schedule_self_delete(folder: str) -> None:
    """自己正在运行，删不掉自己：交给一个临时批处理收尾。

    批处理里带重试：进程退出到释放文件锁之间有几百毫秒空窗，
    一次 del 失败就 rmdir 不干净，所以循环试到目录真的消失为止。
    """
    if not getattr(sys, "frozen", False):
        # 源码调试时不存在「自己占着目录」的问题，直接清干净，绝不动 python 本身
        shutil.rmtree(folder, ignore_errors=True)
        return
    me = sys.executable
    bat = os.path.join(tempfile.gettempdir(), f"pdf2img_uninstall_{int(time.time())}.bat")
    lines = [
        "@echo off",
        f'for /l %%i in (1,1,20) do (',
        f'  if exist "{me}" del /f /q "{me}" >nul 2>&1',
        f'  rmdir /s /q "{folder}" >nul 2>&1',
        f'  if not exist "{folder}" goto done',
        "  ping -n 2 127.0.0.1 >nul",
        ")",
        ":done",
        'del /f /q "%~f0" >nul 2>&1',
    ]
    with open(bat, "w", encoding="mbcs", errors="replace") as fh:
        fh.write("\r\n".join(lines))
    # 自己的工作目录可能就是被删的目录，先挪开再起批处理
    try:
        os.chdir(tempfile.gettempdir())
    except OSError:
        pass
    subprocess.Popen(
        ["cmd", "/c", bat],
        cwd=tempfile.gettempdir(),
        creationflags=CREATE_NO_WINDOW | DETACHED_PROCESS,
        close_fds=True,
    )


def uninstall(folder: str, progress=None) -> dict:
    if not os.path.isdir(folder):
        raise RuntimeError(f"安装目录不存在：{folder}")
    # 安全闸：只认「里面有主程序」的目录，防止传错路径把别的东西删了
    if not os.path.exists(os.path.join(folder, APP_EXE)):
        raise RuntimeError(f"该目录不是 {APP_NAME} 的安装目录：{folder}")
    if app_is_running(folder):
        raise RuntimeError(f"{APP_NAME} 正在运行，请先退出后再卸载。")

    if progress:
        progress("删除快捷方式")
    shortcuts = remove_shortcuts()

    if progress:
        progress("清理卸载信息")
    remove_registry()

    if progress:
        progress("删除程序文件")
    # 保留 uninstall.exe 到最后（它正在运行）
    self_name = os.path.basename(sys.executable) if getattr(sys, "frozen", False) else ""
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        if self_name and name.lower() == self_name.lower():
            continue
        try:
            if os.path.isdir(path):
                shutil.rmtree(path, ignore_errors=True)
            else:
                os.remove(path)
        except OSError:
            pass

    if progress:
        progress("收尾")
    schedule_self_delete(folder)
    return {"dir": folder, "shortcuts": len(shortcuts)}


def main(argv: list[str]) -> int:
    silent = any(a.lower() in ("/s", "-s", "--silent") for a in argv)
    folder = install_dir()
    for arg in argv:
        if arg.lower().startswith("/dir="):
            folder = arg.split("=", 1)[1].strip('"')

    if silent:
        try:
            uninstall(folder)
        except Exception as exc:  # noqa: BLE001
            print(f"UNINSTALL FAILED: {exc}")
            return 1
        print(f"UNINSTALLED {folder}")
        return 0

    root = tk.Tk()
    root.withdraw()
    if not messagebox.askyesno(
        f"卸载 {APP_NAME}",
        f"确定要卸载 {APP_NAME} 吗？\n\n"
        f"目录：{folder}\n\n"
        "只删除程序本身，你转换出来的文件不受影响。",
    ):
        return 0
    try:
        uninstall(folder)
    except Exception as exc:  # noqa: BLE001
        messagebox.showerror("卸载失败", str(exc))
        return 1
    root.destroy()
    tk.Tk().withdraw()
    messagebox.showinfo(f"卸载 {APP_NAME}", f"{APP_NAME} 已卸载。")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
