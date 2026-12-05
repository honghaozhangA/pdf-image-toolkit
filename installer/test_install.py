"""闭环验证：安装包静默安装 → 检查 → 已装程序自测 → 卸载 → 检查清理。"""

import os
import shutil
import subprocess
import sys
import tempfile
import time
import winreg

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SETUP = os.path.join(BASE, "dist", "PDF工具箱_安装程序_v2.0.0.exe")
UNINST_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\PDFToolbox"
CREATE_NO_WINDOW = 0x08000000

tmp_root = tempfile.mkdtemp(prefix="setup_test_")
target = os.path.join(tmp_root, "PDF 工具箱")

print("setup:", SETUP, os.path.getsize(SETUP) // (1024 * 1024), "MB")
print("target:", target)

t0 = time.time()
proc = subprocess.run([SETUP, "/S", "/DIR=" + target, "/NORUN"], capture_output=True)
print(f"install rc={proc.returncode} in {time.time() - t0:.1f}s")
print("stdout:", (proc.stdout or b"").decode("mbcs", "ignore").strip()[:200])

exe = os.path.join(target, "pdf2img_fast.exe")
print("exe exists:", os.path.exists(exe))
print("uninstall.exe:", os.path.exists(os.path.join(target, "uninstall.exe")))
print("app.ico:", os.path.exists(os.path.join(target, "app.ico")))
print("使用说明:", os.path.exists(os.path.join(target, "使用说明.txt")))
print("_internal:", os.path.isdir(os.path.join(target, "_internal")))
total = sum(
    os.path.getsize(os.path.join(r, f)) for r, _d, fs in os.walk(target) for f in fs
)
print("installed size:", round(total / (1024 * 1024), 1), "MB")

menu = os.path.join(os.environ["APPDATA"], "Microsoft", "Windows", "Start Menu", "Programs", "PDF 工具箱")
print("start menu lnk:", os.path.exists(os.path.join(menu, "PDF 工具箱.lnk")))
print("uninstall lnk  :", os.path.exists(os.path.join(menu, "卸载 PDF 工具箱.lnk")))
with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINST_KEY) as k:
    print("registry:", winreg.QueryValueEx(k, "DisplayName")[0], winreg.QueryValueEx(k, "DisplayVersion")[0])
    print("  DisplayIcon:", winreg.QueryValueEx(k, "DisplayIcon")[0])
    print("  UninstallStr:", winreg.QueryValueEx(k, "UninstallString")[0])

print("== 已安装程序自测")
r = subprocess.run([exe, "--selftest"], cwd=target, capture_output=True, timeout=300)
report = os.path.join(target, "selftest_result.txt")
text = open(report, encoding="utf-8", errors="replace").read().strip() if os.path.exists(report) else "(no report)"
print("  rc:", r.returncode, "| tail:", text.splitlines()[-1][:120] if text else "")

print("== 卸载")
u = subprocess.run([os.path.join(target, "uninstall.exe"), "/S"], capture_output=True, timeout=180)
print("  uninstall rc:", u.returncode, (u.stdout or b"").decode("mbcs", "ignore").strip()[:120])
# 自删是后台批处理，给它几秒
for _ in range(15):
    if not os.path.exists(target):
        break
    time.sleep(1)
print("  目录已删除:", not os.path.exists(target))
print("  快捷方式已删:", not os.path.exists(os.path.join(menu, "PDF 工具箱.lnk")))
try:
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINST_KEY):
        print("  注册表: 仍存在（异常）")
except FileNotFoundError:
    print("  注册表: 已清理")

shutil.rmtree(tmp_root, ignore_errors=True)
