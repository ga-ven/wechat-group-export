# -*- coding: utf-8 -*-
"""跨平台 PyInstaller 打包脚本：本机和 GitHub Actions 共用。

用法：python build_exe.py
产物：dist/微信聊天记录导出.exe
"""
from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
# CI 上 PyInstaller 处理中文 --name 不稳定（会落成 default.exe），统一用英文名打包，
# 再由 workflow 重命名为中文名。本机直接用中文名。
IN_CI = bool(__import__("os").environ.get("GITHUB_ACTIONS"))
NAME = "wechat-export" if IN_CI else "微信聊天记录导出"
ICON = ROOT / "app.ico"


def main() -> int:
    py = sys.executable
    print(f"[*] Python: {py}")
    # 依赖检查
    try:
        import PyInstaller  # noqa: F401
        import PySide6  # noqa: F401
        import Crypto  # noqa: F401
        import zstandard  # noqa: F401
        import openpyxl  # noqa: F401
        import psutil  # noqa: F401
    except ImportError as e:
        print(f"[x] 缺少依赖：{e}\n    请先执行：pip install -r requirements-build.txt")
        return 1
    # 清理旧产物（只删 dist 里的 exe 与 build 目录，避免触发删除保护）
    dist = ROOT / "dist"
    old_exe = dist / f"{NAME}.exe"
    if old_exe.exists():
        old_exe.rename(dist / f"{NAME}.old.exe")
    cmd = [
        py, "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile", "--windowed",
        "--name", NAME,
        "--icon", str(ICON),
        "--exclude-module", "PySide6.QtWebEngineCore",
        "--exclude-module", "PySide6.QtWebEngineWidgets",
        "--exclude-module", "PySide6.Qt3DCore",
        "--exclude-module", "PySide6.QtMultimedia",
        "--add-data", f"wx_group_export.py{os_path_sep()}.",
        "--add-data", f"app.ico{os_path_sep()}.",
        "gui_app.py",
    ]
    print("[*] " + " ".join(cmd))
    try:
        r = subprocess.run(cmd, cwd=ROOT, check=False)
    except Exception as e:
        import traceback
        print(f"[x] PyInstaller 启动失败：{e}")
        traceback.print_exc()
        return 1
    if r.returncode != 0:
        print(f"[x] PyInstaller 失败，退出码 {r.returncode}")
        return r.returncode
    # 删掉 .old.exe
    old = dist / f"{NAME}.old.exe"
    if old.exists():
        try:
            old.unlink()
        except OSError:
            pass
    out = dist / f"{NAME}.exe"
    print(f"[OK] {out}  ({out.stat().st_size / 1024 / 1024:.1f} MB)")
    return 0


def os_path_sep() -> str:
    """PyInstaller --add-data 在 Windows 用 ; 其余用 : """
    return ";" if sys.platform == "win32" else ":"


if __name__ == "__main__":
    sys.exit(main())
