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
# 打包完成后再重命名为「英文名_中文名_版本号.exe」的完整分发名。
IN_CI = bool(__import__("os").environ.get("GITHUB_ACTIONS"))
BUILD_NAME = "wechat-export" if IN_CI else "微信聊天记录导出"
ICON = ROOT / "app.ico"


def release_name() -> str:
    """分发包名（中英文 + 版本号）：微信聊天记录导出_WeChatExport_v1.1.1.exe"""
    version = __import__("os").environ.get("RELEASE_VERSION", "").strip() or "v0.0.0"
    return f"微信聊天记录导出_WeChatExport_{version}.exe"


def release_name_ascii() -> str:
    """GitHub 资产名（平台不支持中文，用纯英文）：WeChatExport_WechatGroupExport_v1.1.1.exe"""
    version = __import__("os").environ.get("RELEASE_VERSION", "").strip() or "v0.0.0"
    return f"WeChatExport_WechatGroupExport_{version}.exe"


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
    old_exe = dist / f"{BUILD_NAME}.exe"
    if old_exe.exists():
        old_exe.rename(dist / f"{BUILD_NAME}.old.exe")
    cmd = [
        py, "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile", "--windowed",
        "--name", BUILD_NAME,
        "--icon", str(ICON),
        "--exclude-module", "PySide6.QtWebEngineCore",
        "--exclude-module", "PySide6.QtWebEngineWidgets",
        "--exclude-module", "PySide6.Qt3DCore",
        "--exclude-module", "PySide6.QtMultimedia",
        "--add-data", f"wx_group_export.py{os_path_sep()}.",
        "--add-data", f"jiajiao91_api.py{os_path_sep()}.",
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
    old = dist / f"{BUILD_NAME}.old.exe"
    if old.exists():
        try:
            old.unlink()
        except OSError:
            pass
    built = dist / f"{BUILD_NAME}.exe"
    # CI 上重命名为中英混合分发名；本机保留简洁中文名
    out = dist / release_name() if IN_CI else built
    if IN_CI and built.exists() and built != out:
        built.rename(out)
    print(f"[OK] {out}  ({out.stat().st_size / 1024 / 1024:.1f} MB)")
    return 0


def os_path_sep() -> str:
    """PyInstaller --add-data 在 Windows 用 ; 其余用 : """
    return ";" if sys.platform == "win32" else ":"


if __name__ == "__main__":
    sys.exit(main())
