# -*- coding: utf-8 -*-
"""CI 打包后把 exe 统一命名为中文名（PyInstaller 在 CI 上中文 --name 会落成 default.exe）。"""
from pathlib import Path

d = Path("dist")
target = d / "微信聊天记录导出.exe"
if target.exists():
    print(f"[*] already named: {target}")
else:
    exes = [p for p in d.glob("*.exe") if not p.name.endswith(".old.exe")]
    if not exes:
        raise SystemExit("[x] no exe found in dist")
    src = exes[0]
    src.rename(target)
    print(f"[*] renamed {src.name} -> {target.name}")
print(f"[OK] {target}  {target.stat().st_size / 1024 / 1024:.1f} MB")
