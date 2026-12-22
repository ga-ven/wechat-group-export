# -*- coding: utf-8 -*-
"""CI 辅助：准备纯英文名资产副本，供 GitHub Release 上传。

GitHub 资产下载名不支持中文（会被替换成 .），所以：
- 本地/CI 产物用中英混合名：微信聊天记录导出_WeChatExport_v1.1.1.exe
- 上传时复制一份纯英文名：WeChatExport_WechatGroupExport_v1.1.1.exe
- 再用 set_asset_label.py 把 Release 上的显示名设成中英混合
"""
import os
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent
dist = ROOT / "dist"
version = os.environ.get("RELEASE_VERSION", "").strip() or "v0.0.0"
src = dist / f"微信聊天记录导出_WeChatExport_{version}.exe"
dst = dist / f"WeChatExport_WechatGroupExport_{version}.exe"
if src.exists() and src != dst:
    shutil.copy2(src, dst)
    print("prepared:", dst)
else:
    print("source not found or same:", src)
