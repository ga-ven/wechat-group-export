# -*- coding: utf-8 -*-
"""CI 辅助：把 Release 资产的显示名（label）设为中英混合名。

下载名仍是纯英文（GitHub 限制），但页面上显示中英混合名。
用 GITHUB_TOKEN 通过 gh api 调用。
"""
import json
import os
import subprocess
import sys
import urllib.request

token = os.environ.get("GITHUB_TOKEN", "")
repo = os.environ.get("GITHUB_REPOSITORY", "")
tag = os.environ.get("GITHUB_REF_NAME", "")
version = os.environ.get("RELEASE_VERSION", tag) or "v0.0.0"

ascii_name = f"WeChatExport_WechatGroupExport_{version}.exe"
label = f"微信聊天记录导出_WeChatExport_{version}.exe"

def gh_api(path: str, method: str = "GET", body: dict | None = None):
    url = f"https://api.github.com/repos/{repo}/{path}"
    data = json.dumps(body).encode("utf-8") if body else None
    req = urllib.request.Request(url, data=data, method=method)
    req.add_header("Authorization", f"Bearer {token}")
    req.add_header("Accept", "application/vnd.github+json")
    if data:
        req.add_header("Content-Type", "application/json")
    with urllib.request.urlopen(req, timeout=60) as r:
        raw = r.read().decode("utf-8", "replace")
    return json.loads(raw) if raw else None

rel = gh_api(f"releases/tags/{tag}")
asset = next((a for a in (rel.get("assets") or []) if a["name"] == ascii_name), None)
if not asset:
    print("asset not found:", ascii_name)
    sys.exit(0)
gh_api(f"releases/assets/{asset['id']}", method="PATCH", body={"label": label})
print("asset label set to:", label)
