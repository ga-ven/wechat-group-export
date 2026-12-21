# -*- coding: utf-8 -*-
"""家教91 渠道订单 API 客户端（只读查询 + 批量录入）。

密钥只存本地 %LOCALAPPDATA%\\wx-group-export\\jiajiao91.json，绝不进 git / 日志。
文档：渠道订单对接 API（GET /api/open/v1/orders、POST /api/open/v1/orders/batch）
"""
from __future__ import annotations

import json
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any, Callable

DEFAULT_BASE = "https://www.jiajiao91.com"
CONFIG_FILE = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "wx-group-export" / "jiajiao91.json"

# 联系方式检测（系统也会检测，命中会返回空 content；这里本地预提示）
CONTACT_RE = re.compile(
    r"(?:\b1[3-9]\d{9}\b)|(?:微信号?\s*[:：]?\s*[A-Za-z][-_A-Za-z0-9]{5,})|"
    r"(?:微信\s*[:：]\s*\S+)|(?:QQ\s*[:：]?\s*\d{5,})|(?:[A-Za-z][-_A-Za-z0-9]{7,}\b)"
)


def load_config() -> dict:
    try:
        if CONFIG_FILE.exists():
            obj = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            if isinstance(obj, dict):
                return {
                    "base_url": (obj.get("base_url") or DEFAULT_BASE).rstrip("/"),
                    "api_key": obj.get("api_key") or "",
                }
    except Exception:
        pass
    return {"base_url": DEFAULT_BASE, "api_key": ""}


def save_config(base_url: str, api_key: str) -> None:
    CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
    tmp = str(CONFIG_FILE) + ".tmp"
    Path(tmp).write_text(
        json.dumps({"base_url": base_url.rstrip("/"), "api_key": api_key.strip()}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    os.replace(tmp, CONFIG_FILE)
    try:
        os.chmod(CONFIG_FILE, 0o600)
    except OSError:
        pass


def _request(method: str, path: str, body: dict | None = None, timeout: int = 60) -> dict:
    cfg = load_config()
    if not cfg["api_key"]:
        raise RuntimeError("尚未配置密钥。请在 GUI 右上角「家教91设置」里填写密钥（只存本地，不进 git）。")
    url = cfg["base_url"] + path
    data = None
    if body is not None:
        data = json.dumps(body, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(url, data=data, method=method)
    req.add_header("Authorization", f"Bearer {cfg['api_key']}")
    if data is not None:
        req.add_header("Content-Type", "application/json; charset=utf-8")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", "replace")
        try:
            obj = json.loads(raw)
        except Exception:
            obj = {}
        raise RuntimeError(f"HTTP {e.code}：{obj.get('error') or raw[:200]}")
    except urllib.error.URLError as e:
        raise RuntimeError(f"网络错误：{e.reason}")
    try:
        return json.loads(raw)
    except Exception:
        raise RuntimeError(f"响应不是合法 JSON：{raw[:200]}")


def query_orders(page: int = 1, limit: int = 20, city_id: int | None = None) -> dict:
    params = {"page": page, "limit": max(1, min(100, limit))}
    if city_id is not None:
        params["city_id"] = city_id
    return _request("GET", "/api/open/v1/orders?" + urllib.parse.urlencode(params))


def check_connection() -> dict:
    """只读查询 1 条，验证密钥与接口。"""
    r = query_orders(page=1, limit=1)
    if not r.get("success"):
        raise RuntimeError(f"接口返回失败：{r.get('error')}")
    return {"ok": True, "total": r.get("total", 0)}


def sanitize_order(text: str) -> str:
    """清洗为单条订单原文：去首尾空白、去控制字符、限制 1~4000 字符。"""
    if not isinstance(text, str):
        return ""
    s = text.replace("\r\n", "\n").replace("\r", "\n")
    s = "".join(ch for ch in s if ch in "\n\t" or ord(ch) >= 32)
    s = "\n".join(line.rstrip() for line in s.split("\n"))
    return s.strip()[:4000]


def has_contact(text: str) -> bool:
    return bool(CONTACT_RE.search(text or ""))


def submit_batch(orders: list[str]) -> dict:
    """提交一批（1~20 条），返回逐条结果。"""
    clean = [sanitize_order(o) for o in orders]
    if not clean or len(clean) > 20:
        raise RuntimeError("每批须为 1 至 20 条订单原文")
    if any(not o for o in clean):
        raise RuntimeError("存在空订单，请检查原文")
    return _request("POST", "/api/open/v1/orders/batch", {"orders": clean}, timeout=120)


def submit_all(orders: list[str], emit: Callable[[int, str], None] | None = None) -> dict:
    """分批串行提交，逐条统计结果。返回 {created, duplicate, failed, details}。"""
    clean = [sanitize_order(o) for o in orders]
    total = len(clean)
    stats = {"created": 0, "duplicate": 0, "failed": 0, "details": []}
    for i in range(0, total, 20):
        batch = clean[i:i + 20]
        if emit:
            emit(int(100 * i / max(1, total)), f"提交第 {i // 20 + 1} 批（{len(batch)} 条）…")
        r = submit_batch(batch)
        if not r.get("success"):
            raise RuntimeError(f"整批失败：{r.get('error')}")
        items = r.get("data") or []
        for item in items:
            idx = int(item.get("index", 0))
            status = item.get("status", "")
            orig = batch[idx - 1] if 1 <= idx <= len(batch) else ""
            detail = {
                "index": i + idx,
                "status": status,
                "id": item.get("id", ""),
                "error": item.get("error", ""),
                "missing": item.get("missing") or [],
                "text": orig,
            }
            stats["details"].append(detail)
            if status in stats:
                stats[status] += 1
            else:
                stats["failed"] += 1
        # 批间稍等，避免并发重复
        if i + 20 < total:
            time.sleep(0.4)
    if emit:
        emit(100, f"完成：新增 {stats['created']}，重复 {stats['duplicate']}，失败 {stats['failed']}")
    return stats
