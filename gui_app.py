# -*- coding: utf-8 -*-
"""微信聊天记录导出 · 图形界面版（暖色护眼 / 双模式）

功能：选择微信实例 → 联动群列表（搜索 + 多选）→ 日期多选（默认今天）→
过滤规则（如：仅/排除家教单）→ 浏览全部聊天记录 / 导出 Excel 到 exe 所在目录。

打包：build.bat（PyInstaller onefile）。命令行自检：程序.exe --selftest
"""
from __future__ import annotations

import os
import sys
import traceback
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Callable

from PySide6.QtCore import Qt, QDate, QThread, QTimer, Signal, QUrl
from PySide6.QtGui import QDesktopServices, QFont, QIcon, QPixmap, QPainter, QColor, QBrush
from PySide6.QtWidgets import (
    QApplication, QDialog, QMainWindow, QMessageBox, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QComboBox, QLineEdit, QListWidget, QListWidgetItem, QTableWidget,
    QTableWidgetItem, QCheckBox, QDateEdit, QProgressBar, QScrollArea, QFrame, QSplashScreen,
    QButtonGroup, QAbstractItemView, QHeaderView,
)

import wx_group_export as core
import jiajiao91_api as api91

APP_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
SOURCE_DIR = Path(getattr(sys, "_MEIPASS", "")) if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
CACHE_DIR = core.default_cache_dir()
THEME_FILE = CACHE_DIR / "theme.txt"
LOG_FILE = CACHE_DIR / "error.log"
STATE: dict[str, Any] = {"root": None, "states": [], "keys": {}, "dbc": None}


def app_icon() -> QIcon:
    """从 exe 内置资源取图标（onefile 解压目录 _MEIPASS），找不到再退回 exe 同目录。"""
    for base in (SOURCE_DIR, APP_DIR):
        p = base / "app.ico"
        if p.exists():
            return QIcon(str(p))
    return QIcon()


def log_error(msg: str):
    """把异常写到本地日志，方便排查闪退（界面看不到控制台）。"""
    try:
        CACHE_DIR.mkdir(parents=True, exist_ok=True)
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(f"\n===== {datetime.now():%Y-%m-%d %H:%M:%S} =====\n{msg}\n")
    except Exception:
        pass


# ---------------------------------------------------------------------------
# 暖色护眼配色（无橙）：浅棕 / 米色 / 灰褐，暗色为暖棕灰
# ---------------------------------------------------------------------------
PALETTES = {
    "light": {
        "bg": "#FFFDF4", "card": "#FFFFFF", "border": "#F0E7C8",
        "text": "#4A4531", "muted": "#9C9370", "accent": "#C9A44C",
        "accent_hover": "#D9B55E", "accent_soft": "#FFF6D8",
        "input": "#FFFEFA", "list": "#FFFDF6", "selected": "#F7E9BC",
        "sel_text": "#7A6220", "progress": "#F2E9CC", "alt": "#FDFAF0",
        "check_bd": "#DEC98C", "primary_fg": "#4A4531",
    },
    "dark": {
        "bg": "#2E2C24", "card": "#3B382E", "border": "#5A5544",
        "text": "#F2EDDB", "muted": "#B3A98C", "accent": "#E8C977",
        "accent_hover": "#F5D98F", "accent_soft": "#4E4835",
        "input": "#454134", "list": "#352F26", "selected": "#5A4E30",
        "sel_text": "#F9EFCB", "progress": "#4E4835", "alt": "#352F26",
        "check_bd": "#9C8E5F", "primary_fg": "#2E2C24",
    },
}


def build_qss(p: dict) -> str:
    return f"""
QWidget#root {{ background: {p['bg']}; }}
QLabel#h1 {{ font: 700 22px 'Microsoft YaHei'; color: {p['accent']}; }}
QLabel#h2 {{ font: 11px 'Microsoft YaHei'; color: {p['muted']}; }}
QLabel#sec {{ font: 700 13px 'Microsoft YaHei'; color: {p['text']}; }}
QLabel#hint {{ font: 11px 'Microsoft YaHei'; color: {p['muted']}; }}
QLabel#result {{ font: 11px 'Microsoft YaHei'; color: {p['accent']}; }}
QLabel {{ color: {p['text']}; font: 12px 'Microsoft YaHei'; }}
QFrame#card {{ background: {p['card']}; border: 1px solid {p['border']}; border-radius: 14px; }}
QPushButton {{ font: 12px 'Microsoft YaHei'; color: {p['text']}; background: {p['accent_soft']};
              border: 1px solid {p['border']}; border-radius: 9px; padding: 6px 14px; }}
QPushButton:hover {{ background: {p['selected']}; border-color: {p['check_bd']}; }}
QPushButton:pressed {{ background: {p['selected']}; }}
QPushButton#primary {{ background: {p['accent']}; color: {p['primary_fg']};
                      font: 700 14px 'Microsoft YaHei'; border: none; border-radius: 11px; padding: 11px 26px; }}
QPushButton#primary:hover {{ background: {p['accent_hover']}; }}
QPushButton#primary:disabled {{ background: {p['border']}; color: {p['muted']}; }}
QPushButton#chip {{ padding: 5px 12px; border-radius: 16px; }}
QPushButton#chip:checked {{ background: {p['accent']}; color: {p['primary_fg']}; border-color: {p['accent']}; }}
QLineEdit, QComboBox, QDateEdit {{ background: {p['input']}; border: 1px solid {p['border']};
              border-radius: 9px; padding: 6px 10px; font: 12px 'Microsoft YaHei'; color: {p['text']}; }}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus {{ border-color: {p['accent']}; }}
QListWidget, QTableWidget {{ background: {p['list']}; border: 1px solid {p['border']}; border-radius: 10px;
              font: 12px 'Microsoft YaHei'; color: {p['text']}; padding: 4px; }}
QListWidget::item, QTableWidget::item {{ color: {p['text']}; border-radius: 7px; }}
QListWidget::item:selected {{ background: {p['selected']}; color: {p['sel_text']}; }}
QTableWidget::item:selected {{ background: {p['selected']}; color: {p['sel_text']}; }}
QListWidget::indicator {{ width: 16px; height: 16px; border: 1px solid {p['check_bd']};
                          border-radius: 5px; background: {p['input']}; }}
QListWidget::indicator:checked {{ background: {p['accent']}; border-color: {p['accent']}; }}
QCheckBox {{ font: 12px 'Microsoft YaHei'; color: {p['text']}; spacing: 7px; }}
QCheckBox::indicator {{ width: 16px; height: 16px; border-radius: 5px;
                        border: 1px solid {p['check_bd']}; background: {p['input']}; }}
QCheckBox::indicator:checked {{ background: {p['accent']}; border-color: {p['accent']}; }}
QProgressBar {{ border: none; border-radius: 7px; height: 8px; background: {p['progress']}; text-align: center; }}
QProgressBar::chunk {{ background: {p['accent']}; border-radius: 7px; }}
QScrollArea {{ border: none; background: transparent; }}
QScrollBar:vertical {{ background: transparent; width: 9px; margin: 3px; }}
QScrollBar::handle:vertical {{ background: {p['check_bd']}; border-radius: 4px; min-height: 30px; }}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
QRadioButton {{ font: 12px 'Microsoft YaHei'; color: {p['text']}; }}
QHeaderView::section {{ background: {p['accent_soft']}; color: {p['text']}; font: 700 12px 'Microsoft YaHei';
                        border: 1px solid {p['border']}; padding: 5px; }}
QMenu {{ background: {p['card']}; color: {p['text']}; }}
QMessageBox {{ background: {p['card']}; color: {p['text']}; }}
QCalendarWidget {{ background: {p['card']}; }}
QCalendarWidget QWidget {{ background: {p['card']}; color: {p['text']}; }}
QCalendarWidget QToolButton {{ color: {p['accent']}; background: {p['accent_soft']};
                               border: 1px solid {p['border']}; border-radius: 6px;
                               min-width: 26px; padding: 3px 6px; }}
QCalendarWidget QToolButton:hover {{ background: {p['selected']}; }}
QCalendarWidget QMenu {{ background: {p['card']}; color: {p['text']}; }}
QCalendarWidget QSpinBox {{ background: {p['input']}; color: {p['text']};
                            border: 1px solid {p['border']}; border-radius: 6px; }}
QCalendarWidget QAbstractItemView:enabled {{
    color: {p['text']}; background: {p['card']};
    selection-background-color: {p['accent']}; selection-color: {p['primary_fg']};
}}
QCalendarWidget QTableView {{ alternate-background-color: {p['alt']}; }}
"""


# ---------------------------------------------------------------------------
# 业务逻辑（后台线程，不碰 Qt）
# ---------------------------------------------------------------------------
def prepare(emit: Callable[[int, str], None], force: bool = False) -> dict:
    root = core.find_xwechat_root()
    if not root:
        raise RuntimeError("找不到微信数据目录（xwechat_files）。请确认已安装并登录电脑版微信 4.x。")
    accounts = core.list_accounts(root)
    if not accounts:
        raise RuntimeError("数据目录下没有账号目录。")
    emit(10, "扫描账号数据库…")
    all_dbs: list[dict] = []
    for acc in accounts:
        all_dbs.extend(core.collect_db_files(acc))
    emit(25, "检查数据库密钥…")
    cache_dir = core.default_cache_dir()
    ks = core.KeyStore(cache_dir / "keys.json")
    dbc = core.DecryptedDBCache(cache_dir / "dbcache")
    keys = core.ensure_keys(all_dbs, ks, quiet=True, force=force)
    if not keys:
        raise RuntimeError("没能从微信进程取到数据库密钥。请确认：微信已登录且保持运行；微信版本为 4.1.10.31+ / 4.2.x；若微信以管理员身份运行，本程序也要用管理员身份运行。")
    states = core.load_account_state(accounts, keys, dbc)
    emit(100, f"就绪：{len(accounts)} 个账号")
    return {"root": root, "states": states, "keys": keys, "dbc": dbc}


def load_groups(emit: Callable[[int, str], None], account_name: str) -> list[dict]:
    st = next((s for s in STATE["states"] if s["acc"]["name"] == account_name), None)
    if st is None or not st["logged_in"] or not st["contact_entry"]:
        return []
    ce = st["contact_entry"]
    p = STATE["dbc"].get(ce["key_id"], ce["path"], STATE["keys"][ce["key_id"]])
    if not p:
        raise RuntimeError(f"账号 {account_name} 的 contact.db 解密失败。")
    con = core.open_db(p)
    try:
        rows = con.execute(
            "SELECT username, COALESCE(nick_name,''), COALESCE(remark,'') FROM contact "
            "WHERE username LIKE '%@chatroom' AND (nick_name != '' OR remark != '') ORDER BY nick_name"
        ).fetchall()
    finally:
        con.close()
    emit(100, f"加载 {len(rows)} 个群")
    return [{"username": u, "name": (nick or remark).strip()} for u, nick, remark in rows]


def read_group_rows(st: dict, group: dict, start_ts: int, end_ts: int) -> list[dict]:
    keys, dbc = STATE["keys"], STATE["dbc"]
    username = group["username"]
    table = "Msg_" + __import__("hashlib").md5(username.encode("utf-8")).hexdigest()

    ce = st["contact_entry"]
    ccon = core.open_db(dbc.get(ce["key_id"], ce["path"], keys[ce["key_id"]]))
    contacts: dict[str, tuple[str, str]] = {}
    for u, nick, remark in ccon.execute("SELECT username, COALESCE(nick_name,''), COALESCE(remark,'') FROM contact"):
        contacts[u] = (nick.strip(), remark.strip())
    gnick: dict[str, str] = {}
    try:
        row = ccon.execute("SELECT ext_buffer FROM chat_room WHERE username=?", (username,)).fetchone()
        if row and row[0]:
            gnick = core.parse_room_nicknames(row[0])
    except Exception:
        pass
    ccon.close()

    msg_conns: list[Any] = []
    msg_con = None
    for me in st["msg_entries"]:
        khex = keys.get(me["key_id"])
        if not khex:
            continue
        path = dbc.get(me["key_id"], me["path"], khex)
        if not path:
            continue
        try:
            mc = core.open_db(path)
            mc.execute("SELECT 1 FROM sqlite_master LIMIT 1").fetchall()
        except Exception:
            continue
        msg_conns.append(mc)
        if core.locate_msg_table([mc], table):
            msg_con = mc
            break
    if msg_con is None:
        for mc in msg_conns:
            mc.close()
        return []

    raw = core.read_messages(msg_con, table, start_ts, end_ts)
    n2u = dict(msg_con.execute("SELECT rowid, user_name FROM Name2Id").fetchall())
    for mc in msg_conns:
        mc.close()

    out: list[dict] = []
    for m in raw:
        content = core.decompress_content(m["content"], m["ct"])
        wxid = n2u.get(m["real_sender_id"], "") or ""
        hint, body = core._strip_group_prefix(content, wxid)
        if not wxid:
            wxid = hint
        kind, text = core.summarize_message(m["local_type"], body)
        if wxid == username or not wxid:
            sender = "系统" if kind == "系统消息" else group["name"]
        else:
            nick, remark = contacts.get(wxid, ("", ""))
            sender = gnick.get(wxid, "") or remark or nick or wxid
        text = core.U2005_RE.sub(" ", text or "")
        text = core.XLSX_ILLEGAL_RE.sub("", text)
        sender = core.XLSX_ILLEGAL_RE.sub("", sender)
        out.append({
            "time_str": datetime.fromtimestamp(m["create_time"]).strftime("%Y-%m-%d %H:%M:%S"),
            "sender": sender,
            "kind": kind,
            "text": text[:30000],
        })
    return out


TUTOR_KEYWORDS = (
    "家教", "上门辅导", "今日新单", "新单汇总", "薪酬", "课费", "接单请",
    "【学生】", "【要求】", "【时间】", "简历", "大学生上门", "招老师", "找老师",
)


def apply_filters(rows: list[dict], f: dict) -> list[dict]:
    if f.get("only_text"):
        rows = [r for r in rows if r["kind"] == "文本"]
    if f.get("exclude_system"):
        rows = [r for r in rows if r["kind"] != "系统消息"]
    mode = f.get("tutor_mode", "all")
    if mode == "only":
        rows = [r for r in rows if any(k in r["text"] for k in TUTOR_KEYWORDS)]
    elif mode == "exclude":
        rows = [r for r in rows if not any(k in r["text"] for k in TUTOR_KEYWORDS)]
    kw = [k.strip() for k in f.get("keyword", "").split(",") if k.strip()]
    if kw:
        if f.get("keyword_mode") == "exclude":
            rows = [r for r in rows if not any(k in r["text"] for k in kw)]
        else:
            rows = [r for r in rows if any(k in r["text"] for k in kw)]
    return rows


def build_periods(payload: dict) -> list[tuple[int, int, str, str]]:
    """把选择的日期与自定义区间统一成 (start_ts, end_ts, label, sheet_tag) 列表。

    - payload["dates"]: ["YYYY-MM-DD", ...] 单日（含原来的默认值）
    - payload["date_ranges"]: [{"start": "YYYY-MM-DD", "end": "YYYY-MM-DD"}, ...] 自定义区间
    """
    periods: list[tuple[int, int, str, str]] = []
    for d in payload.get("dates", []):
        dt = datetime.strptime(d, "%Y-%m-%d")
        periods.append((int(dt.timestamp()), int((dt + timedelta(days=1)).timestamp()), d, d[5:]))
    for rg in payload.get("date_ranges", []):
        s = datetime.strptime(rg["start"], "%Y-%m-%d")
        e = datetime.strptime(rg["end"], "%Y-%m-%d")
        if e < s:
            raise RuntimeError(f"自定义区间结束日期早于开始日期：{rg['start']} ~ {rg['end']}")
        end_exclusive = int((e + timedelta(days=1)).timestamp())  # 含结束当天
        label = f"{rg['start']} ~ {rg['end']}"
        periods.append((int(s.timestamp()), end_exclusive, label, f"{rg['start'][5:]}_{rg['end'][5:]}"))
    # 去重（同一天既在单日又在区间里时只留一个）
    seen: set[tuple[int, int]] = set()
    uniq = []
    for p in periods:
        if (p[0], p[1]) not in seen:
            seen.add((p[0], p[1]))
            uniq.append(p)
    return uniq


def collect_rows(emit: Callable[[int, str], None], payload: dict, for_preview: bool = False) -> list[dict]:
    st = next((s for s in STATE["states"] if s["acc"]["name"] == payload["account"]), None)
    if st is None:
        raise RuntimeError("所选微信实例已失效，请重新扫描。")
    groups, periods = payload["groups"], build_periods(payload)
    total = len(groups) * len(periods)
    all_rows: list[dict] = []
    cnt = 0
    for start_ts, end_ts, label, _tag in periods:
        for g in groups:
            cnt += 1
            emit(int(10 + 75 * cnt / max(1, total)), f"读取 {g['name']} · {label}")
            rows = apply_filters(read_group_rows(st, g, start_ts, end_ts), payload["filters"])
            for r in rows:
                r2 = dict(r)
                if for_preview:
                    r2["group"] = g["name"]
                    r2["date"] = label
                all_rows.append(r2)
    emit(90, f"已读取 {len(all_rows)} 条消息")
    return all_rows


def write_sheet(ws, rows: list[dict], title: str) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    ws.title = title[:31]
    ws.sheet_properties.tabColor = "C9A44C"
    headers = ["序号", "时间", "发送者", "类型", "内容"]
    widths = [6, 20, 24, 12, 90]
    header_fill = PatternFill("solid", fgColor="FFF6D8")
    header_font = Font(name="微软雅黑", size=10, bold=True, color="7A6220")
    body_font = Font(name="微软雅黑", size=10, color="4A4531")
    alt_fill = PatternFill("solid", fgColor="FDFAF0")
    thin = Side(style="thin", color="F0E7C8")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for i, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=1, column=i, value=h)
        c.fill, c.font, c.border = header_fill, header_font, border
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 24
    for idx, m in enumerate(rows, 1):
        r = idx + 1
        for ci, v in enumerate([idx, m["time_str"], m["sender"], m["kind"], m["text"]], 1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font, c.border = body_font, border
            c.alignment = Alignment(horizontal="center" if ci in (1, 2, 4) else "left", vertical="top", wrap_text=True)
            if idx % 2 == 0:
                c.fill = alt_fill
        ws.row_dimensions[r].height = core._est_row_height(str(m["text"] or ""))
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:E{len(rows) + 1}"


def export_excel_multi(sheets: list[dict], out: Path) -> None:
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    used: set[str] = set()
    for sh in sheets:
        title = core.safe_sheet_title(sh["name"])
        base = title
        i = 2
        while title in used:
            title = f"{base[:27]}_{i}"
            i += 1
        used.add(title)
        write_sheet(wb.create_sheet(), sh["rows"], title)
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = str(out) + ".tmp"
    wb.save(tmp)
    os.replace(tmp, out)


def run_export(emit: Callable[[int, str], None], payload: dict) -> dict:
    st = next((s for s in STATE["states"] if s["acc"]["name"] == payload["account"]), None)
    if st is None:
        raise RuntimeError("所选微信实例已失效，请重新扫描。")
    groups, periods = payload["groups"], build_periods(payload)
    sheets: list[dict] = []
    grand = 0
    total = len(groups) * len(periods)
    for start_ts, end_ts, label, tag in periods:
        for g in groups:
            emit(int(30 + 60 * (len(sheets) + 1) / max(1, total)), f"读取 {g['name']} · {label}")
            rows = apply_filters(read_group_rows(st, g, start_ts, end_ts), payload["filters"])
            grand += len(rows)
            sheets.append({"name": f"{core.safe_filename(g['name'])[:24]}_{tag}", "rows": rows})
    emit(96, "生成 Excel…")
    out = APP_DIR / f"微信聊天记录_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    export_excel_multi(sheets, out)
    emit(100, "完成")
    return {"path": str(out), "sheets": len(sheets), "messages": grand}


def run_preview(emit: Callable[[int, str], None], payload: dict) -> list[dict]:
    return collect_rows(emit, payload, for_preview=True)


def run_upload_read(emit: Callable[[int, str], None], payload: dict) -> list[dict]:
    """读取勾选群+日期的消息，供上传预览（不提交）。"""
    p = dict(payload)
    p["filters"] = {"tutor_mode": "only", "only_text": True, "exclude_system": True}  # 仅家教单文本
    return collect_rows(emit, p, for_preview=True)


def run_upload(emit: Callable[[int, str], None], orders: list[str]) -> dict:
    """后台批量录入（直接发布）。"""
    return api91.submit_all(orders, emit)


class Worker(QThread):
    progress = Signal(int, str)
    ok = Signal(object)
    fail = Signal(str)

    def __init__(self, fn: Callable, *args, parent=None):
        super().__init__(parent)
        self.fn, self.args = fn, args

    def run(self):
        try:
            self.ok.emit(self.fn(self.progress.emit, *self.args))
        except Exception:
            err = traceback.format_exc()
            log_error(f"[{self.fn.__name__}] {err}")
            self.fail.emit(err)


# ---------------------------------------------------------------------------
# 记录浏览窗口
# ---------------------------------------------------------------------------
class PreviewDialog(QDialog):
    def __init__(self, rows: list[dict], palette: dict, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"聊天记录浏览 · 共 {len(rows)} 条")
        self.resize(1120, 720)
        self.setStyleSheet(build_qss(palette))
        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        info = QLabel(f"共 {len(rows)} 条消息（按时间排序）　·　双击单元格可复制内容")
        info.setObjectName("hint")
        top.addWidget(info, 1)
        btn_close = QPushButton("关闭")
        btn_close.clicked.connect(self.close)
        top.addWidget(btn_close)
        lay.addLayout(top)

        self.table = QTableWidget()
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels(["时间", "群聊", "日期", "发送者", "类型", "内容"])
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        self.table.itemDoubleClicked.connect(self.copy_cell)
        lay.addWidget(self.table, 1)

        rows = sorted(rows, key=lambda r: r["time_str"])
        self.table.setRowCount(len(rows))
        for i, r in enumerate(rows):
            vals = [r.get("time_str", ""), r.get("group", ""), r.get("date", ""),
                    r.get("sender", ""), r.get("kind", ""), r.get("text", "")]
            for c, v in enumerate(vals):
                item = QTableWidgetItem(str(v))
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.table.setItem(i, c, item)
        header = self.table.horizontalHeader()
        for c, w in enumerate((150, 170, 95, 130, 90, 620)):
            header.resizeSection(c, w)
        header.setStretchLastSection(True)

    def copy_cell(self, item: QTableWidgetItem):
        clipboard = QApplication.clipboard()
        if clipboard:
            clipboard.setText(item.text())


# ---------------------------------------------------------------------------
# 家教91 设置 / 上传预览
# ---------------------------------------------------------------------------
class JSettingDialog(QDialog):
    def __init__(self, palette: dict, parent=None):
        super().__init__(parent)
        self.setWindowTitle("家教91 接口设置")
        self.resize(600, 220)
        self.setStyleSheet(build_qss(palette))
        lay = QVBoxLayout(self)
        cfg = api91.load_config()
        row = QHBoxLayout()
        row.addWidget(QLabel("接口地址："))
        self.base_edit = QLineEdit(cfg["base_url"])
        row.addWidget(self.base_edit, 1)
        lay.addLayout(row)
        row = QHBoxLayout()
        row.addWidget(QLabel("密钥："))
        self.key_edit = QLineEdit(cfg["api_key"])
        self.key_edit.setEchoMode(QLineEdit.Password)
        row.addWidget(self.key_edit, 1)
        lay.addLayout(row)
        hint = QLabel("录入一次即自动保存到本机，下次打开自动回填；只存本机 %LOCALAPPDATA%\\wx-group-export\\jiajiao91.json，不进仓库。")
        hint.setObjectName("hint")
        lay.addWidget(hint)
        row = QHBoxLayout()
        btn_test = QPushButton("测试连接")
        btn_test.clicked.connect(self.test)
        btn_save = QPushButton("保存")
        btn_save.clicked.connect(self.save)
        btn_close = QPushButton("关闭")
        btn_close.clicked.connect(self.close)
        row.addWidget(btn_test)
        row.addWidget(btn_save)
        row.addWidget(btn_close)
        row.addStretch(1)
        lay.addLayout(row)
        self.status = QLabel("")
        self.status.setObjectName("hint")
        lay.addWidget(self.status)

    def save(self):
        api91.save_config(self.base_edit.text().strip() or api91.DEFAULT_BASE, self.key_edit.text().strip())
        self.status.setText("已保存到本地配置文件。")

    def closeEvent(self, event):
        """关闭时自动保存（录入一次即永久保存，不必点保存按钮）。"""
        try:
            cfg = api91.load_config()
            new_base = self.base_edit.text().strip() or api91.DEFAULT_BASE
            new_key = self.key_edit.text().strip()
            if new_base != cfg["base_url"] or new_key != cfg["api_key"]:
                api91.save_config(new_base, new_key)
        except Exception:
            pass
        super().closeEvent(event)

    def test(self):
        self.save()
        try:
            r = api91.check_connection()
            self.status.setText(f"连接成功，系统当前有 {r['total']} 条有效渠道订单。")
        except Exception as e:
            self.status.setText(f"连接失败：{e}")


class UploadDialog(QDialog):
    """预览并勾选要上传的家教单原文；确认后批量录入（直接发布）。"""

    def __init__(self, rows: list[dict], palette: dict, parent=None):
        super().__init__(parent)
        self.setWindowTitle("上传到家教91 · 选择订单原文")
        self.resize(1100, 760)
        self.setStyleSheet(build_qss(palette))
        lay = QVBoxLayout(self)
        tip = QLabel("勾选要录入的订单原文（可直接双击单元格修改）。提交后订单会**直接发布**，无预览审核。")
        tip.setObjectName("hint")
        lay.addWidget(tip)

        self.table = QTableWidget()
        self.table.setColumnCount(5)
        self.table.setHorizontalHeaderLabels(["选", "群聊", "时间", "发送者", "订单原文（可编辑）"])
        self.table.verticalHeader().setVisible(False)
        lay.addWidget(self.table, 1)

        # 只放文本类且非系统消息；联系方式本地预提示
        self.candidates = [r for r in rows if r.get("kind") == "文本" and r.get("text")]
        self.table.setRowCount(len(self.candidates))
        for i, r in enumerate(self.candidates):
            chk = QTableWidgetItem()
            chk.setFlags(chk.flags() | Qt.ItemIsUserCheckable)
            chk.setCheckState(Qt.Checked)
            self.table.setItem(i, 0, chk)
            for c, v in enumerate((r.get("group", ""), r.get("time_str", ""), r.get("sender", "")), 1):
                it = QTableWidgetItem(str(v))
                it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                self.table.setItem(i, c, it)
            text_item = QTableWidgetItem(r["text"])
            if api91.has_contact(r["text"]):
                text_item.setToolTip("疑似含联系方式，系统可能拒绝该条")
            self.table.setItem(i, 4, text_item)
        header = self.table.horizontalHeader()
        for c, w in enumerate((40, 150, 150, 130, 620)):
            header.resizeSection(c, w)
        header.setStretchLastSection(True)

        row = QHBoxLayout()
        btn_all = QPushButton("全选")
        btn_all.clicked.connect(lambda: self.toggle_all(True))
        btn_none = QPushButton("全不选")
        btn_none.clicked.connect(lambda: self.toggle_all(False))
        row.addWidget(btn_all)
        row.addWidget(btn_none)
        row.addStretch(1)
        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        row.addWidget(btn_cancel)
        self.btn_ok = QPushButton("确认上传")
        self.btn_ok.setObjectName("primary")
        self.btn_ok.clicked.connect(self.accept)
        row.addWidget(self.btn_ok)
        lay.addLayout(row)

    def toggle_all(self, on: bool):
        for i in range(self.table.rowCount()):
            self.table.item(i, 0).setCheckState(Qt.Checked if on else Qt.Unchecked)

    def selected_orders(self) -> list[str]:
        out = []
        for i in range(self.table.rowCount()):
            if self.table.item(i, 0).checkState() == Qt.Checked:
                it = self.table.item(i, 4)
                text = it.text().strip() if it else ""
                if text:
                    out.append(text)
        return out


# ---------------------------------------------------------------------------
# 主窗口
# ---------------------------------------------------------------------------
def card(title: str, hint: str = "") -> tuple[QFrame, QVBoxLayout]:
    f = QFrame()
    f.setObjectName("card")
    lay = QVBoxLayout(f)
    lay.setContentsMargins(16, 13, 16, 14)
    lay.setSpacing(9)
    h = QLabel(title)
    h.setObjectName("sec")
    lay.addWidget(h)
    if hint:
        t = QLabel(hint)
        t.setObjectName("hint")
        lay.addWidget(t)
    return f, lay


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("微信聊天记录导出")
        self.resize(1020, 940)
        self.setMinimumWidth(780)
        self.theme = self.load_theme()
        QApplication.instance().setStyleSheet(build_qss(PALETTES[self.theme]))
        self.worker: Worker | None = None
        self.groups: list[dict] = []
        self.checked_groups: set[str] = set()
        self.init_ui()
        QTimer.singleShot(120, self.scan_accounts)

    # ---------- 主题 ----------
    def load_theme(self) -> str:
        try:
            if THEME_FILE.exists() and THEME_FILE.read_text(encoding="utf-8").strip() == "dark":
                return "dark"
        except Exception:
            pass
        return "light"

    def save_theme(self):
        try:
            THEME_FILE.parent.mkdir(parents=True, exist_ok=True)
            THEME_FILE.write_text(self.theme, encoding="utf-8")
        except Exception:
            pass

    def apply_theme(self, theme: str):
        self.theme = theme
        QApplication.instance().setStyleSheet(build_qss(PALETTES[theme]))
        self.btn_theme.setText("☾ 夜间" if theme == "light" else "☀ 白天")
        self.save_theme()

    def toggle_theme(self):
        self.apply_theme("dark" if self.theme == "light" else "light")

    # ---------- UI ----------
    def init_ui(self):
        root = QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        outer.setContentsMargins(22, 18, 22, 16)
        outer.setSpacing(12)

        head = QHBoxLayout()
        title = QLabel("微信聊天记录导出")
        title.setObjectName("h1")
        sub = QLabel("选择实例和群 → 选日期 → 设过滤 → 浏览 / 导出 Excel")
        sub.setObjectName("h2")
        head.addWidget(title)
        head.addSpacing(14)
        head.addWidget(sub)
        head.addStretch(1)
        self.btn_theme = QPushButton("☾ 夜间" if self.theme == "light" else "☀ 白天")
        self.btn_theme.setObjectName("chip")
        self.btn_theme.clicked.connect(self.toggle_theme)
        head.addWidget(self.btn_theme)
        btn_setting = QPushButton("家教91设置")
        btn_setting.clicked.connect(self.open_setting)
        head.addWidget(btn_setting)
        outer.addLayout(head)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        inner = QWidget()
        inner.setObjectName("root")
        lay = QVBoxLayout(inner)
        lay.setContentsMargins(2, 2, 8, 2)
        lay.setSpacing(12)
        scroll.setWidget(inner)
        outer.addWidget(scroll, 1)

        # ① 实例：列表展示全部账号（修复"只看到一个"的观感）
        c1, l1 = card("① 选择微信实例", "仅显示已登录的微信；切换实例后群列表自动联动")
        self.account_list = QListWidget()
        self.account_list.setSelectionMode(QAbstractItemView.SingleSelection)
        self.account_list.setFixedHeight(96)
        self.account_list.itemSelectionChanged.connect(self.on_account_changed)
        l1.addWidget(self.account_list)
        row = QHBoxLayout()
        btn_rescan = QPushButton("重新扫描")
        btn_rescan.clicked.connect(self.rescan_forced)
        row.addWidget(btn_rescan)
        row.addStretch(1)
        l1.addLayout(row)
        lay.addWidget(c1)

        # ② 群
        c2, l2 = card("② 选择微信群", "输入群名搜索，可多选；切换实例后自动联动")
        row = QHBoxLayout()
        self.group_search = QLineEdit()
        self.group_search.setPlaceholderText("输入群名搜索…")
        self.group_search.textChanged.connect(self.render_groups)
        self.btn_all = QPushButton("全选")
        self.btn_none = QPushButton("清空")
        self.btn_all.clicked.connect(lambda: self.toggle_all_groups(True))
        self.btn_none.clicked.connect(lambda: self.toggle_all_groups(False))
        row.addWidget(self.group_search, 1)
        row.addWidget(self.btn_all)
        row.addWidget(self.btn_none)
        l2.addLayout(row)
        self.group_list = QListWidget()
        self.group_list.setSelectionMode(QAbstractItemView.NoSelection)
        self.group_list.setFixedHeight(180)
        self.group_list.itemChanged.connect(self.on_group_toggle)
        l2.addWidget(self.group_list)
        lay.addWidget(c2)

        # ③ 日期
        c3, l3 = card("③ 选择日期", "默认今天；快捷项可多选，自定义区间含起止当天")
        # 两行的标签统一宽度，保证内容左边缘对齐
        LABEL_W = 78
        # 第一行：快捷 chip（可多选，选中高亮）
        row = QHBoxLayout()
        lb = QLabel("快捷：")
        lb.setFixedWidth(LABEL_W)
        row.addWidget(lb)
        self.quick_buttons: dict[str, QPushButton] = {}
        for key, text in (("today", "今天"), ("yesterday", "昨天"), ("d3", "近3天"), ("d7", "近7天")):
            b = QPushButton(text)
            b.setObjectName("chip")
            b.setCheckable(True)
            b.setFixedWidth(64)
            b.clicked.connect(self.refresh_actions)
            self.quick_buttons[key] = b
            row.addWidget(b)
        row.addStretch(1)
        l3.addLayout(row)
        # 第二行：自定义时间区间（与第一行从同一 x 开始）
        row = QHBoxLayout()
        lb = QLabel("自定义区间：")
        lb.setFixedWidth(LABEL_W)
        row.addWidget(lb)
        self.date_edit = QDateEdit()
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDisplayFormat("yyyy-MM-dd")
        self.date_edit.setDate(QDate.currentDate())
        self.date_edit.setFixedWidth(120)
        row.addWidget(self.date_edit)
        sep = QLabel("～")
        sep.setAlignment(Qt.AlignCenter)
        sep.setFixedWidth(16)
        row.addWidget(sep)
        self.range_end = QDateEdit()
        self.range_end.setCalendarPopup(True)
        self.range_end.setDisplayFormat("yyyy-MM-dd")
        self.range_end.setDate(QDate.currentDate())
        self.range_end.setFixedWidth(120)
        row.addWidget(self.range_end)
        b_add = QPushButton("添加区间")
        b_add.clicked.connect(self.add_range)
        row.addWidget(b_add)
        row.addStretch(1)
        l3.addLayout(row)
        # 已添加的区间（小 chip，可删除）
        self.range_area = QHBoxLayout()
        self.range_area.setContentsMargins(LABEL_W, 0, 0, 0)  # 与上面两行内容对齐
        l3.addLayout(self.range_area)
        self.selected_ranges: list[dict] = []
        lay.addWidget(c3)

        # ④ 过滤
        c4, l4 = card("④ 过滤规则（不选 = 全部导出）", "按消息内容过滤，可叠加")
        row = QHBoxLayout()
        row.addWidget(QLabel("家教单："))
        self.tutor_group = QButtonGroup(self)
        self.tutor_group.setExclusive(True)
        for key, text in (("all", "不过滤"), ("only", "仅家教单"), ("exclude", "排除家教单")):
            b = QPushButton(text)
            b.setObjectName("chip")
            b.setCheckable(True)
            b.setChecked(key == "all")
            self.tutor_group.addButton(b)
            b.setProperty("mode", key)
            row.addWidget(b)
        row.addStretch(1)
        l4.addLayout(row)
        row = QHBoxLayout()
        self.cb_only_text = QCheckBox("仅文本消息")
        self.cb_no_system = QCheckBox("排除系统消息")
        row.addWidget(self.cb_only_text)
        row.addWidget(self.cb_no_system)
        row.addStretch(1)
        l4.addLayout(row)
        row = QHBoxLayout()
        self.kw_mode = QComboBox()
        self.kw_mode.addItems(["包含关键词", "排除关键词"])
        self.kw_mode.setFixedWidth(120)
        self.kw_edit = QLineEdit()
        self.kw_edit.setPlaceholderText("关键词，用逗号分隔（如：数学, 深圳）")
        row.addWidget(self.kw_mode)
        row.addWidget(self.kw_edit, 1)
        l4.addLayout(row)
        lay.addWidget(c4)

        # 底部
        footer = QHBoxLayout()
        self.status = QLabel("准备中…")
        self.status.setObjectName("hint")
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFixedWidth(150)
        footer.addWidget(self.status, 1)
        footer.addWidget(self.progress)
        self.btn_preview = QPushButton("浏览记录")
        self.btn_preview.setEnabled(False)
        self.btn_preview.clicked.connect(self.start_preview)
        footer.addWidget(self.btn_preview)
        self.btn_export = QPushButton("开始导出")
        self.btn_export.setObjectName("primary")
        self.btn_export.setEnabled(False)
        self.btn_export.clicked.connect(self.start_export)
        footer.addWidget(self.btn_export)
        self.btn_upload = QPushButton("上传到家教91")
        self.btn_upload.setEnabled(False)
        self.btn_upload.clicked.connect(self.start_upload)
        footer.addWidget(self.btn_upload)
        btn_dir = QPushButton("打开输出目录")
        btn_dir.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(str(APP_DIR))))
        footer.addWidget(btn_dir)
        outer.addLayout(footer)
        self.result_label = QLabel(f"导出文件将保存到：{APP_DIR}　（exe 同目录）")
        self.result_label.setObjectName("result")
        self.result_label.setWordWrap(True)
        outer.addWidget(self.result_label)
        self.quick_buttons["today"].setChecked(True)  # 默认今天

    # ---------- 状态 ----------
    def can_act(self) -> bool:
        has_date = bool(self.checked_dates() or self.checked_ranges())
        return bool(self.groups and self.checked_groups and has_date and
                    not (self.worker and self.worker.isRunning()))

    def refresh_actions(self):
        ok = self.can_act()
        self.btn_preview.setEnabled(ok)
        self.btn_export.setEnabled(ok)
        self.btn_upload.setEnabled(ok and bool(api91.load_config()["api_key"]))

    def busy(self, on: bool, msg: str = ""):
        self.btn_preview.setEnabled(not on and self.can_act())
        self.btn_export.setEnabled(not on and self.can_act())
        self.btn_upload.setEnabled(not on and self.can_act() and bool(api91.load_config()["api_key"]))
        for w in (self.btn_all, self.btn_none, self.account_list, self.btn_theme):
            w.setEnabled(not on)
        if msg:
            self.status.setText(msg)

    def checked_dates(self) -> list[str]:
        """快捷 chip 展开成具体日期（含今天/昨天/近3天/近7天，去重）。"""
        today = datetime.now().date()
        days: set[str] = set()
        if self.quick_buttons["today"].isChecked():
            days.add(today.isoformat())
        if self.quick_buttons["yesterday"].isChecked():
            days.add((today - timedelta(days=1)).isoformat())
        if self.quick_buttons["d3"].isChecked():
            days.update((today - timedelta(days=i)).isoformat() for i in range(3))
        if self.quick_buttons["d7"].isChecked():
            days.update((today - timedelta(days=i)).isoformat() for i in range(7))
        return sorted(days)

    def checked_ranges(self) -> list[dict]:
        """已添加的自定义区间。"""
        return list(self.selected_ranges)

    def current_account(self) -> str:
        items = self.account_list.selectedItems()
        return items[0].data(Qt.UserRole) if items else ""

    # ---------- 扫描 / 联动 ----------
    def scan_accounts(self, force: bool = False):
        if self.worker and self.worker.isRunning():
            return
        self.busy(True, "正在扫描微信账号与密钥…（首次约 10～30 秒）")
        self.progress.setValue(0)
        self.worker = Worker(prepare, force)
        self.worker.progress.connect(lambda p, m: (self.progress.setValue(p), self.status.setText(m)))
        self.worker.ok.connect(self.on_scanned)
        self.worker.fail.connect(self.on_failed)
        self.worker.start()

    def rescan_forced(self):
        """用户点「重新扫描」：清掉 miss 缓存强制重扫，解决实例识别不全的问题。"""
        self.scan_accounts(force=True)

    def on_scanned(self, data: dict):
        self.worker = None
        STATE.update(data)
        self.account_list.clear()
        # 只展示已登录的微信实例；未登录的账号目录直接剔除，不出现在列表里
        logged = [st for st in data["states"] if st["logged_in"]]
        for st in logged:
            acc = st["acc"]
            item = QListWidgetItem(f"{acc['wxid']}　{acc['name']}")
            item.setData(Qt.UserRole, acc["name"])
            item.setToolTip(f"账号目录：{acc['name']}")
            self.account_list.addItem(item)
        if self.account_list.count() == 0:
            self.on_failed("没有找到已登录的微信实例。请先在电脑上登录微信（4.x），并保持运行。")
            return
        self.account_list.setCurrentRow(0)
        skipped = len(data["states"]) - len(logged)
        tip = f"就绪：{len(logged)} 个已登录微信" + (f"（已剔除 {skipped} 个未登录账号）" if skipped else "")
        self.busy(False, tip)

    def on_account_changed(self):
        name = self.current_account()
        if not name or not STATE["states"]:
            return
        if self.worker and self.worker.isRunning():
            return
        self.busy(True, "正在加载群列表…")
        self.progress.setValue(0)
        self.worker = Worker(load_groups, name)
        self.worker.progress.connect(lambda p, m: self.status.setText(m))
        self.worker.ok.connect(self.on_groups_loaded)
        self.worker.fail.connect(self.on_failed)
        self.worker.start()

    def on_groups_loaded(self, groups: list[dict]):
        self.worker = None
        self.groups = groups
        self.checked_groups.clear()
        self.render_groups()
        self.busy(False, f"已加载 {len(groups)} 个群，默认未选中")

    def render_groups(self):
        kw = self.group_search.text().strip()
        shown = [g for g in self.groups if not kw or kw in g["name"]]
        self.group_list.clear()
        for g in shown:
            item = QListWidgetItem(g["name"])
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Checked if g["username"] in self.checked_groups else Qt.Unchecked)
            item.setData(Qt.UserRole, g["username"])
            self.group_list.addItem(item)
        self.refresh_actions()

    def on_group_toggle(self, item: QListWidgetItem):
        u = item.data(Qt.UserRole)
        if item.checkState() == Qt.Checked:
            self.checked_groups.add(u)
        else:
            self.checked_groups.discard(u)
        self.refresh_actions()

    def toggle_all_groups(self, on: bool):
        for i in range(self.group_list.count()):
            self.group_list.item(i).setCheckState(Qt.Checked if on else Qt.Unchecked)

    def add_range(self):
        """添加自定义区间（含起止当天），显示为可删除的小 chip。"""
        s = self.date_edit.date().toString("yyyy-MM-dd")
        e = self.range_end.date().toString("yyyy-MM-dd")
        if e < s:
            QMessageBox.warning(self, "提示", "结束日期不能早于开始日期。")
            return
        rg = {"start": s, "end": e}
        if rg not in self.selected_ranges:
            self.selected_ranges.append(rg)
        self.render_ranges()
        self.refresh_actions()

    def remove_range(self, rg: dict):
        self.selected_ranges = [r for r in self.selected_ranges if r != rg]
        self.render_ranges()
        self.refresh_actions()

    def render_ranges(self):
        while self.range_area.count():
            item = self.range_area.takeAt(0)
            w = item.widget()
            if w:
                w.deleteLater()
        for rg in self.selected_ranges:
            label = QPushButton(f"区间 {rg['start']} ～ {rg['end']}  ×")
            label.setObjectName("chip")
            label.setToolTip("点击移除该区间")
            label.clicked.connect(lambda _=False, r=rg: self.remove_range(r))
            self.range_area.addWidget(label)
        self.range_area.addStretch(1)

    def build_payload(self) -> dict | None:
        groups = [g for g in self.groups if g["username"] in self.checked_groups]
        if not groups:
            QMessageBox.warning(self, "提示", "请先选择至少一个微信群。")
            return None
        dates = self.checked_dates()
        ranges = self.checked_ranges()
        if not dates and not ranges:
            QMessageBox.warning(self, "提示", "请至少选择一个日期或自定义区间。")
            return None
        mode = next((b.property("mode") for b in self.tutor_group.buttons() if b.isChecked()), "all")
        return {
            "account": self.current_account(),
            "groups": groups,
            "dates": dates,
            "date_ranges": ranges,
            "filters": {
                "tutor_mode": mode,
                "only_text": self.cb_only_text.isChecked(),
                "exclude_system": self.cb_no_system.isChecked(),
                "keyword": self.kw_edit.text(),
                "keyword_mode": "exclude" if self.kw_mode.currentIndex() == 1 else "include",
            },
        }

    # ---------- 浏览 / 导出 ----------
    def start_preview(self):
        payload = self.build_payload()
        if not payload:
            return
        self.busy(True, "正在读取聊天记录用于浏览…")
        self.progress.setValue(10)
        self.worker = Worker(run_preview, payload)
        self.worker.progress.connect(lambda p, m: (self.progress.setValue(p), self.status.setText(m)))
        self.worker.ok.connect(self.on_previewed)
        self.worker.fail.connect(self.on_failed)
        self.worker.start()

    def on_previewed(self, rows: list[dict]):
        self.worker = None
        self.busy(False, f"已读取 {len(rows)} 条消息")
        self.progress.setValue(100)
        dlg = PreviewDialog(rows, PALETTES[self.theme], self)
        dlg.exec()

    def start_export(self):
        payload = self.build_payload()
        if not payload:
            return
        self.result_label.setText("正在导出，请稍候…")
        self.busy(True, "正在导出…")
        self.progress.setValue(20)
        self.worker = Worker(run_export, payload)
        self.worker.progress.connect(lambda p, m: (self.progress.setValue(p), self.status.setText(m)))
        self.worker.ok.connect(self.on_exported)
        self.worker.fail.connect(self.on_failed)
        self.worker.start()

    def on_exported(self, res: dict):
        self.worker = None
        self.busy(False, "导出完成")
        self.progress.setValue(100)
        path = res["path"]
        name = Path(path).name
        self.result_label.setText(f"已导出：{name}\n完整路径：{path}")
        box = QMessageBox(self)
        box.setWindowTitle("导出完成")
        box.setText(f"文件名：{name}\n路径：{path}\n\n工作表 {res['sheets']} 个，共 {res['messages']} 条消息。")
        b_open = box.addButton("打开所在目录", QMessageBox.ActionRole)
        box.addButton("好的", QMessageBox.AcceptRole)
        box.exec()
        if box.clickedButton() is b_open:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(APP_DIR)))

    # ---------- 家教91 上传 ----------
    def open_setting(self):
        dlg = JSettingDialog(PALETTES[self.theme], self)
        dlg.exec()
        self.refresh_actions()

    def start_upload(self):
        payload = self.build_payload()
        if not payload:
            return
        self.busy(True, "正在读取家教单用于上传预览…")
        self.progress.setValue(10)
        self.worker = Worker(run_upload_read, payload)
        self.worker.progress.connect(lambda p, m: (self.progress.setValue(p), self.status.setText(m)))
        self.worker.ok.connect(self.on_upload_read)
        self.worker.fail.connect(self.on_failed)
        self.worker.start()

    def on_upload_read(self, rows: list[dict]):
        self.worker = None
        self.busy(False, f"已读取 {len(rows)} 条家教单")
        self.progress.setValue(100)
        if not rows:
            QMessageBox.information(self, "提示", "所选范围没有识别到家教单。")
            return
        dlg = UploadDialog(rows, PALETTES[self.theme], self)
        if dlg.exec() != QDialog.Accepted:
            return
        orders = dlg.selected_orders()
        if not orders:
            return
        ans = QMessageBox.question(
            self, "确认上传",
            f"将向家教91系统提交 {len(orders)} 条订单原文。\n\n"
            "订单会直接发布，没有预览或审核环节；重复单会自动跳过。\n"
            "确认继续？",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
        )
        if ans != QMessageBox.Yes:
            return
        self.busy(True, "正在上传到家教91…")
        self.progress.setValue(10)
        self.worker = Worker(run_upload, orders)
        self.worker.progress.connect(lambda p, m: (self.progress.setValue(p), self.status.setText(m)))
        self.worker.ok.connect(self.on_uploaded)
        self.worker.fail.connect(self.on_failed)
        self.worker.start()

    def on_uploaded(self, stats: dict):
        self.worker = None
        self.busy(False, "上传完成")
        self.progress.setValue(100)
        fails = [d for d in stats["details"] if d["status"] == "failed"]
        msg = (f"新增 {stats['created']} 条 · 重复跳过 {stats['duplicate']} 条 · 失败 {stats['failed']} 条")
        if fails:
            lines = []
            for d in fails[:8]:
                miss = ("，缺：" + "、".join(d["missing"])) if d["missing"] else ""
                lines.append(f"#{d['index']} {d['error']}{miss}\n  {d['text'][:80]}")
            msg += "\n\n失败明细（前 8 条）：\n" + "\n".join(lines)
        self.status.setText(msg)
        QMessageBox.information(self, "上传完成", msg)

    def on_failed(self, msg: str):
        self.worker = None
        self.busy(False, "出错")
        self.progress.setValue(0)
        QMessageBox.critical(self, "出错了", msg[:1500])


def selftest() -> int:
    def emit(p, m):
        print(f"[{p:3d}%] {m}", flush=True)
    data = prepare(emit)
    STATE.update(data)
    for st in data["states"]:
        if not st["logged_in"]:
            continue
        groups = load_groups(emit, st["acc"]["name"])
        if not groups:
            continue
        today = datetime.now().strftime("%Y-%m-%d")
        payload = {"account": st["acc"]["name"], "groups": groups[:1],
                   "dates": [today], "filters": {"tutor_mode": "all"}}
        rows = run_preview(emit, payload)
        print("preview rows:", len(rows), flush=True)
        res = run_export(emit, payload)
        print("SELFTEST OK:", res, flush=True)
        return 0
    print("SELFTEST FAILED: no logged-in account", flush=True)
    return 1


def make_splash() -> QSplashScreen:
    """启动画面：告诉用户程序正在启动，避免误以为卡死。"""
    pix = QPixmap(420, 150)
    pix.fill(QColor("#FFFDF4"))
    p = QPainter(pix)
    p.fillRect(0, 0, 420, 6, QBrush(QColor("#C9A44C")))
    p.setPen(QColor("#C9A44C"))
    p.setFont(QFont("Microsoft YaHei", 20, QFont.Bold))
    p.drawText(24, 62, "微信聊天记录导出")
    p.setPen(QColor("#9C9370"))
    p.setFont(QFont("Microsoft YaHei", 11))
    p.drawText(24, 100, "正在启动，请稍候…")
    p.drawText(24, 126, "首次启动需扫描微信密钥，约 10～30 秒")
    p.end()
    splash = QSplashScreen(pix)
    splash.setWindowFlag(Qt.WindowStaysOnTopHint)
    return splash


def main() -> int:
    if "--selftest" in sys.argv:
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
        return selftest()
    try:
        app = QApplication(sys.argv)
        app.setFont(QFont("Microsoft YaHei", 10))
        app.setStyleSheet(build_qss(PALETTES["light"]))
        app.setWindowIcon(app_icon())

        splash = make_splash()
        splash.show()
        app.processEvents()

        w = MainWindow()
        splash.finish(w)
        w.show()
        return app.exec()
    except Exception:
        err = traceback.format_exc()
        log_error(f"[main] {err}")
        try:
            msg = QMessageBox()
            msg.setWindowTitle("启动失败")
            msg.setText(f"程序启动失败，详情已写入：\n{LOG_FILE}\n\n{err[:600]}")
            msg.exec()
        except Exception:
            pass
        return 1


if __name__ == "__main__":
    sys.exit(main())
