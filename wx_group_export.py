# -*- coding: utf-8 -*-
"""
wx_group_export.py — 微信 4.x 群聊记录导出工具（Windows）

从本机正在登录的微信（4.1.10.31+ / 4.2.x）里读取指定群、指定日期的全部聊天记录，
并导出为 Excel（.xlsx）。

用法：
    python wx_group_export.py --group "群名"                  # 导出今天
    python wx_group_export.py --group "群名" --date 2026-12-17
    python wx_group_export.py --list-groups                   # 查看能导出的群
    python wx_group_export.py --group "群名" -o D:\\out\\a.xlsx
    python wx_group_export.py --group "群名" --account wxid_xxx

依赖：pip install pycryptodome zstandard openpyxl psutil
说明：只读取本机微信进程内存中的数据库密钥、只读解密数据库，不修改微信任何数据。
      生成的密钥缓存和解密缓存放在 %LOCALAPPDATA%\\wx-group-export\\，不会进本目录。
"""
from __future__ import annotations

import argparse
import ctypes
import ctypes.wintypes as wt
import hashlib
import hmac as hmac_mod
import json
import math
import os
import re
import sqlite3
import struct
import sys
import time
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Optional

# --------------------------------------------------------------------------
# 依赖检查
# --------------------------------------------------------------------------
try:
    from Crypto.Cipher import AES
except ImportError:
    sys.exit("缺少依赖 pycryptodome，请先执行：pip install pycryptodome zstandard openpyxl psutil")

try:
    import zstandard as _zstd
    _ZSTD = _zstd.ZstdDecompressor()
except ImportError:
    sys.exit("缺少依赖 zstandard，请先执行：pip install pycryptodome zstandard openpyxl psutil")

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("缺少依赖 openpyxl，请先执行：pip install pycryptodome zstandard openpyxl psutil")

# --------------------------------------------------------------------------
# 常量
# --------------------------------------------------------------------------
PAGE_SZ = 4096
KEY_SZ = 32
SALT_SZ = 16
RESERVE_SZ = 80            # IV(16) + HMAC-SHA512(64)
SQLITE_HDR = b"SQLite format 3\x00"
WAL_HEADER_SZ = 32
WAL_FRAME_HEADER_SZ = 24

# 微信 4.1.10.31+ / 4.2.x 的 WCDB Config.Cipher 内存结构常量
CONFIG_CIPHER_NAME = b"com.Tencent.WCDB.Config.Cipher"
CONFIG_XOR_MASK = bytes.fromhex(
    "d2c7442458020000004889442450488b"
    "450048844c2448488944254048584c24"
)
MAX_USER_ADDR = 0x0000_8000_0000_0000
CONFIG_BLOB_MAX = 1024
CONFIG_LITERAL_RE = re.compile(rb"[xX]'([0-9a-fA-F]{64,192})'")

READABLE_PROTECTS = {0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80}
MEM_COMMIT = 0x1000

XLSX_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
WXID_PREFIX_RE = re.compile(r"^([A-Za-z0-9_@.\-]{2,64}):\n")
U2005_RE = re.compile("[\u2005\u2006\u2009\u200a]")


# --------------------------------------------------------------------------
# Windows 进程内存读取（只读）
# --------------------------------------------------------------------------
_k32 = ctypes.WinDLL("kernel32", use_last_error=True)


class _MBI(ctypes.Structure):
    _fields_ = [
        ("BaseAddress", ctypes.c_uint64),
        ("AllocationBase", ctypes.c_uint64),
        ("AllocationProtect", wt.DWORD),
        ("_pad1", wt.DWORD),
        ("RegionSize", ctypes.c_uint64),
        ("State", wt.DWORD),
        ("Protect", wt.DWORD),
        ("Type", wt.DWORD),
        ("_pad2", wt.DWORD),
    ]


_k32.OpenProcess.argtypes = [wt.DWORD, wt.BOOL, wt.DWORD]
_k32.OpenProcess.restype = wt.HANDLE
_k32.VirtualQueryEx.argtypes = [wt.HANDLE, ctypes.c_void_p, ctypes.POINTER(_MBI), ctypes.c_size_t]
_k32.VirtualQueryEx.restype = ctypes.c_size_t
_k32.ReadProcessMemory.argtypes = [
    wt.HANDLE, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.POINTER(ctypes.c_size_t)
]
_k32.ReadProcessMemory.restype = wt.BOOL
_k32.CloseHandle.argtypes = [wt.HANDLE]
_k32.CloseHandle.restype = wt.BOOL


def _weixin_pids() -> list[tuple[int, int]]:
    """返回正在运行的主 Weixin.exe 进程 [(pid, rss)]，按内存占用降序。

    微信 4.x 是多进程架构：主进程 + 若干 Chromium 风格子进程（命令行带 --type=），
    只有主进程内存里才有账号/密钥数据，扫子进程纯属浪费时间，这里直接过滤掉。
    """
    try:
        import psutil
    except ImportError:
        return []
    out: list[tuple[int, int]] = []
    for p in psutil.process_iter(["pid", "name", "memory_info", "cmdline"]):
        try:
            if (p.info["name"] or "").lower() not in ("weixin.exe", "wechat.exe"):
                continue
            cmd = " ".join(p.info.get("cmdline") or [])
            if "--type=" in cmd:
                continue
            out.append((p.info["pid"], p.info["memory_info"].rss))
        except Exception:
            continue
    out.sort(key=lambda x: x[1], reverse=True)
    return out


def wechat_signature() -> str:
    """微信进程的签名（PID + 启动时间）。用于判断微信是否重启过——重启后密钥会变。"""
    try:
        import psutil
    except ImportError:
        return ""
    sigs = []
    for pid, _ in _weixin_pids():
        try:
            p = psutil.Process(pid)
            sigs.append(f"{pid}:{int(p.create_time())}")
        except Exception:
            sigs.append(str(pid))
    return "|".join(sorted(sigs))


def _enum_regions(h) -> list[tuple[int, int]]:
    regs: list[tuple[int, int]] = []
    addr = 0
    mbi = _MBI()
    while addr < 0x7FFFFFFFFFFF:
        n = _k32.VirtualQueryEx(h, ctypes.c_void_p(addr), ctypes.byref(mbi), ctypes.sizeof(mbi))
        if not n:
            break
        if mbi.State == MEM_COMMIT and mbi.Protect in READABLE_PROTECTS and 0 < mbi.RegionSize < 500 * 1024 * 1024:
            regs.append((mbi.BaseAddress, mbi.RegionSize))
        nxt = mbi.BaseAddress + mbi.RegionSize
        if nxt <= addr:
            break
        addr = nxt
    return regs


def _read_proc_mem(h, addr: int, size: int) -> Optional[bytes]:
    buf = ctypes.create_string_buffer(size)
    nread = ctypes.c_size_t(0)
    if _k32.ReadProcessMemory(h, ctypes.c_void_p(addr), buf, size, ctypes.byref(nread)) and nread.value:
        return buf.raw[: nread.value]
    return None


def _u64(data: bytes, off: int) -> int:
    if off < 0 or off + 8 > len(data):
        return 0
    return struct.unpack_from("<Q", data, off)[0]


def _xor_repeat(data: bytes, mask: bytes) -> bytes:
    mlen = len(mask)
    return bytes(b ^ mask[i % mlen] for i, b in enumerate(data))


# --------------------------------------------------------------------------
# SQLCipher 4（微信 4.x）：校验、解密、WAL 合并
# --------------------------------------------------------------------------
def verify_enc_key(enc_key: bytes, page1: bytes) -> bool:
    """用第 1 页的 HMAC-SHA512 校验 enc_key（逐库独立派生的页密钥）。"""
    if len(enc_key) != KEY_SZ or len(page1) < PAGE_SZ:
        return False
    salt = page1[:SALT_SZ]
    mac_salt = bytes(b ^ 0x3A for b in salt)
    try:
        mac_key = hashlib.pbkdf2_hmac("sha512", enc_key, mac_salt, 2, dklen=KEY_SZ)
        hm = hmac_mod.new(mac_key, page1[SALT_SZ: PAGE_SZ - RESERVE_SZ + 16], hashlib.sha512)
        hm.update(struct.pack("<I", 1))
        return hmac_mod.compare_digest(hm.digest(), page1[PAGE_SZ - 64: PAGE_SZ])
    except Exception:
        return False


def decrypt_page(enc_key: bytes, page_data: bytes, pgno: int) -> bytes:
    iv = page_data[PAGE_SZ - RESERVE_SZ: PAGE_SZ - RESERVE_SZ + 16]
    cipher = AES.new(enc_key, AES.MODE_CBC, iv)
    if pgno == 1:
        dec = cipher.decrypt(page_data[SALT_SZ: PAGE_SZ - RESERVE_SZ])
        return SQLITE_HDR + dec + b"\x00" * RESERVE_SZ
    dec = cipher.decrypt(page_data[: PAGE_SZ - RESERVE_SZ])
    return dec + b"\x00" * RESERVE_SZ


def full_decrypt(db_path: str, out_path: str, enc_key: bytes) -> int:
    """整库解密为明文 SQLite 文件（原子替换）。返回页数。"""
    file_size = os.path.getsize(db_path)
    total_pages = file_size // PAGE_SZ
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    tmp_out = out_path + f".tmp.{os.getpid()}"
    chunk_pages = 256
    zero_res = b"\x00" * RESERVE_SZ
    try:
        with open(db_path, "rb") as fin, open(tmp_out, "wb") as fout:
            pgno = 1
            while pgno <= total_pages:
                n_pages = min(chunk_pages, total_pages - pgno + 1)
                raw = fin.read(n_pages * PAGE_SZ)
                if not raw:
                    break
                parts = []
                actual = len(raw) // PAGE_SZ
                for i in range(actual):
                    page = raw[i * PAGE_SZ:(i + 1) * PAGE_SZ]
                    parts.append(decrypt_page(enc_key, page, pgno))
                    pgno += 1
                fout.write(b"".join(parts))
        os.replace(tmp_out, out_path)
    except Exception:
        try:
            os.remove(tmp_out)
        except OSError:
            pass
        raise
    return total_pages


def read_wal_salts(wal_path: str) -> tuple[int, int, int]:
    if not os.path.exists(wal_path):
        return (0, 0, 0)
    try:
        sz = os.path.getsize(wal_path)
        if sz < WAL_HEADER_SZ:
            return (0, 0, sz)
        with open(wal_path, "rb") as f:
            hdr = f.read(WAL_HEADER_SZ)
        s1, s2 = struct.unpack(">II", hdr[16:24])
        return (s1, s2, sz)
    except OSError:
        return (0, 0, 0)


def decrypt_wal(wal_path: str, out_path: str, enc_key: bytes, start_offset: int = WAL_HEADER_SZ) -> tuple[int, int]:
    """把加密 WAL 里的已提交页逐页解密并 patch 到明文 db。返回 (patch 页数, 处理到的 WAL 偏移)。"""
    if not os.path.exists(wal_path):
        return (0, 0)
    wal_size = os.path.getsize(wal_path)
    if wal_size <= WAL_HEADER_SZ:
        return (0, WAL_HEADER_SZ)
    patched = 0
    end_off = start_offset
    frame_size = WAL_FRAME_HEADER_SZ + PAGE_SZ
    with open(wal_path, "rb") as wf, open(out_path, "r+b") as df:
        wal_hdr = wf.read(WAL_HEADER_SZ)
        if len(wal_hdr) < WAL_HEADER_SZ:
            return (0, 0)
        wal_salt1, wal_salt2 = struct.unpack(">II", wal_hdr[16:24])
        pos = max(WAL_HEADER_SZ, start_offset)
        wf.seek(pos)
        while pos + frame_size <= wal_size:
            fh = wf.read(WAL_FRAME_HEADER_SZ)
            if len(fh) < WAL_FRAME_HEADER_SZ:
                break
            pgno = struct.unpack(">I", fh[0:4])[0]
            f_salt1, f_salt2 = struct.unpack(">II", fh[8:16])
            ep = wf.read(PAGE_SZ)
            if len(ep) < PAGE_SZ:
                break
            pos += frame_size
            end_off = pos
            if pgno == 0 or pgno > 2_000_000:
                continue
            if f_salt1 != wal_salt1 or f_salt2 != wal_salt2:
                continue
            df.seek((pgno - 1) * PAGE_SZ)
            df.write(decrypt_page(enc_key, ep, pgno))
            patched += 1
    return (patched, end_off)


# --------------------------------------------------------------------------
# 密钥提取：扫描 Weixin.exe 内存里的 WCDB Config.Cipher 配置对象
# --------------------------------------------------------------------------
def _probable_key(data: bytes) -> bool:
    return (
        len(data) == KEY_SZ
        and len(set(data)) >= 15
        and data not in (b"\x00" * KEY_SZ, b"\xff" * KEY_SZ)
    )


def extract_keys_from_memory(targets: dict[str, bytes]) -> dict[str, str]:
    """
    在 Weixin.exe 进程内存中寻找 Config.Cipher 配置对象并提取每个库的 enc_key。
    targets: {salt_hex: page1_bytes}
    返回: {salt_hex: enc_key_hex}（仅返回通过 HMAC 校验的）
    """
    remaining = dict(targets)
    key_map: dict[str, str] = {}
    pids = _weixin_pids()
    if not pids:
        return key_map

    for pid, _rss in pids:
        if not remaining:
            break
        h = _k32.OpenProcess(0x0410, False, pid)  # QUERY_INFORMATION | VM_READ
        if not h:
            continue
        try:
            regs = _enum_regions(h)
            if not regs:
                continue
            # 第一遍：找 "com.Tencent.WCDB.Config.Cipher" 字符串在内存中的地址
            needle_addrs: set[int] = set()
            for base, size in regs:
                data = _read_proc_mem(h, base, size)
                if not data:
                    continue
                pos = data.find(CONFIG_CIPHER_NAME)
                while pos >= 0:
                    needle_addrs.add(base + pos)
                    pos = data.find(CONFIG_CIPHER_NAME, pos + 1)
                del data
            if not needle_addrs:
                continue

            patterns = [struct.pack("<QQ", a, len(CONFIG_CIPHER_NAME)) for a in needle_addrs]
            pat_len = len(CONFIG_CIPHER_NAME)
            seen: set[tuple[str, Optional[str]]] = set()

            # 第二遍：找引用了该字符串（指针 + 长度）的节点，顺着节点找配置 blob
            for base, size in regs:
                if not remaining:
                    break
                data = _read_proc_mem(h, base, size)
                if not data:
                    continue
                for pat in patterns:
                    pos = data.find(pat)
                    while pos >= 0:
                        if not remaining:
                            break
                        node_addr = base + pos - 0x10
                        if node_addr > 0:
                            node = _read_proc_mem(h, node_addr, 0x50)
                            if (
                                node and len(node) >= 0x40
                                and _u64(node, 0x10) in needle_addrs
                                and _u64(node, 0x18) == pat_len
                            ):
                                cfg_ptr = _u64(node, 0x28)
                                if 0x10000 <= cfg_ptr < MAX_USER_ADDR:
                                    obj = _read_proc_mem(h, cfg_ptr + 0x88, 0x28)
                                    if obj and len(obj) >= 0x18:
                                        dptr = _u64(obj, 0x8)
                                        dlen = _u64(obj, 0x10)
                                        if 0 < dlen <= CONFIG_BLOB_MAX and 0x10000 <= dptr < MAX_USER_ADDR:
                                            blob = _read_proc_mem(h, dptr, int(dlen))
                                            if blob and len(blob) == dlen:
                                                decoded = _xor_repeat(blob, CONFIG_XOR_MASK)
                                                for m in CONFIG_LITERAL_RE.finditer(decoded):
                                                    run = m.group(1).decode("ascii", "ignore").lower()
                                                    if len(run) < 64:
                                                        continue
                                                    khex = run[:64]
                                                    esalt = run[64:96] if len(run) >= 96 else None
                                                    cand = (khex, esalt)
                                                    if cand in seen:
                                                        continue
                                                    seen.add(cand)
                                                    kbytes = bytes.fromhex(khex)
                                                    if not _probable_key(kbytes):
                                                        continue
                                                    tlist = [esalt] if esalt in remaining else list(remaining)
                                                    for sh in tlist:
                                                        p1 = remaining.get(sh)
                                                        if p1 is not None and verify_enc_key(kbytes, p1):
                                                            key_map[sh] = khex
                                                            remaining.pop(sh, None)
                        pos = data.find(pat, pos + 1)
                del data
        finally:
            _k32.CloseHandle(h)
    return key_map


# --------------------------------------------------------------------------
# 本地缓存：密钥缓存 + 解密后的明文库缓存（增量合并 WAL）
# --------------------------------------------------------------------------
def default_cache_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA") or str(Path.home())
    p = Path(base) / "wx-group-export"
    p.mkdir(parents=True, exist_ok=True)
    return p


class KeyStore:
    """salt_hex -> enc_key_hex 的本地缓存。每次使用前用第 1 页 HMAC 校验，失效自动失效。

    miss 记录：某库多次扫描都取不到 key（通常是未登录账号），长期不再重扫，
    避免每次启动都白扫一遍微信内存造成卡顿。只有微信进程重启（PID/启动时间变了）
    或用户显式 --no-cache 时，才会清空 miss 重新扫描。
    """

    MISS_TTL = 30 * 86400  # 未登录账号的库，30 天内不重复扫描

    def __init__(self, path: Path):
        self.path = path
        self.data: dict[str, str] = {}
        self.miss: dict[str, float] = {}
        self.signature: str = ""
        try:
            if path.exists():
                obj = json.loads(path.read_text(encoding="utf-8"))
                if isinstance(obj, dict):
                    if isinstance(obj.get("keys"), dict):
                        self.data = {k: v for k, v in obj["keys"].items() if isinstance(v, str)}
                        self.miss = {k: float(v) for k, v in (obj.get("miss") or {}).items()}
                        self.signature = str(obj.get("signature", ""))
                    else:  # 兼容扁平旧格式 {salt: key}
                        self.data = {k: v for k, v in obj.items() if isinstance(v, str)}
        except Exception:
            self.data, self.miss, self.signature = {}, {}, ""

        # 微信重启过（PID/启动时间变了）⇒ 旧密钥与 miss 记录全部失效，必须重扫
        current_sig = wechat_signature()
        if self.signature and current_sig and self.signature != current_sig:
            self.data.clear()
            self.miss.clear()
            self.signature = ""
            self.save()

    def save(self) -> None:
        try:
            tmp = str(self.path) + ".tmp"
            obj = {"keys": self.data, "miss": self.miss, "signature": self.signature}
            Path(tmp).write_text(json.dumps(obj, indent=1), encoding="utf-8")
            os.replace(tmp, self.path)
        except OSError:
            pass

    def recent_miss(self, salt: str) -> bool:
        ts = self.miss.get(salt)
        return ts is not None and (time.time() - ts) < self.MISS_TTL

    def valid_key(self, salt: str, page1: bytes) -> Optional[str]:
        khex = self.data.get(salt)
        if not khex:
            return None
        try:
            if verify_enc_key(bytes.fromhex(khex), page1):
                return khex
        except Exception:
            pass
        self.data.pop(salt, None)
        return None


class DecryptedDBCache:
    """把解密后的明文 SQLite 缓存到本地；主库没变时只增量合并 WAL 的新帧。"""

    def __init__(self, cache_dir: Path):
        self.dir = cache_dir
        self.dir.mkdir(parents=True, exist_ok=True)
        self.meta_file = self.dir / "_meta.json"
        self.meta: dict[str, Any] = {}
        try:
            if self.meta_file.exists():
                self.meta = json.loads(self.meta_file.read_text(encoding="utf-8"))
        except Exception:
            self.meta = {}

    def _save_meta(self) -> None:
        try:
            tmp = str(self.meta_file) + ".tmp"
            Path(tmp).write_text(json.dumps(self.meta, ensure_ascii=False), encoding="utf-8")
            os.replace(tmp, self.meta_file)
        except OSError:
            pass

    def get(self, key_id: str, db_path: str, enc_key_hex: str) -> Optional[str]:
        """返回解密后的明文库路径；失败返回 None。key_id 需在缓存内唯一。"""
        if not os.path.exists(db_path):
            return None
        wal_path = db_path + "-wal"
        try:
            st = os.stat(db_path)
            db_mt, db_sz = st.st_mtime, st.st_size
            wal_mt = os.path.getmtime(wal_path) if os.path.exists(wal_path) else 0.0
        except OSError:
            return None
        wal_s1, wal_s2, wal_sz = read_wal_salts(wal_path)
        h = hashlib.md5(key_id.encode("utf-8")).hexdigest()[:12]
        out_path = str(self.dir / f"{Path(db_path).stem}_{h}.db")
        prev = self.meta.get(key_id)
        enc_key = bytes.fromhex(enc_key_hex)

        # 1) 什么都没变：直接用缓存
        if (
            prev and os.path.exists(out_path)
            and prev.get("db_mt") == db_mt and prev.get("db_sz") == db_sz
            and prev.get("wal_mt") == wal_mt and prev.get("wal_sz") == wal_sz
        ):
            return out_path

        # 2) 主库没变、WAL 只增长且盐一致：增量 patch
        if (
            prev and os.path.exists(out_path)
            and prev.get("db_mt") == db_mt and prev.get("db_sz") == db_sz
            and wal_s1 != 0
            and prev.get("wal_s1") == wal_s1 and prev.get("wal_s2") == wal_s2
            and wal_sz >= int(prev.get("wal_end", WAL_HEADER_SZ))
        ):
            try:
                _, end_off = decrypt_wal(wal_path, out_path, enc_key, start_offset=int(prev.get("wal_end", WAL_HEADER_SZ)))
                self.meta[key_id] = {
                    "db_mt": db_mt, "db_sz": db_sz, "wal_mt": wal_mt, "wal_sz": wal_sz,
                    "wal_s1": wal_s1, "wal_s2": wal_s2, "wal_end": end_off, "path": out_path,
                }
                self._save_meta()
                return out_path
            except Exception:
                pass  # 落到全量解密

        # 3) 全量解密 + 合并整个 WAL
        try:
            full_decrypt(db_path, out_path, enc_key)
            end_off = WAL_HEADER_SZ
            if wal_sz > WAL_HEADER_SZ:
                _, end_off = decrypt_wal(wal_path, out_path, enc_key, start_offset=WAL_HEADER_SZ)
            self.meta[key_id] = {
                "db_mt": db_mt, "db_sz": db_sz, "wal_mt": wal_mt, "wal_sz": wal_sz,
                "wal_s1": wal_s1, "wal_s2": wal_s2, "wal_end": end_off, "path": out_path,
            }
            self._save_meta()
            return out_path
        except Exception:
            return None


# --------------------------------------------------------------------------
# 微信数据目录 / 账号发现
# --------------------------------------------------------------------------
def _documents_dirs() -> list[Path]:
    """Windows「文档」目录候选（防 OneDrive / 自定义重定向导致 Path.home()/Documents 不是真文档）。"""
    out: list[Path] = []
    if os.name == "nt":
        try:
            buf = ctypes.create_unicode_buffer(260)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0 and buf.value:  # CSIDL_PERSONAL=5
                out.append(Path(buf.value))
        except Exception:
            pass
    out.append(Path.home() / "Documents")
    return out


def find_xwechat_root(manual: str = "") -> Optional[Path]:
    """查找 xwechat_files 目录。

    顺序：--data-dir 手动指定 → 微信配置里的自定义存储路径 → 系统「文档」目录（默认安装位置）。
    所以换一台电脑（数据目录是默认的，或自定义的）都能自动找到。
    """
    if manual:
        p = Path(manual.strip().strip('"')).expanduser()
        for cand in (p / "xwechat_files", p):
            if cand.is_dir():
                return cand
        return None
    cfg_dir = Path(os.environ.get("APPDATA", "")) / "Tencent" / "xwechat" / "config"
    if cfg_dir.is_dir():
        for f in sorted(cfg_dir.glob("*.ini")):
            try:
                txt = f.read_text(encoding="utf-8", errors="ignore").strip().splitlines()
            except OSError:
                continue
            if not txt:
                continue
            base = Path(txt[0].strip().lstrip("\ufeff").strip('"'))
            cand = base / "xwechat_files"
            if cand.is_dir():
                return cand
            if (base / "db_storage").is_dir():
                return base
    for docs in _documents_dirs():
        cand = docs / "xwechat_files"
        if cand.is_dir():
            return cand
    return None


def _wxid_from_dirname(name: str) -> str:
    # 目录名形如 wxid_m1o9vvaro13822_d28b，账号 wxid 是前面部分
    return name.rsplit("_", 1)[0] if name.startswith("wxid_") else name


def list_accounts(root: Path) -> list[dict]:
    out = []
    for d in sorted(root.iterdir()):
        if not d.is_dir():
            continue
        if d.name.lower() in ("all_users", "backup", "applet", "plugins"):
            continue
        db_storage = d / "db_storage"
        if db_storage.is_dir():
            out.append({
                "name": d.name,
                "dir": d,
                "wxid": _wxid_from_dirname(d.name),
                "db_storage": db_storage,
            })
    return out


def collect_db_files(account: dict) -> list[dict]:
    """扫描账号 db_storage 下所有 .db 文件，读取第 1 页（salt / 校验用）。"""
    files = []
    db_storage: Path = account["db_storage"]
    for fp in db_storage.rglob("*.db"):
        if fp.name.endswith(("-wal", "-shm")):
            continue
        try:
            sz = fp.stat().st_size
        except OSError:
            continue
        if sz < PAGE_SZ:
            continue
        try:
            with open(fp, "rb") as f:
                page1 = f.read(PAGE_SZ)
        except OSError:
            continue
        rel = fp.relative_to(db_storage).as_posix()
        files.append({
            "account": account["name"],
            "rel": rel,
            "path": str(fp),
            "size": sz,
            "salt": page1[:SALT_SZ].hex(),
            "page1": page1,
            "key_id": f"{account['name']}/{rel}",
        })
    files.sort(key=lambda x: x["rel"])
    return files


def ensure_keys(db_files: list[dict], key_store: KeyStore, quiet: bool = False, force: bool = False) -> dict[str, str]:
    """先用本地缓存校验，未命中再从微信进程内存里提取。返回 key_id -> enc_key_hex。

    force=True（用户点「重新扫描」）：清掉 miss 记录，强制重扫已登录账号的库。
    """
    if force:
        key_store.miss.clear()
    result: dict[str, str] = {}
    missing: dict[str, bytes] = {}   # salt -> page1
    for d in db_files:
        khex = key_store.valid_key(d["salt"], d["page1"])
        if khex:
            result[d["key_id"]] = khex
        elif not key_store.recent_miss(d["salt"]):
            missing[d["salt"]] = d["page1"]

    if missing:
        if not _weixin_pids():
            raise RuntimeError("没找到正在运行的微信（Weixin.exe）。请先登录电脑版微信再运行。")
        if not quiet:
            print(f"      缓存未命中 {len(missing)} 个库，扫描微信进程内存提取密钥…（约 5～30 秒）")
        t0 = time.time()
        found = extract_keys_from_memory(missing)
        # 有缺失且第一次扫不全（微信刚启动、内存尚未加载完配置）时再重试一次
        if len(found) < len(missing):
            retry = set(missing) - set(found)
            found2 = extract_keys_from_memory({s: b for s, b in missing.items() if s in retry})
            found.update(found2)
        now = time.time()
        for sh in missing:
            if sh in found:
                key_store.miss.pop(sh, None)
            else:
                key_store.miss[sh] = now
        if found:
            key_store.data.update(found)
        key_store.signature = wechat_signature()
        key_store.save()
        if not quiet:
            print(f"      内存扫描完成：命中 {len(found)}/{len(missing)} 个库（{time.time() - t0:.1f}s）")
        for d in db_files:
            if d["key_id"] not in result:
                khex = found.get(d["salt"])
                if khex:
                    result[d["key_id"]] = khex
    # 即使全部命中缓存，也刷新进程签名（微信重启后才能对比出来）
    sig = wechat_signature()
    if sig and key_store.signature != sig:
        key_store.signature = sig
        key_store.save()
    return result


# --------------------------------------------------------------------------
# 群 / 联系人查找
# --------------------------------------------------------------------------
def open_db(path: str) -> sqlite3.Connection:
    con = sqlite3.connect(f"file:{Path(path).as_posix()}?mode=ro", uri=True, timeout=10)
    return con


def find_groups(con: sqlite3.Connection, keyword: str) -> tuple[list[tuple[str, str, str]], list[tuple[str, str, str]]]:
    """按群名/备注/wxid 精确匹配；找不到返回模糊候选。"""
    rows = con.execute(
        "SELECT username, COALESCE(nick_name, ''), COALESCE(remark, '') FROM contact WHERE username LIKE '%@chatroom'"
    ).fetchall()
    kw = keyword.strip()
    exact = []
    for u, nick, remark in rows:
        if u == kw or nick.strip() == kw or remark.strip() == kw:
            exact.append((u, nick.strip(), remark.strip()))
    if exact:
        return exact, []
    fuzzy = []
    for u, nick, remark in rows:
        if kw and (kw in nick or kw in remark):
            fuzzy.append((u, nick.strip(), remark.strip()))
    fuzzy.sort(key=lambda r: (len(r[1] or r[2]), r[1]))
    return [], fuzzy[:15]


# --------------------------------------------------------------------------
# 群昵称解析（chat_room.ext_buffer 是 protobuf）
# --------------------------------------------------------------------------
def _read_varint(buf: bytes, i: int) -> tuple[int, int]:
    r = 0
    s = 0
    while True:
        c = buf[i]
        i += 1
        r |= (c & 0x7F) << s
        if not c & 0x80:
            return r, i
        s += 7
        if s > 63:
            raise ValueError("varint too long")


def _proto_fields(buf: bytes) -> list[tuple[int, int, Any]]:
    fields: list[tuple[int, int, Any]] = []
    i = 0
    n = len(buf)
    while i < n:
        try:
            key, i = _read_varint(buf, i)
        except (IndexError, ValueError):
            break
        fno, wt = key >> 3, key & 7
        if wt == 0:
            v, i = _read_varint(buf, i)
            fields.append((fno, wt, v))
        elif wt == 2:
            ln, i = _read_varint(buf, i)
            fields.append((fno, wt, buf[i:i + ln]))
            i += ln
        elif wt == 5:
            fields.append((fno, wt, buf[i:i + 4]))
            i += 4
        elif wt == 1:
            fields.append((fno, wt, buf[i:i + 8]))
            i += 8
        else:
            break
    return fields


def parse_room_nicknames(ext_buffer: bytes) -> dict[str, str]:
    """chat_room.ext_buffer -> {wxid: 群昵称}（没设群昵称的成员值为空串）。"""
    out: dict[str, str] = {}
    if not ext_buffer:
        return out
    for fno, wt, val in _proto_fields(ext_buffer):
        if fno != 1 or wt != 2:
            continue
        sub = _proto_fields(val)
        wxid = b""
        gnick = b""
        for f2, w2, v2 in sub:
            if w2 != 2:
                continue
            if f2 == 1:
                wxid = v2
            elif f2 == 2:
                gnick = v2
        if wxid:
            out[wxid.decode("utf-8", "ignore")] = gnick.decode("utf-8", "ignore").strip()
    return out


# --------------------------------------------------------------------------
# 消息内容解析
# --------------------------------------------------------------------------
def decompress_content(raw: Any, ct: Any) -> str:
    if raw is None:
        return ""
    if isinstance(raw, bytes):
        if (ct == 4 or raw[:4] == b"\x28\xb5\x2f\xfd") and raw[:4] == b"\x28\xb5\x2f\xfd":
            try:
                raw = _ZSTD.decompress(raw)
            except Exception:
                pass
        return raw.decode("utf-8", "replace")
    return str(raw)


def _xml_root(text: str) -> Optional[ET.Element]:
    t = (text or "").strip().lstrip("\ufeff")
    if not t:
        return None
    i = t.find("<")
    if i < 0:
        return None
    t = t[i:]
    # 去掉 XML 里非法的控制字符
    t = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", t)
    try:
        return ET.fromstring(t)
    except ET.ParseError:
        return None


def _short(s: str, n: int = 200) -> str:
    s = (s or "").strip()
    return s if len(s) <= n else s[:n] + "…"


def _strip_group_prefix(content: str, sender_wxid: str = "") -> tuple[str, str]:
    """群消息正文开头带 '<发送者 username>:\n' 前缀。匹配到就剥掉，返回 (前缀, 正文)。

    username 可能是 wxid_xxx，也可能是用户自定义的微信号（如 lsm03624），所以要和
    real_sender_id 反查出来的 username 比对，不能只认 wxid_ 前缀。
    """
    m = WXID_PREFIX_RE.match(content)
    if m:
        hint = m.group(1)
        if (
            (sender_wxid and hint == sender_wxid)
            or hint.startswith("wxid_")
            or hint.endswith("@chatroom")
            or hint.endswith("@openim")
            or not sender_wxid
        ):
            return hint, content[m.end():]
    return "", content


def _appmsg_summary(body: str, sub: int) -> tuple[str, str]:
    root = _xml_root(body)
    title = des = url = ""
    atype = sub
    appmsg = None
    if root is not None:
        appmsg = root.find("appmsg")
        if appmsg is None and root.tag == "appmsg":
            appmsg = root
    if appmsg is not None:
        title = (appmsg.findtext("title") or "").strip()
        des = (appmsg.findtext("des") or "").strip()
        url = (appmsg.findtext("url") or "").strip()
        try:
            atype = int((appmsg.findtext("type") or "").strip() or sub)
        except ValueError:
            atype = sub
    else:
        mt = re.search(r"<title>(.*?)</title>", body, re.S)
        if mt:
            title = _xml_unescape(mt.group(1))

    if atype == 6 or sub == 6:
        return "文件", f"[文件] {title or '未命名文件'}"
    if atype == 19 or sub == 19:
        extra = f"\n摘要：{_short(des, 150)}" if des else ""
        return "合并转发", f"[合并转发] {title or '聊天记录'}{extra}"
    if atype == 5 or sub == 5:
        txt = f"[链接] {title}"
        if url:
            txt += f"\n{url}"
        return "链接", txt
    if atype in (33, 36):
        return "小程序", f"[小程序] {title or des}"
    if atype == 51:
        if (not title) or ("不支持展示" in title):
            nick = ""
            if root is not None:
                nick = (root.findtext(".//nickname") or "").strip()
            title = f"视频号 · {nick}" if nick else "视频号"
            return "视频号", f"[视频号] {title} · {des}".strip(" ·")
        return "视频号", f"[视频号] {title}"
    if atype == 57:
        txt = title
        if root is not None:
            ref = root.find(".//refermsg")
            if ref is not None:
                rname = (ref.findtext("displayname") or "").strip()
                rcontent = (ref.findtext("content") or "").strip()
                if rcontent:
                    txt += f"\n↪ 引用 {rname or '对方'}：{_short(rcontent, 120)}"
        return "引用", txt or "[引用]"
    if atype == 2000:
        return "转账", f"[转账] {_short(title or des, 100)}"
    if atype == 2001:
        return "红包", f"[红包] {_short(title or des or '微信红包', 100)}"
    if atype == 63:
        return "直播", f"[视频号直播] {title or des}"
    if atype == 49:
        return "卡片", f"[卡片] {_short(title or des or url, 200)}"
    return "卡片", f"[卡片] {_short(title or des or url or f'type={atype}', 200)}"


def _xml_unescape(s: str) -> str:
    return (
        s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')
        .replace("&apos;", "'").replace("&amp;", "&")
    )


def _sysmsg_summary(body: str) -> str:
    """系统消息（入群、撤回、拍一拍等）转成一句可读的话。"""
    root = _xml_root(body)
    if root is None:
        plain = re.sub(r"<[^>]+>", "", body)
        return _short(plain, 200) or "[系统消息]"
    # 撤回消息
    rk = root.find(".//revokemsg")
    if rk is not None:
        replace = (rk.findtext("replacemsg") or "").strip()
        if replace:
            return replace
        content = (rk.findtext("content") or "").strip()
        if content:
            return content
    tmpl = root.findtext(".//sysmsgtemplate/content_template/template")
    if tmpl is None:
        tmpl = root.findtext(".//template")
    if tmpl:
        mapping: dict[str, str] = {}
        for link in root.findall(".//link_list/link"):
            nm = link.attrib.get("name") or ""
            nicks = []
            for mem in link.findall(".//member"):
                nk = (mem.findtext("nickname") or "").strip()
                if nk:
                    nicks.append(nk)
            if nm and nicks:
                mapping[nm] = "、".join(nicks[:5])
        text = re.sub(r"\$(\w+)\$", lambda m: mapping.get(m.group(1), "某成员"), tmpl.strip())
        # 拍一拍之类的模板里可能带多余引号
        return _short(text.replace('""', ""), 200)
    plain = (root.findtext(".//plain") or "").strip()
    if plain:
        return _short(plain, 200)
    raw = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", body)).strip()
    return _short(raw, 200) or "[系统消息]"


def summarize_message(local_type: int, body: str) -> tuple[str, str]:
    """把 (local_type, 正文) 转成 (消息类型标签, 可读内容)。"""
    base = local_type & 0xFFFFFFFF
    sub = local_type >> 32
    if base == 1:
        return "文本", body.strip()
    if base == 3:
        return "图片", "[图片]"
    if base == 34:
        return "语音", "[语音]"
    if base == 43:
        return "视频", "[视频]"
    if base == 47:
        return "表情", "[动画表情]"
    if base == 48:
        root = _xml_root(body)
        loc = root.find(".//location") if root is not None else None
        if loc is not None:
            parts = [loc.attrib.get("poiname", ""), loc.attrib.get("label", "")]
            txt = " ".join(p for p in parts if p).strip()
            return "位置", f"[位置] {txt}".strip()
        return "位置", "[位置]"
    if base in (42, 66):
        root = _xml_root(body)
        nick = (root.attrib.get("nickname") if root is not None else "") or ""
        return "名片", f"[名片] {nick}".strip()
    if base == 49:
        return _appmsg_summary(body, sub)
    if base == 50:
        root = _xml_root(body)
        msg = ""
        if root is not None:
            msg = (root.findtext(".//msg") or "").strip()
        return "通话", f"[通话] {_short(msg, 60)}".strip()
    if base == 10000:
        return "系统消息", _sysmsg_summary(body)
    if base == 10002:
        root = _xml_root(body)
        replace = (root.findtext(".//replacemsg") if root is not None else "") or ""
        return "系统消息", replace.strip() or "[系统消息]"
    if body.strip():
        return f"其他({base})", _short(body.strip(), 200)
    return f"其他({base})", f"[消息类型 {local_type}]"


# --------------------------------------------------------------------------
# 读取群消息
# --------------------------------------------------------------------------
def locate_msg_table(conns: list[sqlite3.Connection], table: str) -> Optional[sqlite3.Connection]:
    for con in conns:
        row = con.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name=?", (table,)
        ).fetchone()
        if row:
            return con
    return None


def read_messages(
    con: sqlite3.Connection,
    table: str,
    start_ts: int,
    end_ts: int,
) -> list[dict]:
    cols = [r[1] for r in con.execute(f"PRAGMA table_info([{table}])")]
    order = "create_time ASC, sort_seq ASC" if "sort_seq" in cols else "create_time ASC, local_id ASC"
    rows = con.execute(
        f"SELECT local_id, local_type, real_sender_id, create_time, message_content, WCDB_CT_message_content "
        f"FROM [{table}] WHERE create_time >= ? AND create_time < ? ORDER BY {order}",
        (start_ts, end_ts),
    ).fetchall()
    return [
        {
            "local_id": r[0],
            "local_type": r[1] or 0,
            "real_sender_id": r[2] or 0,
            "create_time": r[3] or 0,
            "content": r[4],
            "ct": r[5],
        }
        for r in rows
    ]


# --------------------------------------------------------------------------
# Excel 导出
# --------------------------------------------------------------------------
def safe_filename(name: str) -> str:
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", name).strip(" .")
    return (s or "未命名")[:80]


def safe_sheet_title(name: str) -> str:
    s = re.sub(r"[\[\]:*?/\\]", "_", name).strip("'") or "聊天记录"
    return s[:31]


def _est_row_height(text: str, width_chars: int = 45) -> float:
    lines = 0
    for ln in (text or "").split("\n") or [""]:
        lines += max(1, math.ceil(len(ln) / width_chars))
    return min(409.0, max(18.0, lines * 14.5 + 4))


def export_excel(rows: list[dict], out_path: Path, group_name: str, date_str: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = safe_sheet_title(group_name)
    ws.sheet_properties.tabColor = "FF7A1A"

    headers = ["序号", "时间", "发送者", "类型", "内容"]
    widths = [6, 20, 24, 12, 90]
    header_fill = PatternFill("solid", fgColor="FFE4D1")
    header_font = Font(name="微软雅黑", size=10, bold=True, color="9C4A12")
    body_font = Font(name="微软雅黑", size=10, color="1F2328")
    alt_fill = PatternFill("solid", fgColor="FFF8F3")
    thin = Side(style="thin", color="F0D9C8")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    top_align = Alignment(horizontal="left", vertical="top", wrap_text=True)
    center_align = Alignment(horizontal="center", vertical="top")

    for i, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=1, column=i, value=h)
        c.fill = header_fill
        c.font = header_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 24

    for idx, m in enumerate(rows, 1):
        r = idx + 1
        vals = [idx, m["time_str"], m["sender"], m["kind"], m["text"]]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = body_font
            c.border = border
            if ci in (1, 2, 4):
                c.alignment = center_align
            elif ci == 3:
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            else:
                c.alignment = top_align
            if idx % 2 == 0:
                c.fill = alt_fill
        ws.row_dimensions[r].height = _est_row_height(str(m["text"] or ""))

    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:E{len(rows) + 1}"

    # 打印设置：横向、适应页宽
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = str(out_path) + ".tmp.xlsx"
    wb.save(tmp)
    os.replace(tmp, out_path)


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------
def parse_date_arg(s: str) -> datetime:
    v = (s or "").strip().lower()
    now = datetime.now()
    if not v or v in ("today", "今天"):
        return now.replace(hour=0, minute=0, second=0, microsecond=0)
    if v in ("yesterday", "昨天"):
        return (now - timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y%m%d"):
        try:
            return datetime.strptime(v, fmt)
        except ValueError:
            continue
    raise SystemExit(f"日期格式不对：{s}（应为 YYYY-MM-DD，例如 2026-12-17）")


def load_account_state(
    accounts: list[dict],
    keys_by_id: dict[str, str],
    db_cache: DecryptedDBCache,
) -> list[dict]:
    """为每个账号准备：可用的密钥信息、解密的 contact.db 连接。"""
    states = []
    for acc in accounts:
        dbs = collect_db_files(acc)
        contact_entry = next((d for d in dbs if d["rel"] == "contact/contact.db"), None)
        msg_entries = [d for d in dbs if re.match(r"message/message_\d+\.db$", d["rel"])]
        key_ok = contact_entry is not None and contact_entry["key_id"] in keys_by_id
        states.append({
            "acc": acc,
            "dbs": dbs,
            "contact_entry": contact_entry,
            "msg_entries": sorted(msg_entries, key=lambda d: d["rel"]),
            "logged_in": key_ok,
        })
    return states


def cmd_list_groups(states: list[dict], keys_by_id: dict[str, str], db_cache: DecryptedDBCache, start_ts: int, end_ts: int) -> int:
    any_logged = False
    for st in states:
        acc = st["acc"]
        if not st["logged_in"]:
            print(f"\n=== 账号 {acc['name']} —— 未登录（取不到密钥），跳过 ===")
            continue
        any_logged = True
        ce = st["contact_entry"]
        contact_path = db_cache.get(ce["key_id"], ce["path"], keys_by_id[ce["key_id"]])
        if not contact_path:
            print(f"\n=== 账号 {acc['name']} —— contact.db 解密失败，跳过 ===")
            continue
        con = open_db(contact_path)
        groups = con.execute(
            "SELECT username, COALESCE(nick_name, ''), COALESCE(remark, '') FROM contact WHERE username LIKE '%@chatroom'"
        ).fetchall()
        con.close()

        # 今日消息数（需要 message_N.db）
        counts: dict[str, int] = {}
        msg_conns: list[sqlite3.Connection] = []
        for me in st["msg_entries"]:
            khex = keys_by_id.get(me["key_id"])
            if not khex:
                continue
            p = db_cache.get(me["key_id"], me["path"], khex)
            if p:
                try:
                    msg_conns.append(open_db(p))
                except Exception:
                    pass
        if msg_conns:
            table_names: set[str] = set()
            for mc in msg_conns:
                for (t,) in mc.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'Msg_%'"):
                    table_names.add(t)
            for u, nick, remark in groups:
                tbl = "Msg_" + hashlib.md5(u.encode("utf-8")).hexdigest()
                if tbl not in table_names:
                    continue
                for mc in msg_conns:
                    try:
                        r = mc.execute(f"SELECT COUNT(*) FROM [{tbl}] WHERE create_time >= ? AND create_time < ?", (start_ts, end_ts)).fetchone()
                        if r and r[0]:
                            counts[u] = r[0]
                            break
                    except sqlite3.Error:
                        continue
            for mc in msg_conns:
                mc.close()

        named = [(counts.get(u, 0), nick or remark or u, u) for u, nick, remark in groups if (nick or remark)]
        named.sort(key=lambda x: (-x[0], x[1]))
        total_today = sum(1 for _, _, u in named if counts.get(u, 0)) + sum(1 for u, nick, remark in groups if (not (nick or remark)) and counts.get(u, 0))
        print(f"\n=== 账号 {acc['name']}（今天 {total_today} 个群有新消息 / 共 {len(groups)} 个群）===")
        for cnt, name, u in named[:200]:
            print(f"  {cnt:5d}  {name}")
        shown = min(len(named), 200)
        if len(named) > shown:
            print(f"  … 其余 {len(named) - shown} 个群省略")
    if not any_logged:
        print("\n没有已登录的微信账号可用。请确认电脑版微信已登录并保持运行。")
        return 1
    return 0


def main(argv: Optional[list[str]] = None) -> int:
    ap = argparse.ArgumentParser(
        prog="wx_group_export.py",
        description="导出微信指定群、指定日期的全部聊天记录到 Excel（默认今天）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "示例：\n"
            "  python wx_group_export.py --group \"深大26级优质家教群1\"\n"
            "  python wx_group_export.py --group \"深大26级优质家教群1\" --date 2026-12-17\n"
            "  python wx_group_export.py --list-groups\n"
            "  python wx_group_export.py --group \"群名\" -o D:\\桌面\\聊天记录.xlsx\n"
        ),
    )
    ap.add_argument("--group", "-g", help="微信群的群名（或群 wxid / 备注名）")
    ap.add_argument("--date", "-d", default="today", help="日期 YYYY-MM-DD，默认今天（也可写 today / yesterday）")
    ap.add_argument("--account", "-a", default="", help="只处理指定账号（账号目录名或 wxid 前缀），默认自动")
    ap.add_argument("--list-groups", action="store_true", help="列出所有已登录账号下的群（含今天消息数）")
    ap.add_argument("--out", "-o", default="", help="输出的 xlsx 文件路径，或输出目录")
    ap.add_argument("--data-dir", default="", help="手动指定微信数据目录（xwechat_files 或它的上一级），默认自动查找")
    ap.add_argument("--quiet", "-q", action="store_true", help="少打印一些过程信息")
    ap.add_argument("--no-cache", action="store_true", help="忽略本地解密缓存，强制重新解密")
    args = ap.parse_args(argv)

    if not args.group and not args.list_groups:
        ap.print_help()
        return 2

    day = parse_date_arg(args.date)
    date_str = day.strftime("%Y-%m-%d")
    start_ts = int(day.timestamp())
    end_ts = int((day + timedelta(days=1)).timestamp())

    t_start = time.time()
    root = find_xwechat_root(args.data_dir)
    if not root:
        print("[x] 找不到微信数据目录（xwechat_files）。请确认已安装并登录电脑版微信 4.x；")
        print("    若微信的数据目录是自定义位置，可用 --data-dir 手动指定，例如：")
        print('    python wx_group_export.py --group "群名" --data-dir "D:\\你的路径\\xwechat_files"')
        return 1
    if not args.quiet:
        print(f"[*] 微信数据目录：{root}")

    accounts = list_accounts(root)
    if args.account:
        key = args.account.strip().lower()
        accounts = [a for a in accounts if key in a["name"].lower() or a["wxid"].lower().startswith(key)]
        if not accounts:
            print(f"[x] 没找到账号：{args.account}")
            return 1
    if not accounts:
        print("[x] 数据目录下没有账号（wxid_*）")
        return 1

    cache_dir = default_cache_dir()
    key_store = KeyStore(cache_dir / "keys.json")
    db_cache = DecryptedDBCache(cache_dir / "dbcache")
    if args.no_cache:
        db_cache.meta.clear()
        key_store.miss.clear()
        key_store.save()

    # 1) 收集所有库文件 & 确保密钥就绪
    all_dbs: list[dict] = []
    for acc in accounts:
        all_dbs.extend(collect_db_files(acc))
    if not args.quiet:
        print(f"[*] 共 {len(accounts)} 个账号目录，{len(all_dbs)} 个数据库文件")
        print("[1/4] 准备数据库密钥…")
    try:
        keys_by_id = ensure_keys(all_dbs, key_store, quiet=args.quiet)
    except RuntimeError as e:
        print(f"[x] {e}")
        return 1
    if not keys_by_id:
        print("[x] 没能从微信进程取到任何数据库密钥（微信可能未登录，或版本不受支持）。")
        return 1
    if not args.quiet:
        print(f"      已就绪 {len(keys_by_id)}/{len(all_dbs)} 个库的密钥")

    states = load_account_state(accounts, keys_by_id, db_cache)

    # --list-groups 模式
    if args.list_groups:
        return cmd_list_groups(states, keys_by_id, db_cache, start_ts, end_ts)

    # 2) 找群
    if not args.quiet:
        print(f"[2/4] 查找群「{args.group}」…")
    matches: list[dict] = []   # {acc, state, username, nick}
    fuzzy_all: list[tuple[str, str, str]] = []   # (账号, 群名, wxid)
    for st in states:
        acc = st["acc"]
        if not st["logged_in"]:
            if not args.quiet:
                print(f"      账号 {acc['name']}：未登录或取不到密钥，跳过")
            continue
        ce = st["contact_entry"]
        contact_path = db_cache.get(ce["key_id"], ce["path"], keys_by_id[ce["key_id"]])
        if not contact_path:
            if not args.quiet:
                print(f"      账号 {acc['name']}：contact.db 解密失败，跳过")
            continue
        con = open_db(contact_path)
        try:
            exact, fuzzy = find_groups(con, args.group)
        finally:
            con.close()
        for u, nick, remark in exact:
            matches.append({"state": st, "username": u, "nick": nick or remark or u, "had_remark": bool(remark)})
        for u, nick, remark in fuzzy:
            fuzzy_all.append((acc["name"], nick or remark or u, u))

    if not matches:
        print(f"[x] 没找到群「{args.group}」。")
        if fuzzy_all:
            print("    相近的群名：")
            for _, name, _ in fuzzy_all[:15]:
                print(f"      · {name}")
        else:
            print("    可以先用 --list-groups 查看所有群名。")
        return 1

    if not args.quiet:
        for m in matches:
            print(f"      → 账号 {m['state']['acc']['name']}：{m['nick']}（{m['username']}）")

    # 3) 逐个群读取消息
    out_dir = Path(__file__).resolve().parent / "output"
    out_arg = Path(args.out) if args.out else None
    rc = 0
    for mi, m in enumerate(matches):
        st = m["state"]
        acc = st["acc"]
        self_wxid = acc["wxid"]
        username = m["username"]
        table = "Msg_" + hashlib.md5(username.encode("utf-8")).hexdigest()

        if not args.quiet:
            print(f"[3/4] 读取 {date_str} 的聊天记录（{m['nick']}）…")

        # contact 连接（昵称/备注）
        ce = st["contact_entry"]
        contact_path = db_cache.get(ce["key_id"], ce["path"], keys_by_id[ce["key_id"]])
        ccon = open_db(contact_path)
        contacts: dict[str, tuple[str, str]] = {}
        for u, nick, remark in ccon.execute("SELECT username, COALESCE(nick_name,''), COALESCE(remark,'') FROM contact"):
            contacts[u] = (nick.strip(), remark.strip())
        gnick: dict[str, str] = {}
        row = None
        try:
            row = ccon.execute("SELECT ext_buffer FROM chat_room WHERE username=?", (username,)).fetchone()
        except sqlite3.Error:
            pass
        if row and row[0]:
            gnick = parse_room_nicknames(row[0])
        ccon.close()

        # 解密 message_N.db 并定位消息表
        msg_conns: list[sqlite3.Connection] = []
        msg_con = None
        for me in st["msg_entries"]:
            khex = keys_by_id.get(me["key_id"])
            if not khex:
                continue
            p = db_cache.get(me["key_id"], me["path"], khex)
            if not p:
                continue
            try:
                mc = open_db(p)
                mc.execute("SELECT 1 FROM sqlite_master LIMIT 1").fetchall()
            except sqlite3.Error:
                continue
            msg_conns.append(mc)
            msg_con = locate_msg_table([mc], table)
            if msg_con:
                break
        if msg_con is None:
            print(f"[x] 账号 {acc['name']} 的消息库里找不到群 {m['nick']} 的消息表（{table}），该群可能没有本地记录。")
            for mc in msg_conns:
                mc.close()
            rc = 1
            continue

        raw_msgs = read_messages(msg_con, table, start_ts, end_ts)
        n2u = dict(msg_con.execute("SELECT rowid, user_name FROM Name2Id").fetchall())

        # 4) 组装行
        rows_out: list[dict] = []
        senders: set[str] = set()
        for msg in raw_msgs:
            content = decompress_content(msg["content"], msg["ct"])
            wxid = n2u.get(msg["real_sender_id"], "") or ""
            hint, body = _strip_group_prefix(content, wxid)
            if not wxid:
                wxid = hint
            # 显示名：群昵称 > 备注 > 昵称 > wxid
            kind, text = summarize_message(msg["local_type"], body)
            if wxid == username or not wxid:
                sender_name = "系统" if kind == "系统消息" else m["nick"]
            else:
                nick, remark = contacts.get(wxid, ("", ""))
                sender_name = gnick.get(wxid, "") or remark or nick or wxid
            text = U2005_RE.sub(" ", text or "")
            text = XLSX_ILLEGAL_RE.sub("", text)
            sender_name = XLSX_ILLEGAL_RE.sub("", sender_name)
            if len(text) > 30000:
                text = text[:30000] + "…"
            rows_out.append({
                "time_str": datetime.fromtimestamp(msg["create_time"]).strftime("%Y-%m-%d %H:%M:%S"),
                "sender": sender_name,
                "kind": kind,
                "text": text,
            })
            if sender_name:
                senders.add(sender_name)

        # 5) 导出
        if out_arg is None:
            out_dir.mkdir(parents=True, exist_ok=True)
            suffix = f"_{mi + 1}" if len(matches) > 1 else ""
            out_path = out_dir / f"{safe_filename(m['nick'])}_{date_str}{suffix}.xlsx"
        elif out_arg.suffix.lower() == ".xlsx" and len(matches) == 1:
            out_path = out_arg
        else:
            out_arg.mkdir(parents=True, exist_ok=True)
            suffix = f"_{mi + 1}" if len(matches) > 1 else ""
            out_path = out_arg / f"{safe_filename(m['nick'])}_{date_str}{suffix}.xlsx"

        export_excel(rows_out, out_path, m["nick"], date_str)
        for mc in msg_conns:
            mc.close()

        if rows_out:
            print(f"[OK] {out_path}")
            print(f"     {len(rows_out)} 条消息 · {len(senders)} 位成员 · 日期 {date_str}")
        else:
            print(f"[OK] {out_path}")
            print(f"     {date_str} 这天该群没有聊天记录（已生成空表格）")

    if not args.quiet:
        print(f"[*] 总耗时 {time.time() - t_start:.1f}s")
    return rc


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    sys.exit(main())
