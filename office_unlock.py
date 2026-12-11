#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
office_unlock.py —— Office 文档保护批量解除工具

用途
----
批量移除 Word / Excel / PowerPoint 文档中的编辑限制、修改限制、只读限制，包括：

  * Word      ：限制编辑（documentProtection）、修改密码 / 只读推荐（writeProtection）、
                标记为最终状态（_MarkAsFinal）、安全等级元数据（DocSecurity）
  * Excel     ：工作表保护（sheetProtection）、工作簿结构与窗口保护（workbookProtection）、
                允许编辑区域（protectedRanges）、密码以修改 / 只读推荐（fileSharing）
  * PowerPoint：密码以修改（modifyVerifier）
  * 通用      ：NTFS 只读属性、来自网络文件的受保护视图标记（Zone.Identifier）

使用方式
--------
1. 拖放：先执行一次 `--shortcut` 生成 Office解除限制.lnk，把文件或文件夹拖到该
   快捷方式上即可。（Windows 的文件关联只把脚本自身传给解释器，因此直接把文件
   拖到 .py 本身上是收不到参数的，必须走快捷方式或控制台。）
2. 双击：不带参数运行时，自动扫描「当前工作目录」与「程序所在目录」；两处都没有
   文档时改为交互式输入——可以把文件直接拖进控制台窗口，路径会自动填入。
3. 命令行：`office_unlock.py "D:\合同" --dry-run`。
4. 辅助：`--shortcut` 生成支持拖放的快捷方式；`--install-deps` 从本地 wheels
   目录离线安装 pywin32（按解释器位数自动选轮子）。

写入方式
--------
直接覆盖原文件，默认不产生备份。改写采用「同目录临时文件 + 原子替换」，
中途失败时原文件保持完好；临时文件在替换后立即删除，不会残留。
运行日志固定写入程序目录下的「运行日志.txt」单个文件，不创建任何目录。

依赖
----
核心功能仅使用 Python 标准库，无需联网、无需安装 Office。
pywin32 为可选项：仅在需要处理旧版 .doc / .xls 的「限制编辑」且本机装有
Office / WPS 时才会被调用；缺失时自动降级，不影响其他格式。

退出码
------
0 全部处理完毕（含跳过项）；1 存在处理失败项；2 参数或环境错误。
"""

from __future__ import annotations

import argparse
import gc
import os
import platform
import re
import shutil
import struct
import subprocess
import sys
import time
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable, Iterator, Optional

__version__ = "1.2.0"

# --------------------------------------------------------------------------- #
# 常量
# --------------------------------------------------------------------------- #

APP_TITLE = "Office 文档保护解除工具"

WORD_EXT = {".doc", ".docx", ".docm", ".dot", ".dotx", ".dotm"}
EXCEL_EXT = {".xls", ".xlsx", ".xlsm", ".xlt", ".xltx", ".xltm"}
PPT_EXT = {".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".pot", ".potx"}
SUPPORTED_EXT = WORD_EXT | EXCEL_EXT | PPT_EXT

OOXML_EXT = {".docx", ".docm", ".dotx", ".dotm",
             ".xlsx", ".xlsm", ".xltx", ".xltm",
             ".pptx", ".pptm", ".ppsx", ".potx"}

BACKUP_DIR_NAME = "_unlock_backup"      # 仅在显式 --backup 时才会出现
LOG_FILE_NAME = "运行日志.txt"           # 程序目录下的单个日志文件，不建目录

CFB_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGIC = b"PK\x03\x04"

# 状态
ST_CHANGED = "changed"
ST_CLEAN = "clean"
ST_DRY = "dry"
ST_ENCRYPTED = "encrypted"
ST_LOCKED = "locked"
ST_UNSUPPORTED = "unsupported"
ST_FAILED = "failed"

STATUS_LABEL = {
    ST_CHANGED: "已解除",
    ST_CLEAN: "无需处理",
    ST_DRY: "预演将改",
    ST_ENCRYPTED: "需打开密码",
    ST_LOCKED: "文件被占用",
    ST_UNSUPPORTED: "格式不支持",
    ST_FAILED: "处理失败",
}

STATUS_MARK = {
    ST_CHANGED: "OK",
    ST_CLEAN: "--",
    ST_DRY: "..",
    ST_ENCRYPTED: "PW",
    ST_LOCKED: "LK",
    ST_UNSUPPORTED: "??",
    ST_FAILED: "XX",
}

# FIB (Word 二进制) 标志位
FIB_IDENT = 0xA5EC
FIB_FLAG_ENCRYPTED = 0x0100          # fEncrypted：打开密码
FIB_FLAG_READONLY_RECOMMENDED = 0x0400  # fReadOnlyRecommended：只读推荐
FIB_FLAG_WRITE_RESERVATION = 0x0800     # fWriteReservation：修改密码 / 写保护

# BIFF (Excel 二进制) 记录
BIFF_FILEPASS = 0x002F
BIFF_PROTECT = 0x0012

END_OF_CHAIN = 0xFFFFFFFE


class ToolError(Exception):
    """可预期的处理错误，携带面向用户的说明。"""


class EncryptedError(ToolError):
    """文件带打开密码，无法在不提供密码的前提下处理。"""


# --------------------------------------------------------------------------- #
# 控制台与日志
# --------------------------------------------------------------------------- #

def setup_console() -> None:
    """把控制台与标准流统一到 UTF-8，避免中文乱码。"""
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.kernel32.SetConsoleOutputCP(65001)
            ctypes.windll.kernel32.SetConsoleCP(65001)
        except Exception:
            pass
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]
        except Exception:
            pass


class RunLog:
    """同时写控制台与日志文件的轻量记录器。

    日志固定为程序目录下的单个文本文件，不创建任何目录；多次运行追加写入，
    超过 2 MB 时自动从头重写，避免无限增长。
    """

    MAX_BYTES = 2 * 1024 * 1024

    def __init__(self, path: Optional[Path]) -> None:
        self.path = path
        self._fh = None
        if path is None:
            return
        try:
            if path.exists() and path.stat().st_size > self.MAX_BYTES:
                path.unlink()
            fresh = (not path.exists()) or path.stat().st_size == 0
            self._fh = open(path, "a", encoding="utf-8-sig" if fresh else "utf-8",
                            newline="\r\n")
        except OSError:
            self._fh = None
            self.path = None

    def line(self, text: str = "") -> None:
        print(text)
        if self._fh:
            self._fh.write(text + "\n")
            self._fh.flush()

    def event(self, status: str, path: Path, actions: Iterable[str], note: str = "") -> None:
        acts = "、".join(actions) if actions else ""
        mark = STATUS_MARK.get(status, "??")
        label = STATUS_LABEL.get(status, status)
        console = f"[{mark}] {label}  {path.name}"
        if acts:
            console += f"  <{acts}>"
        if note:
            console += f"  ({note})"
        print(console)
        if self._fh:
            stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self._fh.write(f"[{stamp}][{mark}] {label}\t{path}\t{acts}\t{note}\n")
            self._fh.flush()

    def close(self) -> None:
        if self._fh:
            try:
                self._fh.close()
            finally:
                self._fh = None


# --------------------------------------------------------------------------- #
# 结果模型
# --------------------------------------------------------------------------- #

@dataclass
class Result:
    path: Path
    status: str
    actions: list[str] = field(default_factory=list)
    note: str = ""
    backup: Optional[Path] = None
    error: str = ""


@dataclass
class Options:
    dry_run: bool = False
    backup: bool = False           # 默认直接覆盖原文件，不留备份
    recurse: bool = True
    keep_time: bool = True
    clear_readonly: bool = True
    clear_zone: bool = True
    office_mode: str = "auto"      # auto / on / off
    backup_root: Optional[Path] = None
    verbose: bool = False


# --------------------------------------------------------------------------- #
# 文件系统辅助
# --------------------------------------------------------------------------- #

def is_readonly(path: Path) -> bool:
    try:
        return not os.access(path, os.W_OK)
    except OSError:
        return False


def clear_readonly(path: Path) -> bool:
    """清除 NTFS 只读属性。返回是否发生了变更。"""
    try:
        st = os.stat(path)
    except OSError:
        return False
    if not (st.st_mode & 0o200):
        try:
            os.chmod(path, st.st_mode | 0o200)
            return True
        except OSError:
            return False
    return False


def is_file_locked(path: Path) -> bool:
    """判断文件是否被其他进程独占——用「拒绝共享」方式打开，与只读属性无关。"""
    if not path.exists():
        return True
    if os.name != "nt":
        try:
            with open(path, "r+b"):
                return False
        except OSError:
            return True
    try:
        import ctypes
        from ctypes import wintypes
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.CreateFileW.restype = wintypes.HANDLE
        kernel32.CreateFileW.argtypes = [
            wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
            wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE,
        ]
        handle = kernel32.CreateFileW(
            str(path), 0x80000000, 0, None, 3, 0x80, None   # GENERIC_READ, 共享=0
        )
        invalid = ctypes.c_void_p(-1).value
        if handle in (None, invalid):
            return True
        kernel32.CloseHandle(handle)
        return False
    except Exception:
        try:
            with open(path, "r+b"):
                return False
        except OSError:
            return True


def has_zone_identifier(path: Path) -> bool:
    """是否存在 Zone.Identifier 备用数据流（来自网络/邮件的标记）。"""
    if os.name != "nt":
        return False
    try:
        with open(str(path) + ":Zone.Identifier", "rb") as fh:
            fh.read(1)
        return True
    except OSError:
        return False


def remove_zone_identifier(path: Path) -> bool:
    """删除 Zone.Identifier 备用数据流，消除「受保护的视图」黄条。"""
    if os.name != "nt":
        return False
    if not has_zone_identifier(path):
        return False
    try:
        import ctypes
        ok = ctypes.windll.kernel32.DeleteFileW(str(path) + ":Zone.Identifier")
        return bool(ok)
    except Exception:
        return False


def unique_path(base: Path) -> Path:
    if not base.exists():
        return base
    stem, suffix = base.stem, base.suffix
    for i in range(1, 1000):
        cand = base.with_name(f"{stem}({i}){suffix}")
        if not cand.exists():
            return cand
    return base.with_name(f"{stem}({int(time.time())}){suffix}")


def make_backup(src: Path, root: Path, stamp: str, override: Optional[Path]) -> Path:
    base = override if override is not None else (root / BACKUP_DIR_NAME / stamp)
    try:
        rel = src.resolve().relative_to(root.resolve())
    except (ValueError, OSError):
        rel = Path(src.name)
    dest = base / rel
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest = unique_path(dest)
    shutil.copy2(src, dest)
    return dest


# --------------------------------------------------------------------------- #
# OOXML：字节透明 XML 改写
# --------------------------------------------------------------------------- #

_PRE = r"(?:[A-Za-z_][\w.\-]*:)?"


def _attr_on(attrs: str, name: str, default: bool = True) -> bool:
    m = re.search(r"\b" + name + r"\s*=\s*[\"']([^\"']*)[\"']", attrs)
    if not m:
        return default
    return m.group(1).strip().lower() not in ("0", "false", "off", "no")


def _attr_present(attrs: str, name: str) -> bool:
    return re.search(r"\b" + name + r"\s*=", attrs) is not None


def _strip_if(text: str, tag: str, predicate: Callable[[str], bool]) -> tuple[str, int]:
    """按属性条件摘除标签；兼容命名空间前缀、自闭合与成对两种写法。

    predicate 收到属性串，返回 True 表示该元素确实构成限制、应当摘除。
    """
    pat = re.compile(
        r"<" + _PRE + tag + r"\b([^>]*?)(?:/>|>.*?</" + _PRE + tag + r"\s*>)", re.S
    )
    count = 0

    def _sub(m: re.Match) -> str:
        nonlocal count
        if predicate(m.group(1)):
            count += 1
            return ""
        return m.group(0)

    return pat.sub(_sub, text), count


def _locked(attrs: str, keys: tuple[str, ...]) -> bool:
    """保护元素是否真正生效：空元素、显式关闭的属性都视为残留。"""
    if not attrs.strip():
        return False
    for key in keys:
        if _attr_present(attrs, key):
            return _attr_on(attrs, key, default=True)
    return True


def _decode_part(data: bytes) -> tuple[str, Callable[[str], bytes]]:
    """把 XML 部件解码为「字符下标 == 字节下标」的字符串，并返回对应的编码器。"""
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = data.decode("utf-16", "surrogatepass")
        return text, lambda s: s.encode("utf-16", "surrogatepass")
    return data.decode("iso-8859-1"), lambda s: s.encode("iso-8859-1")


# ---- 各部件处理器 --------------------------------------------------------- #

def _h_word_settings(text: str) -> tuple[str, list[str]]:
    """word/settings.xml：限制编辑 + 修改密码 / 只读推荐。"""
    actions: list[str] = []

    # 限制编辑：仅摘除 enforcement 为真的；enforcement="0" 只是面板残留
    text, n = _strip_if(
        text, "documentProtection",
        lambda a: _attr_on(a, "enforcement", default=True),
    )
    if n:
        actions.append(f"限制编辑×{n}")

    # 修改密码 / 只读推荐：空元素不构成限制
    text, n = _strip_if(text, "writeProtection", lambda a: bool(a.strip()))
    if n:
        actions.append(f"修改密码/只读推荐×{n}")

    return text, actions


def _h_xl_workbook(text: str) -> tuple[str, list[str]]:
    """xl/workbook.xml：工作簿结构保护 + 密码以修改 / 只读推荐。"""
    actions: list[str] = []

    text, n = _strip_if(
        text, "workbookProtection",
        lambda a: _locked(a, ("lockStructure", "lockWindows")),
    )
    if n:
        actions.append(f"工作簿保护×{n}")

    text, n = _strip_if(
        text, "fileSharing",
        lambda a: (_attr_on(a, "readOnlyRecommended", default=False)
                   or _attr_present(a, "reservationPassword")),
    )
    if n:
        actions.append(f"密码以修改/只读推荐×{n}")

    return text, actions


def _h_xl_sheet(text: str) -> tuple[str, list[str]]:
    """xl/worksheets|chartsheets/*.xml：工作表保护 + 允许编辑区域。"""
    actions: list[str] = []

    # 容器先摘，内部 protectedRange 随之消失
    has_ranges = "protectedRange" in text
    if has_ranges:
        text, n = _strip_if(text, "protectedRanges", lambda a: True)
        if n:
            actions.append(f"编辑区域限制×{n}")

    text, n = _strip_if(text, "sheetProtection", lambda a: _locked(a, ("sheet",)))
    if n:
        actions.append(f"工作表保护×{n}")

    return text, actions


def _h_ppt_presentation(text: str) -> tuple[str, list[str]]:
    actions: list[str] = []
    text, n = _strip_if(text, "modifyVerifier", lambda a: bool(a.strip()))
    if n:
        actions.append(f"密码以修改×{n}")
    return text, actions


def _h_custom_props(text: str) -> tuple[str, list[str]]:
    """docProps/custom.xml：移除「标记为最终状态」。"""
    actions: list[str] = []
    pat = re.compile(
        r"<property\b[^>]*?name\s*=\s*[\"']_MarkAsFinal[\"'][^>]*?>.*?</property\s*>", re.S
    )
    text, n = pat.subn("", text)
    if n:
        actions.append("标记为最终状态")
    return text, actions


def _h_app_props(text: str) -> tuple[str, list[str]]:
    """docProps/app.xml：安全等级元数据归零。"""
    actions: list[str] = []

    def _sub(m: re.Match) -> str:
        try:
            value = int(m.group(1))
        except ValueError:
            value = 0
        if value == 0:
            return m.group(0)
        actions.append("安全等级元数据")
        return "<DocSecurity>0</DocSecurity>"

    text = re.sub(r"<DocSecurity>\s*(\d+)\s*</DocSecurity>", _sub, text)
    return text, actions


def _ooxml_handler(name: str) -> Optional[Callable[[str], tuple[str, list[str]]]]:
    low = name.lower().lstrip("/")
    if low == "word/settings.xml":
        return _h_word_settings
    if low == "xl/workbook.xml":
        return _h_xl_workbook
    if low.startswith("xl/worksheets/") or low.startswith("xl/chartsheets/"):
        return _h_xl_sheet
    if low == "ppt/presentation.xml":
        return _h_ppt_presentation
    if low == "docprops/custom.xml":
        return _h_custom_props
    if low == "docprops/app.xml":
        return _h_app_props
    return None


# ---- OOXML 主流程 --------------------------------------------------------- #

def unlock_ooxml(path: Path, opts: Options) -> tuple[str, list[str], str]:
    """解包 → 逐部件正则摘除保护元素 → 重新打包（保持条目顺序）。"""
    try:
        with zipfile.ZipFile(path) as zf:
            infos = zf.infolist()
            payload: list[tuple[zipfile.ZipInfo, bytes]] = [(i, zf.read(i.filename)) for i in infos]
            comment = zf.comment
    except zipfile.BadZipFile as exc:
        raise ToolError(f"压缩包结构损坏：{exc}") from exc

    actions: list[str] = []
    replaced: dict[str, bytes] = {}

    for info, data in payload:
        if info.is_dir():
            continue
        handler = _ooxml_handler(info.filename)
        if handler is None:
            continue
        text, encoder = _decode_part(data)
        new_text, acts = handler(text)
        if new_text == text:
            continue
        new_bytes = encoder(new_text)
        # 自检：改写后必须是合法 XML，否则放弃该部件
        if not _xml_ok(new_bytes):
            raise ToolError(f"部件 {info.filename} 改写后 XML 非法，已中止")
        replaced[info.filename] = new_bytes
        actions.extend(acts)

    if not replaced:
        return ST_CLEAN, [], ""

    if opts.dry_run:
        return ST_DRY, _dedupe(actions), ""

    _rewrite_zip(path, payload, replaced, comment)
    _verify_ooxml(path, replaced)
    return ST_CHANGED, _dedupe(actions), ""


def _xml_ok(data: bytes) -> bool:
    import xml.etree.ElementTree as ET
    try:
        ET.fromstring(data)
        return True
    except ET.ParseError:
        return False


def _dedupe(items: Iterable[str]) -> list[str]:
    seen: dict[str, None] = {}
    for it in items:
        seen.setdefault(it, None)
    return list(seen.keys())


def _rewrite_zip(path: Path, payload, replaced: dict[str, bytes], comment: bytes) -> None:
    tmp = path.with_name(path.name + ".unlocktmp")
    try:
        with zipfile.ZipFile(tmp, "w") as out:
            out.comment = comment
            for info, data in payload:
                new_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                new_info.compress_type = info.compress_type
                new_info.external_attr = info.external_attr
                new_info.internal_attr = info.internal_attr
                new_info.create_system = info.create_system
                new_info.comment = info.comment
                out.writestr(new_info, replaced.get(info.filename, data))
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def _verify_ooxml(path: Path, replaced: dict[str, bytes]) -> None:
    try:
        with zipfile.ZipFile(path) as zf:
            bad = zf.testzip()
            if bad is not None:
                raise ToolError(f"重新打包后校验失败：{bad}")
            for name in replaced:
                if not _xml_ok(zf.read(name)):
                    raise ToolError(f"重新打包后部件损坏：{name}")
    except zipfile.BadZipFile as exc:
        raise ToolError(f"重新打包后压缩包损坏：{exc}") from exc


# --------------------------------------------------------------------------- #
# CFB（复合文档）最小读写实现
# --------------------------------------------------------------------------- #

@dataclass
class CfbEntry:
    name: str
    type: int          # 1=storage 2=stream 5=root
    start: int
    size: int
    index: int


class CfbFile:
    """只做「定位数据流 → 原地改几个字节」，不重建容器。"""

    def __init__(self, data: bytes) -> None:
        if data[:8] != CFB_MAGIC:
            raise ToolError("不是有效的 CFB 复合文档")
        self.buf = bytearray(data)
        self.sector_size = 1 << struct.unpack_from("<H", data, 0x1E)[0]
        self.mini_sector_size = 1 << struct.unpack_from("<H", data, 0x20)[0]
        self.dir_start = struct.unpack_from("<I", data, 0x30)[0]
        self.mini_cutoff = struct.unpack_from("<I", data, 0x38)[0]
        self.minifat_start = struct.unpack_from("<I", data, 0x3C)[0]
        self.difat_start = struct.unpack_from("<I", data, 0x44)[0]
        if self.sector_size not in (512, 4096):
            raise ToolError("CFB 扇区大小异常")
        self._load_fat()
        self._load_dir()
        self._load_minifat()

    # -- 基础寻址 --
    def _sector_off(self, sid: int) -> int:
        return (sid + 1) * self.sector_size

    def _read_sector(self, sid: int) -> bytes:
        off = self._sector_off(sid)
        return bytes(self.buf[off:off + self.sector_size])

    def _load_fat(self) -> None:
        fat_sids: list[int] = []
        for i in range(109):
            sid = struct.unpack_from("<I", self.buf, 0x4C + i * 4)[0]
            if sid >= 0xFFFFFFFA:
                break
            fat_sids.append(sid)
        nxt = self.difat_start
        guard = 0
        while nxt < 0xFFFFFFFA and guard < 4096:
            sec = self._read_sector(nxt)
            per = self.sector_size // 4
            for i in range(per - 1):
                sid = struct.unpack_from("<I", sec, i * 4)[0]
                if sid < 0xFFFFFFFA:
                    fat_sids.append(sid)
            nxt = struct.unpack_from("<I", sec, (per - 1) * 4)[0]
            guard += 1
        fat: list[int] = []
        for sid in fat_sids:
            sec = self._read_sector(sid)
            fat.extend(struct.unpack_from("<%dI" % (len(sec) // 4), sec, 0))
        self.fat = fat

    def _chain(self, start: int) -> list[int]:
        out: list[int] = []
        seen: set[int] = set()
        sid = start
        while sid < 0xFFFFFFFA and sid not in seen and sid < len(self.fat):
            seen.add(sid)
            out.append(sid)
            sid = self.fat[sid]
        return out

    def _load_dir(self) -> None:
        raw = b"".join(self._read_sector(s) for s in self._chain(self.dir_start))
        self.entries: list[CfbEntry] = []
        for i in range(0, len(raw) - 127, 128):
            e = raw[i:i + 128]
            etype = e[66]
            if etype == 0:
                continue
            name_len = struct.unpack_from("<H", e, 64)[0]
            name = e[:max(0, name_len - 2)].decode("utf-16-le", "replace") if name_len >= 2 else ""
            self.entries.append(CfbEntry(
                name=name,
                type=etype,
                start=struct.unpack_from("<I", e, 116)[0],
                size=struct.unpack_from("<Q", e, 120)[0],
                index=i // 128,
            ))

    def _load_minifat(self) -> None:
        raw = b"".join(self._read_sector(s) for s in self._chain(self.minifat_start))
        self.minifat = list(struct.unpack_from("<%dI" % (len(raw) // 4), raw, 0)) if raw else []

    def _mini_chain(self, start: int) -> list[int]:
        out: list[int] = []
        seen: set[int] = set()
        sid = start
        while sid < 0xFFFFFFFA and sid not in seen and sid < len(self.minifat):
            seen.add(sid)
            out.append(sid)
            sid = self.minifat[sid]
        return out

    def root(self) -> Optional[CfbEntry]:
        for e in self.entries:
            if e.type == 5:
                return e
        return None

    def find(self, *names: str) -> Optional[CfbEntry]:
        wanted = {n.lower() for n in names}
        for e in self.entries:
            if e.type == 2 and e.name.lower() in wanted:
                return e
        return None

    def _mini_stream(self) -> bytes:
        root = self.root()
        if root is None:
            return b""
        return b"".join(self._read_sector(s) for s in self._chain(root.start))[:root.size]

    def read_stream(self, entry: CfbEntry) -> bytes:
        if entry.size < self.mini_cutoff:
            mini = self._mini_stream()
            data = b"".join(
                mini[s * self.mini_sector_size:(s + 1) * self.mini_sector_size]
                for s in self._mini_chain(entry.start)
            )
        else:
            data = b"".join(self._read_sector(s) for s in self._chain(entry.start))
        return data[:entry.size]

    def patch(self, entry: CfbEntry, offset: int, payload: bytes) -> None:
        """把 payload 写入数据流的指定偏移（长度不变，原地覆盖）。"""
        if offset < 0 or offset + len(payload) > entry.size:
            raise ToolError("写入越界，已放弃修改")
        if entry.size < self.mini_cutoff:
            root = self.root()
            if root is None:
                raise ToolError("CFB 根目录缺失")
            mini_chain = self._mini_chain(entry.start)
            root_chain = self._chain(root.start)
            for i, byte in enumerate(payload):
                pos = offset + i
                m, within = divmod(pos, self.mini_sector_size)
                if m >= len(mini_chain):
                    raise ToolError("迷你流链断裂")
                ms_off = mini_chain[m] * self.mini_sector_size + within
                sidx, w = divmod(ms_off, self.sector_size)
                if sidx >= len(root_chain):
                    raise ToolError("迷你流映射越界")
                self.buf[self._sector_off(root_chain[sidx]) + w] = byte
        else:
            chain = self._chain(entry.start)
            for i, byte in enumerate(payload):
                pos = offset + i
                sidx, w = divmod(pos, self.sector_size)
                if sidx >= len(chain):
                    raise ToolError("扇区链断裂")
                self.buf[self._sector_off(chain[sidx]) + w] = byte


# --------------------------------------------------------------------------- #
# 旧版二进制格式
# --------------------------------------------------------------------------- #

def unlock_doc(path: Path, opts: Options) -> tuple[str, list[str], str]:
    """清除 .doc 的只读推荐与修改密码标志位（FIB flags）。"""
    try:
        data = path.read_bytes()
    except OSError as exc:
        raise ToolError(f"读取失败：{exc}") from exc

    cfb = CfbFile(data)
    entry = cfb.find("WordDocument")
    if entry is None:
        raise ToolError("未找到 WordDocument 数据流，文件可能已损坏")

    head = cfb.read_stream(entry)[:32]
    if len(head) < 12 or struct.unpack_from("<H", head, 0)[0] != FIB_IDENT:
        raise ToolError("WordDocument 流头校验失败")

    flags = struct.unpack_from("<H", head, 0x0A)[0]
    if flags & FIB_FLAG_ENCRYPTED:
        raise EncryptedError("文件设置了打开密码")

    cleared = flags & ~(FIB_FLAG_READONLY_RECOMMENDED | FIB_FLAG_WRITE_RESERVATION)
    if cleared == flags:
        return ST_CLEAN, [], ""

    actions: list[str] = []
    if flags & FIB_FLAG_WRITE_RESERVATION:
        actions.append("修改密码")
    if flags & FIB_FLAG_READONLY_RECOMMENDED:
        actions.append("只读推荐")

    if opts.dry_run:
        return ST_DRY, actions, ""

    cfb.patch(entry, 0x0A, struct.pack("<H", cleared))
    tmp = path.with_name(path.name + ".unlocktmp")
    try:
        tmp.write_bytes(bytes(cfb.buf))
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass

    verify = CfbFile(path.read_bytes()).read_stream(entry)[:32]
    if struct.unpack_from("<H", verify, 0x0A)[0] & 0x0C00:
        raise ToolError("写入后校验未通过")
    return ST_CHANGED, actions, ""


def unlock_xls(path: Path, opts: Options) -> tuple[str, list[str], str]:
    """清除 .xls 各工作表 PROTECT 记录的 fLock 位。"""
    try:
        data = path.read_bytes()
    except OSError as exc:
        raise ToolError(f"读取失败：{exc}") from exc

    cfb = CfbFile(data)
    entry = cfb.find("Workbook", "Book")
    if entry is None:
        raise ToolError("未找到 Workbook 数据流，文件可能已损坏")

    stream = cfb.read_stream(entry)
    pos = 0
    patches: list[int] = []
    while pos + 4 <= len(stream):
        rid, rlen = struct.unpack_from("<HH", stream, pos)
        body = pos + 4
        if body + rlen > len(stream):
            break
        if rid == BIFF_FILEPASS:
            raise EncryptedError("文件设置了打开密码或修改密码")
        if rid == BIFF_PROTECT and rlen >= 2:
            if struct.unpack_from("<H", stream, body)[0]:
                patches.append(body)
        pos = body + rlen

    if not patches:
        return ST_CLEAN, [], ""
    if opts.dry_run:
        return ST_DRY, [f"工作表保护×{len(patches)}"], ""

    for off in patches:
        cfb.patch(entry, off, b"\x00\x00")

    tmp = path.with_name(path.name + ".unlocktmp")
    try:
        tmp.write_bytes(bytes(cfb.buf))
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass

    return ST_CHANGED, [f"工作表保护×{len(patches)}"], ""


# --------------------------------------------------------------------------- #
# COM 通道（旧格式的「限制编辑」只能靠 Office / WPS）
# --------------------------------------------------------------------------- #

COM_PROGIDS = {
    "word": ("Word.Application", "KWPS.Application"),
    "excel": ("Excel.Application", "KET.Application"),
}


def _progid_registered(progid: str) -> bool:
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID"):
            return True
    except OSError:
        return False


class ComSession:
    """按需启动一个 Office/WPS 实例，全程复用；未使用则完全不启动。"""

    def __init__(self, mode: str) -> None:
        self.mode = mode
        self._apps: dict[str, object] = {}
        self._progids: dict[str, str] = {}
        self._failed: set[str] = set()
        self._errors: dict[str, int] = {}
        self.detected: dict[str, str] = {}

    def available(self, kind: str) -> bool:
        if self.mode == "off":
            return False
        if kind in self._apps:
            return True
        if kind in self._failed:
            return False
        for progid in COM_PROGIDS[kind]:
            if _progid_registered(progid):
                self._progids[kind] = progid
                self.detected[kind] = progid
                return True
        if self.mode == "on":
            # 强制模式：即使注册表未命中，也尝试用首个 ProgID 启动
            self._progids[kind] = COM_PROGIDS[kind][0]
            return True
        self._failed.add(kind)
        return False

    def _app(self, kind: str):
        if kind in self._apps:
            return self._apps[kind]
        import win32com.client  # 延迟导入，缺失时抛出 ImportError
        last: Optional[Exception] = None
        for attempt in range(3):
            try:
                app = win32com.client.DispatchEx(self._progids[kind])
                for attr, value in (("Visible", False), ("DisplayAlerts", 0)):
                    try:
                        setattr(app, attr, value)
                    except Exception:
                        pass
                self._apps[kind] = app
                return app
            except Exception as exc:      # CO_E_SERVER_EXEC_FAILURE 等
                last = exc
                time.sleep(1.5 * (attempt + 1))
        self._failed.add(kind)
        raise ToolError(f"无法启动 {self._progids.get(kind, kind)}")

    def _discard(self, kind: str) -> None:
        """实例异常后丢弃，避免后续文件反复命中同一个坏实例。"""
        app = self._apps.pop(kind, None)
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        self._errors[kind] = self._errors.get(kind, 0) + 1
        if self._errors[kind] >= 2:
            self._failed.add(kind)
        gc.collect()
        time.sleep(0.5)

    def clean(self, path: Path, kind: str) -> tuple[bool, list[str]]:
        """返回 (是否发生变更, 动作列表)。无限制时不保存，避免无谓重写。"""
        app = self._app(kind)
        target = str(path.resolve())
        actions: list[str] = []
        changed = False
        try:
            if kind == "word":
                doc = app.Documents.Open(target, False, False, False, "", "", False, "", "")
                try:
                    try:
                        ptype = int(doc.ProtectionType)
                    except Exception:
                        ptype = -1
                    if ptype != -1:
                        doc.Unprotect()
                        actions.append("限制编辑")
                        changed = True
                    try:
                        if bool(doc.ReadOnlyRecommended):
                            doc.ReadOnlyRecommended = False
                            actions.append("只读推荐")
                            changed = True
                    except Exception:
                        pass
                    if changed:
                        doc.Save()
                finally:
                    doc.Close(0)
            else:
                wb = app.Workbooks.Open(target, 0, False, "", "", "")
                try:
                    try:
                        if bool(wb.ProtectStructure) or bool(wb.ProtectWindows):
                            wb.Unprotect()
                            actions.append("工作簿保护")
                            changed = True
                    except Exception:
                        pass
                    try:
                        for ws in wb.Worksheets:
                            try:
                                if bool(ws.ProtectContents):
                                    ws.Unprotect()
                                    actions.append("工作表保护")
                                    changed = True
                            except Exception:
                                continue
                    except Exception:
                        pass
                    try:
                        if bool(wb.ReadOnlyRecommended):
                            wb.ReadOnlyRecommended = False
                            actions.append("只读推荐")
                            changed = True
                    except Exception:
                        pass
                    if changed:
                        wb.Save()
                finally:
                    wb.Close(False)
        except Exception:
            self._discard(kind)
            raise
        return changed, actions

    def close(self) -> None:
        for kind, app in list(self._apps.items()):
            try:
                app.Quit()
            except Exception:
                pass
        self._apps.clear()
        gc.collect()
        time.sleep(0.4)


# --------------------------------------------------------------------------- #
# 单文件处理
# --------------------------------------------------------------------------- #

@dataclass
class Context:
    opts: Options
    log: RunLog
    com: ComSession
    stamp: str

    def note(self, msg: str) -> None:
        if self.opts.verbose:
            self.log.line(f"     {msg}")


def _sniff(path: Path) -> str:
    try:
        with open(path, "rb") as fh:
            head = fh.read(8)
    except OSError:
        return "unknown"
    if head[:4] == ZIP_MAGIC:
        return "zip"
    if head[:8] == CFB_MAGIC:
        return "cfb"
    return "unknown"


def process_file(path: Path, root: Path, ctx: Context) -> Result:
    opts = ctx.opts
    ext = path.suffix.lower()

    if path.name.startswith("~$"):
        return Result(path, ST_CLEAN, note="临时锁文件，跳过")
    if ext not in SUPPORTED_EXT:
        return Result(path, ST_UNSUPPORTED, note="扩展名不在处理范围")
    if is_file_locked(path):
        return Result(path, ST_LOCKED, note="文件正被占用，请关闭后重试")

    container = _sniff(path)
    family = "word" if ext in WORD_EXT else "excel" if ext in EXCEL_EXT else "ppt"

    actions: list[str] = []
    notes: list[str] = []
    status = ST_CLEAN

    # ---- 0. 文件级只读成因：先处理，否则后续替换会被系统拒绝 / 标记被冲掉 ----
    readonly_hit = False
    if opts.clear_readonly and is_readonly(path):
        readonly_hit = True
        if not opts.dry_run:
            clear_readonly(path)

    zone_hit = False
    if opts.clear_zone and has_zone_identifier(path):
        zone_hit = True
        if not opts.dry_run:
            remove_zone_identifier(path)

    # ---- 1. 内容层：解除文档内部保护 ----
    legacy_actual = False
    try:
        if container == "zip":
            status, acts, note = unlock_ooxml(path, opts)
            actions.extend(acts)
            if note:
                notes.append(note)
        elif container == "cfb":
            # 按实际数据流判定，兼容扩展名与真实格式不一致的文件
            probe = CfbFile(path.read_bytes())
            if probe.find("EncryptedPackage") is not None:
                raise EncryptedError("文件设置了打开密码（加密的 OOXML 包）")
            if probe.find("WordDocument") is not None:
                status, acts, note = unlock_doc(path, opts)
                legacy_actual = True
            elif probe.find("Workbook", "Book") is not None:
                status, acts, note = unlock_xls(path, opts)
                legacy_actual = True
            elif probe.find("PowerPoint Document") is not None:
                return Result(path, ST_UNSUPPORTED,
                              note="旧版 .ppt 的写保护无安全的二进制改写方式")
            else:
                raise ToolError("未识别的复合文档结构")
            actions.extend(acts)
            if note:
                notes.append(note)
        else:
            raise ToolError("文件头无法识别，可能已损坏或不是 Office 文档")
    except EncryptedError as exc:
        return Result(path, ST_ENCRYPTED, note=str(exc))
    except ToolError as exc:
        return Result(path, ST_FAILED, error=str(exc), note=str(exc))
    except Exception as exc:                       # 兜底，避免单文件拖垮整批
        return Result(path, ST_FAILED, error=repr(exc), note=f"意外错误：{exc}")

    # ---- 2. COM 通道：补处理旧格式的「限制编辑」 ----
    if legacy_actual and status in (ST_CHANGED, ST_CLEAN) and ctx.com.available(family):
        try:
            changed, acts = ctx.com.clean(path, family)
            if changed:
                status = ST_CHANGED
                actions.extend(acts)
                notes.append("经 Office/WPS 通道重新保存")
        except EncryptedError as exc:
            return Result(path, ST_ENCRYPTED, note=str(exc))
        except Exception as exc:
            notes.append(f"Office 通道未生效（{exc}）")

    # ---- 3. 汇总文件级改动 ----
    if readonly_hit:
        actions.append("只读属性")
        if status == ST_CLEAN:
            status = ST_DRY if opts.dry_run else ST_CHANGED

    if zone_hit:
        actions.append("受保护视图标记")
        if status == ST_CLEAN:
            status = ST_DRY if opts.dry_run else ST_CHANGED

    actions = _dedupe(actions)
    return Result(path, status, actions, "；".join(notes))


# --------------------------------------------------------------------------- #
# 目录扫描
# --------------------------------------------------------------------------- #

def _is_excluded(path: Path) -> bool:
    parts = {p.lower() for p in path.parts}
    if BACKUP_DIR_NAME.lower() in parts:
        return True
    name = path.name
    if name.startswith("~$") or name.endswith(".unlocktmp") or name == LOG_FILE_NAME:
        return True
    return False


def iter_targets(paths: Iterable[Path], recurse: bool) -> Iterator[tuple[Path, Path]]:
    for raw in paths:
        p = raw.expanduser()
        if p.is_dir():
            it = p.rglob("*") if recurse else p.glob("*")
            for f in it:
                if f.is_file() and f.suffix.lower() in SUPPORTED_EXT and not _is_excluded(f):
                    yield f, p
        elif p.is_file():
            yield p, p.parent


SYSTEM_DIRS = {"system32", "syswow64", "windows", "system", "systemapps", "winsxs"}


def _app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent


def _is_system_dir(path: Path) -> bool:
    try:
        resolved = path.resolve()
    except OSError:
        return False
    return any(p.lower() in SYSTEM_DIRS for p in resolved.parts)


def resolve_auto_targets() -> tuple[list[Path], str]:
    """无参数运行（双击）时，判断应当扫描哪个目录。

    通过文件关联启动时，工作目录常被设为 System32，此时无从判断用户想处理哪里，
    直接返回空列表转入交互式询问，避免「悄悄处理了别的目录」。
    """
    def has_docs(folder: Path) -> bool:
        try:
            return any(f.is_file() and f.suffix.lower() in SUPPORTED_EXT
                       and not _is_excluded(f) for f in folder.iterdir())
        except OSError:
            return False

    cwd = Path.cwd()
    if not _is_system_dir(cwd) and has_docs(cwd):
        return [cwd], "当前工作目录"
    return [], "未定位到可处理文档"


# --------------------------------------------------------------------------- #
# 命令行
# --------------------------------------------------------------------------- #

def _stdin_is_tty() -> bool:
    try:
        return bool(sys.stdin and sys.stdin.isatty())
    except Exception:
        return False


def _split_input_paths(text: str) -> list[Path]:
    """解析手工输入/拖入控制台的路径。

    从资源管理器把文件拖进控制台时，路径会被自动加上双引号并以空格分隔，
    因此优先按引号切分；其次按分号；最后整体视作一个路径。
    """
    raw = text.strip()
    if not raw:
        return []
    quoted = re.findall(r'"([^"]+)"', raw)
    if quoted:
        return [Path(q) for q in quoted if q.strip()]
    if Path(raw).exists():
        return [Path(raw)]
    if ";" in raw:
        cands = [Path(x.strip().strip('"')) for x in raw.split(";") if x.strip()]
        if any(c.exists() for c in cands):
            return cands
    return [Path(raw)]


def prompt_targets(log: RunLog) -> list[Path]:
    """无参数且未定位到文档时，改为交互式接收路径。"""
    log.line("")
    log.line("未发现可处理的文档。")
    log.line("可以把文件或文件夹直接拖进本窗口（路径会自动填入），或手动输入后回车。")
    log.line("多个路径用分号分隔；直接回车退出。")
    log.line("")
    while True:
        try:
            raw = input("路径> ").strip()
        except (EOFError, KeyboardInterrupt):
            return []
        if not raw:
            return []
        paths = _split_input_paths(raw)
        valid = [p for p in paths if p.exists()]
        if valid:
            return valid
        log.line("  路径不存在，请重新输入。")


def _ps_quote(text: str) -> str:
    return "'" + text.replace("'", "''") + "'"


def create_shortcut() -> int:
    """生成支持拖放的 .lnk：拖到快捷方式上的文件会被追加为命令行参数。"""
    script = Path(__file__).resolve()
    exe = Path(sys.executable)
    lnk = script.parent / "Office解除限制.lnk"

    ps = (
        "$w=New-Object -ComObject WScript.Shell;"
        f"$s=$w.CreateShortcut({_ps_quote(str(lnk))});"
        f"$s.TargetPath={_ps_quote(str(exe))};"
        f"$s.Arguments={_ps_quote(chr(34) + str(script) + chr(34))};"
        f"$s.WorkingDirectory={_ps_quote(str(script.parent))};"
        f"$s.IconLocation={_ps_quote(str(exe) + ',0')};"
        f"$s.Description={_ps_quote('批量解除 Word/Excel 文档的编辑与只读限制')};"
        "$s.Save()"
    )
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
            capture_output=True, timeout=30,
        )
    except Exception as exc:
        print(f"调用 PowerShell 失败：{exc}")
        print("可手动创建：右键 office_unlock.py → 发送到 → 桌面快捷方式。")
        return 1

    if lnk.exists():
        print(f"已生成快捷方式：{lnk}")
        print("把文件或文件夹拖到该快捷方式上即可批量处理；")
        print("把它复制到文档文件夹后，双击可处理该文件夹（需在属性里把「起始位置」设为该文件夹）。")
        return 0
    print("生成失败。可手动创建：右键 office_unlock.py → 发送到 → 桌面快捷方式。")
    return 1


def install_deps() -> int:
    """从本地 wheels 目录离线安装 pywin32（按当前解释器位数自动选轮子）。"""
    wheels = _app_dir() / "wheels"
    bits = 64 if sys.maxsize > 2 ** 32 else 32
    print(f"当前解释器：{sys.executable}", flush=True)
    print(f"Python {platform.python_version()}（{bits} 位）", flush=True)
    if not wheels.is_dir():
        print(f"未找到依赖目录：{wheels}", flush=True)
        return 1

    cmd = [sys.executable, "-m", "pip", "install",
           "--no-index", "--find-links", str(wheels), "pywin32"]
    print("执行：" + " ".join(cmd), flush=True)
    print("-" * 60, flush=True)
    rc = subprocess.call(cmd)
    print("-" * 60, flush=True)
    if rc != 0:
        print("安装失败。请确认 wheels 目录内有与本机 Python 位数匹配的轮子：", flush=True)
        print("  32 位 → pywin32-311-cp311-cp311-win32.whl", flush=True)
        print("  64 位 → pywin32-311-cp311-cp311-win_amd64.whl", flush=True)
        return rc

    chk = subprocess.run([sys.executable, "-c", "import win32com.client; print('win32com 可用')"])
    if chk.returncode != 0:
        print("安装完成，但导入 win32com 失败。可尝试以管理员身份执行：", flush=True)
        print("  py -3.11 -m pywin32_postinstall -install", flush=True)
        return 1
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="office_unlock",
        description=f"{APP_TITLE} v{__version__} —— 批量移除 Word/Excel/PPT 的编辑、修改与只读限制",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="示例：\n"
               "  office_unlock.py D:\\合同\\a.docx D:\\报表\\b.xlsx\n"
               "  office_unlock.py D:\\资料库 --dry-run\n"
               "  office_unlock.py --shortcut        生成支持拖放的快捷方式\n"
               "  office_unlock.py --install-deps    离线安装 pywin32\n"
               "  office_unlock.py                   不带参数：交互式接收路径\n",
    )
    p.add_argument("paths", nargs="*", help="文件或文件夹路径；留空则进入交互式输入")
    p.add_argument("--shortcut", action="store_true",
                   help="在脚本所在目录生成支持拖放的快捷方式后退出")
    p.add_argument("--install-deps", action="store_true",
                   help="从本地 wheels 目录离线安装 pywin32 后退出")
    p.add_argument("--dry-run", action="store_true", help="只检测不修改")
    p.add_argument("--backup", action="store_true",
                   help="改写前保留备份（默认关闭：直接覆盖原文件）")
    p.add_argument("--backup-dir", type=Path, default=None,
                   help="配合 --backup 使用，指定备份存放目录")
    p.add_argument("--no-recurse", action="store_true", help="仅处理文件夹第一层")
    p.add_argument("--no-keep-time", action="store_true", help="不保留原修改时间")
    p.add_argument("--keep-readonly", action="store_true", help="保留文件只读属性")
    p.add_argument("--keep-zone", action="store_true", help="保留受保护视图标记")
    p.add_argument("--office", choices=("auto", "on", "off"), default="auto",
                   help="旧格式（doc/xls/ppt）是否借助 Office/WPS 通道，默认 auto 自动探测")
    p.add_argument("--no-pause", action="store_true", help="结束后不等待回车")
    p.add_argument("--verbose", "-v", action="store_true", help="输出细节")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def main(argv: Optional[list[str]] = None) -> int:
    setup_console()
    args = build_parser().parse_args(argv)

    # ---- 独立功能：生成快捷方式 / 离线装依赖 ----
    if args.shortcut:
        rc = create_shortcut()
        if not args.no_pause and _stdin_is_tty():
            input("\n按回车键退出...")
        return rc
    if args.install_deps:
        rc = install_deps()
        if not args.no_pause and _stdin_is_tty():
            input("\n按回车键退出...")
        return rc

    opts = Options(
        dry_run=args.dry_run,
        backup=bool(args.backup),
        recurse=not args.no_recurse,
        keep_time=not args.no_keep_time,
        clear_readonly=not args.keep_readonly,
        clear_zone=not args.keep_zone,
        office_mode=args.office,
        backup_root=args.backup_dir,
        verbose=args.verbose,
    )

    tty = getattr(sys, "frozen", False) or _stdin_is_tty()
    pause = tty and not args.no_pause

    if args.paths:
        targets_in = [Path(x) for x in args.paths]
        source_desc = "命令行参数"
    else:
        targets_in, source_desc = resolve_auto_targets()

    app_dir = _app_dir()
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log = RunLog(app_dir / LOG_FILE_NAME)

    log.line("=" * 68)
    log.line(f"{APP_TITLE}  v{__version__}")
    log.line(f"运行时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    log.line(f"目标来源：{source_desc}")
    log.line(f"处理模式：{'预演（不修改）' if opts.dry_run else '实际修改（直接覆盖原文件）'}"
             f"｜备份：{'开启' if opts.backup else '关闭'}"
             f"｜Office 通道：{opts.office_mode}")
    log.line("=" * 68)

    # ---- 没有命令行参数且未定位到文档：改为交互式接收路径 ----
    if not targets_in:
        if not tty:
            log.line("")
            log.line("未发现可处理的文档。请把文件或文件夹作为参数传入。")
            log.close()
            return 0
        targets_in = prompt_targets(log)
        if not targets_in:
            log.line("已退出。")
            log.close()
            if pause:
                input("\n按回车键退出...")
            return 0
        source_desc = "交互输入"

    com = ComSession(opts.office_mode)
    ctx = Context(opts=opts, log=log, com=com, stamp=stamp)

    targets = sorted(iter_targets(targets_in, opts.recurse), key=lambda t: str(t[0]).lower())
    if not targets:
        log.line("")
        log.line("上述路径中没有可处理的 Word / Excel / PowerPoint 文档。")
        log.line("支持的扩展名：doc docx docm dot dotx xls xlsx xlsm xlt ppt pptx pptm")
        log.close()
        if pause:
            input("\n按回车键退出...")
        return 0

    results: list[Result] = []
    started = time.time()
    try:
        for path, root in targets:
            result = _run_one(path, root, ctx)
            results.append(result)
            log.event(result.status, result.path, result.actions, result.note)
    except KeyboardInterrupt:
        log.line("")
        log.line("已被用户中断。")
    finally:
        com.close()

    elapsed = time.time() - started
    _print_summary(log, results, opts, elapsed, stamp)
    log.close()

    if pause:
        input("\n按回车键退出...")

    return 1 if any(r.status == ST_FAILED for r in results) else 0


def _run_one(path: Path, root: Path, ctx: Context) -> Result:
    """处理单个文件：默认直接覆盖，仅在显式 --backup 时才留副本。"""
    opts = ctx.opts
    needs_backup = (not opts.dry_run) and opts.backup and path.suffix.lower() in SUPPORTED_EXT

    backup_path: Optional[Path] = None
    if needs_backup:
        try:
            backup_path = make_backup(path, root, ctx.stamp, opts.backup_root)
        except OSError as exc:
            return Result(path, ST_FAILED, note=f"备份失败，已跳过：{exc}", error=str(exc))

    st_before = None
    try:
        st_before = os.stat(path)
    except OSError:
        pass

    result = process_file(path, root, ctx)
    result.backup = backup_path if result.status in (ST_CHANGED, ST_DRY) else None

    if result.status == ST_FAILED and backup_path and backup_path.exists():
        # 写入是原子的：仅当文件确实被动过才回滚
        touched = True
        try:
            st_after = os.stat(path)
            if st_before is not None and (st_after.st_size != st_before.st_size
                                          or st_after.st_mtime != st_before.st_mtime):
                touched = True
            else:
                touched = False
        except OSError:
            touched = True
        if touched:
            try:
                shutil.copy2(backup_path, path)
                result.note = (result.note + "；已从备份还原").strip("；")
            except OSError:
                result.note = (result.note + "；还原失败，请手工从备份恢复").strip("；")
                result.backup = backup_path
        else:
            try:
                backup_path.unlink()
            except OSError:
                pass

    # 无实际改动：删除多余备份，保持目录干净
    if result.status in (ST_CLEAN, ST_ENCRYPTED, ST_LOCKED, ST_UNSUPPORTED) and backup_path:
        try:
            backup_path.unlink()
        except OSError:
            pass
        result.backup = None

    # 保留原修改时间
    if (result.status == ST_CHANGED and opts.keep_time and st_before is not None):
        try:
            os.utime(path, (st_before.st_atime, st_before.st_mtime))
        except OSError:
            pass

    return result


def _pad(text: str, width: int) -> str:
    """按显示宽度补空格，保证中文标签对齐。"""
    import unicodedata
    shown = sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in text)
    return text + " " * max(0, width - shown)


def _print_summary(log: RunLog, results: list[Result], opts: Options,
                   elapsed: float, stamp: str) -> None:
    counts: dict[str, int] = {}
    for r in results:
        counts[r.status] = counts.get(r.status, 0) + 1

    log.line("")
    log.line("─" * 30 + " 处理汇总 " + "─" * 30)
    log.line(f"{_pad('扫描文件', 12)}: {len(results)}")
    for st in (ST_CHANGED, ST_DRY, ST_CLEAN, ST_ENCRYPTED, ST_LOCKED, ST_UNSUPPORTED, ST_FAILED):
        if counts.get(st):
            log.line(f"{_pad(STATUS_LABEL[st], 12)}: {counts[st]}")
    log.line(f"{_pad('耗时', 12)}: {elapsed:.2f} 秒")

    if opts.backup and not opts.dry_run:
        changed = [r for r in results if r.status == ST_CHANGED and r.backup]
        if changed:
            log.line(f"{_pad('备份目录', 12)}: {changed[0].backup.parent}")

    for st, title in ((ST_FAILED, "处理失败"), (ST_ENCRYPTED, "需提供打开密码"),
                      (ST_LOCKED, "文件被占用"), (ST_UNSUPPORTED, "格式不支持")):
        items = [r for r in results if r.status == st]
        if not items:
            continue
        log.line("")
        log.line(f"【{title}】")
        for r in items:
            log.line(f"  - {r.path}  {r.note}")
    log.line("─" * 70)
    if log.path:
        log.line(f"{_pad('日志文件', 12)}: {log.path}")


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as exc:      # 最后一道防线
        setup_console()
        print(f"\n程序异常终止：{exc}")
        try:
            input("\n按回车键退出...")
        except EOFError:
            pass
        sys.exit(2)
