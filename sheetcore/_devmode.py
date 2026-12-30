"""DEVMODE 合成：从零构造最小合法的打印机设置二进制，以及可选的驱动抓取。

边界说明：DEVMODEW 前 220 字节是公开结构，其后 dmDriverExtra 段是具体打印机
驱动的私有二进制（字段/长度随厂商、型号、驱动版本变化），离线无法凭空构造。
因此 new_printer_settings 合成 dmDriverExtra=0 的「通用驱动级」DEVMODE；
需要完整 blob 时，在 Windows 上用 capture_devmode 从系统驱动取得，
再由 set_devmode / set_printer_settings 搬运到目标工作表。
"""

from __future__ import annotations

import os
import re
import struct
import sys
from dataclasses import dataclass
from typing import Optional

from ._book import Book
from ._media import _add_rel, _rel_path, _unique_part
from ._pkg import insert_override_in_content_types, part_rls, rel_infos, set_text, text_of

DEVMODE_W_SIZE = 220
CT_PRINTER_SETTINGS = "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"
NS_PRINTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings"

# DEVMODE dmFields 位标志
DM_ORIENTATION, DM_PAPERSIZE, DM_SCALE = 0x1, 0x2, 0x10
DM_COPIES, DM_PRINTQUALITY, DM_COLOR = 0x100, 0x400, 0x800
DM_DUPLEX, DM_YRESOLUTION, DM_COLLATE = 0x1000, 0x2000, 0x8000
DM_FORMNAME, DM_LOGPIXELS = 0x10000, 0x20000


@dataclass
class PrinterOptions:
    device_name: str = "Microsoft Print to PDF"
    form_name: str = "A4"
    paper_size: int = 9          # DMPAPER_A4；1=Letter, 8=A3
    orientation: int = 1         # 1=纵向, 2=横向
    copies: int = 1
    scale: int = 100
    color: int = 2               # 1=黑白, 2=彩色
    duplex: int = 1              # 1=单面, 2=双面长边, 3=双面短边
    collate: bool = False
    pixels_per_in: int = 600


def _wstr(s: str, chars: int) -> bytes:
    raw = s[:chars - 1].encode("utf-16-le")
    return raw + b"\x00" * (chars * 2 - len(raw))


def new_printer_settings(opts: Optional[PrinterOptions] = None) -> bytes:
    """合成最小合法 DEVMODE 块（带 4 字节长度前缀），可直接传给 set_devmode。"""
    o = opts or PrinterOptions()
    if o.orientation not in (1, 2):
        raise ValueError("orientation 须为 1（纵向）或 2（横向）")
    if not (1 <= o.copies <= 32767 and 1 <= o.scale <= 1000):
        raise ValueError("copies/scale 超出合法范围")
    if len(o.device_name) > 31 or len(o.form_name) > 31:
        raise ValueError("device_name/form_name 不能超过 31 个字符")
    fields = (DM_ORIENTATION | DM_PAPERSIZE | DM_SCALE | DM_COPIES |
              DM_PRINTQUALITY | DM_COLOR | DM_DUPLEX | DM_YRESOLUTION |
              DM_COLLATE | DM_FORMNAME | DM_LOGPIXELS)
    buf = bytearray(DEVMODE_W_SIZE)

    def p16(off: int, v: int) -> None:
        struct.pack_into("<H", buf, off, v & 0xFFFF)

    def p32(off: int, v: int) -> None:
        struct.pack_into("<I", buf, off, v)

    buf[0:64] = _wstr(o.device_name, 32)
    buf[102:166] = _wstr(o.form_name, 32)
    p16(64, 0x0401)                # dmSpecVersion
    p16(66, 0)                     # dmDriverVersion（由驱动填写）
    p16(68, DEVMODE_W_SIZE)         # dmSize
    p16(70, 0)                     # dmDriverExtra = 0
    p32(72, fields)                 # dmFields
    p16(76, o.orientation)
    p16(78, o.paper_size)
    p16(84, o.scale)
    p16(86, o.copies)
    p16(90, (-o.pixels_per_in) & 0xFFFF)  # dmPrintQuality：负值表示 dpi
    p16(92, o.color)
    p16(94, o.duplex)
    p16(96, o.pixels_per_in)
    p16(100, 1 if o.collate else 0)
    p16(166, o.pixels_per_in)       # dmLogPixels
    return struct.pack("<I", len(buf)) + bytes(buf)


def _ensure_bin_default(files: dict[str, bytes]) -> None:
    ct = text_of(files, "[Content_Types].xml")
    if 'Extension="bin"' in ct:
        return
    entry = f'<Default Extension="bin" ContentType="{CT_PRINTER_SETTINGS}"/>'
    ct = ct.replace("</Types>", entry + "</Types>", 1) if "</Types>" in ct else ct + entry
    set_text(files, "[Content_Types].xml", ct)


def set_devmode(path: str, sheet_ref: object, data: bytes,
                opts: Optional[PrinterOptions] = None) -> str:
    """把 DEVMODE 二进制挂到工作表，返回部件路径。data 为空时自动合成最小 DEVMODE。"""
    if not data:
        data = new_printer_settings(opts)
    b = Book.open(path)
    files = b.files
    from ._pkg import resolve_sheet
    part, _, _, _ = resolve_sheet(files, sheet_ref)
    bin_part = _unique_part(files, "xl/printerSettings/printerSettings", ".bin")
    files[bin_part] = data
    _ensure_bin_default(files)
    rid = _add_rel(files, part, NS_PRINTER_REL,
                   _rel_path(part.rsplit("/", 1)[0], bin_part))
    ws = text_of(files, part)
    if re.search(r"<pageSetup\b[^>]*/>", ws):
        ws = re.sub(r"<pageSetup\b([^>]*)/>",
                    lambda m: "<pageSetup" + re.sub(r'\s*r:id="[^"]*"', "", m.group(1))
                    + f' r:id="{rid}"/>', ws, count=1)
    else:
        ws = re.sub(r"(</worksheet>)", f'<pageSetup r:id="{rid}"/>\\1', ws, count=1)
    set_text(files, part, ws)
    b.save()
    return bin_part


def capture_devmode(printer_name: Optional[str] = None) -> bytes:
    """Windows：从系统打印机驱动取回完整 DEVMODE（含驱动私有段）。

    非 Windows 平台抛出 NotImplementedError —— DEVMODE 是 Windows 驱动结构。
    无第三方依赖，直接通过 ctypes 调用 winspool.drv。
    """
    if sys.platform != "win32":
        raise NotImplementedError("DEVMODE 是 Windows 驱动结构，仅 Windows 可抓取")
    import ctypes
    from ctypes import wintypes

    winspool = ctypes.WinDLL("winspool.drv")
    winspool.OpenPrinterW.argtypes = [wintypes.LPCWSTR, ctypes.POINTER(wintypes.HANDLE), ctypes.c_void_p]
    winspool.OpenPrinterW.restype = wintypes.BOOL
    winspool.GetPrinterW.argtypes = [wintypes.HANDLE, wintypes.DWORD, ctypes.c_void_p,
                                     wintypes.DWORD, ctypes.POINTER(wintypes.DWORD)]
    winspool.GetPrinterW.restype = wintypes.BOOL
    winspool.ClosePrinter.argtypes = [wintypes.HANDLE]
    winspool.ClosePrinter.restype = wintypes.BOOL
    if printer_name is None:
        winspool.GetDefaultPrinterW.argtypes = [wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
        buf = ctypes.create_unicode_buffer(256)
        size = wintypes.DWORD(256)
        winspool.GetDefaultPrinterW(buf, ctypes.byref(size))
        printer_name = buf.value
    handle = wintypes.HANDLE()
    if not winspool.OpenPrinterW(printer_name, ctypes.byref(handle), None):
        raise OSError(f"无法打开打印机 {printer_name!r}: {ctypes.get_last_error()}")
    try:
        needed = wintypes.DWORD()
        winspool.GetPrinterW(handle, 2, None, 0, ctypes.byref(needed))
        raw = ctypes.create_string_buffer(needed.value)
        if not winspool.GetPrinterW(handle, 2, raw, needed.value, ctypes.byref(needed)):
            raise OSError("GetPrinterW 失败")
        # PRINTER_INFO_2 的第 8 个指针字段为 pDevMode（x64: offset 56 / x86: 28）
        ptr_size = ctypes.sizeof(ctypes.c_void_p)
        off = 7 * ptr_size
        pdev = struct.unpack_from("<P" if ptr_size == 8 else "<I", raw, off)[0]
        if not pdev:
            raise OSError("该打印机未返回 DEVMODE")
        dev = ctypes.string_at(pdev, DEVMODE_W_SIZE)
        dm_size = struct.unpack_from("<H", dev, 68)[0]
        dm_extra = struct.unpack_from("<H", dev, 70)[0]
        full = ctypes.string_at(pdev, dm_size + dm_extra)
        return struct.pack("<I", len(full)) + full
    finally:
        winspool.ClosePrinter(handle)
