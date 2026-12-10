# -*- coding: utf-8 -*-
"""实战测试用例文档与多重嵌套容器构建工具库。

支持构造真实可打开与可解析的：
1. Outlook .msg（含传输头、MAPI FILETIME、多级收件人、普通附件及内嵌子 .msg）
2. OLE2 Package .bin（封装任意文件以便插入 PPTX 幻灯片）
3. PPTX（python-pptx 排版表格/正文 + XML 插入 OLE .msg 附件与伴生图标 + 逻辑页序重排与隐藏页）
4. 原生中文 PDF（通过本机 Edge Headless 渲染 HTML，并支持 pypdf 写入文档级嵌入附件）
5. 高清仿真 OA/IEM 会签日志截图 PNG（Pillow + 微软雅黑）
6. 多级合并表头 XLSX（支持公式与未计算公式缓存陷阱）及 DOCX / EML / ZIP / 加密 ZIP / 损坏 ZIP
"""
from __future__ import annotations

import datetime as dt
import io
import math
import os
import posixpath
import random
import re
import shutil
import struct
import subprocess
import tempfile
import uuid
import xml.etree.ElementTree as ET
import zipfile
from email.message import EmailMessage
from pathlib import Path
from typing import Any

import openpyxl
import pypdfium2 as pdfium
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt
from pypdf import PdfReader, PdfWriter

EDGE_EXE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
FONT_MSYH = r"C:\Windows\Fonts\msyh.ttc"
FONT_SIMHEI = r"C:\Windows\Fonts\simhei.ttf"

CFB_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF


def _datetime_to_filetime(value: dt.datetime) -> int:
    """将带时区时间转为 Windows FILETIME（100ns since 1601-01-01 UTC）。"""
    utc_val = value.astimezone(dt.timezone.utc)
    epoch = dt.datetime(1601, 1, 1, tzinfo=dt.timezone.utc)
    delta = utc_val - epoch
    return int(delta.total_seconds() * 10_000_000)


class CFBFWriter:
    """纯 Python MS-CFB v3 复合文档写入器，用于生成标准 .msg 与 OLE2 嵌入容器。"""

    def __init__(self) -> None:
        self.tree: dict[str, Any] = {}

    def add_stream(self, path: str | tuple[str, ...], data: bytes) -> None:
        parts = tuple(p for p in (path.split("/") if isinstance(path, str) else path) if p)
        cur = self.tree
        for p in parts[:-1]:
            cur = cur.setdefault(p, {})
        cur[parts[-1]] = data

    def to_bytes(self) -> bytes:
        sector_size = 512
        entries: list[dict[str, Any]] = [
            {"name": "Root Entry", "type": 5, "children": [], "data": b""}
        ]

        def build_nodes(node_dict: dict[str, Any], parent_idx: int) -> None:
            names = sorted(node_dict.keys(), key=lambda s: (len(s), s.upper()))
            for name in names:
                val = node_dict[name]
                idx = len(entries)
                entries[parent_idx]["children"].append(idx)
                if isinstance(val, dict):
                    entries.append({"name": name, "type": 1, "children": [], "data": b""})
                    build_nodes(val, idx)
                else:
                    entries.append({"name": name, "type": 2, "children": [], "data": bytes(val)})

        build_nodes(self.tree, 0)

        def link_bst(indices: list[int]) -> int:
            if not indices:
                return NOSTREAM
            mid = len(indices) // 2
            eid = indices[mid]
            entries[eid]["left"] = link_bst(indices[:mid])
            entries[eid]["right"] = link_bst(indices[mid + 1 :])
            return eid

        for ent in entries:
            ent["left"] = NOSTREAM
            ent["right"] = NOSTREAM
        for ent in entries:
            ent["child"] = link_bst(ent["children"])

        mini_buf = bytearray()
        minifat: list[int] = []
        fat: list[int] = []
        data_sectors: list[bytes] = []

        def alloc_regular(raw: bytes) -> int:
            if not raw:
                return ENDOFCHAIN
            start = len(data_sectors)
            num_secs = math.ceil(len(raw) / sector_size)
            padded = raw.ljust(num_secs * sector_size, b"\x00")
            for i in range(num_secs):
                sec_id = len(data_sectors)
                data_sectors.append(padded[i * sector_size : (i + 1) * sector_size])
                fat.append(sec_id + 1 if i + 1 < num_secs else ENDOFCHAIN)
            return start

        def alloc_mini(raw: bytes) -> int:
            if not raw:
                return ENDOFCHAIN
            start = len(minifat)
            num_secs = math.ceil(len(raw) / 64)
            padded = raw.ljust(num_secs * 64, b"\x00")
            for i in range(num_secs):
                msec_id = len(minifat)
                mini_buf.extend(padded[i * 64 : (i + 1) * 64])
                minifat.append(msec_id + 1 if i + 1 < num_secs else ENDOFCHAIN)
            return start

        for ent in entries[1:]:
            if ent["type"] != 2:
                ent["start"] = 0
                ent["size"] = 0
                continue
            raw = ent["data"]
            ent["size"] = len(raw)
            if len(raw) == 0:
                ent["start"] = ENDOFCHAIN
            elif len(raw) < 4096:
                ent["start"] = alloc_mini(raw)
            else:
                ent["start"] = alloc_regular(raw)

        if mini_buf:
            entries[0]["start"] = alloc_regular(bytes(mini_buf))
            entries[0]["size"] = len(mini_buf)
        else:
            entries[0]["start"] = ENDOFCHAIN
            entries[0]["size"] = 0

        if minifat:
            while len(minifat) % 128 != 0:
                minifat.append(FREESECT)
            mf_raw = struct.pack(f"<{len(minifat)}I", *minifat)
            first_minifat = alloc_regular(mf_raw)
            num_minifat = math.ceil(len(mf_raw) / sector_size)
        else:
            first_minifat = ENDOFCHAIN
            num_minifat = 0

        dir_raw = bytearray()
        for ent in entries:
            rec = bytearray(128)
            u16 = (ent["name"] + "\x00").encode("utf-16-le")[:64]
            rec[: len(u16)] = u16
            struct.pack_into("<H", rec, 64, len(u16))
            rec[66] = ent["type"]
            rec[67] = 1
            struct.pack_into("<III", rec, 68, ent["left"], ent["right"], ent["child"])
            struct.pack_into("<II", rec, 116, ent["start"], ent["size"])
            dir_raw.extend(rec)
        while len(dir_raw) % sector_size != 0:
            dir_raw.extend(b"\x00" * 128)
        first_dir = alloc_regular(bytes(dir_raw))

        num_fat = max(1, math.ceil((len(fat) + 16) / 128))
        while True:
            needed = math.ceil((len(fat) + num_fat) / 128)
            if needed <= num_fat:
                break
            num_fat = needed
        if num_fat > 109:
            raise ValueError("单容器超过 109 个 FAT 扇区上限（约 8MB）")

        fat_sector_ids: list[int] = []
        for _ in range(num_fat):
            fat_sector_ids.append(len(data_sectors))
            data_sectors.append(b"\x00" * sector_size)
            fat.append(FATSECT)

        while len(fat) < num_fat * 128:
            fat.append(FREESECT)
        fat_bytes = struct.pack(f"<{len(fat)}I", *fat)
        for i, sec_id in enumerate(fat_sector_ids):
            data_sectors[sec_id] = fat_bytes[i * sector_size : (i + 1) * sector_size]

        header = bytearray(512)
        header[0:8] = CFB_MAGIC
        struct.pack_into("<HHHHHH", header, 24, 0x003E, 0x0003, 0xFFFE, 9, 6, 0)
        struct.pack_into(
            "<IIIIIIII",
            header,
            40,
            0,
            num_fat,
            first_dir,
            0,
            4096,
            first_minifat,
            num_minifat,
            ENDOFCHAIN,
        )
        struct.pack_into("<I", header, 72, 0)
        difat = fat_sector_ids + [FREESECT] * (109 - len(fat_sector_ids))
        struct.pack_into("<109I", header, 76, *difat)
        return bytes(header) + b"".join(data_sectors)


def _write_msg_tree(
    writer: CFBFWriter,
    prefix: tuple[str, ...],
    *,
    sender_name: str,
    sender_email: str,
    to: str,
    subject: str,
    date_dt: dt.datetime,
    plain_body: str,
    html_body: str = "",
    cc: str = "",
    date_header_override: str | None = None,
    attachments: list[dict[str, Any]] | None = None,
    is_embedded: bool = False,
) -> None:
    """将完整 MAPI 邮件节点树写入 CFBFWriter 指定路径前缀，支持普通附件、外链附件与递归子 .msg。"""
    def add(name: str, data: bytes) -> None:
        writer.add_stream(prefix + (name,), data)

    def u16(s: str) -> bytes:
        return s.encode("utf-16-le")

    date_str = date_header_override or date_dt.strftime("%a, %d %b %Y %H:%M:%S %z")
    msg_id = f"<{uuid.uuid4().hex}@mail.internal>"
    headers_lines = [
        f"From: {sender_name} <{sender_email}>",
        f"To: {to}",
    ]
    if cc:
        headers_lines.append(f"Cc: {cc}")
    headers_lines += [
        f"Subject: {subject}",
        f"Date: {date_str}",
        f"Message-ID: {msg_id}",
        "MIME-Version: 1.0",
    ]
    transport_headers = "\r\n".join(headers_lines) + "\r\n"

    # 字符串属性流（Unicode PT_UNICODE 0x001F）
    add("__substg1.0_001A001F", u16("IPM.Note"))
    add("__substg1.0_0037001F", u16(subject))
    add("__substg1.0_0E1D001F", u16(subject))
    add("__substg1.0_0C1A001F", u16(sender_name))
    add("__substg1.0_0042001F", u16(sender_name))
    add("__substg1.0_5D01001F", u16(sender_email))
    add("__substg1.0_0C1F001F", u16(sender_email))
    add("__substg1.0_0E04001F", u16(to))
    if cc:
        add("__substg1.0_0E03001F", u16(cc))
    add("__substg1.0_007D001F", u16(transport_headers))
    add("__substg1.0_1035001F", u16(msg_id))
    add("__substg1.0_1000001F", u16(plain_body))
    if html_body:
        add("__substg1.0_10130102", html_body.encode("utf-8"))

    if not is_embedded:
        for nstream in ("__substg1.0_00020102", "__substg1.0_00030102", "__substg1.0_00040102"):
            writer.add_stream(prefix + ("__nameid_version1.0", nstream), b"")

    # 根/嵌入消息固定属性头（根消息 32B，嵌套消息 24B）
    att_list = attachments or []
    recip_list = [r.strip() for r in to.split(",") if r.strip()]
    if is_embedded:
        prop_hdr = struct.pack("<IIIIII", 0, len(recip_list), len(att_list), len(recip_list), len(att_list), 0)
    else:
        prop_hdr = struct.pack("<QIIIIII", 0, len(recip_list), len(att_list), len(recip_list), len(att_list), 0, 0)

    ft = _datetime_to_filetime(date_dt)
    prop_entries = bytearray(prop_hdr)
    # 0x0039 PR_CLIENT_SUBMIT_TIME, 0x0E06 PR_MESSAGE_DELIVERY_TIME (PT_SYSTIME 0x0040)
    for tag in (0x00390040, 0x0E060040):
        prop_entries.extend(struct.pack("<IIQ", tag, 0x00000006, ft))
    # 0x0E07 PR_MESSAGE_FLAGS (PT_LONG 0x0003) = 1 (READ)
    prop_entries.extend(struct.pack("<IIII", 0x0E070003, 0x00000006, 1, 0))
    add("__properties_version1.0", bytes(prop_entries))

    # 收件人表
    for idx, r_raw in enumerate(recip_list):
        rdir = f"__recip_version1.0_{idx:08X}"
        m_email = re.search(r"<([^>]+)>", r_raw)
        r_email = m_email.group(1) if m_email else r_raw
        r_name = r_raw.split("<")[0].strip() if "<" in r_raw else r_email
        writer.add_stream(prefix + (rdir, "__substg1.0_3001001F"), u16(r_name))
        writer.add_stream(prefix + (rdir, "__substg1.0_39FE001F"), u16(r_email))
        writer.add_stream(prefix + (rdir, "__substg1.0_3003001F"), u16(r_email))
        rprops = bytearray(8)
        rprops.extend(struct.pack("<IIII", 0x0C150003, 0x6, 1, 0))  # MAPI_TO = 1
        rprops.extend(struct.pack("<IIII", 0x30000003, 0x6, idx, 0))
        writer.add_stream(prefix + (rdir, "__properties_version1.0"), bytes(rprops))

    # 附件表
    for idx, att in enumerate(att_list):
        adir = f"__attach_version1.0_{idx:08X}"
        fname = att["filename"]
        kind = att.get("kind", "bytes")
        writer.add_stream(prefix + (adir, "__substg1.0_3707001F"), u16(fname))
        writer.add_stream(prefix + (adir, "__substg1.0_3704001F"), u16(fname))
        writer.add_stream(prefix + (adir, "__substg1.0_3001001F"), u16(fname))
        aprops = bytearray(8)
        if kind == "embedded_msg":
            aprops.extend(struct.pack("<IIII", 0x37050003, 0x6, 5, 0))  # ATTACH_EMBEDDED_MSG
            aprops.extend(struct.pack("<IIII", 0x37140003, 0x6, 0, 0))
            writer.add_stream(prefix + (adir, "__properties_version1.0"), bytes(aprops))
            nested_cfg = att["msg_kwargs"]
            _write_msg_tree(writer, prefix + (adir, "__substg1.0_3701000D"), is_embedded=True, **nested_cfg)
        elif kind == "external_link":
            aprops.extend(struct.pack("<IIII", 0x37050003, 0x6, 2, 0))  # ATTACH_BY_REFERENCE
            aprops.extend(struct.pack("<IIII", 0x37140003, 0x6, 0, 0))
            writer.add_stream(prefix + (adir, "__properties_version1.0"), bytes(aprops))
            writer.add_stream(prefix + (adir, "__substg1.0_3708001F"), u16(att["link_target"]))
        else:
            aprops.extend(struct.pack("<IIII", 0x37050003, 0x6, 1, 0))  # ATTACH_BY_VALUE
            aprops.extend(struct.pack("<IIII", 0x37140003, 0x6, 0, 0))
            writer.add_stream(prefix + (adir, "__properties_version1.0"), bytes(aprops))
            writer.add_stream(prefix + (adir, "__substg1.0_37010102"), att["data"])


def make_msg_bytes(**kwargs: Any) -> bytes:
    """构造标准可解析 Outlook .msg 二进制字节。"""
    writer = CFBFWriter()
    _write_msg_tree(writer, (), is_embedded=False, **kwargs)
    return writer.to_bytes()


def make_ole_package_bin(filename: str, payload: bytes, *, link_only: bool = False, link_target: str = "") -> bytes:
    """将任意文件包装为 PowerPoint OLE Package（\x01Ole10Native + \x01Ole）二进制流。"""
    body = bytearray(struct.pack("<H", 2))
    fname_b = filename.encode("utf-8") + b"\x00"
    orig_b = (link_target if link_only else f"C:\\Temp\\{filename}").encode("utf-8") + b"\x00"
    body.extend(fname_b)
    body.extend(orig_b)
    if link_only:
        body.extend(struct.pack("<HH", 1, 0))
        body.extend(struct.pack("<I", len(orig_b)))
        body.extend(orig_b)
    else:
        body.extend(struct.pack("<HH", 2, 0))
        temp_b = orig_b
        body.extend(struct.pack("<I", len(temp_b)))
        body.extend(temp_b)
        body.extend(struct.pack("<I", len(payload)))
        body.extend(payload)

    stream = struct.pack("<I", len(body)) + bytes(body)
    writer = CFBFWriter()
    writer.add_stream("\x01Ole10Native", stream)
    writer.add_stream("\x01Ole", struct.pack("<IIIII", 0x02000001, 0, 0, 0, 0))
    return writer.to_bytes()


def make_eml_bytes(
    *,
    sender: str,
    to: str,
    subject: str,
    date_header: str,
    plain_body: str,
    html_body: str = "",
    cc: str = "",
    attachments: list[tuple[str, bytes, str, str]] | None = None,
) -> bytes:
    """构造标准 RFC822 .eml 邮件字节。"""
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = to
    if cc:
        msg["Cc"] = cc
    msg["Subject"] = subject
    msg["Date"] = date_header
    msg["Message-ID"] = f"<{uuid.uuid4().hex}@mail.internal>"
    msg.set_content(plain_body, charset="utf-8")
    if html_body:
        msg.add_alternative(html_body, subtype="html", charset="utf-8")
    for fname, data, maintype, subtype in attachments or []:
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=fname)
    return msg.as_bytes()


def _get_tmp_root() -> Path:
    """返回可写的临时根目录（优先使用纯 ASCII 沙箱目录以确保外部子进程稳定）。"""
    scratch_tmp = Path(r"C:\Users\Admin\.gemini\antigravity\brain\a2ee32ef-7957-4722-9cc1-e129e917e747\scratch\.edge_tmp")
    root = scratch_tmp if scratch_tmp.parent.exists() else (Path(__file__).resolve().parent / ".tmp")
    root.mkdir(parents=True, exist_ok=True)
    return root


def make_zip_bytes(entries: dict[str, bytes], *, password: str | None = None) -> bytes:
    """构造标准 ZIP（或按需由 7z 构造加密 ZIP）。"""
    if password:
        seven_z = r"C:\Program Files\7-Zip\7z.exe"
        with tempfile.TemporaryDirectory(dir=str(_get_tmp_root())) as tmp:
            src_dir = Path(tmp) / "src"
            src_dir.mkdir()
            for rel, content in entries.items():
                p = src_dir / rel
                p.parent.mkdir(parents=True, exist_ok=True)
                p.write_bytes(content)
            out_zip = Path(tmp) / "enc.zip"
            subprocess.run(
                [seven_z, "a", "-tzip", f"-p{password}", str(out_zip), "."],
                cwd=str(src_dir),
                check=True,
                capture_output=True,
            )
            return out_zip.read_bytes()

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for rel, content in entries.items():
            zf.writestr(rel, content)
    return buf.getvalue()


def make_icon_png(label: str, accent_rgb: tuple[int, int, int] = (0, 114, 198)) -> bytes:
    """绘制 PPT 内嵌邮件/文档的清晰展示图标 PNG。"""
    img = Image.new("RGBA", (220, 96), (255, 255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([2, 2, 217, 93], radius=10, fill=(246, 249, 253, 255), outline=accent_rgb, width=2)
    draw.rectangle([14, 22, 58, 56], fill=accent_rgb)
    draw.line([14, 22, 36, 40, 58, 22], fill=(255, 255, 255, 255), width=2)
    try:
        font = ImageFont.truetype(FONT_MSYH, 13)
    except Exception:
        font = ImageFont.load_default()
    short_lbl = label if len(label) <= 18 else label[:16] + "…"
    draw.text((68, 26), short_lbl, fill=(25, 35, 50), font=font)
    draw.text((68, 50), "双击打开嵌入对象", fill=(100, 115, 135), font=font)
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def make_sign_log_png(
    *,
    project_title: str,
    doc_no: str,
    init_time: str,
    steps: list[dict[str, str]],
) -> bytes:
    """绘制高清逼真的企业会签系统审批日志截图 PNG（专供多模态与人工视觉核对）。"""
    width = 1120
    row_h = 56
    height = 250 + len(steps) * row_h + 70
    img = Image.new("RGB", (width, height), (245, 247, 250))
    draw = ImageDraw.Draw(img)

    f_title = ImageFont.truetype(FONT_MSYH, 24)
    f_sub = ImageFont.truetype(FONT_MSYH, 16)
    f_bold = ImageFont.truetype(FONT_MSYH, 16)
    f_cell = ImageFont.truetype(FONT_MSYH, 15)

    # 顶部深蓝导航条
    draw.rectangle([0, 0, width, 64], fill=(20, 54, 102))
    draw.text((28, 17), "生产设备引入电子评审与会签系统（IEM Workflow）— 会签日志详情", fill=(255, 255, 255), font=f_title)

    # 信息卡片
    draw.rounded_rectangle([24, 82, width - 24, 176], radius=8, fill=(255, 255, 255), outline=(218, 224, 232), width=1)
    draw.text((44, 98), f"流程单号：{doc_no}      项目名称：{project_title}", fill=(30, 38, 50), font=f_bold)
    draw.text((44, 134), f"流程发起时间：{init_time}      当前状态：会签审批已完成（供 TMG 上会评审）", fill=(70, 82, 98), font=f_sub)

    # 表头
    y0 = 196
    cols = [(24, 110, "节点序号"), (110, 310, "会签评审环节"), (310, 490, "审批人 / 角色"), (490, 700, "处理时间 (UTC+8)"), (700, 820, "审批结论"), (820, width - 24, "会签意见")]
    draw.rectangle([24, y0, width - 24, y0 + 46], fill=(232, 239, 249), outline=(200, 210, 224))
    for x1, x2, htxt in cols:
        draw.line([x1, y0, x1, y0 + 46], fill=(200, 210, 224))
        draw.text((x1 + 12, y0 + 12), htxt, fill=(20, 42, 76), font=f_bold)

    # 数据行
    for i, st in enumerate(steps, 1):
        ry = y0 + 46 + (i - 1) * row_h
        bg = (255, 255, 255) if i % 2 == 1 else (250, 252, 255)
        draw.rectangle([24, ry, width - 24, ry + row_h], fill=bg, outline=(218, 224, 232))
        vals = [f"0{i}", st["stage"], st["reviewer"], st["time"], st["result"], st["comment"]]
        for (x1, x2, _), val in zip(cols, vals):
            draw.line([x1, ry, x1, ry + row_h], fill=(218, 224, 232))
            color = (18, 130, 62) if "同意" in val or "通过" in val else ((185, 35, 35) if "驳回" in val else (38, 46, 58))
            draw.text((x1 + 12, ry + 16), val, fill=color, font=f_cell)

    fy = y0 + 46 + len(steps) * row_h + 16
    draw.text((28, fy), "系统电子水印：本截图用于生产设备评估报告流程审计，时间口径均为北京时间 (UTC+8)。", fill=(120, 130, 145), font=f_cell)

    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def make_realistic_oa_sign_png(
    *,
    system_name: str = "企业数字化采购与设备引入协同平台（IEM）",
    doc_no: str,
    project_title: str,
    requester: str,
    dept: str,
    init_time: str,
    summary_fields: list[tuple[str, str]] | None = None,
    steps: list[dict[str, str]],
    watermark_text: str = "内部受控文件 严禁外传",
) -> bytes:
    """绘制高仿企业微信 / OA / IEM 系统桌面端审批详情截图（含导航栏、干扰字段、退回重审轨迹与全图水印）。"""
    width = 1280
    row_h = 62
    sidebar_w = 188
    fields = summary_fields or []
    field_rows = math.ceil(len(fields) / 2)
    card_h = 128 + field_rows * 32
    height = max(720, 120 + card_h + 76 + len(steps) * row_h + 90)

    img = Image.new("RGB", (width, height), (240, 243, 248))
    draw = ImageDraw.Draw(img)

    try:
        f_title = ImageFont.truetype(FONT_MSYH, 19)
        f_h2 = ImageFont.truetype(FONT_MSYH, 15)
        f_nav = ImageFont.truetype(FONT_MSYH, 14)
        f_small = ImageFont.truetype(FONT_MSYH, 13)
        f_tiny = ImageFont.truetype(FONT_MSYH, 11)
        f_wm = ImageFont.truetype(FONT_MSYH, 20)
    except Exception:
        f_title = f_h2 = f_nav = f_small = f_tiny = f_wm = ImageFont.load_default()

    # 1. 顶部主导航条
    draw.rectangle([0, 0, width, 54], fill=(18, 42, 78))
    draw.text((20, 14), system_name, fill=(255, 255, 255), font=f_title)
    draw.rounded_rectangle([940, 12, 1130, 42], radius=4, fill=(32, 64, 112), outline=(72, 110, 165))
    draw.text((954, 18), "搜索单号 / 项目名...", fill=(185, 202, 228), font=f_small)
    draw.ellipse([1155, 13, 1185, 43], fill=(56, 124, 210))
    draw.text((1194, 18), requester.split(" ")[0], fill=(225, 234, 246), font=f_small)

    # 2. 左侧企业应用导航栏
    draw.rectangle([0, 54, sidebar_w, height], fill=(26, 37, 54))
    nav_items = [
        ("工作台概览", False),
        ("我的待办 (14)", False),
        ("已办事项", False),
        ("设备引入立项", False),
        ("技术标准会签", True),
        ("供应商准入库", False),
        ("TMG 会议归档", False),
        ("历史项目查询", False),
    ]
    for ni, (lbl, active) in enumerate(nav_items):
        ny = 74 + ni * 46
        if active:
            draw.rectangle([0, ny, sidebar_w, ny + 40], fill=(41, 86, 152))
            draw.rectangle([0, ny, 4, ny + 40], fill=(96, 165, 250))
        draw.text((22, ny + 10), lbl, fill=(255, 255, 255) if active else (164, 178, 198), font=f_nav)

    # 3. 面包屑与操作按钮条
    cx0 = sidebar_w + 22
    draw.text((cx0, 68), f"流程中心 / 设备引入会签 / 单据详情 / {doc_no}", fill=(95, 108, 128), font=f_small)
    btns = [("转交他人", (255, 255, 255), (70, 82, 98)), ("导出审批单", (255, 255, 255), (70, 82, 98)), ("打印归档", (37, 99, 235), (255, 255, 255))]
    bx = width - 350
    for btxt, bbg, bfg in btns:
        draw.rounded_rectangle([bx, 62, bx + 102, 92], radius=4, fill=bbg, outline=(203, 213, 225))
        draw.text((bx + 14, 69), btxt, fill=bfg, font=f_small)
        bx += 112

    # 4. 基本信息详情卡片
    cy0 = 104
    draw.rounded_rectangle([cx0, cy0, width - 22, cy0 + card_h], radius=6, fill=(255, 255, 255), outline=(216, 222, 233))
    draw.text((cx0 + 18, cy0 + 14), project_title, fill=(20, 32, 52), font=f_title)
    draw.rounded_rectangle([width - 154, cy0 + 14, width - 38, cy0 + 40], radius=12, fill=(220, 252, 231), outline=(134, 239, 172))
    draw.text((width - 138, cy0 + 19), "流程已归档", fill=(21, 128, 61), font=f_small)

    draw.line([cx0 + 18, cy0 + 50, width - 40, cy0 + 50], fill=(232, 236, 243))
    draw.text((cx0 + 18, cy0 + 62), f"流程单号：{doc_no}", fill=(55, 65, 81), font=f_small)
    draw.text((cx0 + 360, cy0 + 62), f"发起人：{requester}（{dept}）", fill=(55, 65, 81), font=f_small)
    draw.text((cx0 + 740, cy0 + 62), f"提交时间：{init_time}", fill=(55, 65, 81), font=f_small)

    for fi, (fk, fv) in enumerate(fields):
        fr = fi // 2
        fc = fi % 2
        fx = cx0 + 18 + fc * 510
        fy = cy0 + 96 + fr * 32
        draw.text((fx, fy), f"{fk}：", fill=(107, 114, 128), font=f_small)
        draw.text((fx + 128, fy), fv, fill=(31, 41, 55), font=f_small)

    # 5. 审批记录表格区
    ty0 = cy0 + card_h + 18
    draw.rounded_rectangle([cx0, ty0, width - 22, ty0 + 54 + len(steps) * row_h + 26], radius=6, fill=(255, 255, 255), outline=(216, 222, 233))
    draw.text((cx0 + 18, ty0 + 12), "会签审批轨迹（含历史退回修改记录）", fill=(20, 32, 52), font=f_h2)

    cols = [
        (cx0 + 16, cx0 + 68, "步序"),
        (cx0 + 68, cx0 + 258, "审批节点"),
        (cx0 + 258, cx0 + 448, "处理人 / 部门角色"),
        (cx0 + 448, cx0 + 628, "操作时间"),
        (cx0 + 628, cx0 + 748, "动作结论"),
        (cx0 + 748, width - 38, "批注意见"),
    ]
    hy = ty0 + 44
    draw.rectangle([cx0 + 16, hy, width - 38, hy + 36], fill=(241, 245, 249), outline=(203, 213, 225))
    for x1, x2, htxt in cols:
        draw.line([x1, hy, x1, hy + 36], fill=(203, 213, 225))
        draw.text((x1 + 8, hy + 9), htxt, fill=(30, 41, 59), font=f_small)

    for idx, st in enumerate(steps, 1):
        ry = hy + 36 + (idx - 1) * row_h
        bg = (255, 255, 255) if idx % 2 == 1 else (249, 251, 254)
        res_txt = st.get("result", "")
        if "驳回" in res_txt or "退回" in res_txt:
            bg = (254, 242, 242)
        draw.rectangle([cx0 + 16, ry, width - 38, ry + row_h], fill=bg, outline=(226, 232, 240))
        vals = [
            f"{idx:02d}",
            st.get("stage", ""),
            st.get("reviewer", ""),
            st.get("time", ""),
            res_txt,
            st.get("comment", ""),
        ]
        for ci, ((x1, x2, _), val) in enumerate(zip(cols, vals)):
            draw.line([x1, ry, x1, ry + row_h], fill=(226, 232, 240))
            color = (38, 46, 58)
            if ci == 4:
                if "同意" in val or "通过" in val or "核准" in val:
                    color = (21, 128, 61)
                elif "驳回" in val or "退回" in val:
                    color = (185, 28, 28)
                elif "撤回" in val or "重新" in val:
                    color = (180, 83, 9)
            # 简单两行换行处理长批注
            if len(val) > 22 and ci == 5:
                line1, line2 = val[:22], val[22:44] + ("…" if len(val) > 44 else "")
                draw.text((x1 + 8, ry + 10), line1, fill=color, font=f_small)
                draw.text((x1 + 8, ry + 32), line2, fill=color, font=f_small)
            elif len(val) > 14 and ci in (1, 2):
                line1, line2 = val[:14], val[14:28]
                draw.text((x1 + 8, ry + 10), line1, fill=color, font=f_small)
                draw.text((x1 + 8, ry + 32), line2, fill=color, font=f_small)
            else:
                draw.text((x1 + 8, ry + 20), val, fill=color, font=f_small)

    draw.text((cx0 + 18, height - 32), "注：审批记录由企业微信工作流同步归档；若存在多轮驳回重提，以最近一轮有效节点签批时间为准。", fill=(120, 130, 145), font=f_tiny)

    # 6. 半透明防泄密斜向水印叠加
    wm_layer = Image.new("RGBA", (width, height), (255, 255, 255, 0))
    wm_draw = ImageDraw.Draw(wm_layer)
    for wx in range(-120, width + 160, 360):
        for wy in range(40, height + 120, 220):
            wm_draw.text((wx, wy), watermark_text, fill=(100, 116, 139, 34), font=f_wm)
    wm_rot = wm_layer.rotate(22, resample=Image.Resampling.BICUBIC, expand=False)
    composed = Image.alpha_composite(img.convert("RGBA"), wm_rot).convert("RGB")

    out = io.BytesIO()
    composed.save(out, format="PNG", optimize=True)
    return out.getvalue()


def make_device_photo_png(
    title: str,
    subtitle: str = "",
    *,
    blocks: list[tuple[str, str, tuple[int, int, int]]] | None = None,
    footer_note: str = "",
) -> bytes:
    """绘制设备布局 / 工艺光路 / 测量架构示意图 PNG，用于嵌入 PPTX 内容幻灯片（区分于 OLE 附件图标）。"""
    w, h = 920, 500
    img = Image.new("RGB", (w, h), (248, 250, 253))
    draw = ImageDraw.Draw(img)
    try:
        f_title = ImageFont.truetype(FONT_MSYH, 20)
        f_sub = ImageFont.truetype(FONT_MSYH, 14)
        f_box_t = ImageFont.truetype(FONT_MSYH, 16)
        f_box_d = ImageFont.truetype(FONT_MSYH, 13)
    except Exception:
        f_title = f_sub = f_box_t = f_box_d = ImageFont.load_default()

    # 外框与标题条
    draw.rectangle([0, 0, w, 58], fill=(24, 52, 92))
    draw.text((22, 12), title, fill=(255, 255, 255), font=f_title)
    if subtitle:
        draw.text((22, 68), subtitle, fill=(71, 85, 105), font=f_sub)

    # 绘制工艺流程方框与连接箭头
    items = blocks or [
        ("上料传送单元", "轨道宽度 50-350mm\nESD接地 <=1.0Ω", (37, 99, 235)),
        ("核心检测/工艺头", "主模块闭环控制\n精度标定中", (15, 118, 110)),
        ("下料分拣与MES", "实时上传/NG剔除\n异常互锁", (180, 83, 9)),
    ]
    n = len(items)
    box_w = 240
    gap = max(36, (w - 80 - n * box_w) // max(1, n - 1))
    start_x = (w - (n * box_w + (n - 1) * gap)) // 2
    by0, by1 = 126, 390

    # 背景微网格
    for gx in range(30, w - 20, 40):
        draw.line([gx, 104, gx, 430], fill=(235, 240, 247), width=1)
    for gy in range(104, 430, 40):
        draw.line([30, gy, w - 20, gy], fill=(235, 240, 247), width=1)

    for i, (btitle, bdesc, color) in enumerate(items):
        bx0 = start_x + i * (box_w + gap)
        bx1 = bx0 + box_w
        draw.rounded_rectangle([bx0, by0, bx1, by1], radius=8, fill=(255, 255, 255), outline=color, width=2)
        draw.rectangle([bx0, by0, bx1, by0 + 44], fill=color)
        draw.text((bx0 + 14, by0 + 11), btitle, fill=(255, 255, 255), font=f_box_t)
        for li, line in enumerate(bdesc.splitlines()):
            draw.text((bx0 + 14, by0 + 62 + li * 28), line, fill=(31, 41, 55), font=f_box_d)
        if i < n - 1:
            ax0, ax1 = bx1 + 4, bx1 + gap - 4
            ay = (by0 + by1) // 2
            draw.line([ax0, ay, ax1 - 8, ay], fill=(100, 116, 139), width=3)
            draw.polygon([(ax1, ay), (ax1 - 10, ay - 7), (ax1 - 10, ay + 7)], fill=(100, 116, 139))

    if footer_note:
        draw.rectangle([28, 444, w - 28, 480], fill=(241, 245, 249), outline=(203, 213, 225))
        draw.text((40, 453), footer_note, fill=(51, 65, 85), font=f_box_d)

    out = io.BytesIO()
    img.save(out, format="PNG", optimize=True)
    return out.getvalue()


def make_pdf_from_html(
    html_body: str,
    *,
    title: str = "文档",
    attachments: list[tuple[str, bytes]] | None = None,
) -> bytes:
    """使用 Edge Headless 渲染高颜值原生中文 PDF，并按需附加文档级嵌入附件。"""
    full_html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>{title}</title>
<style>
  @page {{ size: A4; margin: 16mm 15mm; }}
  body {{ font-family: "SimHei", sans-serif; color: #1f2937; font-size: 12px; line-height: 1.55; }}
  h1, h2, th, strong, b {{ font-weight: normal; }}
  h1 {{ font-size: 19px; color: #0f3d7a; border-bottom: 2px solid #0f3d7a; padding-bottom: 6px; margin-bottom: 10px; }}
  h2 {{ font-size: 14px; color: #1e3a5f; margin-top: 14px; margin-bottom: 6px; border-left: 4px solid #2563eb; padding-left: 8px; }}
  .meta-box {{ background: #f3f6fb; border: 1px solid #cbd5e1; border-radius: 4px; padding: 10px 12px; margin-bottom: 12px; }}
  .meta-box p {{ margin: 3px 0; }}
  table {{ width: 100%; border-collapse: collapse; margin: 8px 0 12px 0; font-size: 11px; }}
  th {{ background: #e6eef8; color: #0f294a; text-align: left; padding: 6px 8px; border: 1px solid #94a3b8; }}
  td {{ padding: 6px 8px; border: 1px solid #cbd5e1; vertical-align: top; }}
  .badge {{ display: inline-block; padding: 2px 7px; border-radius: 3px; background: #dbeafe; color: #1e40af; font-size: 11px; }}
  .sign-box {{ margin-top: 14px; border: 1px dashed #64748b; padding: 10px 12px; background: #fafafa; }}
</style>
</head>
<body>
{html_body}
</body>
</html>"""

    tmp_root = _get_tmp_root()
    user_dir = tmp_root / "edge_profile_shared"
    with tempfile.TemporaryDirectory(dir=str(tmp_root)) as tmp:
        tmp_path = Path(tmp)
        html_file = tmp_path / "doc.html"
        pdf_file = tmp_path / "doc.pdf"
        html_file.write_text(full_html, encoding="utf-8")

        subprocess.run(
            [
                EDGE_EXE,
                "--headless=new",
                "--disable-gpu",
                "--no-sandbox",
                "--no-first-run",
                "--no-proxy-server",
                "--disable-background-networking",
                "--disable-extensions",
                "--disable-sync",
                f"--user-data-dir={user_dir}",
                "--no-pdf-header-footer",
                f"--print-to-pdf={pdf_file}",
                html_file.as_uri(),
            ],
            check=True,
            capture_output=True,
        )
        raw_pdf = pdf_file.read_bytes()

    if not attachments:
        return raw_pdf

    writer = PdfWriter()
    reader = PdfReader(io.BytesIO(raw_pdf))
    for page in reader.pages:
        writer.add_page(page)
    for att_name, att_data in attachments:
        writer.add_attachment(att_name, att_data)
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


def make_scanned_pdf_from_html(
    html_body: str,
    *,
    title: str = "扫描归档件",
    stamp_text: str | None = "装备技术委员会专用章",
    stamp_pages: tuple[int, ...] | None = None,
    skew_deg: float = 0.9,
    render_scale: float = 1.55,
    attachments: list[tuple[str, bytes]] | None = None,
) -> bytes:
    """将 HTML 渲染并栅格化为含扫描噪点、微倾斜与红色公章的纯图像扫描件 PDF（不可直接复制文本）。"""
    raw_pdf = make_pdf_from_html(html_body, title=title)
    pdf_doc = pdfium.PdfDocument(raw_pdf)
    num_pages = len(pdf_doc)
    target_stamp_pages = set(stamp_pages) if stamp_pages is not None else {num_pages}

    try:
        f_stamp_big = ImageFont.truetype(FONT_MSYH, 18)
        f_stamp_sub = ImageFont.truetype(FONT_MSYH, 14)
    except Exception:
        f_stamp_big = f_stamp_sub = ImageFont.load_default()

    rng = random.Random(hash(title) & 0xFFFFFFFF)
    scanned_pages: list[Image.Image] = []

    for pidx in range(num_pages):
        page = pdf_doc[pidx]
        bitmap = page.render(scale=render_scale, rotation=0)
        pil_img = bitmap.to_pil().convert("RGB")
        pw, ph = pil_img.size

        # 轻微扫描纸张偏色叠加 + 偶发细微噪点
        tint = Image.new("RGB", (pw, ph), (248, 246, 240))
        pil_img = Image.blend(pil_img, tint, 0.08)

        # 盖红色公章（仅指定页或最后一页）
        page_no = pidx + 1
        if stamp_text and page_no in target_stamp_pages:
            rgba = pil_img.convert("RGBA")
            stamp_sz = 190
            st_layer = Image.new("RGBA", (stamp_sz, stamp_sz), (255, 255, 255, 0))
            sd = ImageDraw.Draw(st_layer)
            red = (196, 28, 36, 175)
            sd.ellipse([10, 10, stamp_sz - 10, stamp_sz - 10], outline=red, width=4)
            sd.ellipse([18, 18, stamp_sz - 18, stamp_sz - 18], outline=red, width=2)
            # 中心五角星近似徽记
            cx, cy = stamp_sz // 2, stamp_sz // 2 - 4
            sd.text((cx - 12, cy - 14), "★", fill=red, font=f_stamp_big)
            top_txt = stamp_text[:10]
            bot_txt = stamp_text[10:20] if len(stamp_text) > 10 else "受控归档专用"
            sd.text((32, 34), top_txt, fill=red, font=f_stamp_sub)
            sd.text((48, stamp_sz - 54), bot_txt, fill=red, font=f_stamp_sub)
            st_rot = st_layer.rotate(rng.uniform(-16, 12), resample=Image.Resampling.BICUBIC)
            sx = pw - stamp_sz - rng.randint(60, 120)
            sy = ph - stamp_sz - rng.randint(70, 130)
            rgba.alpha_composite(st_rot, dest=(max(10, sx), max(10, sy)))
            pil_img = rgba.convert("RGB")

        # 扫面微模糊与倾斜，模拟进纸器扫描
        pil_img = pil_img.filter(ImageFilter.GaussianBlur(radius=0.35))
        angle = skew_deg * (1 if pidx % 2 == 0 else -0.7) + rng.uniform(-0.25, 0.25)
        pil_img = pil_img.rotate(angle, resample=Image.Resampling.BICUBIC, fillcolor=(244, 243, 238))

        # 使用较高压缩比的 JPEG 中转，防止多页扫描 PDF 体积过大挤爆 OLE 容器
        jpg_buf = io.BytesIO()
        pil_img.save(jpg_buf, format="JPEG", quality=72, optimize=True)
        jpg_buf.seek(0)
        compact_img = Image.open(jpg_buf).convert("RGB")
        compact_img.load()
        scanned_pages.append(compact_img)

    pdf_doc.close()

    out_pdf = io.BytesIO()
    scanned_pages[0].save(
        out_pdf,
        format="PDF",
        resolution=112.0,
        save_all=True,
        append_images=scanned_pages[1:],
    )
    raw_scanned = out_pdf.getvalue()

    if not attachments:
        return raw_scanned

    writer = PdfWriter()
    reader = PdfReader(io.BytesIO(raw_scanned))
    for p in reader.pages:
        writer.add_page(p)
    for att_name, att_data in attachments:
        writer.add_attachment(att_name, att_data)
    final_buf = io.BytesIO()
    writer.write(final_buf)
    return final_buf.getvalue()


def make_xlsx_bytes(sheets: list[dict[str, Any]]) -> bytes:
    """使用 openpyxl 构造真实企业级工作簿，支持抬头、元信息、小节行、合并表头、纵向合并与签批尾栏。"""
    wb = openpyxl.Workbook()
    ws0 = wb.active
    first = True
    thin = Side(border_style="thin", color="CBD5E1")
    med_blue = Side(border_style="medium", color="1E3A5F")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    title_border = Border(left=thin, right=thin, top=thin, bottom=med_blue)

    title_fill = PatternFill("solid", fgColor="EFF6FF")
    meta_fill = PatternFill("solid", fgColor="F8FAFC")
    note_fill = PatternFill("solid", fgColor="FEFCE8")
    grp_fill = PatternFill("solid", fgColor="2B547E")
    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    sec_fill = PatternFill("solid", fgColor="E2E8F0")
    footer_fill = PatternFill("solid", fgColor="F8FAFC")

    title_font = Font(name="Microsoft YaHei", size=13, bold=True, color="0F3D7A")
    meta_font = Font(name="Microsoft YaHei", size=9.5, bold=False, color="334155")
    note_font = Font(name="Microsoft YaHei", size=9.5, italic=True, color="854D0E")
    hdr_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    sec_font = Font(name="Microsoft YaHei", size=10, bold=True, color="1E293B")
    body_font = Font(name="Microsoft YaHei", size=10, color="1F2937")
    footer_font = Font(name="Microsoft YaHei", size=9.5, color="334155")

    for sh in sheets:
        ws = ws0 if first else wb.create_sheet(title=sh["name"])
        if first:
            ws.title = sh["name"]
            first = False

        if sh.get("hidden"):
            ws.sheet_state = "hidden"

        headers = sh.get("headers", [])
        num_cols = max(
            len(headers),
            max((c2 for _, c2, _ in (sh.get("top_group_headers") or [])), default=0),
            max((len(r) for r in (sh.get("rows") or []) if isinstance(r, list)), default=0),
            1,
        )
        cur_row = 1

        # 1. 顶部合并大标题
        if sh.get("title_banner"):
            c = ws.cell(row=cur_row, column=1, value=sh["title_banner"])
            c.font = title_font
            c.fill = title_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if num_cols > 1:
                ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=num_cols)
            for cc in range(1, num_cols + 1):
                ws.cell(row=cur_row, column=cc).border = title_border
                ws.cell(row=cur_row, column=cc).fill = title_fill
            ws.row_dimensions[cur_row].height = 30
            cur_row += 1

        # 2. 元信息区（文档编号、项目名、编制人、会签时间等）
        for mrow in sh.get("meta_rows") or []:
            if len(mrow) == 1 and num_cols > 1:
                c = ws.cell(row=cur_row, column=1, value=mrow[0])
                c.font = meta_font
                c.fill = meta_fill
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=num_cols)
                for cc in range(1, num_cols + 1):
                    ws.cell(row=cur_row, column=cc).border = border
                    ws.cell(row=cur_row, column=cc).fill = meta_fill
            else:
                for cc in range(1, num_cols + 1):
                    val = mrow[cc - 1] if cc - 1 < len(mrow) else ""
                    c = ws.cell(row=cur_row, column=cc, value=val)
                    c.font = meta_font
                    c.fill = meta_fill
                    c.border = border
                    c.alignment = Alignment(vertical="center", wrap_text=True)
            ws.row_dimensions[cur_row].height = 22
            cur_row += 1

        # 3. 填表须知/提示条
        if sh.get("pre_note"):
            c = ws.cell(row=cur_row, column=1, value=sh["pre_note"])
            c.font = note_font
            c.fill = note_fill
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if num_cols > 1:
                ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=num_cols)
            for cc in range(1, num_cols + 1):
                ws.cell(row=cur_row, column=cc).border = border
                ws.cell(row=cur_row, column=cc).fill = note_fill
            ws.row_dimensions[cur_row].height = 22
            cur_row += 1

        # 4. 顶部多级分组表头
        top_groups = sh.get("top_group_headers") or []
        if top_groups:
            for c1, c2, gtitle in top_groups:
                cell = ws.cell(row=cur_row, column=c1, value=gtitle)
                cell.fill = grp_fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border
                if c2 > c1:
                    ws.merge_cells(start_row=cur_row, start_column=c1, end_row=cur_row, end_column=c2)
                    for cc in range(c1 + 1, c2 + 1):
                        ws.cell(row=cur_row, column=cc).border = border
                        ws.cell(row=cur_row, column=cc).fill = grp_fill
            ws.row_dimensions[cur_row].height = 24
            cur_row += 1

        # 5. 列头行
        if headers:
            for c_idx, htxt in enumerate(headers, 1):
                c = ws.cell(row=cur_row, column=c_idx, value=htxt)
                c.fill = hdr_fill
                c.font = hdr_font
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                c.border = border
            ws.row_dimensions[cur_row].height = 26
            cur_row += 1

        # 6. 数据行（含小节整行分隔条与普通数据行）
        data_start_row = cur_row
        for row in sh.get("rows", []):
            if isinstance(row, dict) and "section" in row:
                c = ws.cell(row=cur_row, column=1, value=row["section"])
                c.font = sec_font
                c.fill = sec_fill
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                if num_cols > 1:
                    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=num_cols)
                for cc in range(1, num_cols + 1):
                    ws.cell(row=cur_row, column=cc).border = border
                    ws.cell(row=cur_row, column=cc).fill = sec_fill
                ws.row_dimensions[cur_row].height = 22
                cur_row += 1
                continue

            max_lines = 1
            for c_idx, val in enumerate(row, 1):
                c = ws.cell(row=cur_row, column=c_idx)
                if isinstance(val, dict) and "formula" in val:
                    c.value = val["formula"]
                    if val.get("num_fmt"):
                        c.number_format = val["num_fmt"]
                    disp_len = len(str(val["formula"]))
                elif isinstance(val, dict) and "val" in val:
                    c.value = val["val"]
                    if val.get("num_fmt"):
                        c.number_format = val["num_fmt"]
                    sval = "" if val["val"] is None else str(val["val"])
                    max_lines = max(max_lines, sval.count("\n") + 1, math.ceil(len(sval) / 28))
                    disp_len = len(sval)
                else:
                    c.value = val
                    sval = "" if val is None else str(val)
                    max_lines = max(max_lines, sval.count("\n") + 1, math.ceil(len(sval) / 28))
                    disp_len = len(sval)
                _ = disp_len
                c.font = body_font
                c.alignment = Alignment(vertical="center", wrap_text=True)
                c.border = border
            ws.row_dimensions[cur_row].height = min(90, max(22, max_lines * 16))
            cur_row += 1

        # 数据区相对行号合并 (0-based row idx -> 1-based Excel row)
        for dr1, c1, dr2, c2 in sh.get("data_merges") or []:
            ar1 = data_start_row + dr1
            ar2 = data_start_row + dr2
            ws.merge_cells(start_row=ar1, start_column=c1, end_row=ar2, end_column=c2)
            top_cell = ws.cell(row=ar1, column=c1)
            top_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for rr in range(ar1, ar2 + 1):
                for cc in range(c1, c2 + 1):
                    ws.cell(row=rr, column=cc).border = border

        # 绝对行号合并（兼容既有调用）
        for r1, c1, r2, c2 in sh.get("merge_ranges") or []:
            ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
            top_cell = ws.cell(row=r1, column=c1)
            top_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for rr in range(r1, r2 + 1):
                for cc in range(c1, c2 + 1):
                    ws.cell(row=rr, column=cc).border = border

        # 7. 底部签批与汇总尾栏
        for frow in sh.get("footer_rows") or []:
            if len(frow) == 1 and num_cols > 1:
                c = ws.cell(row=cur_row, column=1, value=frow[0])
                c.font = footer_font
                c.fill = footer_fill
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=num_cols)
                for cc in range(1, num_cols + 1):
                    ws.cell(row=cur_row, column=cc).border = border
                    ws.cell(row=cur_row, column=cc).fill = footer_fill
            else:
                for cc in range(1, num_cols + 1):
                    val = frow[cc - 1] if cc - 1 < len(frow) else ""
                    c = ws.cell(row=cur_row, column=cc)
                    c.value = val["formula"] if isinstance(val, dict) and "formula" in val else val
                    c.font = footer_font
                    c.fill = footer_fill
                    c.border = border
                    c.alignment = Alignment(vertical="center", wrap_text=True)
            ws.row_dimensions[cur_row].height = 24
            cur_row += 1

        for idx, w in enumerate(sh.get("col_widths") or [], 1):
            col_letter = openpyxl.utils.get_column_letter(idx)
            ws.column_dimensions[col_letter].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def make_docx_bytes(
    *,
    title: str,
    paragraphs: list[str] | None = None,
    tables: list[list[list[str]]] | None = None,
    sections: list[dict[str, Any]] | None = None,
    subtitle: str = "",
) -> bytes:
    """构造合规标准 DOCX 字节（支持旧版 paragraphs/tables 与新版交错 sections 多节排版）。"""
    def esc(s: str) -> str:
        return (
            str(s)
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
        )

    def _p_xml(txt: str, *, bold: bool = False, sz: int = 21, after: int = 90, color: str = "1F2937", left_indent: int = 0) -> str:
        b_tag = "<w:b/>" if bold else ""
        ind_tag = f'<w:ind w:left="{left_indent}"/>' if left_indent else ""
        return (
            f'<w:p><w:pPr><w:spacing w:after="{after}"/>{ind_tag}</w:pPr>'
            f'<w:r><w:rPr><w:rFonts w:ascii="Microsoft YaHei" w:eastAsia="Microsoft YaHei" w:hAnsi="Microsoft YaHei"/>'
            f'{b_tag}<w:color w:val="{color}"/><w:sz w:val="{sz}"/></w:rPr>'
            f'<w:t xml:space="preserve">{esc(txt)}</w:t></w:r></w:p>'
        )

    def _tbl_xml(tbl: list[list[str]]) -> str:
        t_rows = []
        for r_idx, row in enumerate(tbl):
            cells = []
            for cell_txt in row:
                shd = '<w:shd w:val="clear" w:color="auto" w:fill="E6EEF8"/>' if r_idx == 0 else ""
                bold = r_idx == 0
                lines = str(cell_txt).splitlines() or [""]
                cell_ps = "".join(_p_xml(ln, bold=bold, sz=19, after=40, color="0F294A" if bold else "1F2937") for ln in lines)
                cells.append(
                    f'<w:tc><w:tcPr>{shd}<w:tcBorders>'
                    '<w:top w:val="single" w:sz="4" w:color="94A3B8"/>'
                    '<w:left w:val="single" w:sz="4" w:color="94A3B8"/>'
                    '<w:bottom w:val="single" w:sz="4" w:color="94A3B8"/>'
                    '<w:right w:val="single" w:sz="4" w:color="94A3B8"/>'
                    '</w:tcBorders></w:tcPr>'
                    f"{cell_ps}</w:tc>"
                )
            t_rows.append(f"<w:tr>{''.join(cells)}</w:tr>")
        return f"<w:tbl>{''.join(t_rows)}</w:tbl><w:p/>"

    body_parts: list[str] = [_p_xml(title, bold=True, sz=32, after=140, color="0F3D7A")]
    if subtitle:
        body_parts.append(_p_xml(subtitle, bold=False, sz=20, after=140, color="475569"))

    if sections:
        for sec in sections:
            if sec.get("heading"):
                body_parts.append(_p_xml(sec["heading"], bold=True, sz=25, after=100, color="1E3A5F"))
            for p in sec.get("paragraphs") or []:
                body_parts.append(_p_xml(p, sz=21, after=90))
            for b in sec.get("bullets") or []:
                body_parts.append(_p_xml(f"• {b}", sz=20, after=65, left_indent=320))
            if sec.get("table"):
                body_parts.append(_tbl_xml(sec["table"]))
    else:
        for p in paragraphs or []:
            body_parts.append(_p_xml(p, sz=21, after=100))
        for tbl in tables or []:
            body_parts.append(_tbl_xml(tbl))

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{''.join(body_parts)}<w:sectPr/></w:body></w:document>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", doc_xml)
    return buf.getvalue()


def make_pptx_with_embeds(slides_spec: list[dict[str, Any]]) -> bytes:
    """使用 python-pptx 构造排版完善的幻灯片，并通过 XML 注入真实 OLE 嵌入对象（含 .msg）、伴生图标、页序重排与隐藏页。

    每页 slide_spec 支持：
    - title: str
    - subtitle: str (可选)
    - texts: list[str]
    - tables: list[list[list[str]]]
    - notes: str (演讲者备注)
    - hidden: bool (是否隐藏页)
    - xml_slide_num: int (可选，故意重排物理 slideN.xml 编号以测试编辑视图页码映射)
    - footer_num: str (可选，显式页脚编号文本)
    - embeds: list[dict]:
        - filename: str
        - data: bytes
        - link_only: bool (可选)
        - link_target: str (可选)
        - raw_bytes: bytes (可选，若提供则不经 Ole10Native 包装直接作为嵌入流，如损坏包)
        - icon_label: str (可选)
    """
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    for s_idx, spec in enumerate(slides_spec, 1):
        slide = prs.slides.add_slide(blank_layout)

        # 顶部标题条
        title_box = slide.shapes.add_textbox(Inches(0.55), Inches(0.32), Inches(12.2), Inches(0.65))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        p = tf_title.paragraphs[0]
        p.text = spec["title"]
        p.font.name = "Microsoft YaHei"
        p.font.size = Pt(22)
        p.font.bold = True
        p.font.color.rgb = RGBColor(15, 61, 122)

        # 将标题形状标记为 title 占位符语义以便编辑视图读取
        nv_pr = title_box._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}nvPr")
        if nv_pr is not None:
            nv_pr.append(parse_xml('<p:ph xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="title"/>'))

        cur_top = 1.05
        if spec.get("subtitle"):
            sub_box = slide.shapes.add_textbox(Inches(0.55), Inches(cur_top), Inches(12.2), Inches(0.38))
            sp = sub_box.text_frame.paragraphs[0]
            sp.text = spec["subtitle"]
            sp.font.name = "Microsoft YaHei"
            sp.font.size = Pt(12)
            sp.font.color.rgb = RGBColor(90, 105, 125)
            cur_top += 0.42

        if spec.get("texts"):
            t_height = min(2.4, 0.35 * len(spec["texts"]) + 0.25)
            txt_box = slide.shapes.add_textbox(Inches(0.55), Inches(cur_top), Inches(12.2), Inches(t_height))
            tf = txt_box.text_frame
            tf.word_wrap = True
            for i, line in enumerate(spec["texts"]):
                tp = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                tp.text = line
                tp.font.name = "Microsoft YaHei"
                tp.font.size = Pt(13)
                tp.font.color.rgb = RGBColor(38, 46, 58)
            cur_top += t_height + 0.12

        for tbl_data in spec.get("tables") or []:
            rows_n = len(tbl_data)
            cols_n = max(len(r) for r in tbl_data)
            tbl_h = min(3.4, 0.38 * rows_n + 0.1)
            shape = slide.shapes.add_table(rows_n, cols_n, Inches(0.55), Inches(cur_top), Inches(12.2), Inches(tbl_h))
            tbl = shape.table
            for r_i, row in enumerate(tbl_data):
                for c_i in range(cols_n):
                    val = row[c_i] if c_i < len(row) else ""
                    cell = tbl.cell(r_i, c_i)
                    cell.text = str(val)
                    for para in cell.text_frame.paragraphs:
                        para.font.name = "Microsoft YaHei"
                        para.font.size = Pt(10.5)
                        para.font.bold = r_i == 0
                        para.font.color.rgb = RGBColor(255, 255, 255) if r_i == 0 else RGBColor(31, 41, 55)
                    if r_i == 0:
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = RGBColor(30, 58, 95)
            cur_top += tbl_h + 0.15

        if spec.get("images"):
            for img_info in spec["images"]:
                ileft = img_info.get("left", 0.6)
                itop = img_info.get("top", cur_top)
                iwidth = img_info.get("width", 6.2)
                slide.shapes.add_picture(io.BytesIO(img_info["data"]), Inches(ileft), Inches(itop), width=Inches(iwidth))
                if img_info.get("caption"):
                    cap_top = itop + img_info.get("height", iwidth * 0.54) + 0.06
                    c_box = slide.shapes.add_textbox(Inches(ileft), Inches(cap_top), Inches(iwidth), Inches(0.32))
                    cp = c_box.text_frame.paragraphs[0]
                    cp.text = img_info["caption"]
                    cp.font.name = "Microsoft YaHei"
                    cp.font.size = Pt(10)
                    cp.font.color.rgb = RGBColor(90, 102, 120)

        if spec.get("footnote"):
            fn_box = slide.shapes.add_textbox(Inches(0.55), Inches(6.75), Inches(11.4), Inches(0.45))
            fnp = fn_box.text_frame
            fnp.word_wrap = True
            fp0 = fnp.paragraphs[0]
            fp0.text = spec["footnote"]
            fp0.font.name = "Microsoft YaHei"
            fp0.font.size = Pt(8.5)
            fp0.font.color.rgb = RGBColor(115, 123, 138)

        if spec.get("notes"):
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = spec["notes"]

        # 显式页脚编号占位符
        if spec.get("footer_num"):
            f_box = slide.shapes.add_textbox(Inches(12.2), Inches(6.95), Inches(0.8), Inches(0.35))
            fp = f_box.text_frame.paragraphs[0]
            fp.text = str(spec["footer_num"])
            fp.font.size = Pt(11)
            fnv = f_box._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}nvPr")
            if fnv is not None:
                fnv.append(parse_xml('<p:ph xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="sldNum"/>'))

        if spec.get("hidden"):
            slide._element.set("show", "0")

    base_buf = io.BytesIO()
    prs.save(base_buf)
    base_buf.seek(0)

    # 后处理 ZIP：注入 OLE 嵌入对象（含 .msg）并支持重排物理 slideN.xml 编号
    with zipfile.ZipFile(base_buf, "r") as zin:
        files: dict[str, bytes] = {name: zin.read(name) for name in zin.namelist()}

    NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
    NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

    ET.register_namespace("p", NS_P)
    ET.register_namespace("a", NS_A)
    ET.register_namespace("r", NS_R)

    pres_xml = ET.fromstring(files["ppt/presentation.xml"])
    pres_rels = ET.fromstring(files["ppt/_rels/presentation.xml.rels"])
    ct_root = ET.fromstring(files["[Content_Types].xml"])

    # 补充 .bin / .png ContentType
    existing_exts = {el.get("Extension", "").lower() for el in ct_root.findall(f"{{{NS_CT}}}Default")}
    if "bin" not in existing_exts:
        ET.SubElement(ct_root, f"{{{NS_CT}}}Default", {
            "Extension": "bin",
            "ContentType": "application/vnd.openxmlformats-officedocument.oleObject",
        })
    if "png" not in existing_exts:
        ET.SubElement(ct_root, f"{{{NS_CT}}}Default", {
            "Extension": "png",
            "ContentType": "image/png",
        })

    # 记录原始顺序对应的物理部件路径
    pres_rel_by_id = {el.get("Id"): el for el in pres_rels.findall(f"{{{NS_REL}}}Relationship")}
    sld_id_lst = pres_xml.find(f"{{{NS_P}}}sldIdLst")
    sld_elems = list(sld_id_lst) if sld_id_lst is not None else []

    ole_counter = 1
    icon_counter = 1
    rename_map: dict[str, str] = {}

    for idx, spec in enumerate(slides_spec):
        if idx >= len(sld_elems):
            break
        rid = sld_elems[idx].get(f"{{{NS_R}}}id")
        rel_el = pres_rel_by_id[rid]
        old_rel_target = rel_el.get("Target")  # e.g. slides/slide1.xml
        old_part = posixpath.normpath(posixpath.join("ppt", old_rel_target))
        old_rels_part = f"ppt/slides/_rels/{posixpath.basename(old_part)}.rels"

        # 注入本页 embeds
        embeds = spec.get("embeds") or []
        if embeds:
            s_root = ET.fromstring(files[old_part])
            sp_tree = s_root.find(f".//{{{NS_P}}}cSld/{{{NS_P}}}spTree")
            r_root = ET.fromstring(files[old_rels_part]) if old_rels_part in files else ET.Element(f"{{{NS_REL}}}Relationships")
            existing_rids = {el.get("Id", "") for el in r_root}
            next_rid_num = 1
            while f"rId{next_rid_num}" in existing_rids:
                next_rid_num += 1

            for e_i, emb in enumerate(embeds):
                if emb.get("raw_bytes") is not None:
                    bin_bytes = emb["raw_bytes"]
                    emb_filename = f"oleObject{ole_counter}.bin"
                    ole_part = f"ppt/embeddings/{emb_filename}"
                    files[ole_part] = bin_bytes
                    r_id_ole = f"rId{next_rid_num}"
                    next_rid_num += 1
                    ET.SubElement(r_root, f"{{{NS_REL}}}Relationship", {
                        "Id": r_id_ole,
                        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject",
                        "Target": f"../embeddings/{emb_filename}",
                    })
                    ole_counter += 1
                elif emb.get("raw_archive_as_ole_name"):
                    # 特殊损坏包直接挂载测试
                    emb_filename = emb["raw_archive_as_ole_name"]
                    ole_part = f"ppt/embeddings/{emb_filename}"
                    files[ole_part] = emb["data"]
                    r_id_ole = f"rId{next_rid_num}"
                    next_rid_num += 1
                    ET.SubElement(r_root, f"{{{NS_REL}}}Relationship", {
                        "Id": r_id_ole,
                        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
                        "Target": f"../embeddings/{emb_filename}",
                    })
                else:
                    bin_bytes = make_ole_package_bin(
                        emb["filename"],
                        emb.get("data", b""),
                        link_only=bool(emb.get("link_only")),
                        link_target=emb.get("link_target", ""),
                    )
                    emb_filename = f"oleObject{ole_counter}.bin"
                    ole_part = f"ppt/embeddings/{emb_filename}"
                    files[ole_part] = bin_bytes
                    r_id_ole = f"rId{next_rid_num}"
                    next_rid_num += 1
                    ET.SubElement(r_root, f"{{{NS_REL}}}Relationship", {
                        "Id": r_id_ole,
                        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject",
                        "Target": f"../embeddings/{emb_filename}",
                    })
                    ole_counter += 1

                # 生成伴生图标
                icon_name = f"ole_icon_{icon_counter}.png"
                icon_counter += 1
                files[f"ppt/media/{icon_name}"] = make_icon_png(emb.get("icon_label") or emb["filename"])
                r_id_img = f"rId{next_rid_num}"
                next_rid_num += 1
                ET.SubElement(r_root, f"{{{NS_REL}}}Relationship", {
                    "Id": r_id_img,
                    "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                    "Target": f"../media/{icon_name}",
                })

                # 将 graphicFrame + oleObj 放置在页面底部卡片区
                col_pos = e_i % 4
                row_pos = e_i // 4
                x_emu = int((0.55 + col_pos * 3.05) * 914400)
                y_emu = int((5.35 + row_pos * 1.05) * 914400)
                cx_emu = int(2.85 * 914400)
                cy_emu = int(0.95 * 914400)

                gf = ET.SubElement(sp_tree, f"{{{NS_P}}}graphicFrame")
                nv = ET.SubElement(gf, f"{{{NS_P}}}nvGraphicFramePr")
                ET.SubElement(nv, f"{{{NS_P}}}cNvPr", {"id": str(500 + ole_counter + e_i), "name": f"OLE_{emb['filename']}"})
                c_nv = ET.SubElement(nv, f"{{{NS_P}}}cNvGraphicFramePr")
                ET.SubElement(c_nv, f"{{{NS_A}}}graphicFrameLocks", {"noChangeAspect": "1"})
                ET.SubElement(nv, f"{{{NS_P}}}nvPr")
                xfrm = ET.SubElement(gf, f"{{{NS_P}}}xfrm")
                ET.SubElement(xfrm, f"{{{NS_A}}}off", {"x": str(x_emu), "y": str(y_emu)})
                ET.SubElement(xfrm, f"{{{NS_A}}}ext", {"cx": str(cx_emu), "cy": str(cy_emu)})
                graphic = ET.SubElement(gf, f"{{{NS_A}}}graphic")
                gdata = ET.SubElement(graphic, f"{{{NS_A}}}graphicData", {"uri": "http://schemas.openxmlformats.org/presentationml/2006/ole"})
                ole_el = ET.SubElement(gdata, f"{{{NS_P}}}oleObj", {
                    "name": emb["filename"],
                    "progId": "Package",
                    "imgW": str(cx_emu),
                    "imgH": str(cy_emu),
                    f"{{{NS_R}}}id": r_id_ole,
                })
                ET.SubElement(ole_el, f"{{{NS_P}}}embed")
                pic = ET.SubElement(ole_el, f"{{{NS_P}}}pic")
                nvpic = ET.SubElement(pic, f"{{{NS_P}}}nvPicPr")
                ET.SubElement(nvpic, f"{{{NS_P}}}cNvPr", {"id": str(900 + ole_counter + e_i), "name": f"icon_{emb['filename']}"})
                ET.SubElement(nvpic, f"{{{NS_P}}}cNvPicPr")
                ET.SubElement(nvpic, f"{{{NS_P}}}nvPr")
                blip_fill = ET.SubElement(pic, f"{{{NS_P}}}blipFill")
                ET.SubElement(blip_fill, f"{{{NS_A}}}blip", {f"{{{NS_R}}}embed": r_id_img})
                stretch = ET.SubElement(blip_fill, f"{{{NS_A}}}stretch")
                ET.SubElement(stretch, f"{{{NS_A}}}fillRect")
                sp_pr = ET.SubElement(pic, f"{{{NS_P}}}spPr")
                pxfrm = ET.SubElement(sp_pr, f"{{{NS_A}}}xfrm")
                ET.SubElement(pxfrm, f"{{{NS_A}}}off", {"x": str(x_emu), "y": str(y_emu)})
                ET.SubElement(pxfrm, f"{{{NS_A}}}ext", {"cx": str(cx_emu), "cy": str(cy_emu)})
                prst = ET.SubElement(sp_pr, f"{{{NS_A}}}prstGeom", {"prst": "rect"})
                ET.SubElement(prst, f"{{{NS_A}}}avLst")

            files[old_part] = ET.tostring(s_root, encoding="utf-8", xml_declaration=True)
            files[old_rels_part] = ET.tostring(r_root, encoding="utf-8", xml_declaration=True)

        if spec.get("xml_slide_num"):
            new_part = f"ppt/slides/slide{spec['xml_slide_num']}.xml"
            if new_part != old_part:
                rename_map[old_part] = new_part

    # 应用物理 slideN.xml 编号重排（保持逻辑页序在 sldIdLst 不变，同时更新 rels 与 Content_Types）
    if rename_map:
        temp_moved: dict[str, bytes] = {}
        temp_rels_moved: dict[str, bytes] = {}
        for old_p, new_p in rename_map.items():
            temp_moved[new_p] = files.pop(old_p)
            old_r = f"ppt/slides/_rels/{posixpath.basename(old_p)}.rels"
            new_r = f"ppt/slides/_rels/{posixpath.basename(new_p)}.rels"
            if old_r in files:
                temp_rels_moved[new_r] = files.pop(old_r)
        files.update(temp_moved)
        files.update(temp_rels_moved)

        # 更新 presentation.xml.rels 和 notesSlide rels 的指向
        for el in pres_rels.findall(f"{{{NS_REL}}}Relationship"):
            t = el.get("Target", "")
            norm = posixpath.normpath(posixpath.join("ppt", t))
            if norm in rename_map:
                el.set("Target", posixpath.relpath(rename_map[norm], "ppt").replace("\\", "/"))

        for p_name in list(files.keys()):
            if p_name.startswith("ppt/notesSlides/_rels/") and p_name.endswith(".rels"):
                nroot = ET.fromstring(files[p_name])
                changed = False
                for el in nroot.findall(f"{{{NS_REL}}}Relationship"):
                    t = el.get("Target", "")
                    norm = posixpath.normpath(posixpath.join("ppt/notesSlides", t))
                    if norm in rename_map:
                        el.set("Target", "../slides/" + posixpath.basename(rename_map[norm]))
                        changed = True
                if changed:
                    files[p_name] = ET.tostring(nroot, encoding="utf-8", xml_declaration=True)

        for ov in ct_root.findall(f"{{{NS_CT}}}Override"):
            pn = ov.get("PartName", "").lstrip("/")
            if pn in rename_map:
                ov.set("PartName", "/" + rename_map[pn])

    files["ppt/presentation.xml"] = ET.tostring(pres_xml, encoding="utf-8", xml_declaration=True)
    files["ppt/_rels/presentation.xml.rels"] = ET.tostring(pres_rels, encoding="utf-8", xml_declaration=True)
    files["[Content_Types].xml"] = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in files.items():
            zout.writestr(k, v)
    return out_buf.getvalue()
