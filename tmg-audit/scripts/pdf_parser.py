# -*- coding: utf-8 -*-
"""PDF 解析与嵌入文件提取器（优先使用 pypdf/PyMuPDF 增强，缺失时自动启用内置纯 Python PDF 解析器）。"""
from __future__ import annotations

import io
import re
import zlib
from typing import Any


def _decode_pdf_literal(raw: bytes) -> str:
    if raw.startswith(b"\xFE\xFF"):
        return raw[2:].decode("utf-16-be", errors="replace")
    if raw.startswith(b"\xFF\xFE"):
        return raw[2:].decode("utf-16-le", errors="replace")
    for enc in ("utf-8", "gb18030", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")


def _unescape_pdf_str(s: bytes) -> bytes:
    out = bytearray()
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == ord("\\") and i + 1 < len(s):
            nxt = s[i + 1]
            esc_map = {ord("n"): 10, ord("r"): 13, ord("t"): 9, ord("b"): 8, ord("f"): 12, ord("("): 40, ord(")"): 41, ord("\\"): 92}
            if nxt in esc_map:
                out.append(esc_map[nxt])
                i += 2
                continue
            if 48 <= nxt <= 55:
                oct_digits = s[i + 1 : i + 4]
                m = re.match(rb"[0-7]{1,3}", oct_digits)
                if m:
                    out.append(int(m.group(0), 8) & 0xFF)
                    i += 1 + len(m.group(0))
                    continue
        out.append(ch)
        i += 1
    return bytes(out)


def _extract_text_ops(stream_bytes: bytes) -> str:
    """从解压后的 PDF 内容流提取 Tj / TJ 文本片段。"""
    chunks: list[str] = []
    # 匹配括号字符串或十六进制字符串后跟 Tj / TJ
    for m in re.finditer(rb"\((?:\\.|[^\\()])*\)\s*Tj|\[(.*?)\]\s*TJ|<([0-9A-Fa-f\s]+)>\s*Tj", stream_bytes, re.S):
        token = m.group(0)
        if token.endswith(b"Tj"):
            if token.startswith(b"("):
                inner = token[1 : token.rfind(b")")]
                chunks.append(_decode_pdf_literal(_unescape_pdf_str(inner)))
            elif token.startswith(b"<"):
                hx = re.sub(rb"\s+", b"", m.group(2) or b"")
                if len(hx) % 2 == 1:
                    hx += b"0"
                chunks.append(_decode_pdf_literal(bytes.fromhex(hx.decode("ascii"))))
        else:
            arr = m.group(1) or b""
            parts: list[str] = []
            for item in re.finditer(rb"\((?:\\.|[^\\()])*\)|<([0-9A-Fa-f\s]+)>", arr, re.S):
                it = item.group(0)
                if it.startswith(b"("):
                    parts.append(_decode_pdf_literal(_unescape_pdf_str(it[1:-1])))
                else:
                    hx = re.sub(rb"\s+", b"", item.group(1) or b"")
                    if len(hx) % 2 == 1:
                        hx += b"0"
                    parts.append(_decode_pdf_literal(bytes.fromhex(hx.decode("ascii"))))
            if parts:
                chunks.append("".join(parts))
    return "\n".join(c for c in chunks if c.strip())


def _builtin_parse_pdf(data: bytes) -> dict[str, Any]:
    if not data.startswith(b"%PDF-"):
        raise ValueError("不是有效的 PDF 文件")
    if re.search(rb"/Encrypt\s+\d+\s+\d+\s+R|/Encrypt\s*<<", data):
        return {"encrypted": True, "pages": [], "attachments": [], "engine": "builtin"}

    objects: dict[int, bytes] = {}
    for m in re.finditer(rb"(\d+)\s+\d+\s+obj\b(.*?)\bendobj\b", data, re.S):
        obj_id = int(m.group(1))
        objects[obj_id] = m.group(2)

    def read_stream(obj_body: bytes) -> bytes:
        sm = re.search(rb"<<(.*?)>>\s*stream\r?\n(.*?)\r?\n?endstream", obj_body, re.S)
        if not sm:
            return b""
        hdr, raw = sm.group(1), sm.group(2)
        if b"/FlateDecode" in hdr:
            try:
                return zlib.decompress(raw)
            except Exception:
                return raw
        return raw

    # 查找页面对象（保持对象内出现或 /Kids 顺序）
    page_objs: list[tuple[int, bytes]] = []
    # 尝试从 /Type /Pages 的 /Kids 提取顺序
    kids_order: list[int] = []
    for oid, body in objects.items():
        if re.search(rb"/Type\s*/Pages\b", body):
            km = re.search(rb"/Kids\s*\[(.*?)\]", body, re.S)
            if km:
                for ref in re.finditer(rb"(\d+)\s+\d+\s+R", km.group(1)):
                    rid = int(ref.group(1))
                    if rid in objects and re.search(rb"/Type\s*/Page\b(?!s)", objects[rid]):
                        kids_order.append(rid)
    if kids_order:
        page_objs = [(rid, objects[rid]) for rid in kids_order]
    else:
        page_objs = [(oid, body) for oid, body in objects.items() if re.search(rb"/Type\s*/Page\b(?!s)", body)]

    pages: list[dict[str, Any]] = []
    attachments: list[dict[str, Any]] = []
    seen_ef_streams: set[int] = set()

    def parse_filespec(fs_body: bytes, source_label: str) -> None:
        name = ""
        uh = re.search(rb"/UF\s*<([0-9A-Fa-f\s]+)>", fs_body)
        if uh:
            hx = re.sub(rb"\s+", b"", uh.group(1))
            name = _decode_pdf_literal(bytes.fromhex(hx.decode("ascii")))
        if not name:
            nm = re.search(rb"/UF\s*\(((?:\\.|[^\\()])*)\)|/F\s*\(((?:\\.|[^\\()])*)\)", fs_body)
            if nm:
                raw_name = nm.group(1) or nm.group(2)
                name = _decode_pdf_literal(_unescape_pdf_str(raw_name))
            else:
                fh = re.search(rb"/F\s*<([0-9A-Fa-f\s]+)>", fs_body)
                if fh:
                    hx = re.sub(rb"\s+", b"", fh.group(1))
                    name = _decode_pdf_literal(bytes.fromhex(hx.decode("ascii")))
        ef = re.search(rb"/EF\s*<<.*?/F\s*(\d+)\s+\d+\s+R", fs_body, re.S)
        if ef:
            ef_id = int(ef.group(1))
            if ef_id in objects:
                seen_ef_streams.add(ef_id)
                payload = read_stream(objects[ef_id])
                attachments.append(
                    {
                        "name": name or f"pdf_embedded_{ef_id}.bin",
                        "data": payload,
                        "source_location": source_label,
                    }
                )

    for pno, (_, pbody) in enumerate(page_objs, 1):
        # 提取页面内容流
        texts: list[str] = []
        cm = re.search(rb"/Contents\s+(\d+)\s+\d+\s+R", pbody)
        if cm:
            cid = int(cm.group(1))
            if cid in objects:
                texts.append(_extract_text_ops(read_stream(objects[cid])))
        else:
            cam = re.search(rb"/Contents\s*\[(.*?)\]", pbody, re.S)
            if cam:
                for ref in re.finditer(rb"(\d+)\s+\d+\s+R", cam.group(1)):
                    cid = int(ref.group(1))
                    if cid in objects:
                        texts.append(_extract_text_ops(read_stream(objects[cid])))
        joined = "\n".join(t for t in texts if t.strip()).strip()
        pages.append(
            {
                "page": pno,
                "text": joined,
                "needs_visual_review": not bool(joined),
            }
        )

        # 页级 /Annots 文件附件
        am = re.search(rb"/Annots\s*\[(.*?)\]", pbody, re.S)
        if am:
            for ref in re.finditer(rb"(\d+)\s+\d+\s+R", am.group(1)):
                aid = int(ref.group(1))
                abody = objects.get(aid, b"")
                if b"/FileAttachment" in abody:
                    fsm = re.search(rb"/FS\s*(\d+)\s+\d+\s+R", abody)
                    if fsm:
                        parse_filespec(objects.get(int(fsm.group(1)), b""), f"第 {pno} 页批注附件")

    # 文档级 /Filespec 嵌入文件
    for oid, body in objects.items():
        if b"/Filespec" in body or (b"/EF" in body and b"/F" in body):
            ef_m = re.search(rb"/EF\s*<<.*?/F\s*(\d+)\s+\d+\s+R", body, re.S)
            if ef_m and int(ef_m.group(1)) not in seen_ef_streams:
                parse_filespec(body, "PDF 文档级嵌入文件")

    return {"encrypted": False, "pages": pages, "attachments": attachments, "engine": "builtin"}


def parse_pdf(data: bytes) -> dict[str, Any]:
    """统一 PDF 解析入口：优先 pypdf（若已安装），否则回退内置零依赖解析器。"""
    try:
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(io.BytesIO(data))
        if reader.is_encrypted:
            return {"encrypted": True, "pages": [], "attachments": [], "engine": "pypdf"}
        pages = []
        for idx, page in enumerate(reader.pages, 1):
            txt = (page.extract_text() or "").strip()
            pages.append({"page": idx, "text": txt, "needs_visual_review": not bool(txt)})
        attachments = []
        for att in getattr(reader, "attachment_list", []) or []:
            attachments.append(
                {
                    "name": att.name or "pdf_embedded.bin",
                    "data": att.content,
                    "source_location": "PDF 文档级嵌入文件",
                }
            )
        # 若 pypdf 未枚举页级批注嵌入文件，补充扫一次内置批注扫描
        if not attachments:
            builtin_res = _builtin_parse_pdf(data)
            attachments = builtin_res.get("attachments", [])
        return {"encrypted": False, "pages": pages, "attachments": attachments, "engine": "pypdf"}
    except ImportError:
        return _builtin_parse_pdf(data)
