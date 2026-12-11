# -*- coding: utf-8 -*-
"""纯 Python 构造真实可打开的 PPTX / XLSX / OLE2 / MSG / EML / ZIP / PDF 匿名验收样例。"""
from __future__ import annotations

import datetime as dt
import io
import json
import struct
import sys
import zipfile
import zlib
from email.message import EmailMessage
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "equipment-selection-audit" / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from ole_msg import CFBFWriter, datetime_to_filetime  # noqa: E402

# 最小有效 1x1 PNG 图片
TINY_PNG = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
    b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
    b"\x00\x00\x03\x01\x01\x00\x18\xdd\x8d\xb0\x00\x00\x00\x00IEND\xaeB`\x82"
)


def make_ole_package(filename: str, payload: bytes, *, is_link: bool = False, link_path: str = "") -> bytes:
    """构造标准 MS-OLEDS Ole10Native 封装的 OLE2 复合文档 (.bin)。"""
    writer = CFBFWriter()
    if is_link:
        inner = bytearray()
        inner += struct.pack("<H", 2)
        inner += (filename.encode("utf-8") + b"\x00")
        inner += ((link_path or filename).encode("utf-8") + b"\x00")
        inner += struct.pack("<HH", 1, 0)
        native = struct.pack("<I", len(inner)) + bytes(inner)
    else:
        fn_b = filename.encode("utf-8") + b"\x00"
        inner = bytearray()
        inner += struct.pack("<H", 2)
        inner += fn_b
        inner += fn_b
        inner += struct.pack("<HHI", 3, 0, len(fn_b))
        inner += fn_b
        inner += struct.pack("<I", len(payload))
        inner += payload
        native = struct.pack("<I", len(inner)) + bytes(inner)
    writer.add_stream("\x01Ole10Native", native)
    return writer.to_bytes()


def make_msg_bytes(
    *,
    sender_name: str,
    sender_email: str,
    to: str,
    subject: str,
    date_header: str,
    plain_body: str,
    html_body: str = "",
    attachments: list[tuple[str, bytes]] | None = None,
    embedded_msgs: list[tuple[str, dict[str, Any]]] | None = None,
) -> bytes:
    """构造标准可由 Outlook/extract-msg 读取的 CFBF .msg 文件。"""
    w = CFBFWriter()
    for s in ("00020102", "00030102", "00040102"):
        w.add_stream(f"__nameid_version1.0/__substg1.0_{s}", b"")

    def prop16(tag: int, val: int) -> bytes:
        return struct.pack("<IIII", tag, 6, val, 0)

    def prop64(tag: int, val: int) -> bytes:
        return struct.pack("<IIQ", tag, 6, val)

    # MAPI 提交时间
    ft_val = datetime_to_filetime(dt.datetime(2026, 12, 11, 9, 45, tzinfo=dt.timezone.utc))
    root_props = bytes(32) + prop16(0x340D0003, 0x40000) + prop64(0x00390040, ft_val)
    w.add_stream("__properties_version1.0", root_props)
    w.add_stream("__substg1.0_001A001F", "IPM.Note".encode("utf-16-le"))
    w.add_stream("__substg1.0_0037001F", subject.encode("utf-16-le"))
    w.add_stream("__substg1.0_0C1A001F", sender_name.encode("utf-16-le"))
    w.add_stream("__substg1.0_5D01001F", sender_email.encode("utf-16-le"))
    w.add_stream("__substg1.0_0E04001F", to.encode("utf-16-le"))
    th = f"From: {sender_name} <{sender_email}>\r\nTo: {to}\r\nSubject: {subject}\r\nDate: {date_header}\r\n"
    w.add_stream("__substg1.0_007D001F", th.encode("utf-16-le"))
    w.add_stream("__substg1.0_1000001F", plain_body.encode("utf-16-le"))
    if html_body:
        w.add_stream("__substg1.0_10130102", html_body.encode("utf-8"))

    att_idx = 0
    for fname, fdata in attachments or []:
        prefix = f"__attach_version1.0_#{att_idx:08X}/"
        w.add_stream(prefix + "__properties_version1.0", bytes(8) + prop16(0x37050003, 1))
        w.add_stream(prefix + "__substg1.0_3707001F", fname.encode("utf-16-le"))
        w.add_stream(prefix + "__substg1.0_3704001F", fname[:12].encode("utf-16-le"))
        w.add_stream(prefix + "__substg1.0_37010102", fdata)
        att_idx += 1

    for fname, sub in embedded_msgs or []:
        prefix = f"__attach_version1.0_#{att_idx:08X}/"
        w.add_stream(prefix + "__properties_version1.0", bytes(8) + prop16(0x37050003, 5))
        w.add_stream(prefix + "__substg1.0_3707001F", fname.encode("utf-16-le"))
        sub_prefix = prefix + "__substg1.0_3701000D/"
        w.add_stream(sub_prefix + "__properties_version1.0", bytes(24) + prop16(0x340D0003, 0x40000))
        w.add_stream(sub_prefix + "__substg1.0_0037001F", sub["subject"].encode("utf-16-le"))
        w.add_stream(sub_prefix + "__substg1.0_5D01001F", sub["sender_email"].encode("utf-16-le"))
        w.add_stream(sub_prefix + "__substg1.0_0E04001F", sub["to"].encode("utf-16-le"))
        w.add_stream(sub_prefix + "__substg1.0_007D001F", f"From: {sub['sender_email']}\r\nTo: {sub['to']}\r\nSubject: {sub['subject']}\r\nDate: {sub['date_header']}\r\n".encode("utf-16-le"))
        w.add_stream(sub_prefix + "__substg1.0_1000001F", sub["plain_body"].encode("utf-16-le"))
        att_idx += 1

    return w.to_bytes()


def _col_letter(idx: int) -> str:
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def make_xlsx_bytes(sheets: list[dict[str, Any]]) -> bytes:
    """
    构造完整合法、可被 Excel / LibreOffice / openpyxl 打开的 OOXML .xlsx。
    每个 sheet dict:
      name: str
      rows: list[list[str | dict(formula=..., value=...)]]
      merges: list[str] (如 ['A1:B1', 'C1:D1'])
    """
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        ct_overrides = [
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        ]
        wb_sheets = []
        wb_rels = [
            '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        ]

        for idx, sh in enumerate(sheets, 1):
            spart = f"/xl/worksheets/sheet{idx}.xml"
            ct_overrides.append(
                f'<Override PartName="{spart}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
            wb_sheets.append(f'<sheet name="{escape(sh["name"])}" sheetId="{idx}" r:id="rId{idx}"/>')
            wb_rels.append(
                f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>'
            )

            row_xmls: list[str] = []
            for r_no, row in enumerate(sh.get("rows", []), 1):
                cell_xmls: list[str] = []
                for c_no, cell in enumerate(row, 1):
                    ref = f"{_col_letter(c_no)}{r_no}"
                    if isinstance(cell, dict) and "formula" in cell:
                        f_str = escape(str(cell["formula"]))
                        v_part = f"<v>{escape(str(cell['value']))}</v>" if cell.get("value") is not None else ""
                        cell_xmls.append(f'<c r="{ref}"><f>{f_str}</f>{v_part}</c>')
                    elif cell is None or cell == "":
                        # 模拟样式空行或空白单元格
                        if sh.get("styled_blank_row") == r_no:
                            cell_xmls.append(f'<c r="{ref}" s="1"/>')
                        continue
                    elif isinstance(cell, (int, float)):
                        cell_xmls.append(f'<c r="{ref}"><v>{cell}</v></c>')
                    else:
                        cell_xmls.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(cell))}</t></is></c>')
                if cell_xmls:
                    row_xmls.append(f'<row r="{r_no}">{"".join(cell_xmls)}</row>')

            merges = sh.get("merges", [])
            merge_xml = ""
            if merges:
                merge_xml = f'<mergeCells count="{len(merges)}">' + "".join(f'<mergeCell ref="{m}"/>' for m in merges) + "</mergeCells>"

            ws_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<sheetData>{"".join(row_xmls)}</sheetData>'
                f'{merge_xml}'
                '</worksheet>'
            )
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", ws_xml.encode("utf-8"))

        zf.writestr(
            "[Content_Types].xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                + "".join(ct_overrides)
                + "</Types>"
            ).encode("utf-8"),
        )
        zf.writestr(
            "_rels/.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                "</Relationships>"
            ).encode("utf-8"),
        )
        zf.writestr(
            "xl/workbook.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                f'<sheets>{"".join(wb_sheets)}</sheets></workbook>'
            ).encode("utf-8"),
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + "".join(wb_rels)
                + "</Relationships>"
            ).encode("utf-8"),
        )
        zf.writestr(
            "xl/styles.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
                '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
                '<borders count="1"><border/></borders>'
                '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
                '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
                '</styleSheet>'
            ).encode("utf-8"),
        )
    return buf.getvalue()


def make_pptx_bytes(slides_spec: list[dict[str, Any]], *, drop_slide_rels_idx: list[int] | None = None) -> bytes:
    """
    构造完整、可被 PowerPoint / LibreOffice 打开的 OOXML .pptx。
    支持自定义 xml_slide_num（用于模拟重排/删除后 XML 部件名 slide9.xml 与逻辑页序不一致）、
    hidden=True（<p:sld show="0">）、footer_num、title、texts、tables、ole_objects、images、notes。
    """
    buf = io.BytesIO()
    drop_rels_set = set(drop_slide_rels_idx or [])
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        ct_entries = [
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
            '<Default Extension="png" ContentType="image/png"/>',
            '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>',
            '<Default Extension="eml" ContentType="message/rfc822"/>',
            '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>',
            '<Default Extension="zip" ContentType="application/zip"/>',
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
            '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
            '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        ]
        pres_rels = [
            '<Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
        ]
        sld_id_list = []

        emb_counter = 0
        media_counter = 0

        for pos_idx, sp in enumerate(slides_spec, 1):
            xml_num = sp.get("xml_slide_num", pos_idx)
            slide_part = f"ppt/slides/slide{xml_num}.xml"
            rid_pres = f"rIdSlide{pos_idx}"
            sid_val = 255 + pos_idx
            sld_id_list.append(f'<p:sldId id="{sid_val}" r:id="{rid_pres}"/>')
            pres_rels.append(
                f'<Relationship Id="{rid_pres}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{xml_num}.xml"/>'
            )
            ct_entries.append(
                f'<Override PartName="/{slide_part}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            )

            slide_rels = [
                '<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            ]
            shapes_xml: list[str] = []
            shape_id = 2

            if sp.get("title"):
                shapes_xml.append(
                    f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
                    f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{escape(sp["title"])}</a:t></a:r></a:p></p:txBody></p:sp>'
                )
                shape_id += 1

            for txt in sp.get("texts", []):
                paras = "".join(f"<a:p><a:r><a:t>{escape(line)}</a:t></a:r></a:p>" for line in txt.splitlines() or [""])
                shapes_xml.append(
                    f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="TextBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                    f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{paras}</p:txBody></p:sp>'
                )
                shape_id += 1

            if sp.get("footer_num"):
                shapes_xml.append(
                    f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="SlideNumber"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr>'
                    f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{escape(str(sp["footer_num"]))}</a:t></a:r></a:p></p:txBody></p:sp>'
                )
                shape_id += 1

            for tbl in sp.get("tables", []):
                rows_xml = []
                for row in tbl:
                    tcs = "".join(
                        f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{escape(str(c))}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>'
                        for c in row
                    )
                    rows_xml.append(f'<a:tr h="370840">{tcs}</a:tr>')
                cols_cnt = max((len(r) for r in tbl), default=1)
                grid_cols = '<a:gridCol w="1524000"/>' * cols_cnt
                shapes_xml.append(
                    f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{shape_id}" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                    f'<p:xfrm><a:off x="457200" y="1600200"/><a:ext cx="6858000" cy="1828800"/></p:xfrm>'
                    f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
                    f'<a:tbl><a:tblPr/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(rows_xml)}</a:tbl>'
                    f'</a:graphicData></a:graphic></p:graphicFrame>'
                )
                shape_id += 1

            rel_idx = 1
            for ole in sp.get("ole_objects", []):
                emb_counter += 1
                emb_rid = f"rIdEmb{rel_idx}"
                rel_idx += 1
                if ole.get("external"):
                    slide_rels.append(
                        f'<Relationship Id="{emb_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="{escape(ole["target"])}" TargetMode="External"/>'
                    )
                else:
                    ext = ole.get("ext", "bin")
                    target_name = f"oleObject{emb_counter}.{ext}"
                    zf.writestr(f"ppt/embeddings/{target_name}", ole["data"])
                    slide_rels.append(
                        f'<Relationship Id="{emb_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/{target_name}"/>'
                    )

                # 为每个嵌入对象生成伴生图标图片（检验图标单列与内容图片区分）
                media_counter += 1
                icon_rid = f"rIdIcon{rel_idx}"
                rel_idx += 1
                icon_name = f"icon_{media_counter}.png"
                zf.writestr(f"ppt/media/{icon_name}", TINY_PNG)
                slide_rels.append(
                    f'<Relationship Id="{icon_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{icon_name}"/>'
                )

                prog_id = escape(ole.get("prog_id", "Package"))
                ole_name = escape(ole.get("name", f"obj_{emb_counter}"))
                shapes_xml.append(
                    f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{shape_id}" name="{ole_name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                    f'<p:xfrm><a:off x="457200" y="3657600"/><a:ext cx="914400" cy="914400"/></p:xfrm>'
                    f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
                    f'<p:oleObj name="{ole_name}" progId="{prog_id}" r:id="{emb_rid}">'
                    f'<p:embed/><p:pic><p:nvPicPr><p:cNvPr id="{shape_id + 1}" name="OLE_Icon"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
                    f'<p:blipFill><a:blip r:embed="{icon_rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                    f'<p:spPr/></p:pic></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>'
                )
                shape_id += 2

            for img in sp.get("images", []):
                media_counter += 1
                img_rid = f"rIdImg{rel_idx}"
                rel_idx += 1
                img_name = img.get("filename") or f"image_{media_counter}.png"
                zf.writestr(f"ppt/media/{img_name}", img["data"])
                slide_rels.append(
                    f'<Relationship Id="{img_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{img_name}"/>'
                )
                shapes_xml.append(
                    f'<p:pic><p:nvPicPr><p:cNvPr id="{shape_id}" name="{escape(img_name)}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
                    f'<p:blipFill><a:blip r:embed="{img_rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                    f'<p:spPr/></p:pic>'
                )
                shape_id += 1

            show_attr = ' show="0"' if sp.get("hidden") else ""
            slide_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<p:sld{show_attr} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                f'<p:grpSpPr/>{"".join(shapes_xml)}</p:spTree></p:cSld></p:sld>'
            )
            zf.writestr(slide_part, slide_xml.encode("utf-8"))
            if pos_idx not in drop_rels_set:
                zf.writestr(
                    f"ppt/slides/_rels/slide{xml_num}.xml.rels",
                    (
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        + "".join(slide_rels)
                        + "</Relationships>"
                    ).encode("utf-8"),
                )

        zf.writestr("[Content_Types].xml", ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + "".join(ct_entries) + "</Types>").encode("utf-8"))
        zf.writestr("_rels/.rels", ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>').encode("utf-8"))
        zf.writestr(
            "ppt/presentation.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster1"/></p:sldMasterIdLst>'
                f'<p:sldIdLst>{"".join(sld_id_list)}</p:sldIdLst>'
                '<p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>'
            ).encode("utf-8"),
        )
        zf.writestr(
            "ppt/_rels/presentation.xml.rels",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + "".join(pres_rels)
                + "</Relationships>"
            ).encode("utf-8"),
        )
        zf.writestr(
            "ppt/slideMasters/slideMaster1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'.encode("utf-8"),
        )
        zf.writestr(
            "ppt/slideMasters/_rels/slideMaster1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>'.encode("utf-8"),
        )
        zf.writestr(
            "ppt/slideLayouts/slideLayout1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>'.encode("utf-8"),
        )
        zf.writestr(
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>'.encode("utf-8"),
        )
        zf.writestr(
            "ppt/theme/theme1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>'.encode("utf-8"),
        )
    return buf.getvalue()


def make_pdf_with_embedded(page_texts: list[str], attachments: list[tuple[str, bytes]]) -> bytes:
    """构造标准可打开的 PDF，含正文页流与 /EmbeddedFiles 嵌入附件。"""
    objs: list[bytes] = []

    def add_obj(body: bytes) -> int:
        objs.append(body)
        return len(objs)

    # 1: Catalog, 2: Pages, 3: Font
    add_obj(b"")  # placeholder 1
    add_obj(b"")  # placeholder 2
    font_id = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")

    page_ids: list[int] = []
    for txt in page_texts:
        safe = txt.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        stream = zlib.compress(f"BT /F1 12 Tf 72 720 Td ({safe}) Tj ET".encode("latin-1", "replace"))
        cid = add_obj(f"<< /Length {len(stream)} /Filter /FlateDecode >>\nstream\n".encode("ascii") + stream + b"\nendstream")
        pid = add_obj(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 {font_id} 0 R >> >> /Contents {cid} 0 R >>".encode("ascii"))
        page_ids.append(pid)

    ef_pairs: list[str] = []
    for fname, fdata in attachments:
        comp = zlib.compress(fdata)
        ef_id = add_obj(f"<< /Type /EmbeddedFile /Length {len(comp)} /Filter /FlateDecode >>\nstream\n".encode("ascii") + comp + b"\nendstream")
        fn_hex = fname.encode("utf-16-be").hex().upper()
        ascii_fname = "".join(ch if 32 <= ord(ch) < 127 and ch not in "()\\" else "_" for ch in fname)
        fs_id = add_obj(f"<< /Type /Filespec /F ({ascii_fname}) /UF <FEFF{fn_hex}> /EF << /F {ef_id} 0 R >> >>".encode("ascii"))
        ef_pairs.append(f"<{fn_hex}> {fs_id} 0 R")

    names_id = add_obj(f"<< /EmbeddedFiles << /Names [ {' '.join(ef_pairs)} ] >> >>".encode("ascii")) if ef_pairs else None
    kids = " ".join(f"{pid} 0 R" for pid in page_ids)
    objs[1] = f"<< /Type /Pages /Kids [ {kids} ] /Count {len(page_ids)} >>".encode("ascii")
    names_ref = f" /Names {names_id} 0 R" if names_id else ""
    objs[0] = f"<< /Type /Catalog /Pages 2 0 R{names_ref} >>".encode("ascii")

    out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for i, body in enumerate(objs, 1):
        offsets.append(len(out))
        out.extend(f"{i} 0 obj\n".encode("ascii"))
        out.extend(body)
        out.extend(b"\nendobj\n")
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode("ascii"))
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii"))
    return bytes(out)


def make_eml_bytes(
    *,
    sender: str,
    to: str,
    subject: str,
    date_header: str,
    plain_body: str,
    html_body: str = "",
    attachments: list[tuple[str, bytes, str, str]] | None = None,
) -> bytes:
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = to
    msg["Subject"] = subject
    msg["Date"] = date_header
    msg.set_content(plain_body)
    if html_body:
        msg.add_alternative(html_body, subtype="html")
    for fname, data, mt, st in attachments or []:
        msg.add_attachment(data, maintype=mt, subtype=st, filename=fname)
    return msg.as_bytes()


def make_zip_bytes(entries: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for k, v in entries.items():
            zf.writestr(k, v)
    return buf.getvalue()
