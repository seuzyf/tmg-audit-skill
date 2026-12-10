# -*- coding: utf-8 -*-
"""纯 Python OOXML (PPTX / XLSX / DOCX) 精准解析器，修复页码错配、合并表头、公式空行与图标混杂问题。"""
from __future__ import annotations

import io
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import Any

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
}


def _resolve_target(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, target)).lstrip("/")


def _rels_path_for(part_path: str) -> str:
    d = posixpath.dirname(part_path)
    b = posixpath.basename(part_path)
    return f"{d}/_rels/{b}.rels" if d else f"_rels/{b}.rels"


def _parse_rels(zf: zipfile.ZipFile, part_path: str) -> tuple[dict[str, dict[str, str]], bool]:
    rpath = _rels_path_for(part_path)
    if rpath not in zf.namelist():
        return {}, False
    try:
        root = ET.fromstring(zf.read(rpath))
    except ET.ParseError:
        return {}, False
    rels: dict[str, dict[str, str]] = {}
    for elem in root:
        if elem.tag.endswith("Relationship"):
            rid = elem.get("Id", "")
            if rid:
                rels[rid] = {
                    "type": elem.get("Type", ""),
                    "target": elem.get("Target", ""),
                    "target_mode": elem.get("TargetMode", ""),
                    "resolved": (
                        elem.get("Target", "")
                        if elem.get("TargetMode") == "External"
                        else _resolve_target(part_path, elem.get("Target", ""))
                    ),
                }
    return rels, True


def _extract_tx_body(elem: ET.Element) -> list[str]:
    lines: list[str] = []
    for p in elem.findall(".//a:p", NS):
        runs = [t.text or "" for t in p.findall(".//a:t", NS)]
        txt = "".join(runs).strip()
        if txt:
            lines.append(txt)
    return lines


def _extract_slide_shapes(slide_root: ET.Element, slide_rels: dict[str, dict[str, str]]) -> dict[str, Any]:
    """解析单页幻灯片的标题、正文、表格、页脚页码、嵌入对象及图标/内容图片区分。"""
    sp_tree = slide_root.find(".//p:cSld/p:spTree", NS)
    texts: list[str] = []
    title_text = ""
    footer_num = ""
    tables: list[list[list[str]]] = []
    embedded_refs: list[dict[str, Any]] = []
    icon_rids: set[str] = set()
    all_image_rids: list[str] = []

    if sp_tree is None:
        return {
            "title": "",
            "footer_number": "",
            "texts": [],
            "tables": [],
            "embedded_refs": [],
            "icon_rids": set(),
            "content_image_rids": [],
        }

    # 先搜集所有 oleObj 及其伴生图标 blip rId（含 AlternateContent / Choice / Fallback）
    seen_ole_rids: set[str] = set()
    for ole in slide_root.iter(f"{{{NS['p']}}}oleObj"):
        rid = ole.get(f"{{{NS['r']}}}id") or ""
        if rid in seen_ole_rids:
            continue
        if rid:
            seen_ole_rids.add(rid)
        prog_id = ole.get("progId", "")
        label = ole.get("name", "")
        rel_info = slide_rels.get(rid, {})
        # 收集 oleObj 内部或紧邻 <p:pic> 图标
        for blip in ole.iter(f"{{{NS['a']}}}blip"):
            b_rid = blip.get(f"{{{NS['r']}}}embed")
            if b_rid:
                icon_rids.add(b_rid)
        embedded_refs.append(
            {
                "r_id": rid,
                "prog_id": prog_id,
                "name": label,
                "rel_type": rel_info.get("type", ""),
                "target_mode": rel_info.get("target_mode", ""),
                "resolved_part": rel_info.get("resolved", ""),
                "raw_target": rel_info.get("target", ""),
            }
        )

    # 在包含 oleObj 的 graphicFrame 或 AlternateContent 中，关联的 <p:pic> 往往也是附件图标
    def _walk_tree(container: ET.Element) -> None:
        nonlocal title_text, footer_num
        for child in list(container):
            tag = child.tag
            if tag == f"{{{NS['p']}}}sp":
                ph = child.find(".//p:nvSpPr/p:nvPr/p:ph", NS)
                ph_type = ph.get("type", "") if ph is not None else ""
                lines = _extract_tx_body(child)
                joined = "\n".join(lines)
                if ph_type in ("title", "ctrTitle") and joined and not title_text:
                    title_text = joined
                elif ph_type == "sldNum" and joined and not footer_num:
                    footer_num = joined
                if joined and ph_type != "sldNum":
                    texts.append(joined)
            elif tag == f"{{{NS['p']}}}grpSp":
                _walk_tree(child)
            elif tag == f"{{{NS['p']}}}graphicFrame":
                # 表格
                for tbl in child.findall(".//a:tbl", NS):
                    rows_data: list[list[str]] = []
                    for tr in tbl.findall("./a:tr", NS):
                        row_cells: list[str] = []
                        for tc in tr.findall("./a:tc", NS):
                            cell_lines = _extract_tx_body(tc)
                            row_cells.append(" / ".join(cell_lines))
                        if any(c.strip() for c in row_cells):
                            rows_data.append(row_cells)
                    if rows_data:
                        tables.append(rows_data)
                # 某些 graphicFrame 里嵌入了 oleObj 的替代 pic
                if child.find(f".//{{{NS['p']}}}oleObj") is not None:
                    for blip in child.iter(f"{{{NS['a']}}}blip"):
                        b_rid = blip.get(f"{{{NS['r']}}}embed")
                        if b_rid:
                            icon_rids.add(b_rid)
            elif tag == f"{{{NS['p']}}}pic":
                nv_pic = child.find("./p:nvPicPr/p:cNvPr", NS)
                pic_name = (nv_pic.get("name", "") if nv_pic is not None else "").lower()
                pic_descr = (nv_pic.get("descr", "") if nv_pic is not None else "").lower()
                has_ole_child = child.find(f".//{{{NS['p']}}}oleObj") is not None
                for blip in child.findall(".//a:blip", NS):
                    b_rid = blip.get(f"{{{NS['r']}}}embed")
                    if b_rid:
                        if has_ole_child or "ole" in pic_name or "icon" in pic_name or "图标" in pic_descr:
                            icon_rids.add(b_rid)
                        if b_rid not in all_image_rids:
                            all_image_rids.append(b_rid)
            elif tag == f"{{{NS['mc']}}}AlternateContent":
                has_ole = child.find(f".//{{{NS['p']}}}oleObj") is not None
                for sub in child:
                    if has_ole:
                        for blip in sub.iter(f"{{{NS['a']}}}blip"):
                            b_rid = blip.get(f"{{{NS['r']}}}embed")
                            if b_rid:
                                icon_rids.add(b_rid)
                    _walk_tree(sub)

    _walk_tree(sp_tree)

    # 也检查 slide_rels 中未被 <p:oleObj> 捕获但类型为 oleObject/package 的关系
    known_ole_parts = {e["resolved_part"] for e in embedded_refs if e["resolved_part"]}
    for rid, info in slide_rels.items():
        rtype = info["type"].lower()
        if ("oleobject" in rtype or "package" in rtype) and rid not in seen_ole_rids:
            if info["resolved"] not in known_ole_parts:
                embedded_refs.append(
                    {
                        "r_id": rid,
                        "prog_id": "",
                        "name": posixpath.basename(info["resolved"]) or f"ole_{rid}",
                        "rel_type": info["type"],
                        "target_mode": info["target_mode"],
                        "resolved_part": info["resolved"],
                        "raw_target": info["target"],
                    }
                )

    content_image_rids = [rid for rid in all_image_rids if rid not in icon_rids]
    return {
        "title": title_text,
        "footer_number": footer_num,
        "texts": texts,
        "tables": tables,
        "embedded_refs": embedded_refs,
        "icon_rids": icon_rids,
        "content_image_rids": content_image_rids,
    }


def _progid_guess_ext(prog_id: str) -> str:
    pid = (prog_id or "").lower()
    for key, ext in (
        ("word.document", ".docx"),
        ("word.macroenabled", ".docm"),
        ("excel.sheet", ".xlsx"),
        ("excel.macroenabled", ".xlsm"),
        ("powerpoint.show", ".pptx"),
        ("powerpoint.slide", ".pptx"),
        ("acrord", ".pdf"),
        ("pdf", ".pdf"),
        ("outlook.msgattach", ".msg"),
        ("msgfile", ".msg"),
        ("message", ".msg"),
    ):
        if key in pid:
            return ext
    return ""


def parse_pptx(data: bytes) -> dict[str, Any]:
    """按 ppt/presentation.xml 的 p:sldIdLst 真实逻辑页序解析 PPTX，不按部件名数字猜页码。"""
    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        names = set(zf.namelist())
        if "ppt/presentation.xml" not in names:
            return {
                "mapping_degraded": True,
                "degraded_reason": "缺少 ppt/presentation.xml，无法确立编辑视图逻辑页序，仅列出容器内部件",
                "slides": [],
                "unmapped_parts": sorted(n for n in names if n.startswith("ppt/embeddings/") or n.startswith("ppt/media/")),
            }

        pres_rels, pres_rels_ok = _parse_rels(zf, "ppt/presentation.xml")
        if not pres_rels_ok:
            return {
                "mapping_degraded": True,
                "degraded_reason": "缺少或损坏 ppt/_rels/presentation.xml.rels，无法从 p:sldIdLst 解析真实幻灯片页码",
                "slides": [],
                "unmapped_parts": sorted(n for n in names if n.startswith("ppt/embeddings/") or n.startswith("ppt/media/")),
            }

        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        sld_id_lst = pres_root.find(".//p:sldIdLst", NS)
        if sld_id_lst is None:
            return {
                "mapping_degraded": True,
                "degraded_reason": "ppt/presentation.xml 中缺少 p:sldIdLst 节点，无法确立幻灯片顺序",
                "slides": [],
                "unmapped_parts": [],
            }

        slides: list[dict[str, Any]] = []
        show_counter = 0
        mapped_embeddings: set[str] = set()

        for logical_page, sld_id in enumerate(sld_id_lst.findall("./p:sldId", NS), 1):
            rid = sld_id.get(f"{{{NS['r']}}}id") or ""
            rel_info = pres_rels.get(rid)
            if not rel_info:
                slides.append(
                    {
                        "logical_page": logical_page,
                        "show_order": None,
                        "is_hidden": False,
                        "slide_part": None,
                        "rels_missing": True,
                        "error": f"presentation.xml.rels 中缺少 rId={rid}，无法定位第 {logical_page} 页部件",
                        "title": "",
                        "footer_number": "",
                        "texts": [],
                        "tables": [],
                        "notes": [],
                        "attachments": [],
                        "images": [],
                        "icons": [],
                    }
                )
                continue

            slide_part = rel_info["resolved"]
            if slide_part not in names:
                slides.append(
                    {
                        "logical_page": logical_page,
                        "show_order": None,
                        "is_hidden": False,
                        "slide_part": slide_part,
                        "rels_missing": True,
                        "error": f"缺少幻灯片部件 {slide_part}",
                        "title": "",
                        "footer_number": "",
                        "texts": [],
                        "tables": [],
                        "notes": [],
                        "attachments": [],
                        "images": [],
                        "icons": [],
                    }
                )
                continue

            slide_root = ET.fromstring(zf.read(slide_part))
            is_hidden = slide_root.get("show") == "0"
            if not is_hidden:
                show_counter += 1
                show_order = show_counter
            else:
                show_order = None

            slide_rels, slide_rels_ok = _parse_rels(zf, slide_part)
            extracted = _extract_slide_shapes(slide_root, slide_rels)

            # 备注页
            notes_lines: list[str] = []
            for rinfo in slide_rels.values():
                if "notesslide" in rinfo["type"].lower() and rinfo["resolved"] in names:
                    try:
                        nroot = ET.fromstring(zf.read(rinfo["resolved"]))
                        for sp in nroot.findall(".//p:sp", NS):
                            ph = sp.find(".//p:nvSpPr/p:nvPr/p:ph", NS)
                            if ph is not None and ph.get("type") == "sldNum":
                                continue
                            notes_lines.extend(_extract_tx_body(sp))
                    except ET.ParseError:
                        pass

            attachments: list[dict[str, Any]] = []
            for eref in extracted["embedded_refs"]:
                target_part = eref["resolved_part"]
                if eref["target_mode"] == "External":
                    attachments.append(
                        {
                            "name": eref["name"] or posixpath.basename(eref["raw_target"]) or "external_link",
                            "kind": "external_link",
                            "target": eref["raw_target"],
                            "source_part": slide_part,
                            "r_id": eref["r_id"],
                        }
                    )
                    continue
                if not target_part or target_part not in names:
                    attachments.append(
                        {
                            "name": eref["name"] or target_part or "missing_embedded",
                            "kind": "missing_part",
                            "source_part": slide_part,
                            "target_part": target_part,
                            "r_id": eref["r_id"],
                        }
                    )
                    continue
                mapped_embeddings.add(target_part)
                raw_bytes = zf.read(target_part)
                disp_name = eref["name"] or posixpath.basename(target_part)
                ext_guess = _progid_guess_ext(eref["prog_id"])
                if ext_guess and "." not in disp_name:
                    disp_name += ext_guess
                attachments.append(
                    {
                        "name": disp_name,
                        "kind": "bytes",
                        "data": raw_bytes,
                        "source_part": slide_part,
                        "target_part": target_part,
                        "prog_id": eref["prog_id"],
                        "r_id": eref["r_id"],
                    }
                )

            images: list[dict[str, Any]] = []
            icons: list[dict[str, Any]] = []
            for rid in extracted["icon_rids"]:
                info = slide_rels.get(rid)
                if info and info["resolved"] in names:
                    icons.append(
                        {
                            "name": posixpath.basename(info["resolved"]),
                            "target_part": info["resolved"],
                            "source_part": slide_part,
                            "data": zf.read(info["resolved"]),
                            "r_id": rid,
                        }
                    )
            for rid in extracted["content_image_rids"]:
                info = slide_rels.get(rid)
                if info and info["resolved"] in names:
                    images.append(
                        {
                            "name": posixpath.basename(info["resolved"]),
                            "target_part": info["resolved"],
                            "source_part": slide_part,
                            "data": zf.read(info["resolved"]),
                            "r_id": rid,
                        }
                    )

            slides.append(
                {
                    "logical_page": logical_page,
                    "show_order": show_order,
                    "is_hidden": is_hidden,
                    "slide_part": slide_part,
                    "rels_missing": not slide_rels_ok,
                    "error": None if slide_rels_ok else f"缺少或损坏关系文件 {_rels_path_for(slide_part)}，无法解析该页嵌入对象关系",
                    "title": extracted["title"],
                    "footer_number": extracted["footer_number"],
                    "texts": extracted["texts"],
                    "tables": extracted["tables"],
                    "notes": notes_lines,
                    "attachments": attachments,
                    "images": images,
                    "icons": icons,
                }
            )

        # 未被任何页 .rels 引用的孤立嵌入部件（不猜测其页码，单列为未映射部件）
        unmapped = sorted(
            n for n in names if n.startswith("ppt/embeddings/") and n not in mapped_embeddings
        )
        return {
            "mapping_degraded": any(s.get("rels_missing") for s in slides),
            "degraded_reason": (
                "部分幻灯片缺少或损坏 .rels 文件，未对缺失页的嵌入对象猜页码"
                if any(s.get("rels_missing") for s in slides)
                else ""
            ),
            "slides": slides,
            "unmapped_parts": unmapped,
        }


def _col_to_idx(ref: str) -> int:
    letters = "".join(ch for ch in ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _parse_cell_ref(ref: str) -> tuple[int, int]:
    m = re.fullmatch(r"([A-Za-z]+)(\d+)", ref.strip())
    if not m:
        return 0, 0
    return int(m.group(2)), _col_to_idx(m.group(1))


def _parse_merge_ref(ref: str) -> tuple[int, int, int, int]:
    a, b = ref.split(":", 1)
    r1, c1 = _parse_cell_ref(a)
    r2, c2 = _parse_cell_ref(b)
    return r1, c1, r2, c2


def parse_xlsx(data: bytes) -> dict[str, Any]:
    """解析 XLSX（支持合并表头展开、保留空白答复格、公式与缓存值、过滤样式空行）。"""
    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        names = set(zf.namelist())
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall("./x:si", NS):
                txt = "".join(t.text or "" for t in si.iter(f"{{{NS['x']}}}t"))
                shared_strings.append(txt)

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        wb_rels, _ = _parse_rels(zf, "xl/workbook.xml")
        sheets_out: list[dict[str, Any]] = []

        for sheet_el in wb_root.findall(".//x:sheets/x:sheet", NS):
            sname = sheet_el.get("name", "Sheet")
            rid = sheet_el.get(f"{{{NS['r']}}}id") or ""
            rel = wb_rels.get(rid, {})
            spart = rel.get("resolved", "")
            if not spart or spart not in names:
                continue
            sroot = ET.fromstring(zf.read(spart))
            merges = [
                _parse_merge_ref(mc.get("ref", ""))
                for mc in sroot.findall(".//x:mergeCells/x:mergeCell", NS)
                if ":" in mc.get("ref", "")
            ]

            grid: dict[tuple[int, int], dict[str, Any]] = {}
            max_row = 0
            max_col = 0
            for row_el in sroot.findall(".//x:sheetData/x:row", NS):
                r_idx_default = int(row_el.get("r", "0") or 0)
                for c_el in row_el.findall("./x:c", NS):
                    ref = c_el.get("r", "")
                    r_idx, c_idx = _parse_cell_ref(ref)
                    if not r_idx:
                        r_idx = r_idx_default
                    ctype = c_el.get("t", "")
                    f_el = c_el.find("./x:f", NS)
                    v_el = c_el.find("./x:v", NS)
                    is_el = c_el.find("./x:is", NS)
                    formula = f_el.text.strip() if f_el is not None and f_el.text else None

                    val_str = ""
                    if ctype == "s" and v_el is not None and v_el.text is not None:
                        idx = int(v_el.text)
                        val_str = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                    elif ctype == "inlineStr" and is_el is not None:
                        val_str = "".join(t.text or "" for t in is_el.iter(f"{{{NS['x']}}}t"))
                    elif ctype == "b" and v_el is not None:
                        val_str = "TRUE" if v_el.text == "1" else "FALSE"
                    elif v_el is not None and v_el.text is not None:
                        val_str = v_el.text

                    uncalc = bool(formula and (v_el is None or v_el.text is None or v_el.text == ""))
                    display = f"[未计算公式: ={formula}]" if uncalc else val_str
                    # 仅保留真正有内容或有公式的单元格，过滤纯样式空白格
                    if display != "" or formula is not None:
                        grid[(r_idx, c_idx)] = {
                            "display": display,
                            "cached_value": val_str if not uncalc else None,
                            "formula": formula,
                            "uncalculated_formula": uncalc,
                            "is_blank": False,
                        }
                        max_row = max(max_row, r_idx)
                        max_col = max(max_col, c_idx)

            if max_row == 0 or max_col == 0:
                sheets_out.append({"name": sname, "headers": [], "rows": [], "header_rows": 0})
                continue

            # 判定表头行数（首行若参与多行合并，或横向合并列正下方存在子表头行，扩展覆盖到表头区域）
            header_end = 1
            for r1, c1, r2, c2 in merges:
                if r1 <= 2 and r2 <= 3 and r2 > r1:
                    header_end = max(header_end, r2)
                if r1 == 1 and c2 > c1 and max_row >= 2:
                    # 检查第 2 行对应合并列是否包含子表头字段
                    sub_vals = [grid.get((2, cc), {}).get("display", "") for cc in range(c1, min(c2, max_col) + 1)]
                    if any(re.search(r"答复|应答|响应|备注|说明|型号|参数|单位|comment|remark", sv, re.I) for sv in sub_vals):
                        header_end = max(header_end, 2)
            header_end = min(header_end, max_row)

            # 展开合并表头到 header_grid[1..header_end, 1..max_col]
            header_grid: dict[tuple[int, int], str] = {}
            for r in range(1, header_end + 1):
                for c in range(1, max_col + 1):
                    if (r, c) in grid:
                        header_grid[(r, c)] = grid[(r, c)]["display"].strip()
            for r1, c1, r2, c2 in merges:
                if r1 <= header_end:
                    top_val = header_grid.get((r1, c1), "")
                    if top_val:
                        for rr in range(r1, min(r2, header_end) + 1):
                            for cc in range(c1, min(c2, max_col) + 1):
                                header_grid.setdefault((rr, cc), top_val)

            headers: list[str] = []
            for c in range(1, max_col + 1):
                parts: list[str] = []
                for r in range(1, header_end + 1):
                    v = header_grid.get((r, c), "").strip()
                    if v and (not parts or parts[-1] != v):
                        parts.append(v)
                headers.append(" / ".join(parts) if parts else f"列{c}")

            # 识别“答复/应答/回复/备注”列索引；对于数据区的跨行合并，仅对非答复/非备注的结构归属列向下继承
            reply_like_cols = {
                c
                for c, h in enumerate(headers, 1)
                if re.search(r"答复|应答|回复|响应|备注|说明|comment|remark|compliance", h, re.I)
            }
            data_grid = dict(grid)
            for r1, c1, r2, c2 in merges:
                if r1 > header_end and c1 == c2 and c1 not in reply_like_cols:
                    top_cell = grid.get((r1, c1))
                    if top_cell:
                        for rr in range(r1 + 1, min(r2, max_row) + 1):
                            data_grid.setdefault((rr, c1), dict(top_cell))

            rows_out: list[dict[str, Any]] = []
            for r in range(header_end + 1, max_row + 1):
                row_cells: list[dict[str, Any]] = []
                non_empty = False
                for c in range(1, max_col + 1):
                    cell = data_grid.get((r, c))
                    if cell is not None and (cell["display"] != "" or cell["formula"] is not None):
                        non_empty = True
                        row_cells.append(cell)
                    else:
                        row_cells.append(
                            {
                                "display": "",
                                "cached_value": None,
                                "formula": None,
                                "uncalculated_formula": False,
                                "is_blank": True,
                            }
                        )
                if non_empty:
                    rows_out.append({"excel_row": r, "cells": row_cells})

            sheets_out.append(
                {
                    "name": sname,
                    "header_rows": header_end,
                    "headers": headers,
                    "rows": rows_out,
                }
            )
        return {"sheets": sheets_out}


def parse_docx(data: bytes) -> dict[str, Any]:
    """解析 DOCX（正文段落、表格含合并去重、文本框、页眉页脚与嵌入对象）。"""
    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        names = set(zf.namelist())
        parts_out: list[dict[str, Any]] = []
        xml_parts = [n for n in sorted(names) if re.fullmatch(r"word/(document|header\d+|footer\d+)\.xml", n)]
        for part in xml_parts:
            root = ET.fromstring(zf.read(part))
            body_items: list[dict[str, Any]] = []
            # 记录表格内的段落避免重复输出
            tbl_p_ids = {id(p) for tbl in root.findall(".//w:tbl", NS) for p in tbl.findall(".//w:p", NS)}
            for elem in root.iter():
                if elem.tag == f"{{{NS['w']}}}tr":
                    cells_txt: list[str] = []
                    for tc in elem.findall("./w:tc", NS):
                        # 跳过纵向续合并单元格内容为空的重复占用
                        tc_txt = "".join(t.text or "" for t in tc.findall(".//w:t", NS)).strip()
                        vmerge = tc.find("./w:tcPr/w:vMerge", NS)
                        if vmerge is not None and vmerge.get(f"{{{NS['w']}}}val") is None and not tc_txt:
                            tc_txt = ""
                        cells_txt.append(tc_txt)
                    if any(cells_txt):
                        body_items.append({"kind": "table_row", "cells": cells_txt})
                elif elem.tag == f"{{{NS['w']}}}p" and id(elem) not in tbl_p_ids:
                    txt = "".join(t.text or "" for t in elem.findall(".//w:t", NS)).strip()
                    if txt:
                        body_items.append({"kind": "paragraph", "text": txt})
            if body_items:
                parts_out.append({"part": part, "items": body_items})

        # 提取 word/embeddings 与 word/media（区分图标）
        doc_rels, _ = _parse_rels(zf, "word/document.xml")
        icon_parts: set[str] = set()
        if "word/document.xml" in names:
            droot = ET.fromstring(zf.read("word/document.xml"))
            for ole in droot.iter("{urn:schemas-microsoft-com:office:office}OLEObject"):
                # 紧邻 imagedata 图标
                pass
            for obj_el in droot.iter(f"{{{NS['w']}}}object"):
                for img in obj_el.iter("{urn:schemas-microsoft-com:vml}imagedata"):
                    rid = img.get(f"{{{NS['r']}}}id")
                    if rid and rid in doc_rels:
                        icon_parts.add(doc_rels[rid]["resolved"])

        embeddings: list[dict[str, Any]] = []
        images: list[dict[str, Any]] = []
        icons: list[dict[str, Any]] = []
        for n in sorted(names):
            if n.startswith("word/embeddings/"):
                embeddings.append({"name": posixpath.basename(n), "part": n, "data": zf.read(n)})
            elif n.startswith("word/media/"):
                item = {"name": posixpath.basename(n), "part": n, "data": zf.read(n)}
                if n in icon_parts:
                    icons.append(item)
                else:
                    images.append(item)
        return {"parts": parts_out, "embeddings": embeddings, "images": images, "icons": icons}
