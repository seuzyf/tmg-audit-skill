# -*- coding: utf-8 -*-
"""统一递归文件遍历器：支持多格式联合识别、同容哈希复用、同名隔离、坏包容错与三态附件核对。"""
from __future__ import annotations

import base64
import csv
import gzip
import hashlib
import io
import mimetypes
import os
import re
import shutil
import subprocess
import tarfile
import zipfile
from email import policy
from email.parser import BytesParser
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

from ole_msg import CFB_MAGIC, parse_ole_or_msg
from ooxml_parser import parse_docx, parse_pptx, parse_xlsx
from pdf_parser import parse_pdf

MAX_FILE_BYTES = 128 * 1024 * 1024
MAX_TOTAL_BYTES = 512 * 1024 * 1024
MAX_NODES = 5000
MAX_DEPTH = 24


class _HTMLTextExtractor(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.parts: list[str] = []
        self._skip = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t in ("script", "style"):
            self._skip += 1
        elif t in ("br", "p", "div", "tr", "li", "blockquote", "h1", "h2", "h3", "h4"):
            self.parts.append("\n")

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("script", "style"):
            self._skip = max(0, self._skip - 1)
        elif t in ("p", "div", "tr", "blockquote"):
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        if not self._skip:
            self.parts.append(data)


def html_to_text(raw_html: str) -> str:
    p = _HTMLTextExtractor()
    p.feed(raw_html)
    p.close()
    text = "".join(p.parts)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def decode_text(raw: bytes) -> tuple[str, bool]:
    for enc in ("utf-8-sig", "utf-8", "gb18030", "utf-16", "latin-1"):
        try:
            return raw.decode(enc), False
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace"), True


def _strip_rtf(raw_text: str) -> str:
    try:
        from striprtf.striprtf import rtf_to_text  # type: ignore

        return rtf_to_text(raw_text)
    except ImportError:
        cleaned = re.sub(r"\\'[0-9a-fA-F]{2}", "", raw_text)
        cleaned = re.sub(r"\\[a-zA-Z]+-?\d* ?", " ", cleaned)
        cleaned = cleaned.replace("{", "").replace("}", "")
        return re.sub(r"[ \t]{2,}", " ", cleaned).strip()


def _looks_like_rfc822(data: bytes) -> bool:
    head = data[:4096]
    if b"\x00" in head[:512]:
        return False
    has_from_date = bool(re.search(rb"(?im)^(from|date|subject)\s*:", head))
    has_second = bool(re.search(rb"(?im)^(to|cc|mime-version|content-type|message-id|received)\s*:", head))
    return has_from_date and has_second


def detect_format(data: bytes, filename: str, declared_mime: str = "") -> tuple[str, str]:
    """结合字节魔数、容器结构、MIME 与扩展名识别真实格式，返回 (format_id, mime_type)。"""
    ext = Path(filename).suffix.lower().lstrip(".")
    mime = (declared_mime or "").split(";")[0].strip().lower()

    if data.startswith(b"%PDF-"):
        return "pdf", "application/pdf"
    if data.startswith(CFB_MAGIC):
        try:
            res = parse_ole_or_msg(data)
            if res["container_type"] == "msg":
                return "msg", "application/vnd.ms-outlook"
            if res.get("legacy_office"):
                return res["legacy_office"], f"application/vnd.ms-{res['legacy_office']}"
            return "ole", "application/x-ole-storage"
        except Exception:
            return ("msg" if ext == "msg" else "ole"), "application/x-ole-storage"
    if data.startswith(b"PK\x03\x04") or data.startswith(b"PK\x05\x06"):
        try:
            with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
                names = set(zf.namelist())
                if "ppt/presentation.xml" in names or any(n.startswith("ppt/slides/") for n in names):
                    return "pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation"
                if "xl/workbook.xml" in names or any(n.startswith("xl/worksheets/") for n in names):
                    return "xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                if "word/document.xml" in names:
                    return "docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                return "zip", "application/zip"
        except Exception:
            if ext in {"pptx", "pptm", "xlsx", "xlsm", "docx", "docm", "zip"}:
                return ext, "application/zip"
            return "zip", "application/zip"
    if data.startswith(b"7z\xBC\xAF\x27\x1C"):
        return "7z", "application/x-7z-compressed"
    if data.startswith(b"Rar!\x1A\x07"):
        return "rar", "application/vnd.rar"
    if data.startswith(b"\x1f\x8b"):
        if filename.lower().endswith(".tar.gz") or ext == "tgz":
            return "tgz", "application/gzip"
        return "gz", "application/gzip"
    if len(data) >= 265 and data[257:262] == b"ustar":
        return "tar", "application/x-tar"
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png", "image/png"
    if data.startswith(b"\xFF\xD8\xFF"):
        return "jpg", "image/jpeg"
    if data.startswith(b"GIF87a") or data.startswith(b"GIF89a"):
        return "gif", "image/gif"
    if data.startswith(b"BM"):
        return "bmp", "image/bmp"
    if data.startswith(b"RIFF") and data[8:12] == b"WEBP":
        return "webp", "image/webp"
    if data.startswith(b"{\\rtf"):
        return "rtf", "application/rtf"
    if ext == "eml" or mime == "message/rfc822" or _looks_like_rfc822(data):
        return "eml", "message/rfc822"
    if ext in {"zip", "7z", "rar", "tar", "tgz", "gz", "pptx", "pptm", "xlsx", "xlsm", "docx", "docm", "pdf", "msg", "xls", "doc", "ppt", "csv", "txt", "md", "json", "html", "htm", "xml", "rtf", "png", "jpg", "jpeg", "bmp", "gif", "webp", "emf", "wmf"}:
        guessed_mime = mimetypes.guess_type(filename)[0] or "application/octet-stream"
        norm_ext = {"htm": "html", "jpeg": "jpg", "pptm": "pptx", "xlsm": "xlsx", "docm": "docx"}.get(ext, ext)
        return norm_ext, mime or guessed_mime
    if b"\x00" not in data[:1024]:
        return "txt", "text/plain"
    return "bin", mime or "application/octet-stream"


def _find_7z_cli() -> str | None:
    for cmd in ("7zz", "7z"):
        found = shutil.which(cmd)
        if found:
            return found
    p = Path(r"C:\Program Files\7-Zip\7z.exe")
    return str(p) if p.is_file() else None


class Collector:
    """统一本地递归遍历器。"""

    def __init__(self, run_dir: Path) -> None:
        self.run_dir = run_dir.resolve()
        self.blobs_dir = self.run_dir / "blobs"
        self.blobs_dir.mkdir(parents=True, exist_ok=True)
        self.nodes: list[dict[str, Any]] = []
        self.parsed_cache: dict[str, dict[str, Any]] = {}
        self.total_bytes = 0
        self.issues: list[str] = []

    def _new_node_id(self) -> str:
        return f"F{len(self.nodes) + 1:04d}"

    def _save_blob(self, sha256: str, fmt: str, data: bytes) -> str:
        ext = fmt if re.fullmatch(r"[a-z0-9]{1,8}", fmt) else "bin"
        rel = f"blobs/{sha256[:16]}.{ext}"
        target = self.run_dir / rel
        if not target.exists():
            target.write_bytes(data)
        return rel

    def collect_inputs(self, inputs: list[Path]) -> list[dict[str, Any]]:
        files: list[Path] = []
        for item in inputs:
            resolved = item.resolve()
            if not resolved.exists():
                raise FileNotFoundError(f"输入路径不存在：{item}")
            if resolved.is_dir() and (self.run_dir == resolved or resolved in self.run_dir.parents):
                raise ValueError("运行输出目录必须在输入材料目录之外")
            if resolved.is_dir():
                for p in sorted(resolved.rglob("*")):
                    if p.is_file() and not p.name.startswith(".") and not p.name.startswith("~$"):
                        files.append(p)
            else:
                files.append(resolved)

        for file_path in files:
            self._visit_bytes(
                name=file_path.name,
                read_fn=file_path.read_bytes,
                declared_size=file_path.stat().st_size,
                parent_id=None,
                root_id=None,
                depth=0,
                source_part="root",
                logical_page=None,
                is_hidden_page=False,
                mount_label="根目录输入",
                role_kind="document",
                declared_mime="",
                ancestor_hashes=set(),
                parent_chain=[],
            )
        return self.nodes

    def _add_special_node(
        self,
        *,
        name: str,
        parent_id: str | None,
        root_id: str | None,
        depth: int,
        source_part: str,
        logical_page: int | None,
        is_hidden_page: bool,
        mount_label: str,
        role_kind: str,
        status: str,
        error_reason: str,
        parent_chain: list[str],
        detected_format: str = "unknown",
        sha256: str = "",
        stored_blob: str = "",
    ) -> dict[str, Any]:
        nid = self._new_node_id()
        node = {
            "node_id": nid,
            "parent_id": parent_id,
            "root_id": root_id or nid,
            "depth": depth,
            "original_name": name,
            "detected_format": detected_format,
            "mime_type": "",
            "source_part": source_part,
            "logical_page": logical_page,
            "is_hidden_page": is_hidden_page,
            "mount_label": mount_label,
            "role_kind": role_kind,
            "sha256": sha256,
            "content_reused_from": None,
            "stored_blob": stored_blob,
            "size_bytes": 0,
            "status": status,
            "error_reason": error_reason,
            "source_chain": [*parent_chain, f"{mount_label} -> {name}" if mount_label else name],
            "parsed_ref": sha256 or None,
        }
        self.nodes.append(node)
        return node

    def _visit_bytes(
        self,
        *,
        name: str,
        read_fn: Any,
        declared_size: int | None,
        parent_id: str | None,
        root_id: str | None,
        depth: int,
        source_part: str,
        logical_page: int | None,
        is_hidden_page: bool,
        mount_label: str,
        role_kind: str,
        declared_mime: str,
        ancestor_hashes: set[str],
        parent_chain: list[str],
    ) -> dict[str, Any]:
        if len(self.nodes) >= MAX_NODES:
            node = self._add_special_node(
                name=name,
                parent_id=parent_id,
                root_id=root_id,
                depth=depth,
                source_part=source_part,
                logical_page=logical_page,
                is_hidden_page=is_hidden_page,
                mount_label=mount_label,
                role_kind=role_kind,
                status="limit_exceeded",
                error_reason=f"节点总数达到上限 {MAX_NODES}，剩余分支未展开",
                parent_chain=parent_chain,
            )
            self.issues.append(f"{node['node_id']} {name}: 节点总数达到上限")
            return node

        if depth > MAX_DEPTH or (declared_size is not None and declared_size > MAX_FILE_BYTES):
            node = self._add_special_node(
                name=name,
                parent_id=parent_id,
                root_id=root_id,
                depth=depth,
                source_part=source_part,
                logical_page=logical_page,
                is_hidden_page=is_hidden_page,
                mount_label=mount_label,
                role_kind=role_kind,
                status="limit_exceeded",
                error_reason=f"超出递归深度({MAX_DEPTH})或单文件大小({MAX_FILE_BYTES // (1024*1024)}MB)上限",
                parent_chain=parent_chain,
            )
            self.issues.append(f"{node['node_id']} {name}: {node['error_reason']}")
            return node

        try:
            data = read_fn()
            if data is None:
                data = b""
        except Exception as exc:
            node = self._add_special_node(
                name=name,
                parent_id=parent_id,
                root_id=root_id,
                depth=depth,
                source_part=source_part,
                logical_page=logical_page,
                is_hidden_page=is_hidden_page,
                mount_label=mount_label,
                role_kind=role_kind,
                status="corrupted",
                error_reason=f"读取字节流失败：{exc}",
                parent_chain=parent_chain,
            )
            self.issues.append(f"{node['node_id']} {name}: {node['error_reason']}")
            return node

        if len(data) > MAX_FILE_BYTES or (self.total_bytes + len(data)) > MAX_TOTAL_BYTES:
            node = self._add_special_node(
                name=name,
                parent_id=parent_id,
                root_id=root_id,
                depth=depth,
                source_part=source_part,
                logical_page=logical_page,
                is_hidden_page=is_hidden_page,
                mount_label=mount_label,
                role_kind=role_kind,
                status="limit_exceeded",
                error_reason="超过单文件或总提取体积上限",
                parent_chain=parent_chain,
            )
            self.issues.append(f"{node['node_id']} {name}: {node['error_reason']}")
            return node

        self.total_bytes += len(data)
        sha256 = hashlib.sha256(data).hexdigest()
        if sha256 in ancestor_hashes:
            node = self._add_special_node(
                name=name,
                parent_id=parent_id,
                root_id=root_id,
                depth=depth,
                source_part=source_part,
                logical_page=logical_page,
                is_hidden_page=is_hidden_page,
                mount_label=mount_label,
                role_kind=role_kind,
                status="cycle_detected",
                error_reason="检测到循环引用（与祖先节点内容哈希相同），已安全终止该分支",
                parent_chain=parent_chain,
                sha256=sha256,
            )
            self.issues.append(f"{node['node_id']} {name}: 循环引用")
            return node

        fmt, mime = detect_format(data, name, declared_mime)
        blob_rel = self._save_blob(sha256, fmt, data)
        nid = self._new_node_id()
        effective_root = root_id or nid
        chain_label = f"{mount_label} -> {name}" if (parent_id and mount_label) else name
        chain = [*parent_chain, chain_label]

        reused_from = self.parsed_cache[sha256]["first_node_id"] if sha256 in self.parsed_cache else None
        node = {
            "node_id": nid,
            "parent_id": parent_id,
            "root_id": effective_root,
            "depth": depth,
            "original_name": name,
            "detected_format": fmt,
            "mime_type": mime,
            "source_part": source_part,
            "logical_page": logical_page,
            "is_hidden_page": is_hidden_page,
            "mount_label": mount_label,
            "role_kind": role_kind,
            "sha256": sha256,
            "content_reused_from": reused_from,
            "stored_blob": blob_rel,
            "size_bytes": len(data),
            "status": "reused" if reused_from else "ok",
            "error_reason": None,
            "source_chain": chain,
            "parsed_ref": sha256,
        }
        self.nodes.append(node)

        if role_kind == "attachment_icon":
            node["status"] = "icon_only"
            return node

        # 内容哈希命中缓存：跳过重复解包与解析，同时为当前路径生成子节点的轻量复用引用
        if reused_from is not None:
            cached = self.parsed_cache[sha256]
            if cached.get("status") not in (None, "ok"):
                node["status"] = cached["status"]
                node["error_reason"] = cached.get("error_reason")
            self._clone_reused_children(
                cached_children=cached.get("children_records", []),
                parent_id=nid,
                root_id=effective_root,
                parent_depth=depth,
                parent_chain=chain,
            )
            return node

        # 首次解析此内容哈希
        next_ancestors = ancestor_hashes | {sha256}
        child_specs: list[dict[str, Any]] = []
        parsed_payload: dict[str, Any] = {"format": fmt, "first_node_id": nid, "status": "ok", "error_reason": None, "children_records": []}

        try:
            if fmt == "pptx":
                parsed = parse_pptx(data)
                parsed_payload["pptx"] = parsed
                if parsed.get("mapping_degraded"):
                    parsed_payload["error_reason"] = parsed.get("degraded_reason")
                    self.issues.append(f"{nid} {name}: {parsed.get('degraded_reason')}")
                for slide in parsed.get("slides", []):
                    lp = slide["logical_page"]
                    hidden_tag = "（隐藏）" if slide["is_hidden"] else ""
                    title_part = f"《{slide['title']}》" if slide.get("title") else ""
                    mlabel = f"第 {lp} 页{hidden_tag}{title_part}"
                    if slide.get("rels_missing"):
                        self._add_special_node(
                            name=f"第{lp}页关系缺失",
                            parent_id=nid,
                            root_id=effective_root,
                            depth=depth + 1,
                            source_part=slide.get("slide_part") or f"logical_page:{lp}",
                            logical_page=lp,
                            is_hidden_page=slide["is_hidden"],
                            mount_label=mlabel,
                            role_kind="document",
                            status="corrupted",
                            error_reason=slide.get("error") or "缺少幻灯片关系文件",
                            parent_chain=chain,
                        )
                    for att in slide.get("attachments", []):
                        if att["kind"] == "external_link":
                            self._add_special_node(
                                name=att["name"],
                                parent_id=nid,
                                root_id=effective_root,
                                depth=depth + 1,
                                source_part=att["source_part"],
                                logical_page=lp,
                                is_hidden_page=slide["is_hidden"],
                                mount_label=mlabel,
                                role_kind="external_link",
                                status="external_link",
                                error_reason=f"外部链接未内嵌文件：{att.get('target', '')}",
                                parent_chain=chain,
                            )
                        elif att["kind"] == "missing_part":
                            self._add_special_node(
                                name=att["name"],
                                parent_id=nid,
                                root_id=effective_root,
                                depth=depth + 1,
                                source_part=att["source_part"],
                                logical_page=lp,
                                is_hidden_page=slide["is_hidden"],
                                mount_label=mlabel,
                                role_kind="document",
                                status="corrupted",
                                error_reason=f"幻灯片引用的嵌入部件不存在：{att.get('target_part', '')}",
                                parent_chain=chain,
                            )
                        else:
                            child_specs.append(
                                {
                                    "name": att["name"],
                                    "data": att["data"],
                                    "source_part": att.get("target_part") or att["source_part"],
                                    "logical_page": lp,
                                    "is_hidden_page": slide["is_hidden"],
                                    "mount_label": mlabel,
                                    "role_kind": "document",
                                }
                            )
                    for img in slide.get("images", []):
                        child_specs.append(
                            {
                                "name": img["name"],
                                "data": img["data"],
                                "source_part": img["target_part"],
                                "logical_page": lp,
                                "is_hidden_page": slide["is_hidden"],
                                "mount_label": mlabel,
                                "role_kind": "slide_image",
                            }
                        )
                    for icon in slide.get("icons", []):
                        child_specs.append(
                            {
                                "name": icon["name"],
                                "data": icon["data"],
                                "source_part": icon["target_part"],
                                "logical_page": lp,
                                "is_hidden_page": slide["is_hidden"],
                                "mount_label": mlabel,
                                "role_kind": "attachment_icon",
                            }
                        )
                # 未能关联到任何页面关系的孤立嵌入部件（不猜页码）
                for upart in parsed.get("unmapped_parts", []):
                    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
                        udata = zf.read(upart)
                    child_specs.append(
                        {
                            "name": os.path.basename(upart),
                            "data": udata,
                            "source_part": upart,
                            "logical_page": None,
                            "is_hidden_page": False,
                            "mount_label": f"未映射部件（缺少页关系定位：{upart}）",
                            "role_kind": "document",
                        }
                    )

            elif fmt == "docx":
                parsed = parse_docx(data)
                parsed_payload["docx"] = parsed
                for emb in parsed.get("embeddings", []):
                    child_specs.append(
                        {
                            "name": emb["name"],
                            "data": emb["data"],
                            "source_part": emb["part"],
                            "logical_page": None,
                            "is_hidden_page": False,
                            "mount_label": "Word 嵌入对象",
                            "role_kind": "document",
                        }
                    )
                for img in parsed.get("images", []):
                    child_specs.append(
                        {
                            "name": img["name"],
                            "data": img["data"],
                            "source_part": img["part"],
                            "logical_page": None,
                            "is_hidden_page": False,
                            "mount_label": "Word 正文图片",
                            "role_kind": "slide_image",
                        }
                    )
                for icon in parsed.get("icons", []):
                    child_specs.append(
                        {
                            "name": icon["name"],
                            "data": icon["data"],
                            "source_part": icon["part"],
                            "logical_page": None,
                            "is_hidden_page": False,
                            "mount_label": "Word 附件图标",
                            "role_kind": "attachment_icon",
                        }
                    )

            elif fmt == "xlsx":
                parsed_payload["xlsx"] = parse_xlsx(data)

            elif fmt == "xls":
                try:
                    import xlrd  # type: ignore

                    book = xlrd.open_workbook(file_contents=data, on_demand=True)
                    sheets = []
                    for sh in book.sheets():
                        rows = [[str(v) if v is not None else "" for v in sh.row_values(r)] for r in range(sh.nrows)]
                        headers = rows[0] if rows else []
                        sheets.append({"name": sh.name, "headers": headers, "raw_rows": rows[1:] if len(rows) > 1 else []})
                    book.release_resources()
                    parsed_payload["xls"] = {"sheets": sheets}
                except ImportError:
                    node["status"] = "missing_tool"
                    node["error_reason"] = "缺少 xlrd 库，无法读取旧版 .xls 二进制工作簿"
                    parsed_payload["status"] = "missing_tool"
                    parsed_payload["error_reason"] = node["error_reason"]
                    self.issues.append(f"{nid} {name}: {node['error_reason']}")

            elif fmt in {"doc", "ppt"}:
                # 旧版 Office 二进制文档中如果还含 OLE 内嵌对象，也尝试提取；同时提示需转换以读取主体正文
                try:
                    ole_res = parse_ole_or_msg(data)
                    for ch in ole_res.get("children", []):
                        if ch["kind"] == "bytes":
                            child_specs.append(
                                {
                                    "name": ch["filename"],
                                    "data": ch["data"],
                                    "source_part": ch["stream_path"],
                                    "logical_page": None,
                                    "is_hidden_page": False,
                                    "mount_label": f"旧版 {fmt.upper()} 嵌入流",
                                    "role_kind": "document",
                                }
                            )
                except Exception:
                    pass
                node["status"] = "missing_tool"
                node["error_reason"] = f"旧版 .{fmt} 格式需转换为 .{fmt}x 或安装 LibreOffice 后读取正文"
                parsed_payload["status"] = "missing_tool"
                parsed_payload["error_reason"] = node["error_reason"]
                self.issues.append(f"{nid} {name}: {node['error_reason']}")

            elif fmt == "pdf":
                parsed = parse_pdf(data)
                parsed_payload["pdf"] = parsed
                if parsed.get("encrypted"):
                    node["status"] = "encrypted"
                    node["error_reason"] = "PDF 已加密，无法提取正文与嵌入文件"
                    parsed_payload["status"] = "encrypted"
                    parsed_payload["error_reason"] = node["error_reason"]
                    self.issues.append(f"{nid} {name}: {node['error_reason']}")
                else:
                    for att in parsed.get("attachments", []):
                        child_specs.append(
                            {
                                "name": att["name"],
                                "data": att["data"],
                                "source_part": att["source_location"],
                                "logical_page": None,
                                "is_hidden_page": False,
                                "mount_label": att["source_location"],
                                "role_kind": "document",
                            }
                        )

            elif fmt == "ole":
                ole_res = parse_ole_or_msg(data)
                parsed_payload["ole"] = ole_res
                for ch in ole_res.get("children", []):
                    if ch["kind"] == "external_link":
                        self._add_special_node(
                            name=ch["filename"],
                            parent_id=nid,
                            root_id=effective_root,
                            depth=depth + 1,
                            source_part=ch["stream_path"],
                            logical_page=logical_page,
                            is_hidden_page=is_hidden_page,
                            mount_label="OLE 外部链接",
                            role_kind="external_link",
                            status="external_link",
                            error_reason=f"OLE 对象为外部链接（未包含文件本体）：{ch.get('link_target', '')}",
                            parent_chain=chain,
                        )
                    else:
                        child_specs.append(
                            {
                                "name": ch["filename"],
                                "data": ch["data"],
                                "source_part": ch["stream_path"],
                                "logical_page": logical_page,
                                "is_hidden_page": is_hidden_page,
                                "mount_label": "OLE 内嵌对象",
                                "role_kind": "document",
                            }
                        )

            elif fmt == "msg":
                ole_res = parse_ole_or_msg(data)
                msg_obj = ole_res.get("msg", {}) if ole_res.get("container_type") == "msg" else {}
                parsed_payload["email"] = {
                    "headers": msg_obj.get("headers", {}),
                    "mapi_times": msg_obj.get("mapi_times", {}),
                    "plain_body": msg_obj.get("plain_body", ""),
                    "html_body": html_to_text(msg_obj["html_body"]) if msg_obj.get("html_body") else "",
                    "raw_html": msg_obj.get("html_body", ""),
                }
                for att in msg_obj.get("attachments", []):
                    if att["kind"] == "external_link":
                        self._add_special_node(
                            name=att["filename"],
                            parent_id=nid,
                            root_id=effective_root,
                            depth=depth + 1,
                            source_part="msg_attachment",
                            logical_page=None,
                            is_hidden_page=False,
                            mount_label="MSG 附件（外部链接）",
                            role_kind="external_link",
                            status="external_link",
                            error_reason=f"MSG 附件为外部引用：{att.get('link_target', '')}",
                            parent_chain=chain,
                        )
                    elif att["kind"] == "embedded_msg":
                        # 将嵌套 MSG 构造成标准内存字典或重新序列化供子节点统一处理
                        nested_node = self._collect_embedded_msg_dict(
                            att["filename"],
                            att["parsed_msg"],
                            parent_id=nid,
                            root_id=effective_root,
                            depth=depth + 1,
                            ancestor_hashes=next_ancestors,
                            parent_chain=chain,
                        )
                        _ = nested_node
                    elif att["kind"] == "bytes":
                        child_specs.append(
                            {
                                "name": att["filename"],
                                "data": att["data"],
                                "source_part": "msg_attachment",
                                "logical_page": None,
                                "is_hidden_page": False,
                                "mount_label": "MSG 邮件内联图" if att.get("is_inline_cid") else "MSG 邮件附件",
                                "role_kind": "slide_image" if att.get("is_inline_cid") else "document",
                            }
                        )

            elif fmt == "eml":
                eml_parsed, eml_children = self._parse_eml_bytes(data)
                parsed_payload["email"] = eml_parsed
                child_specs.extend(eml_children)

            elif fmt == "zip":
                with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
                    for member in zf.infolist():
                        if member.is_dir():
                            continue
                        if member.flag_bits & 0x1:
                            self._add_special_node(
                                name=member.filename,
                                parent_id=nid,
                                root_id=effective_root,
                                depth=depth + 1,
                                source_part=member.filename,
                                logical_page=None,
                                is_hidden_page=False,
                                mount_label="ZIP 加密成员",
                                role_kind="document",
                                status="encrypted",
                                error_reason="ZIP 成员已加密，需提供密码或原件",
                                parent_chain=chain,
                            )
                            continue
                        try:
                            mdata = zf.read(member.filename)
                        except RuntimeError as rerr:
                            status_val = "encrypted" if "encrypted" in str(rerr).lower() or "password" in str(rerr).lower() else "corrupted"
                            self._add_special_node(
                                name=member.filename,
                                parent_id=nid,
                                root_id=effective_root,
                                depth=depth + 1,
                                source_part=member.filename,
                                logical_page=None,
                                is_hidden_page=False,
                                mount_label="ZIP 异常成员",
                                role_kind="document",
                                status=status_val,
                                error_reason=str(rerr),
                                parent_chain=chain,
                            )
                            continue
                        child_specs.append(
                            {
                                "name": member.filename,
                                "data": mdata,
                                "source_part": member.filename,
                                "logical_page": None,
                                "is_hidden_page": False,
                                "mount_label": "ZIP 归档成员",
                                "role_kind": "document",
                            }
                        )

            elif fmt in {"tar", "tgz"}:
                with tarfile.open(fileobj=io.BytesIO(data), mode="r:*") as tf:
                    for member in tf:
                        if member.isfile():
                            fobj = tf.extractfile(member)
                            if fobj is not None:
                                child_specs.append(
                                    {
                                        "name": member.name,
                                        "data": fobj.read(),
                                        "source_part": member.name,
                                        "logical_page": None,
                                        "is_hidden_page": False,
                                        "mount_label": "TAR 归档成员",
                                        "role_kind": "document",
                                    }
                                )

            elif fmt == "gz":
                with gzip.GzipFile(fileobj=io.BytesIO(data)) as gz:
                    inner = gz.read(MAX_FILE_BYTES + 1)
                inner_name = Path(name).stem or "decompressed.bin"
                child_specs.append(
                    {
                        "name": inner_name,
                        "data": inner,
                        "source_part": "gzip_stream",
                        "logical_page": None,
                        "is_hidden_page": False,
                        "mount_label": "GZ 解压内容",
                        "role_kind": "document",
                    }
                )

            elif fmt in {"7z", "rar"}:
                self._extract_7z_rar(fmt, Path(self.run_dir / blob_rel), nid, chain, child_specs, node)

            elif fmt == "csv":
                text_val, bad = decode_text(data)
                rows = list(csv.reader(io.StringIO(text_val)))
                parsed_payload["csv"] = {"rows": rows, "lossy_decode": bad}

            elif fmt in {"txt", "md", "json", "html", "xml", "rtf"}:
                raw_txt, bad = decode_text(data)
                if fmt in {"html", "xml"}:
                    txt = html_to_text(raw_txt)
                elif fmt == "rtf":
                    txt = _strip_rtf(raw_txt)
                else:
                    txt = raw_txt
                parsed_payload["text"] = {"text": txt, "lossy_decode": bad}

            elif fmt in {"png", "jpg", "gif", "bmp", "webp"}:
                parsed_payload["image"] = {"size": len(data)}

            elif fmt in {"emf", "wmf"}:
                # 常见 OLE 矢量预览图，当未归到图标时标为矢量预览图
                parsed_payload["image"] = {"size": len(data), "vector_preview": True}

            else:
                parsed_payload["text"] = {"text": f"[二进制对象 {fmt}，大小 {len(data)} 字节]", "binary": True}

        except Exception as exc:
            node["status"] = "corrupted"
            node["error_reason"] = f"容器或文档解析失败：{exc}"
            parsed_payload["status"] = "corrupted"
            parsed_payload["error_reason"] = node["error_reason"]
            self.issues.append(f"{nid} {name}: {node['error_reason']}")

        self.parsed_cache[sha256] = parsed_payload

        for ch in child_specs:
            cnode = self._visit_bytes(
                name=ch["name"],
                read_fn=lambda d=ch["data"]: d,
                declared_size=len(ch["data"]),
                parent_id=nid,
                root_id=effective_root,
                depth=depth + 1,
                source_part=ch["source_part"],
                logical_page=ch["logical_page"],
                is_hidden_page=ch["is_hidden_page"],
                mount_label=ch["mount_label"],
                role_kind=ch["role_kind"],
                declared_mime=ch.get("mime", ""),
                ancestor_hashes=next_ancestors,
                parent_chain=chain,
            )
            parsed_payload["children_records"].append(cnode["node_id"])

        return node

    def _clone_reused_children(
        self,
        *,
        cached_children: list[str],
        parent_id: str,
        root_id: str,
        parent_depth: int,
        parent_chain: list[str],
    ) -> None:
        """为哈希复用的容器在当前挂载路径下生成轻量子节点引用链，不重复解包或解析正文。"""
        by_id = {n["node_id"]: n for n in self.nodes}
        for orig_cid in cached_children:
            orig = by_id.get(orig_cid)
            if not orig:
                continue
            new_nid = self._new_node_id()
            mlabel = orig["mount_label"]
            new_chain = [*parent_chain, f"{mlabel} -> {orig['original_name']}" if mlabel else orig["original_name"]]
            cloned = {
                "node_id": new_nid,
                "parent_id": parent_id,
                "root_id": root_id,
                "depth": parent_depth + 1,
                "original_name": orig["original_name"],
                "detected_format": orig["detected_format"],
                "mime_type": orig["mime_type"],
                "source_part": orig["source_part"],
                "logical_page": orig["logical_page"],
                "is_hidden_page": orig["is_hidden_page"],
                "mount_label": mlabel,
                "role_kind": orig["role_kind"],
                "sha256": orig["sha256"],
                "content_reused_from": orig["content_reused_from"] or orig["node_id"],
                "stored_blob": orig["stored_blob"],
                "size_bytes": orig["size_bytes"],
                "status": orig["status"] if orig["status"] in {"icon_only", "corrupted", "encrypted", "external_link", "missing_tool", "limit_exceeded", "cycle_detected"} else "reused",
                "error_reason": orig["error_reason"],
                "source_chain": new_chain,
                "parsed_ref": orig["parsed_ref"],
            }
            self.nodes.append(cloned)
            # 递归克隆原节点的下一级引用（仅限已在缓存中的节点）
            if orig.get("sha256") and orig["sha256"] in self.parsed_cache:
                sub_ids = self.parsed_cache[orig["sha256"]].get("children_records", [])
                if sub_ids:
                    self._clone_reused_children(
                        cached_children=sub_ids,
                        parent_id=new_nid,
                        root_id=root_id,
                        parent_depth=parent_depth + 1,
                        parent_chain=new_chain,
                    )

    def _collect_embedded_msg_dict(
        self,
        name: str,
        msg_obj: dict[str, Any],
        *,
        parent_id: str,
        root_id: str,
        depth: int,
        ancestor_hashes: set[str],
        parent_chain: list[str],
    ) -> dict[str, Any]:
        """处理 MSG 内嵌的嵌套 MAPI 邮件存储。"""
        import json as _json

        canon = _json.dumps(
            {
                "headers": msg_obj.get("headers", {}),
                "plain": msg_obj.get("plain_body", ""),
                "html": msg_obj.get("html_body", ""),
            },
            ensure_ascii=False,
            sort_keys=True,
        ).encode("utf-8")
        sha256 = hashlib.sha256(canon).hexdigest()
        nid = self._new_node_id()
        chain = [*parent_chain, f"MSG 嵌套邮件 -> {name}"]
        reused_from = self.parsed_cache[sha256]["first_node_id"] if sha256 in self.parsed_cache else None
        node = {
            "node_id": nid,
            "parent_id": parent_id,
            "root_id": root_id,
            "depth": depth,
            "original_name": name,
            "detected_format": "msg",
            "mime_type": "application/vnd.ms-outlook",
            "source_part": "msg_embedded_storage",
            "logical_page": None,
            "is_hidden_page": False,
            "mount_label": "MSG 嵌套邮件",
            "role_kind": "email",
            "sha256": sha256,
            "content_reused_from": reused_from,
            "stored_blob": "",
            "size_bytes": len(canon),
            "status": "reused" if reused_from else "ok",
            "error_reason": None,
            "source_chain": chain,
            "parsed_ref": sha256,
        }
        self.nodes.append(node)
        if reused_from is not None:
            return node
        self.parsed_cache[sha256] = {
            "format": "msg",
            "first_node_id": nid,
            "status": "ok",
            "error_reason": None,
            "email": {
                "headers": msg_obj.get("headers", {}),
                "mapi_times": msg_obj.get("mapi_times", {}),
                "plain_body": msg_obj.get("plain_body", ""),
                "html_body": html_to_text(msg_obj["html_body"]) if msg_obj.get("html_body") else "",
                "raw_html": msg_obj.get("html_body", ""),
            },
        }
        next_anc = ancestor_hashes | {sha256}
        for att in msg_obj.get("attachments", []):
            if att["kind"] == "embedded_msg":
                self._collect_embedded_msg_dict(
                    att["filename"],
                    att["parsed_msg"],
                    parent_id=nid,
                    root_id=root_id,
                    depth=depth + 1,
                    ancestor_hashes=next_anc,
                    parent_chain=chain,
                )
            elif att["kind"] == "bytes":
                self._visit_bytes(
                    name=att["filename"],
                    read_fn=lambda d=att["data"]: d,
                    declared_size=len(att["data"]),
                    parent_id=nid,
                    root_id=root_id,
                    depth=depth + 1,
                    source_part="embedded_msg_attachment",
                    logical_page=None,
                    is_hidden_page=False,
                    mount_label="嵌套邮件附件",
                    role_kind="slide_image" if att.get("is_inline_cid") else "document",
                    declared_mime="",
                    ancestor_hashes=next_anc,
                    parent_chain=chain,
                )
        return node

    def _parse_eml_bytes(self, data: bytes) -> tuple[dict[str, Any], list[dict[str, Any]]]:
        msg = BytesParser(policy=policy.default).parsebytes(data)
        headers: dict[str, str] = {}
        for k in ("From", "To", "Cc", "Subject", "Date", "Message-ID"):
            if msg[k]:
                headers[k] = str(msg[k])
        for rk, rv in msg.raw_items():
            if rk.lower() == "date" and rv:
                headers["Date"] = rv.strip()
                break

        plain_parts: list[str] = []
        html_parts: list[str] = []
        raw_html_parts: list[str] = []
        children: list[dict[str, Any]] = []

        def visit_part(part: Any) -> None:
            ctype = part.get_content_type()
            disp = (part.get_content_disposition() or "").lower()
            fname = part.get_filename()

            if ctype == "message/rfc822":
                payload = part.get_payload()
                cte = str(part.get("Content-Transfer-Encoding", "")).lower()
                if cte == "base64" and isinstance(payload, str):
                    raw_nested = base64.b64decode("".join(payload.split()))
                    children.append(
                        {
                            "name": fname or "attached_message.eml",
                            "data": raw_nested,
                            "source_part": "message/rfc822",
                            "logical_page": None,
                            "is_hidden_page": False,
                            "mount_label": "EML 嵌套附件邮件",
                            "role_kind": "email",
                            "mime": "message/rfc822",
                        }
                    )
                else:
                    sub_msgs = payload if isinstance(payload, list) else [part]
                    for idx, sub in enumerate(sub_msgs, 1):
                        try:
                            raw_nested = sub.as_bytes(policy=policy.SMTPUTF8)
                        except Exception:
                            try:
                                raw_nested = sub.as_bytes()
                            except Exception:
                                raw_nested = str(sub).encode("utf-8", "replace")
                        children.append(
                            {
                                "name": fname or f"attached_message_{idx}.eml",
                                "data": raw_nested,
                                "source_part": "message/rfc822",
                                "logical_page": None,
                                "is_hidden_page": False,
                                "mount_label": "EML 嵌套附件邮件",
                                "role_kind": "email",
                                "mime": "message/rfc822",
                            }
                        )
                return

            if part.is_multipart():
                for sub in part.iter_parts():
                    visit_part(sub)
                return

            if ctype in {"text/plain", "text/html"} and not fname and disp != "attachment":
                raw = part.get_payload(decode=True) or b""
                charset = part.get_content_charset()
                decoded = ""
                if charset:
                    try:
                        decoded = raw.decode(charset)
                    except (LookupError, UnicodeError):
                        decoded, _ = decode_text(raw)
                else:
                    decoded, _ = decode_text(raw)
                if ctype == "text/html":
                    raw_html_parts.append(decoded)
                    html_parts.append(html_to_text(decoded))
                else:
                    plain_parts.append(decoded.strip())
                return

            payload_bytes = part.get_payload(decode=True)
            if payload_bytes is None:
                raw_str = part.get_payload()
                payload_bytes = raw_str.encode("utf-8", "replace") if isinstance(raw_str, str) else b""
            ext = mimetypes.guess_extension(ctype) or ".bin"
            att_name = fname or f"unnamed_part{ext}"
            is_inline_img = disp == "inline" and ctype.startswith("image/")
            children.append(
                {
                    "name": att_name,
                    "data": payload_bytes,
                    "source_part": f"mime:{ctype}",
                    "logical_page": None,
                    "is_hidden_page": False,
                    "mount_label": "EML 内联图片" if is_inline_img else "EML 邮件附件",
                    "role_kind": "slide_image" if is_inline_img else "document",
                    "mime": ctype,
                }
            )

        visit_part(msg)
        return (
            {
                "headers": headers,
                "mapi_times": {},
                "plain_body": "\n\n".join(p for p in plain_parts if p),
                "html_body": "\n\n".join(h for h in html_parts if h),
                "raw_html": "\n\n".join(raw_html_parts),
            },
            children,
        )

    def _extract_7z_rar(
        self,
        fmt: str,
        blob_path: Path,
        parent_id: str,
        chain: list[str],
        child_specs: list[dict[str, Any]],
        node: dict[str, Any],
    ) -> None:
        if fmt == "7z":
            try:
                import py7zr  # type: ignore

                with py7zr.SevenZipFile(blob_path, mode="r") as archive:
                    for mname, bio in archive.readall().items():
                        child_specs.append(
                            {
                                "name": mname,
                                "data": bio.read(),
                                "source_part": mname,
                                "logical_page": None,
                                "is_hidden_page": False,
                                "mount_label": "7z 归档成员",
                                "role_kind": "document",
                            }
                        )
                return
            except ImportError:
                pass
        elif fmt == "rar":
            try:
                import rarfile  # type: ignore

                with rarfile.RarFile(blob_path) as rf:
                    for info in rf.infolist():
                        if not info.is_dir():
                            child_specs.append(
                                {
                                    "name": info.filename,
                                    "data": rf.read(info),
                                    "source_part": info.filename,
                                    "logical_page": None,
                                    "is_hidden_page": False,
                                    "mount_label": "RAR 归档成员",
                                    "role_kind": "document",
                                }
                            )
                return
            except ImportError:
                pass

        exe = _find_7z_cli()
        if not exe:
            node["status"] = "missing_tool"
            node["error_reason"] = f"缺少 {fmt.upper()} 解压能力（可安装 7-Zip 或 {'py7zr' if fmt == '7z' else 'rarfile'}）"
            self.issues.append(f"{node['node_id']} {node['original_name']}: {node['error_reason']}")
            return

        listing = subprocess.run(
            [exe, "l", "-slt", "-ba", "-sccUTF-8", "--", str(blob_path)],
            stdin=subprocess.DEVNULL,
            capture_output=True,
            timeout=60,
        )
        if listing.returncode != 0:
            err = listing.stderr.decode("utf-8", "replace")
            node["status"] = "encrypted" if "password" in err.lower() else "corrupted"
            node["error_reason"] = err.strip() or f"{fmt.upper()} 列表读取失败"
            self.issues.append(f"{node['node_id']} {node['original_name']}: {node['error_reason']}")
            return
        text_out = listing.stdout.decode("utf-8", "replace").replace("\r\n", "\n")
        for block in text_out.strip().split("\n\n"):
            fields = dict(line.split(" = ", 1) for line in block.splitlines() if " = " in line)
            if fields.get("Folder") == "+" or fields.get("Attributes", "").startswith("D"):
                continue
            mpath = fields.get("Path")
            if not mpath:
                continue
            proc = subprocess.run(
                [exe, "x", "-so", "-spd", "--", str(blob_path), mpath],
                stdin=subprocess.DEVNULL,
                capture_output=True,
                timeout=60,
            )
            if proc.returncode != 0:
                err_txt = proc.stderr.decode("utf-8", "replace")
                self._add_special_node(
                    name=mpath,
                    parent_id=parent_id,
                    root_id=node["root_id"],
                    depth=node["depth"] + 1,
                    source_part=mpath,
                    logical_page=None,
                    is_hidden_page=False,
                    mount_label=f"{fmt.upper()} 成员",
                    role_kind="document",
                    status="encrypted" if "password" in err_txt.lower() else "corrupted",
                    error_reason=err_txt.strip() or "解压失败",
                    parent_chain=chain,
                )
            else:
                child_specs.append(
                    {
                        "name": mpath,
                        "data": proc.stdout,
                        "source_part": mpath,
                        "logical_page": None,
                        "is_hidden_page": False,
                        "mount_label": f"{fmt.upper()} 归档成员",
                        "role_kind": "document",
                    }
                )


def _extract_mentions_from_text(text: str) -> list[str]:
    """从邮件或幻灯片正文中识别明确提及的附件文件名（或《材料名》）。"""
    mentions: list[str] = []
    # 明确带扩展名的文件名
    for m in re.finditer(
        r"([A-Za-z0-9_\-\u4e00-\u9fff\.]+?\.(?:xlsx?|docx?|pptx?|pdf|zip|rar|7z|eml|msg|csv|png|jpg|jpeg))",
        text,
        re.I,
    ):
        cand = m.group(1).strip("《》\"'()（）[]【】")
        if cand and cand not in mentions and not re.match(r"^\d+\.\d+$", cand):
            mentions.append(cand)
    return mentions


def build_attachment_audit(nodes: list[dict[str, Any]], parsed_cache: dict[str, dict[str, Any]], text_by_node: dict[str, str]) -> list[dict[str, Any]]:
    """生成可追溯的三态附件核对清单：已读 / 存在但未读 / 仅被提及。"""
    audit: list[dict[str, Any]] = []
    by_parent: dict[str | None, list[dict[str, Any]]] = {}
    for n in nodes:
        by_parent.setdefault(n["parent_id"], []).append(n)

    for n in nodes:
        if n["role_kind"] == "attachment_icon":
            state = "附件图标（非文档本体）"
        elif n["status"] in {"ok", "reused"}:
            state = "已读"
        elif n["status"] in {"corrupted", "encrypted", "external_link", "missing_tool", "limit_exceeded", "cycle_detected"}:
            state = "存在但未读"
        else:
            state = "存在但未读"

        audit.append(
            {
                "node_id": n["node_id"],
                "parent_id": n["parent_id"],
                "name": n["original_name"],
                "format": n["detected_format"],
                "state": state,
                "role_kind": n["role_kind"],
                "logical_page": n["logical_page"],
                "source_part": n["source_part"],
                "sha256": n["sha256"][:16] if n["sha256"] else "",
                "reused_from": n["content_reused_from"],
                "reason": n["error_reason"] or ("内容哈希复用" if n["content_reused_from"] else ""),
                "source_chain": " -> ".join(n["source_chain"]),
            }
        )

        # 检查该节点正文中明确提及的附件文件是否实际出现在其子节点或整棵树中
        body_txt = text_by_node.get(n["node_id"], "")
        if body_txt:
            child_names = {c["original_name"].lower() for c in by_parent.get(n["node_id"], [])}
            all_names = {x["original_name"].lower() for x in nodes}
            for mentioned in _extract_mentions_from_text(body_txt):
                ml = mentioned.lower()
                if ml == n["original_name"].lower():
                    continue
                if ml not in child_names and ml not in all_names:
                    audit.append(
                        {
                            "node_id": f"{n['node_id']}-REF",
                            "parent_id": n["node_id"],
                            "name": mentioned,
                            "format": Path(mentioned).suffix.lstrip(".") or "unknown",
                            "state": "仅被提及",
                            "role_kind": "mentioned_only",
                            "logical_page": None,
                            "source_part": "body_mention",
                            "sha256": "",
                            "reused_from": None,
                            "reason": f"正文中提及附件 [{mentioned}]，但本节点及容器树中未找到该文件实体",
                            "source_chain": " -> ".join(n["source_chain"]) + f" -> [正文提及: {mentioned}]",
                        }
                    )
    return audit
