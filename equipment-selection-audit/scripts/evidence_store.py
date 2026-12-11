# -*- coding: utf-8 -*-
"""本地 SQLite 证据索引库、材料综合识别（防演示 PPT 误判）与多供应商表格核销引擎。"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import sqlite3
from contextlib import closing
from pathlib import Path
from typing import Any

from collector import Collector, build_attachment_audit
from mail_timeline import parse_datetime_flexible, parse_email_segments

# 单位换算至基准单位，支持常见工程参数差额比对
UNIT_FACTORS: dict[str, tuple[str, float]] = {
    "mm": ("m", 0.001),
    "cm": ("m", 0.01),
    "m": ("m", 1.0),
    "w": ("w", 1.0),
    "kw": ("w", 1000.0),
    "mw": ("w", 1_000_000.0),
    "bar": ("pa", 100_000.0),
    "kpa": ("pa", 1000.0),
    "mpa": ("pa", 1_000_000.0),
    "pa": ("pa", 1.0),
    "l/min": ("l/min", 1.0),
    "l/h": ("l/min", 1.0 / 60.0),
    "ml/min": ("l/min", 0.001),
    "hz": ("hz", 1.0),
    "khz": ("hz", 1000.0),
    "mhz": ("hz", 1_000_000.0),
    "ms": ("s", 0.001),
    "s": ("s", 1.0),
    "min": ("s", 60.0),
    "h": ("s", 3600.0),
    "%": ("%", 1.0),
    "v": ("v", 1.0),
    "kv": ("v", 1000.0),
    "a": ("a", 1.0),
    "ma": ("a", 0.001),
    "°c": ("c", 1.0),
    "℃": ("c", 1.0),
    "kg": ("kg", 1.0),
    "g": ("kg", 0.001),
}

TITLE_PATTERNS = [
    ("tmg_review_minutes", re.compile(r"TMG.{0,12}(?:纪要|minutes|评审纪要)", re.I)),
    ("evaluation_sign_log", re.compile(r"(?:评估报告.{0,8})?会签(?:日志|截图|记录)|会签记录截图", re.I)),
    ("exclusive_risk_mail", re.compile(r"独家.{0,16}(?:决策|审批|风险评估)", re.I)),
    ("review_meeting_minutes", re.compile(r"(?:技术标准|标准).{0,10}评审.{0,6}(?:纪要|会议记录)|技术标准评审会", re.I)),
    ("requirement_review", re.compile(r"(?:生产设备)?(?:引入)?需求评审表", re.I)),
    ("supplier_tech_proposal", re.compile(r"(?:供应商|设备)?技术方案", re.I)),
    ("supplier_reply_mail", re.compile(r"供应商.{0,8}(?:技术应答|应答|回复)|技术应答(?:邮件|回复|已反馈|要求|与)|技术应答表|技术响应表", re.I)),
    ("tech_evaluation_report", re.compile(r"(?:生产设备)?技术评估报告", re.I)),
    ("technical_standard", re.compile(r"(?:生产设备|设备)?技术标准", re.I)),
]


def estimate_tokens(text: str) -> int:
    """估算文本 Token 数；若环境有 tiktoken 优先实测。"""
    if not text:
        return 0
    try:
        import tiktoken  # type: ignore

        enc = tiktoken.get_encoding("cl100k_base")
        return len(enc.encode(text))
    except Exception:
        cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
        other = max(0, len(text) - cjk)
        return int(cjk * 1.5 + other / 3.5) + 1


def token_meter_mode() -> str:
    try:
        import tiktoken  # type: ignore  # noqa: F401

        return "measured(tiktoken:cl100k_base)"
    except Exception:
        return "estimated(CJK*1.5 + ASCII/3.5)"


def classify_node(
    node: dict[str, Any],
    parsed_payload: dict[str, Any] | None,
    first_title: str,
    table_headers: list[str],
    full_text_preview: str,
) -> tuple[str | None, str]:
    """综合文件名、真实标题、表头、发件人/主题与正文结构识别 9 类材料，严防演示 PPT 误判。"""
    if node["role_kind"] in {"attachment_icon", "external_link"}:
        return None, ""

    fname = Path(node["original_name"]).stem
    is_email = node["detected_format"] in {"eml", "msg"}
    subject = ""
    if parsed_payload and "email" in parsed_payload:
        subject = parsed_payload["email"].get("headers", {}).get("Subject", "")

    # 检查是否为“含应答邮件的演示/示例 PPT”，不得仅凭 .pptx 扩展名或含“评估”字样归类为正式评估报告
    is_demo_ppt = node["detected_format"] == "pptx" and bool(
        re.search(r"演示|demo|示例|样例|模拟材料", f"{fname} {first_title}", re.I)
    )
    has_formal_eval_structure = bool(
        re.search(r"潜在供应商|长名单|短名单|技术对比分析|决策页|预测采购金额", full_text_preview)
    )

    candidates = [
        ("文件名", fname),
        ("邮件主题", subject),
        ("首页/首段标题", first_title),
    ]
    for source, raw_val in candidates:
        val = re.sub(r"\s+", "", raw_val or "")[:120]
        if not val:
            continue
        if source == "首页/首段标题" and not is_email and re.search(r"(请|附件|缺少|见《|需要提供)", val):
            continue
        for role, pat in TITLE_PATTERNS:
            if not pat.search(val):
                continue
            if role == "tech_evaluation_report":
                if is_demo_ppt and not has_formal_eval_structure:
                    continue
                if is_email:
                    continue
            if is_email and role in {"technical_standard", "requirement_review", "tech_evaluation_report", "supplier_tech_proposal"}:
                continue
            if role == "supplier_reply_mail" and not (
                is_email or re.search(r"应答表|响应表|应答文件|应答", val)
            ):
                continue
            return role, source

    # 根据表头语义识别独立或嵌套的供应商应答表 / 需求评审表 / 技术标准
    hdr_joined = " ".join(table_headers)
    if hdr_joined:
        has_req = bool(re.search(r"条款|技术指标|规格要求|技术要求|标准要求|需求内容", hdr_joined))
        has_rep = bool(re.search(r"答复|应答|响应|厂商回复|Compliance", hdr_joined, re.I))
        if has_req and has_rep:
            return "supplier_reply_mail", "表头语义"
        if re.search(r"是否关键技术要求|关键技术要求", hdr_joined):
            return "technical_standard", "表头语义"
        if re.search(r"需求内容|需求部门|引入需求", hdr_joined):
            return "requirement_review", "表头语义"

    # 若演示 PPT 未匹配正式报告，再看邮件语义等（通常保持未归类，由其内部提取的子邮件归类为 supplier_reply_mail）
    return None, ""


def _extract_doc_time_candidates(node: dict[str, Any], role: str | None, text: str) -> list[dict[str, Any]]:
    """从文档（会签记录/评审纪要/TMG纪要等）提取结构化时间候选。"""
    out: list[dict[str, Any]] = []
    if not text:
        return out
    for line in text.splitlines():
        s = line.strip()
        if not s:
            continue
        kind = None
        if re.search(r"(?:最终|最后)?会签(?:完成|日志|评审)?时间|(?:启动|最早)会签(?:评审)?时间|最早(?:会签|评审)时间|最终评审时间|评审时间|签署时间", s):
            if role == "technical_standard" or "技术标准" in s:
                kind = "tech_standard_sign"
            elif role == "evaluation_sign_log" or "评估报告" in s or "启动会签" in s:
                kind = "eval_report_sign"
        elif re.search(r"(?:最终)?(?:会议|评审)(?:召开)?时间|评审日期|TMG.{0,8}(?:会议|评审)?时间", s, re.I):
            if role == "tmg_review_minutes" or "TMG" in s.upper():
                kind = "tmg_review_meeting"
            elif role == "review_meeting_minutes" or "技术标准" in s:
                kind = "standard_review_meeting"
        if kind:
            dt_info = parse_datetime_flexible(s)
            if dt_info["parsed"]:
                out.append(
                    {
                        "node_id": node["node_id"],
                        "material_role": role,
                        "kind": kind,
                        "raw_text": s,
                        "utc8_time": dt_info["utc8_iso"],
                        "date_only": dt_info["date_only"],
                        "original_tz": dt_info["original_tz"],
                        "tz_assumption": dt_info["tz_assumption"],
                        "source": f"{node['node_id']} ({node['original_name']})",
                        "is_ocr_or_image": node["detected_format"] in {"png", "jpg", "bmp", "gif", "webp"},
                        "is_final": bool(re.search(r"最终|最后", s)),
                        "is_earliest": bool(re.search(r"最早|启动会签", s)),
                    }
                )
    return out


def _render_slide_summary(node_id: str, slide: dict[str, Any], child_nodes: list[dict[str, Any]]) -> str:
    """生成单个 PPT 逻辑页文本（绝不拼接后代全文，只列本页正文+表格+子对象索引）。"""
    lp = slide["logical_page"]
    hidden_tag = "（隐藏页）" if slide["is_hidden"] else ""
    footer = f" | 页脚编号:{slide['footer_number']}" if slide.get("footer_number") else ""
    header = f"[PPT 逻辑第 {lp} 页{hidden_tag}{footer} | 部件:{slide.get('slide_part')}]"
    lines = [header]
    if slide.get("error"):
        lines.append(f"⚠️ 映射缺口：{slide['error']}")
    for t in slide.get("texts", []):
        lines.append(t)
    for ti, tbl in enumerate(slide.get("tables", []), 1):
        lines.append(f"[表格{ti}]")
        for ri, row in enumerate(tbl, 1):
            lines.append(f"  表行{ri}: " + " | ".join(row))
    if slide.get("notes"):
        lines.append("[演讲者备注] " + " ".join(slide["notes"]))
    page_children = [c for c in child_nodes if c.get("logical_page") == lp]
    if page_children:
        lines.append("[本页子对象索引（独立编号，未拼入后代全文）]")
        for c in page_children:
            lines.append(f"  - {c['node_id']} {c['original_name']} ({c['detected_format']}, {c['role_kind']}, 状态:{c['status']})")
    return "\n".join(lines)


def _extract_numeric_unit(text: str) -> tuple[str | None, float | None, str | None, float | None]:
    """提取简单比较符与数值单位，如 '>= 10 L/min' 或 '8 L/min'。"""
    m = re.search(
        r"(>=|<=|>|<|≥|≤|至少|不少于|不超过|不低于|不高于)?\s*(-?\d+(?:\.\d+)?)\s*(L/min|L/h|mL/min|MPa|kPa|Pa|bar|kW|MW|W|mm|cm|m|kHz|MHz|Hz|ms|min|s|h|kV|V|mA|A|°C|℃|kg|g|%)?",
        text or "",
        re.I,
    )
    if not m:
        return None, None, None, None
    op = m.group(1) or ""
    val = float(m.group(2))
    unit_raw = m.group(3) or ""
    unit_key = unit_raw.lower()
    if unit_key in UNIT_FACTORS:
        base_unit, factor = UNIT_FACTORS[unit_key]
        return op, val * factor, base_unit, val
    return op, val, unit_raw.lower(), val


def _detect_vendor_columns(headers: list[str]) -> list[dict[str, Any]]:
    """识别单供应商或多供应商表格列映射（兼容合并表头 '供应商A / 答复' 与单表头）。"""
    req_col = None
    clause_col = None
    remark_cols: list[tuple[int, str]] = []
    reply_cols: list[tuple[int, str]] = []

    for idx, h in enumerate(headers):
        hl = h.strip()
        if clause_col is None and re.search(r"^(?:序号|条款号?|Item)", hl, re.I):
            clause_col = idx
        elif req_col is None and re.search(r"技术指标|规格要求|技术要求|基准参数|招标要求|待应答|需求内容", hl, re.I):
            req_col = idx
        elif re.search(r"答复|应答|响应|厂商回复|Compliance", hl, re.I):
            reply_cols.append((idx, hl))
        elif re.search(r"备注|说明|补充|Comment|Remark", hl, re.I):
            remark_cols.append((idx, hl))

    if req_col is None and len(headers) >= 2:
        req_col = 1 if clause_col == 0 else 0

    vendors: list[dict[str, Any]] = []
    for r_idx, r_header in reply_cols:
        # 从合并表头 "供应商A / 答复" 提取供应商名
        vname = re.split(r"\s*/\s*", r_header)[0] if "/" in r_header else "默认供应商"
        if re.fullmatch(r"答复|供应商答复|厂商回复|响应情况|是否满足|Compliance", vname, re.I):
            vname = "供应商"
        # 查找同供应商对应的备注列
        matched_rem = None
        for c_idx, c_header in remark_cols:
            if "/" in c_header and c_header.split("/")[0].strip() == vname:
                matched_rem = c_idx
                break
        if matched_rem is None and len(reply_cols) == 1 and remark_cols:
            matched_rem = remark_cols[0][0]
        vendors.append({"vendor": vname, "reply_col": r_idx, "remark_col": matched_rem})

    return [{"clause_col": clause_col, "req_col": req_col, "vendors": vendors}]


def analyze_reply_tables(db: sqlite3.Connection, file_ids: list[str] | None = None) -> dict[str, Any]:
    """对结构化表格执行确定性逐格覆盖、空白格(D)、数值差额(C)与备注存疑(B)预核销。"""
    sql = "SELECT node_id, sheet_name, row_no, headers_json, cells_json FROM table_rows"
    args: list[Any] = []
    if file_ids:
        placeholders = ",".join("?" for _ in file_ids)
        sql += f" WHERE node_id IN ({placeholders})"
        args.extend(file_ids)
    sql += " ORDER BY node_id, sheet_name, row_no"

    by_sheet: dict[tuple[str, str], list[tuple[int, list[str], list[dict[str, Any]]]]] = {}
    for nid, sh, rno, hjson, cjson in db.execute(sql, args):
        by_sheet.setdefault((nid, sh), []).append((rno, json.loads(hjson), json.loads(cjson)))

    sheet_reports: list[dict[str, Any]] = []
    total_cells = 0
    total_d = 0
    total_c = 0
    total_b = 0

    for (nid, sh), rows in by_sheet.items():
        if not rows:
            continue
        headers = rows[0][1]
        cfg = _detect_vendor_columns(headers)[0]
        if cfg["req_col"] is None or not cfg["vendors"]:
            continue

        vendor_stats = {
            v["vendor"]: {"total": 0, "rule_d": 0, "rule_c": 0, "rule_b": 0, "rule_a_candidate": 0}
            for v in cfg["vendors"]
        }
        findings: list[dict[str, Any]] = []

        for rno, _, cells in rows:
            clause = cells[cfg["clause_col"]]["display"] if (cfg["clause_col"] is not None and cfg["clause_col"] < len(cells)) else f"行{rno}"
            req_txt = cells[cfg["req_col"]]["display"] if cfg["req_col"] < len(cells) else ""
            if not req_txt.strip():
                continue
            req_op, req_base, req_unit, req_orig = _extract_numeric_unit(req_txt)

            for v in cfg["vendors"]:
                vname = v["vendor"]
                rc = v["reply_col"]
                mc = v["remark_col"]
                rep_cell = cells[rc] if rc < len(cells) else {"display": "", "is_blank": True, "uncalculated_formula": False}
                rem_cell = cells[mc] if (mc is not None and mc < len(cells)) else {"display": ""}
                rep_txt = (rep_cell.get("display") or "").strip()
                rem_txt = (rem_cell.get("display") or "").strip()

                total_cells += 1
                vendor_stats[vname]["total"] += 1

                # 规则 D：空白、未计算公式、占位符、拒答、空话答复
                if (
                    rep_cell.get("is_blank")
                    or rep_cell.get("uncalculated_formula")
                    or rep_txt in {"", "/", "—", "-", "...", "…"}
                    or re.search(r"不满足|无法提供|偏离|不接受|不参与|弃标", rep_txt)
                    or re.fullmatch(r"(?:见附件|以我司为准|N/?A)", rep_txt, re.I)
                ):
                    total_d += 1
                    vendor_stats[vname]["rule_d"] += 1
                    findings.append(
                        {
                            "rule": "D",
                            "level": "🔴 严重偏离",
                            "node_id": nid,
                            "sheet": sh,
                            "row_no": rno,
                            "clause": clause,
                            "vendor": vname,
                            "requirement": req_txt,
                            "reply": rep_txt or "[空白未填]",
                            "remark": rem_txt,
                            "detail": "未填写有效答复、存在未计算公式、空话推诿或明确偏离",
                        }
                    )
                    continue

                # 规则 C：带单位数值比较（如 10 L/min vs 8 L/min）
                _, rep_base, rep_unit, rep_orig = _extract_numeric_unit(rep_txt)
                is_numeric_gap = False
                diff_note = ""
                if req_base is not None and rep_base is not None and req_unit == rep_unit:
                    is_upper = req_op in {"<=", "≤", "<", "不超过", "不高于"}
                    if is_upper and rep_base > req_base:
                        is_numeric_gap = True
                        diff_val = rep_base - req_base
                        diff_note = f"超出上限（要求 {req_txt}，实答 {rep_txt}，超出 {diff_val:g} {req_unit}）"
                    elif (not is_upper) and rep_base < req_base:
                        is_numeric_gap = True
                        diff_val = req_base - rep_base
                        diff_note = f"参数不达标（要求 {req_txt}，实答 {rep_txt}，差额 {diff_val:g} {req_unit}）"

                if is_numeric_gap:
                    total_c += 1
                    vendor_stats[vname]["rule_c"] += 1
                    findings.append(
                        {
                            "rule": "C",
                            "level": "🟠 实质性不足",
                            "node_id": nid,
                            "sheet": sh,
                            "row_no": rno,
                            "clause": clause,
                            "vendor": vname,
                            "requirement": req_txt,
                            "reply": rep_txt,
                            "remark": rem_txt,
                            "detail": diff_note,
                        }
                    )
                    continue

                # 规则 C/B 交叉核查：答复肯定但备注含数值不达标时升级为规则 C，否则再判定规则 B 备注存疑
                if re.search(r"^(?:满足|同意|接受|YES|符合|支持)$", rep_txt, re.I) and rem_txt:
                    if req_base is not None:
                        _, rem_base, rem_unit, _ = _extract_numeric_unit(rem_txt)
                        if rem_base is not None and rem_unit == req_unit:
                            is_upper = req_op in {"<=", "≤", "<", "不超过", "不高于"}
                            if is_upper and rem_base > req_base:
                                total_c += 1
                                vendor_stats[vname]["rule_c"] += 1
                                findings.append(
                                    {
                                        "rule": "C",
                                        "level": "🟠 实质性不足",
                                        "node_id": nid,
                                        "sheet": sh,
                                        "row_no": rno,
                                        "clause": clause,
                                        "vendor": vname,
                                        "requirement": req_txt,
                                        "reply": rep_txt,
                                        "remark": rem_txt,
                                        "detail": f"答复为满足但备注技术指标不达标（要求 {req_txt}，备注 {rem_txt}，超出 {rem_base - req_base:g} {req_unit}）",
                                    }
                                )
                                continue
                            if (not is_upper) and rem_base < req_base:
                                total_c += 1
                                vendor_stats[vname]["rule_c"] += 1
                                findings.append(
                                    {
                                        "rule": "C",
                                        "level": "🟠 实质性不足",
                                        "node_id": nid,
                                        "sheet": sh,
                                        "row_no": rno,
                                        "clause": clause,
                                        "vendor": vname,
                                        "requirement": req_txt,
                                        "reply": rep_txt,
                                        "remark": rem_txt,
                                        "detail": f"答复为满足但备注技术指标不达标（要求 {req_txt}，备注 {rem_txt}，差额 {req_base - rem_base:g} {req_unit}）",
                                    }
                                )
                                continue
                    if not re.fullmatch(r"(?:我司可以满足|确认满足要求|无|—|-)", rem_txt):
                        total_b += 1
                        vendor_stats[vname]["rule_b"] += 1
                        findings.append(
                            {
                                "rule": "B",
                                "level": "🟡 备注存疑",
                                "node_id": nid,
                                "sheet": sh,
                                "row_no": rno,
                                "clause": clause,
                                "vendor": vname,
                                "requirement": req_txt,
                                "reply": rep_txt,
                                "remark": rem_txt,
                                "detail": f"附带备注条件需复核：{rem_txt}",
                            }
                        )
                        continue

                vendor_stats[vname]["rule_a_candidate"] += 1

        clause_cnt = len([r for r in rows if (r[2][cfg["req_col"]]["display"] or "").strip()])
        for vname, vs in vendor_stats.items():
            if vs["rule_d"] > 0:
                vs["risk_level"] = "🔴 高风险"
            elif vs["rule_c"] > 0 or vs["rule_b"] >= 3:
                vs["risk_level"] = "🟠 中风险"
            elif vs["rule_b"] > 0:
                vs["risk_level"] = "🟡 低风险"
            else:
                vs["risk_level"] = "✅ 无风险"

        sheet_reports.append(
            {
                "node_id": nid,
                "sheet": sh,
                "clause_count": clause_cnt,
                "vendor_count": len(vendor_stats),
                "expected_cells": clause_cnt * len(vendor_stats),
                "checked_cells": sum(vs["total"] for vs in vendor_stats.values()),
                "vendors": vendor_stats,
                "findings": findings,
            }
        )

    roles_present = {r[0] for r in db.execute("SELECT role FROM assignments")}
    has_formal_benchmark = bool({"technical_standard", "requirement_review"} & roles_present)
    return {
        "has_formal_benchmark": has_formal_benchmark,
        "benchmark_notice": "" if has_formal_benchmark else "由于缺少比对基准，本次仅对应答文件本身做形式审查",
        "total_cells_checked": total_cells,
        "summary_counts": {"D": total_d, "C": total_c, "B": total_b},
        "sheets": sheet_reports,
    }


def build_evidence_store(
    run_dir: Path,
    inputs: list[Path],
    rules: dict[str, Any],
) -> dict[str, Any]:
    """执行一次本地全量采集并写入 evidence.sqlite 与 inventory.json。"""
    run_dir.mkdir(parents=True, exist_ok=True)
    collector = Collector(run_dir)
    nodes = collector.collect_inputs(inputs)
    cache = collector.parsed_cache

    db_path = run_dir / "evidence.sqlite"
    if db_path.exists():
        db_path.unlink()

    text_by_node: dict[str, str] = {}
    doc_time_candidates: list[dict[str, Any]] = []
    all_mail_segments: list[dict[str, Any]] = []
    children_by_parent: dict[str | None, list[dict[str, Any]]] = {}
    for n in nodes:
        children_by_parent.setdefault(n["parent_id"], []).append(n)

    # 先按每个解析后节点准备证据单元与结构化表行
    with closing(sqlite3.connect(db_path)) as db, db:
        db.executescript(
            """
            CREATE TABLE meta (key TEXT PRIMARY KEY, value TEXT);
            CREATE TABLE nodes (
                node_id TEXT PRIMARY KEY,
                parent_id TEXT,
                root_id TEXT,
                depth INTEGER,
                original_name TEXT,
                detected_format TEXT,
                source_part TEXT,
                logical_page INTEGER,
                is_hidden_page INTEGER,
                mount_label TEXT,
                role_kind TEXT,
                sha256 TEXT,
                content_reused_from TEXT,
                status TEXT,
                error_reason TEXT,
                source_chain_json TEXT
            );
            CREATE TABLE evidence_units (
                unit_id TEXT PRIMARY KEY,
                seq INTEGER,
                node_id TEXT,
                logical_page INTEGER,
                location TEXT,
                body TEXT,
                char_len INTEGER,
                est_tokens INTEGER,
                version_tag TEXT,
                business_key TEXT
            );
            CREATE INDEX idx_units_node ON evidence_units(node_id);
            CREATE TABLE mail_segments (
                seg_id INTEGER PRIMARY KEY AUTOINCREMENT,
                node_id TEXT,
                segment_seq INTEGER,
                quote_depth INTEGER,
                is_quote_only INTEGER,
                line_range TEXT,
                from_addr TEXT,
                to_addr TEXT,
                subject TEXT,
                raw_time TEXT,
                utc8_time TEXT,
                date_only INTEGER,
                original_tz TEXT,
                tz_assumption TEXT,
                sender_domain TEXT,
                action TEXT,
                action_quote TEXT,
                projects_json TEXT,
                versions_json TEXT,
                mentioned_json TEXT,
                body TEXT
            );
            CREATE TABLE table_rows (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                node_id TEXT,
                sheet_name TEXT,
                row_no INTEGER,
                headers_json TEXT,
                cells_json TEXT
            );
            CREATE TABLE assignments (
                node_id TEXT PRIMARY KEY,
                role TEXT,
                basis TEXT,
                is_manual INTEGER
            );
            CREATE TABLE task_queue (
                position INTEGER PRIMARY KEY,
                task_id TEXT UNIQUE,
                partial INTEGER
            );
            CREATE TABLE unit_coverage (
                task_id TEXT,
                unit_id TEXT,
                covered_chars INTEGER DEFAULT 0,
                batch_id INTEGER,
                PRIMARY KEY (task_id, unit_id)
            );
            CREATE TABLE batch_ledger (
                batch_id INTEGER PRIMARY KEY AUTOINCREMENT,
                task_id TEXT,
                budget_tokens INTEGER,
                used_tokens INTEGER,
                peak_cumulative_tokens INTEGER,
                meter_mode TEXT,
                unit_ids_json TEXT,
                unit_spans_json TEXT DEFAULT '[]',
                findings_json TEXT,
                created_at TEXT
            );
            CREATE TABLE task_results (
                task_id TEXT PRIMARY KEY,
                verdict TEXT,
                body TEXT,
                recorded_at TEXT
            );
            """
        )

        # 指纹记录，用于检测材料或规则变动
        input_fp = hashlib.sha256(
            "|".join(f"{n['node_id']}:{n['sha256']}" for n in nodes).encode("utf-8")
        ).hexdigest()
        db.execute("INSERT INTO meta VALUES('rules_sha256', ?)", (rules["rules_sha256"],))
        db.execute("INSERT INTO meta VALUES('inputs_sha256', ?)", (input_fp,))
        db.execute("INSERT INTO meta VALUES('meter_mode', ?)", (token_meter_mode(),))
        db.execute("INSERT INTO meta VALUES('created_at', ?)", (dt.datetime.now(dt.timezone(dt.timedelta(hours=8))).isoformat(timespec="seconds"),))

        unit_counter = 0

        def add_unit(node_id: str, lp: int | None, loc: str, body: str, version_tag: str = "", bkey: str = "") -> None:
            nonlocal unit_counter
            txt = (body or "").strip()
            if not txt:
                return
            for off in range(0, len(txt), 1800):
                unit_counter += 1
                uid = f"E{unit_counter:04d}"
                chunk = txt[off : off + 1800]
                db.execute(
                    "INSERT INTO evidence_units VALUES(?,?,?,?,?,?,?,?,?,?)",
                    (uid, unit_counter, node_id, lp, loc, chunk, len(chunk), estimate_tokens(chunk), version_tag, bkey),
                )

        for n in nodes:
            db.execute(
                "INSERT INTO nodes VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (
                    n["node_id"],
                    n["parent_id"],
                    n["root_id"],
                    n["depth"],
                    n["original_name"],
                    n["detected_format"],
                    n["source_part"],
                    n["logical_page"],
                    1 if n["is_hidden_page"] else 0,
                    n["mount_label"],
                    n["role_kind"],
                    n["sha256"],
                    n["content_reused_from"],
                    n["status"],
                    n["error_reason"],
                    json.dumps(n["source_chain"], ensure_ascii=False),
                ),
            )

            # 若为同内容哈希复用节点，无需重复写入冗余正文单元（其出处链已保留在 nodes 中；但若需要按挂载路径单独检索，也可引用首个节点或按需映射）
            if n["status"] in {"icon_only", "corrupted", "encrypted", "external_link", "missing_tool", "limit_exceeded", "cycle_detected"}:
                continue

            payload = cache.get(n["sha256"], {})
            fmt = n["detected_format"]
            nid = n["node_id"]
            first_title = ""
            table_headers: list[str] = []
            preview_buf: list[str] = []

            if n["content_reused_from"] is None:
                if fmt == "pptx" and "pptx" in payload:
                    pptx_obj = payload["pptx"]
                    ver_m = re.search(r"(V\d+(?:\.\d+)?|最终版)", n["original_name"], re.I)
                    vtag = ver_m.group(1).upper() if ver_m else ""
                    if pptx_obj.get("mapping_degraded"):
                        add_unit(nid, None, "PPTX结构提示", pptx_obj.get("degraded_reason", ""), vtag)
                    for slide in pptx_obj.get("slides", []):
                        if not first_title and slide.get("title"):
                            first_title = slide["title"]
                        if not first_title and slide.get("texts"):
                            first_title = slide["texts"][0].splitlines()[0][:120]
                        rendered = _render_slide_summary(nid, slide, children_by_parent.get(nid, []))
                        preview_buf.append(rendered)
                        add_unit(
                            nid,
                            slide["logical_page"],
                            f"第{slide['logical_page']}页" + ("（隐藏）" if slide["is_hidden"] else ""),
                            rendered,
                            vtag,
                            slide.get("title", ""),
                        )
                        for tbl in slide.get("tables", []):
                            if tbl:
                                table_headers.extend(tbl[0])
                elif fmt == "xlsx" and "xlsx" in payload:
                    for sh in payload["xlsx"].get("sheets", []):
                        table_headers.extend(sh.get("headers", []))
                        hdr_line = " | ".join(sh.get("headers", []))
                        lines_block = [f"[工作表 {sh['name']} | 表头] {hdr_line}"]
                        for r in sh.get("rows", []):
                            rno = r["excel_row"]
                            db.execute(
                                "INSERT INTO table_rows(node_id,sheet_name,row_no,headers_json,cells_json) VALUES(?,?,?,?,?)",
                                (nid, sh["name"], rno, json.dumps(sh["headers"], ensure_ascii=False), json.dumps(r["cells"], ensure_ascii=False)),
                            )
                            row_str = f"第{rno}行: " + " | ".join(c["display"] if not c["is_blank"] else "[空白]" for c in r["cells"])
                            lines_block.append(row_str)
                            if len("\n".join(lines_block)) >= 1400:
                                txt_blk = "\n".join(lines_block)
                                preview_buf.append(txt_blk)
                                add_unit(nid, None, f"{sh['name']} (至第{rno}行)", txt_blk)
                                lines_block = [f"[工作表 {sh['name']} | 表头] {hdr_line}"]
                        if len(lines_block) > 1 or (sh.get("headers") and not sh.get("rows")):
                            txt_blk = "\n".join(lines_block)
                            preview_buf.append(txt_blk)
                            add_unit(nid, None, f"{sh['name']}", txt_blk)
                elif fmt == "xls" and "xls" in payload:
                    for sh in payload["xls"].get("sheets", []):
                        table_headers.extend(sh.get("headers", []))
                        txt_blk = "\n".join([" | ".join(sh.get("headers", []))] + [" | ".join(r) for r in sh.get("raw_rows", [])])
                        preview_buf.append(txt_blk)
                        add_unit(nid, None, sh["name"], txt_blk)
                elif fmt == "docx" and "docx" in payload:
                    for p in payload["docx"].get("parts", []):
                        lines_blk = []
                        for it in p["items"]:
                            if it["kind"] == "paragraph":
                                if not first_title:
                                    first_title = it["text"][:120]
                                lines_blk.append(it["text"])
                            else:
                                if not table_headers:
                                    table_headers.extend(it["cells"])
                                lines_blk.append(" | ".join(it["cells"]))
                        joined = "\n".join(lines_blk)
                        preview_buf.append(joined)
                        add_unit(nid, None, p["part"], joined)
                elif fmt == "pdf" and "pdf" in payload:
                    for pg in payload["pdf"].get("pages", []):
                        txt = pg["text"] if pg["text"] else "[扫描页/无提取文本，需视觉或OCR复核]"
                        if not first_title and pg["text"]:
                            first_title = pg["text"].splitlines()[0][:120]
                        preview_buf.append(txt)
                        add_unit(nid, pg["page"], f"第{pg['page']}页", txt)
                elif fmt in {"eml", "msg"} and "email" in payload:
                    em = payload["email"]
                    segs = parse_email_segments(nid, em.get("headers", {}), em.get("plain_body", ""), em.get("raw_html", ""), em.get("mapi_times"))
                    for seg in segs:
                        all_mail_segments.append(seg)
                        db.execute(
                            """INSERT INTO mail_segments(
                                node_id, segment_seq, quote_depth, is_quote_only, line_range,
                                from_addr, to_addr, subject, raw_time, utc8_time, date_only,
                                original_tz, tz_assumption, sender_domain, action, action_quote,
                                projects_json, versions_json, mentioned_json, body
                            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                            (
                                nid, seg["segment_seq"], seg["quote_depth"], 1 if seg["is_quote_only"] else 0, seg["line_range"],
                                seg["from"], seg["to"], seg["subject"], seg["raw_time"], seg["utc8_time"], 1 if seg["date_only"] else 0,
                                seg["original_tz"], seg["tz_assumption"], seg["sender_domain"], seg["action"], seg["action_quote"],
                                json.dumps(seg["projects"], ensure_ascii=False),
                                json.dumps(seg["versions"], ensure_ascii=False),
                                json.dumps(seg["mentioned_attachments"], ensure_ascii=False),
                                seg["body"],
                            ),
                        )
                        if seg["segment_seq"] == 1 and seg["body"] and not first_title:
                            first_title = seg["body"].splitlines()[0][:120]
                        seg_text = (
                            f"[消息段{seg['segment_seq']} | 引用层:{seg['quote_depth']} | {seg['line_range']}]\n"
                            f"From: {seg['from']}\nTo: {seg['to']}\nSubject: {seg['subject']}\n"
                            f"原始时间: {seg['raw_time']} -> UTC+8: {seg['utc8_time'] or '未解析'}\n"
                            f"{seg['body']}"
                        )
                        preview_buf.append(seg_text)
                        add_unit(nid, None, f"消息段{seg['segment_seq']} ({seg['line_range']})", seg_text)
                elif fmt == "csv" and "csv" in payload:
                    rows = payload["csv"].get("rows", [])
                    if rows:
                        table_headers.extend(rows[0])
                        headers = rows[0]
                        for rno, r in enumerate(rows[1:], 2):
                            cells_obj = [{"display": v, "is_blank": (v.strip() == ""), "uncalculated_formula": False} for v in r]
                            db.execute(
                                "INSERT INTO table_rows(node_id,sheet_name,row_no,headers_json,cells_json) VALUES(?,?,?,?,?)",
                                (nid, "CSV", rno, json.dumps(headers, ensure_ascii=False), json.dumps(cells_obj, ensure_ascii=False)),
                            )
                        txt = "\n".join(f"第{i}行: " + " | ".join(r) for i, r in enumerate(rows, 1))
                        preview_buf.append(txt)
                        add_unit(nid, None, "CSV正文", txt)
                elif fmt in {"txt", "md", "json", "html", "xml", "rtf"} and "text" in payload:
                    txt = payload["text"].get("text", "")
                    if txt:
                        first_title = txt.splitlines()[0][:120]
                        preview_buf.append(txt)
                        add_unit(nid, None, "正文", txt)
                elif fmt in {"png", "jpg", "gif", "bmp", "webp"}:
                    txt = f"[图片节点 {n['original_name']}，格式 {fmt}，需多模态视觉或OCR核查]"
                    preview_buf.append(txt)
                    add_unit(nid, n["logical_page"], "图片占位", txt)

            full_preview = "\n".join(preview_buf)
            text_by_node[nid] = full_preview
            role, basis = classify_node(n, payload, first_title, table_headers, full_preview)
            n["auto_role"] = role
            n["auto_basis"] = basis
            if role:
                db.execute("INSERT OR REPLACE INTO assignments VALUES(?,?,?,0)", (nid, role, basis))
            if full_preview:
                doc_time_candidates.extend(_extract_doc_time_candidates(n, role, full_preview))

        # 若有复用节点，从首次节点的分段或单元同步材料分类（若名称一致）
        role_by_nid = {r[0]: (r[1], r[2]) for r in db.execute("SELECT node_id, role, basis FROM assignments")}
        for n in nodes:
            if n["content_reused_from"] and n["node_id"] not in role_by_nid:
                orig_role = role_by_nid.get(n["content_reused_from"])
                if orig_role:
                    n["auto_role"], n["auto_basis"] = orig_role[0], f"同内容复用({n['content_reused_from']})"
                    db.execute("INSERT OR REPLACE INTO assignments VALUES(?,?,?,0)", (n["node_id"], orig_role[0], n["auto_basis"]))

        db.execute("INSERT INTO meta VALUES('doc_time_candidates', ?)", (json.dumps(doc_time_candidates, ensure_ascii=False),))

    # 生成三态附件清单
    att_audit = build_attachment_audit(nodes, cache, text_by_node)
    inventory = {
        "rules_sha256": rules["rules_sha256"],
        "inputs_sha256": input_fp,
        "nodes": nodes,
        "attachments_audit": att_audit,
        "issues": collector.issues,
    }
    (run_dir / "inventory.json").write_text(json.dumps(inventory, ensure_ascii=False, indent=2), encoding="utf-8")
    return inventory
