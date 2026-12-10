# -*- coding: utf-8 -*-
"""邮件多层引用切分、时区归一化（UTC+8）与五节点四关系时间逻辑引擎。"""
from __future__ import annotations

import datetime as dt
import email.utils
import re
from html.parser import HTMLParser
from typing import Any

TZ_UTC8 = dt.timezone(dt.timedelta(hours=8))

TZ_ABBR_HOURS = {
    "UTC": 0,
    "GMT": 0,
    "Z": 0,
    "CST": 8,
    "HKT": 8,
    "SGT": 8,
    "BJT": 8,
    "JST": 9,
    "KST": 9,
    "EST": -5,
    "EDT": -4,
    "PST": -8,
    "PDT": -7,
    "CET": 1,
    "CEST": 2,
    "IST": 5.5,
}

CN_MONTHS = {
    "一月": 1, "二月": 2, "三月": 3, "四月": 4, "五月": 5, "六月": 6,
    "七月": 7, "八月": 8, "九月": 9, "十月": 10, "十一月": 11, "十二月": 12,
}


def parse_datetime_flexible(raw: str) -> dict[str, Any]:
    """解析邮件头与正文中的多种日期格式并归一化至 UTC+8（仅有日期时不补时分）。"""
    text = (raw or "").strip()
    if not text:
        return {"parsed": False, "date_only": False, "utc8_iso": None, "original_tz": None, "tz_assumption": None}

    cleaned = re.sub(r"\s+", " ", text)
    # 1. RFC 2822 / email.utils
    try:
        parsed_dt = email.utils.parsedate_to_datetime(cleaned)
        if parsed_dt is not None:
            if parsed_dt.tzinfo is None:
                utc8 = parsed_dt.replace(tzinfo=TZ_UTC8)
                return {
                    "parsed": True,
                    "date_only": False,
                    "utc8_iso": utc8.isoformat(timespec="seconds"),
                    "original_tz": None,
                    "tz_assumption": "原时间缺少时区，按项目口径假设为 UTC+8",
                }
            off = parsed_dt.utcoffset()
            sign = "+" if (off and off >= dt.timedelta(0)) else "-"
            mins = abs(int(off.total_seconds() // 60)) if off else 0
            orig_tz = f"UTC{sign}{mins // 60:02d}:{mins % 60:02d}"
            return {
                "parsed": True,
                "date_only": False,
                "utc8_iso": parsed_dt.astimezone(TZ_UTC8).isoformat(timespec="seconds"),
                "original_tz": orig_tz,
                "tz_assumption": f"由原偏移量 {orig_tz} 确定性换算至 UTC+8",
            }
    except Exception:
        pass

    # 2. 先提取年月日 + 可选时分秒，避免将 YYYY-MM-DD 中的 '-MM' 误判为时区偏移
    m_ymd = re.search(
        r"(\d{4})\s*[年/\-\.]\s*(\d{1,2})\s*[月/\-\.]\s*(\d{1,2})\s*日?"
        r"(?:\s*(?:星期[一二三四五六日天]|周[一二三四五六日天]|Mon|Tue|Wed|Thu|Fri|Sat|Sun)?\s*"
        r"(上午|下午|AM|PM)?\s*(\d{1,2})\s*[:：时点]\s*(\d{1,2})(?:\s*[:：分]\s*(\d{1,2}))?)?",
        cleaned,
        re.I,
    )
    dt_end_pos = 0
    if not m_ymd:
        # 英文 "9 December 2026 14:00 +0800" 或 "December 9, 2026 14:05"
        m_en = re.search(
            r"(\d{1,2})\s+(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+(\d{4})"
            r"(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?",
            cleaned,
            re.I,
        )
        if m_en:
            mon_map = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6, "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12}
            day = int(m_en.group(1))
            mon = mon_map[m_en.group(2)[:3].lower()]
            year = int(m_en.group(3))
            has_time = m_en.group(4) is not None
            hh = int(m_en.group(4) or 0)
            mm = int(m_en.group(5) or 0)
            ss = int(m_en.group(6) or 0)
            dt_end_pos = m_en.end()
        else:
            return {"parsed": False, "date_only": False, "utc8_iso": None, "original_tz": None, "tz_assumption": None}
    else:
        year, mon, day = int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3))
        ampm = (m_ymd.group(4) or "").upper()
        has_time = m_ymd.group(5) is not None
        hh = int(m_ymd.group(5) or 0)
        mm = int(m_ymd.group(6) or 0)
        ss = int(m_ymd.group(7) or 0)
        if ampm in ("下午", "PM") and hh < 12:
            hh += 12
        elif ampm in ("上午", "AM") and hh == 12:
            hh = 0
        dt_end_pos = m_ymd.end()

    # 3. 仅从日期时间主体之后（或紧贴 UTC/GMT）检测显式时区，防止 YYYY-MM-DD 被误拆
    tail_tz = cleaned[dt_end_pos:]
    tz_info: dt.timezone | None = None
    orig_tz_str: str | None = None
    tz_match = re.search(r"(?:^|[\s(（]|UTC|GMT)([+-])\s*(\d{1,2})(?::?(\d{2}))?(?=$|[\s)）])", tail_tz, re.I)
    if tz_match:
        sign = 1 if tz_match.group(1) == "+" else -1
        tz_hh = int(tz_match.group(2))
        tz_mm = int(tz_match.group(3) or 0)
        if tz_hh <= 14 and tz_mm < 60:
            tz_info = dt.timezone(sign * dt.timedelta(hours=tz_hh, minutes=tz_mm))
            orig_tz_str = f"{tz_match.group(1)}{tz_hh:02d}:{tz_mm:02d}"
    elif re.search(r"北京时间|中国标准时间|东八区", cleaned):
        tz_info = TZ_UTC8
        orig_tz_str = "北京时间(UTC+8)"
    else:
        abbr_m = re.search(r"\b(UTC|GMT|CST|HKT|SGT|BJT|JST|KST|EST|EDT|PST|PDT|CET|CEST|IST)\b", tail_tz)
        if abbr_m:
            hrs = TZ_ABBR_HOURS[abbr_m.group(1).upper()]
            tz_info = dt.timezone(dt.timedelta(hours=hrs))
            orig_tz_str = abbr_m.group(1).upper()

    try:
        if not has_time:
            d = dt.date(year, mon, day)
            return {
                "parsed": True,
                "date_only": True,
                "utc8_iso": d.isoformat(),
                "original_tz": orig_tz_str,
                "tz_assumption": "仅有日期无具体时分，严禁补造时刻；按项目日口径归类",
            }
        base_dt = dt.datetime(year, mon, day, hh, mm, ss)
        if tz_info is None:
            utc8 = base_dt.replace(tzinfo=TZ_UTC8)
            return {
                "parsed": True,
                "date_only": False,
                "utc8_iso": utc8.isoformat(timespec="seconds"),
                "original_tz": None,
                "tz_assumption": "原时间缺少时区，按项目口径假设为 UTC+8",
            }
        aware = base_dt.replace(tzinfo=tz_info)
        utc8 = aware.astimezone(TZ_UTC8)
        return {
            "parsed": True,
            "date_only": False,
            "utc8_iso": utc8.isoformat(timespec="seconds"),
            "original_tz": orig_tz_str,
            "tz_assumption": f"由原时区 {orig_tz_str} 换算至 UTC+8",
        }
    except ValueError:
        return {"parsed": False, "date_only": False, "utc8_iso": None, "original_tz": orig_tz_str, "tz_assumption": None}


class _HTMLBlockquoteParser(HTMLParser):
    """把 HTML 邮件拆成按 <blockquote> 嵌套深度的结构化行。"""

    def __init__(self) -> None:
        super().__init__()
        self.depth = 0
        self.skip = 0
        self.lines: list[tuple[int, str]] = []
        self.buf: list[str] = []

    def _flush(self) -> None:
        txt = "".join(self.buf).strip()
        self.buf.clear()
        if txt:
            self.lines.append((self.depth, txt))

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t in ("script", "style"):
            self.skip += 1
        elif t == "blockquote":
            self._flush()
            self.depth += 1
        elif t in ("br", "div", "p", "tr", "li", "h1", "h2", "h3", "h4"):
            self._flush()

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("script", "style"):
            self.skip = max(0, self.skip - 1)
        elif t == "blockquote":
            self._flush()
            self.depth = max(0, self.depth - 1)
        elif t in ("div", "p", "tr", "li"):
            self._flush()

    def handle_data(self, data: str) -> None:
        if not self.skip:
            self.buf.append(data)

    def finish(self) -> list[tuple[int, str]]:
        self._flush()
        return self.lines


_HDR_PAT = re.compile(
    r"^(发件人|发送时间|发件时间|收件人|抄送|主题|日期|时间|From|Sent|Date|To|Cc|Subject)\s*[:：]\s*(.*)$",
    re.I,
)
_OUTLOOK_SEP = re.compile(
    r"^-{2,}\s*(?:原始邮件|转发邮件|Original Message|Forwarded Message)\s*-{2,}$",
    re.I,
)
_GMAIL_ON_WROTE = re.compile(r"^On\s+(.+?)\s+wrote\s*[:：]?$", re.I)
_CN_WROTE = re.compile(r"^(?:在\s*)?(.+?)\s*(?:于\s*(.+?)\s*)?写道\s*[:：]?$")


def _normalize_folded_lines(depth_lines: list[tuple[int, str]]) -> list[tuple[int, int, str]]:
    """合并同一引用层级内的 Gmail 'On ... wrote:' 断行并记录 1-based 行号。"""
    out: list[tuple[int, int, str]] = []
    i = 0
    while i < len(depth_lines):
        d, txt = depth_lines[i]
        # 合并断行的 On ... \n ... wrote:
        if re.match(r"^On\s+.+$", txt, re.I) and not txt.lower().rstrip(":：").endswith("wrote") and i + 1 < len(depth_lines):
            nd, ntxt = depth_lines[i + 1]
            if nd == d and "wrote" in ntxt.lower():
                out.append((i + 1, d, f"{txt} {ntxt}"))
                i += 2
                continue
        out.append((i + 1, d, txt))
        i += 1
    return out


def _extract_email_addrs(text: str) -> list[str]:
    return [m.lower() for m in re.findall(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", text or "")]


def _classify_action_and_meta(sender: str, to: str, subject: str, body: str) -> dict[str, Any]:
    combined = f"{subject}\n{body}"
    sender_addrs = _extract_email_addrs(sender)
    sender_domain = sender_addrs[0].split("@", 1)[1] if sender_addrs else ""
    to_addrs = _extract_email_addrs(to)
    to_domains = sorted({a.split("@", 1)[1] for a in to_addrs})

    # 提取项目代号（如 A17, 项目A 等）和版本（V1, V2, 最终版）
    proj_matches = re.findall(r"(?:项目\s*)?([A-Z]{1,4}\d{1,4}|\b项目[A-Za-z0-9]+\b)", combined)
    ver_matches = re.findall(r"\b(V\d+(?:\.\d+)?)\b|最终版", combined, re.I)

    # 识别业务动作
    action = "general"
    action_quote = ""
    if re.search(r"确认.{0,8}(?:评审)?(?:是否有空|排期|时间)|会议排期|预约评审", combined):
        action = "scheduling"
    elif re.search(r"TMG.{0,12}(?:评审|会议|纪要|决议)", combined, re.I):
        action = "tmg_review_meeting"
    elif re.search(r"技术标准评审.{0,8}(?:会议|召开|纪要|通过)|评审会议于", combined):
        action = "standard_review_meeting"
    elif re.search(r"(?:收到确认|已收到|内部确认中)", combined):
        action = "ack_receipt"
    elif re.search(r"(?:修改|更新|变更|重发).{0,24}(?:技术标准|V\d+|规格书)", combined, re.I) and re.search(r"发送|附上|请按", combined):
        action = "spec_resend"
    elif re.search(r"(?:请按|发送|发出|提供|随附).{0,60}(?:完成|提交|反馈)?(?:技术应答|技术标准|应答要求|应答材料|规格书)", combined) or (
        re.search(r"技术应答要求", subject) and not re.search(r"我司|已反馈|已完成", body)
    ):
        action = "huawei_send_spec"
    elif re.search(r"(?:我司|供应商)?(?:技术应答|首次提交|已反馈|已完成.{0,10}应答|提交.{0,6}应答)", combined):
        action = "supplier_reply"
    elif re.search(r"请归档|内部归档|内部转发|抄送各位", combined):
        action = "internal_forward"

    for line in body.splitlines():
        ls = line.strip()
        if ls:
            action_quote = ls[:120]
            break

    # 检测邮件内提及的附件名
    mentioned_atts = re.findall(
        r"([A-Za-z0-9_\-\u4e00-\u9fff\.]+?\.(?:xlsx?|docx?|pptx?|pdf|zip|rar|7z|eml|msg|csv))",
        combined,
        re.I,
    )

    return {
        "sender_emails": sender_addrs,
        "sender_domain": sender_domain,
        "recipient_emails": to_addrs,
        "recipient_domains": to_domains,
        "projects": sorted(set(proj_matches)),
        "versions": sorted({v.upper() if v else "最终版" for v in ver_matches}),
        "action": action,
        "action_quote": action_quote,
        "mentioned_attachments": list(dict.fromkeys(mentioned_atts)),
    }


def _split_lines_to_segments(
    node_id: str,
    outer_headers: dict[str, str],
    indexed_lines: list[tuple[int, int, str]],
    source_kind: str,
) -> list[dict[str, Any]]:
    """将按行号与引用深度排列的文本切分为互不串拼的消息段。"""
    segments: list[dict[str, Any]] = []

    def new_seg(depth: int, start_line: int) -> dict[str, Any]:
        return {
            "node_id": node_id,
            "source_kind": source_kind,
            "quote_depth": depth,
            "start_line": start_line,
            "end_line": start_line,
            "headers": {},
            "lines": [],
            "raw_time": "",
            "boundary_text": "",
        }

    cur = new_seg(0, 1)
    if outer_headers:
        cur["headers"] = dict(outer_headers)
        cur["raw_time"] = outer_headers.get("Date", "")

    def flush(end_line: int) -> None:
        if cur["headers"] or cur["lines"]:
            cur["end_line"] = max(cur["start_line"], end_line)
            segments.append(cur)

    for line_no, html_depth, raw_line in indexed_lines:
        # 计算前导 '>' 引用层数
        prefix_depth = 0
        s = raw_line.lstrip()
        while s.startswith(">") or s.startswith("＞"):
            prefix_depth += 1
            s = s[1:].lstrip()
        depth = max(html_depth, prefix_depth)
        text = s.strip()
        if not text:
            continue

        is_outlook_sep = bool(_OUTLOOK_SEP.match(text))
        m_gmail = _GMAIL_ON_WROTE.match(text)
        m_cn = _CN_WROTE.match(text) if not m_gmail else None
        m_hdr = _HDR_PAT.match(text)

        # 如果遇到明确的消息分隔线或引用导语，开启新段
        if is_outlook_sep or m_gmail or m_cn:
            prev_depth = cur["quote_depth"]
            flush(line_no - 1)
            if segments:
                # 连续嵌套引用：若当前已在引用段内且遇到分隔符或 '>' 加深，递增引用层级
                if depth > 0 and is_outlook_sep:
                    next_depth = max(depth + 1, prev_depth + 1)
                elif depth > 0:
                    next_depth = depth
                else:
                    next_depth = max(prev_depth + 1, 1) if cur["headers"] or cur["lines"] else max(prev_depth, 1)
            else:
                next_depth = max(depth, 1)
            cur = new_seg(next_depth, line_no)
            cur["boundary_text"] = text
            if m_gmail:
                inner = m_gmail.group(1)
                # 解析 "On <date>, <sender> wrote:" 或 "On <date> <sender> wrote:"
                if "," in inner:
                    parts = inner.rsplit(",", 1)
                    if parse_datetime_flexible(parts[0])["parsed"]:
                        cur["raw_time"] = parts[0].strip()
                        cur["headers"]["From"] = parts[1].strip()
                if not cur["raw_time"]:
                    cur["raw_time"] = inner
            elif m_cn:
                who = (m_cn.group(1) or "").strip()
                when = (m_cn.group(2) or "").strip()
                if when and parse_datetime_flexible(when)["parsed"]:
                    cur["raw_time"] = when
                    cur["headers"]["From"] = who
                else:
                    cur["raw_time"] = who
            continue

        # 如果遇到紧邻的头字段块且当前段已有正文行（避免把下一封引用邮件的 From/Sent 拼进上一段）
        if m_hdr:
            hk_raw, hv = m_hdr.group(1).lower(), m_hdr.group(2).strip()
            key_map = {
                "发件人": "From", "from": "From",
                "发送时间": "Date", "发件时间": "Date", "sent": "Date", "date": "Date", "日期": "Date", "时间": "Date",
                "收件人": "To", "to": "To",
                "抄送": "Cc", "cc": "Cc",
                "主题": "Subject", "subject": "Subject",
            }
            norm_k = key_map.get(hk_raw, hk_raw)
            if cur["lines"] and norm_k in {"From", *cur["headers"].keys()}:
                flush(line_no - 1)
                cur = new_seg(max(depth, 1), line_no)
            elif (cur["lines"] or cur["headers"]) and depth != cur["quote_depth"] and norm_k == "From":
                flush(line_no - 1)
                cur = new_seg(max(depth, 1), line_no)
            cur["headers"][norm_k] = hv
            if norm_k == "Date" and not cur["raw_time"]:
                cur["raw_time"] = hv
            continue

        if (cur["lines"] or cur["headers"]) and depth > cur["quote_depth"] and cur["lines"]:
            flush(line_no - 1)
            cur = new_seg(depth, line_no)
        cur["lines"].append(text)

    flush(indexed_lines[-1][0] if indexed_lines else 1)

    # 后处理每个消息段
    final_segs: list[dict[str, Any]] = []
    for idx, seg in enumerate(segments, 1):
        hdrs = seg["headers"]
        body = "\n".join(seg["lines"]).strip()
        raw_time = seg["raw_time"] or hdrs.get("Date", "")
        dt_info = parse_datetime_flexible(raw_time)
        meta = _classify_action_and_meta(hdrs.get("From", ""), hdrs.get("To", ""), hdrs.get("Subject", ""), body)
        final_segs.append(
            {
                "segment_seq": idx,
                "node_id": node_id,
                "source_kind": source_kind,
                "quote_depth": seg["quote_depth"],
                "is_quote_only": seg["quote_depth"] > 0,
                "line_range": f"L{seg['start_line']}-L{seg['end_line']}",
                "from": hdrs.get("From", ""),
                "to": hdrs.get("To", ""),
                "cc": hdrs.get("Cc", ""),
                "subject": hdrs.get("Subject", ""),
                "raw_time": raw_time,
                "utc8_time": dt_info["utc8_iso"],
                "date_only": dt_info["date_only"],
                "original_tz": dt_info["original_tz"],
                "tz_assumption": dt_info["tz_assumption"],
                "body": body,
                "boundary_text": seg["boundary_text"],
                **meta,
            }
        )
    return final_segs


def parse_email_segments(
    node_id: str,
    headers: dict[str, str],
    plain_body: str,
    raw_html: str,
    mapi_times: dict[str, str] | None = None,
) -> list[dict[str, Any]]:
    """同时解析纯文本与 HTML 正文，并对同一邮件的重复表示去重合并。"""
    candidates: list[dict[str, Any]] = []
    if plain_body and plain_body.strip():
        plain_lines = [(0, ln) for ln in plain_body.splitlines()]
        candidates.extend(_split_lines_to_segments(node_id, headers, _normalize_folded_lines(plain_lines), "plain"))
    if raw_html and raw_html.strip():
        hp = _HTMLBlockquoteParser()
        hp.feed(raw_html)
        hp.close()
        html_lines = hp.finish()
        candidates.extend(_split_lines_to_segments(node_id, headers, _normalize_folded_lines(html_lines), "html"))
    if not candidates and headers:
        candidates.extend(_split_lines_to_segments(node_id, headers, [], "headers_only"))

    # 去重：同一封信的 plain 与 html 往往表达相同的外层与引用段，按 (from, utc8_time or raw_time, body核心前缀) 去重
    deduped: list[dict[str, Any]] = []
    seen_fp: dict[tuple[str, str, str], int] = {}
    for seg in candidates:
        fp = (
            re.sub(r"\s+", "", seg["from"].lower()),
            str(seg["utc8_time"] or seg["raw_time"]),
            re.sub(r"\s+", "", seg["body"])[:80],
        )
        if fp in seen_fp:
            # 保留 quote_depth 或字段更完整的那条
            existing = deduped[seen_fp[fp]]
            if (seg["quote_depth"] > existing["quote_depth"]) or (len(seg["body"]) > len(existing["body"])):
                deduped[seen_fp[fp]] = seg
            continue
        seen_fp[fp] = len(deduped)
        deduped.append(seg)

    for i, seg in enumerate(deduped, 1):
        seg["segment_seq"] = i
        if i == 1 and not seg["utc8_time"] and mapi_times:
            fallback_t = mapi_times.get("client_submit_utc") or mapi_times.get("delivery_utc")
            if fallback_t:
                dt_obj = dt.datetime.fromisoformat(fallback_t)
                seg["raw_time"] = seg["raw_time"] or fallback_t
                seg["utc8_time"] = dt_obj.astimezone(TZ_UTC8).isoformat(timespec="seconds")
                seg["original_tz"] = "UTC+00:00 (MAPI)"
                seg["tz_assumption"] = "由 MAPI 属性时间换算至 UTC+8"
    return deduped


def _cmp_times(t1: dict[str, Any] | None, t2: dict[str, Any] | None) -> tuple[str, str]:
    """比较两个时间节点，区分：通过 / 已证实倒挂 / 缺少证据 / 同日存疑 / OCR存疑。"""
    if not t1 or not t1.get("utc8_time") or not t2 or not t2.get("utc8_time"):
        missing_parts = []
        if not t1 or not t1.get("utc8_time"):
            missing_parts.append("前项时间缺失")
        if not t2 or not t2.get("utc8_time"):
            missing_parts.append("后项时间缺失")
        return "🔴 严重异常（缺少证据）", "；".join(missing_parts)

    s1, s2 = t1["utc8_time"], t2["utc8_time"]
    d1, d2 = s1[:10], s2[:10]
    only_d1, only_d2 = bool(t1.get("date_only")), bool(t2.get("date_only"))

    if only_d1 or only_d2:
        if d1 > d2:
            return "🔴 严重异常（已证实倒挂）", f"前项日期 {d1} 晚于后项日期 {d2}"
        if d1 == d2:
            return "🟡 存疑（同一日期需人工复核时刻）", f"两项均落在 {d1} 且缺少精确时分"
        if t1.get("is_ocr_or_image") or t2.get("is_ocr_or_image"):
            return "🟡 存疑（图片/OCR待核）", f"{s1} < {s2}，但一方来自图片/截图需复核"
        return "✅ 通过", f"{s1} 早于 {s2}"

    dt1 = dt.datetime.fromisoformat(s1)
    dt2 = dt.datetime.fromisoformat(s2)
    if dt1 > dt2:
        return "🔴 严重异常（已证实倒挂）", f"前项 {s1} 晚于后项 {s2}"
    if dt1 == dt2:
        return "🟡 存疑（同一时刻需复核）", f"两项时间均为 {s1}"
    if d1 == d2:
        # 原规则：两个时间戳同一天，需人工复核具体时刻；若精确时分已证实早于，也标注同日提示或遵照 JSON 规则标 🟡 同日复核
        return "🟡 存疑（同一日期需人工复核时刻）", f"两项同在 {d1}（{s1[11:19]} 早于 {s2[11:19]}），按规则标注同日复核"
    if t1.get("is_ocr_or_image") or t2.get("is_ocr_or_image"):
        return "🟡 存疑（图片/OCR待核）", f"{s1} 早于 {s2}，但存在截图/OCR 不确定性"
    return "✅ 通过", f"{s1} 早于 {s2}"


def evaluate_timeline(
    segments: list[dict[str, Any]],
    doc_candidates: list[dict[str, Any]],
    *,
    project_filter: str | None = None,
    org_domains: list[str] | None = None,
) -> dict[str, Any]:
    """根据源规则 5 个时间节点与 4 组相邻关系输出可审计的时间轴与排除理由。"""
    allowed_domains = [d.lower().lstrip("@") for d in (org_domains or ["huawei.com"])]

    def match_org(domain: str) -> bool:
        d = (domain or "").lower()
        return any(d == ad or d.endswith("." + ad) for ad in allowed_domains)

    def match_project(seg: dict[str, Any]) -> bool:
        if not project_filter:
            return True
        pf = project_filter.upper()
        hay = f"{seg.get('subject', '')}\n{seg.get('body', '')}".upper()
        return pf in hay

    # 筛选节点3（华为邮箱最早向供应商发送本项目技术应答材料）与变更检查后续发送
    send_candidates: list[dict[str, Any]] = []
    excluded_candidates: list[dict[str, Any]] = []

    for seg in segments:
        if not seg.get("utc8_time"):
            continue
        is_org_sender = match_org(seg.get("sender_domain", ""))
        has_ext_recip = any(not match_org(rd) for rd in seg.get("recipient_domains", []))
        act = seg.get("action", "")
        proj_ok = match_project(seg)

        if is_org_sender and act in {"huawei_send_spec", "spec_resend"} and proj_ok and (has_ext_recip or not seg.get("recipient_domains")):
            send_candidates.append(seg)
        else:
            reasons: list[str] = []
            if not is_org_sender:
                reasons.append(f"发件域 {seg.get('sender_domain') or '未知'} 不属于目标组织域 {allowed_domains}")
            if act == "scheduling":
                reasons.append("业务动作为会议排期询问，非正式发送技术应答材料")
            elif act == "internal_forward":
                reasons.append("业务动作为内部转发/归档")
            elif act == "supplier_reply":
                reasons.append("业务动作为供应商回复，非采购方发出")
            elif act not in {"huawei_send_spec", "spec_resend"}:
                reasons.append(f"业务动作({act})非发送技术应答材料")
            if not proj_ok:
                reasons.append(f"未匹配目标项目 {project_filter}")
            if is_org_sender and seg.get("recipient_domains") and not has_ext_recip:
                reasons.append("收件人均为内部邮箱（内部转发）")
            excluded_candidates.append(
                {
                    "node_id": seg["node_id"],
                    "segment_seq": seg["segment_seq"],
                    "utc8_time": seg["utc8_time"],
                    "from": seg["from"],
                    "subject": seg["subject"],
                    "action": act,
                    "quote_depth": seg["quote_depth"],
                    "reason": "；".join(reasons) or "未满足筛选条件",
                }
            )

    send_candidates.sort(key=lambda s: s["utc8_time"])
    conflicts: list[dict[str, Any]] = []
    originals = [c for c in send_candidates if not c["is_quote_only"]]
    quotes = [c for c in send_candidates if c["is_quote_only"]]
    if originals and quotes:
        orig_t = originals[0]["utc8_time"]
        for q in quotes:
            if q["utc8_time"][:16] != orig_t[:16]:
                conflicts.append(
                    {
                        "event": "华为邮箱发送本项目技术应答材料",
                        "original_source": f"{originals[0]['node_id']} 消息段{originals[0]['segment_seq']}",
                        "original_time": orig_t,
                        "quoted_source": f"{q['node_id']} 消息段{q['segment_seq']} (第 {q['quote_depth']} 层引用)",
                        "quoted_time": q["utc8_time"],
                        "resolution": "原件与引用时间不一致，默认优先采信原件邮件并标记需人工复核",
                    }
                )
    node3 = None
    if send_candidates:
        # 若同时存在原件与引用且无更早有效原件，按最早时间筛选，同时在冲突存在时给出原件/引用并列依据
        first = originals[0] if (conflicts and originals) else send_candidates[0]
        cite_tag = f"据引用邮件（第 {first['quote_depth']} 层引用）" if first["is_quote_only"] else "据原件邮件"
        node3 = {
            "utc8_time": first["utc8_time"],
            "raw_time": first["raw_time"],
            "date_only": first["date_only"],
            "original_tz": first["original_tz"],
            "tz_assumption": first["tz_assumption"],
            "from": first["from"],
            "to": first["to"],
            "subject": first["subject"],
            "action": first["action"],
            "action_quote": first["action_quote"],
            "source": f"{first['node_id']} 消息段{first['segment_seq']} ({first['line_range']})",
            "cite_tag": cite_tag,
            "quote_depth": first["quote_depth"],
            "is_quote_only": first["is_quote_only"],
            "quote_warning": (
                "该记录仅来自引用邮件正文，可证明曾发出/提及相关要求，但不足以单独验证当时所附文件的完整内容"
                if first["is_quote_only"]
                else ""
            ),
            "is_ocr_or_image": False,
        }

    # 从文档候选及邮件中提取其余 4 个节点
    def pick_doc_node(role_target: str, kinds: set[str], mode: str = "earliest") -> dict[str, Any] | None:
        hits = [c for c in doc_candidates if c.get("material_role") == role_target or c.get("kind") in kinds]
        hits = [h for h in hits if h.get("utc8_time")]
        if not hits:
            return None
        if mode == "latest":
            final_hits = [h for h in hits if h.get("is_final")]
            pool = final_hits or hits
            pool.sort(key=lambda x: x["utc8_time"], reverse=True)
            return pool[0]
        earliest_hits = [h for h in hits if h.get("is_earliest")]
        pool = earliest_hits or hits
        pool.sort(key=lambda x: x["utc8_time"])
        return pool[0]

    # 节点1（技术标准最终会签）与节点2（技术标准最终评审）取最终/最晚时间；节点4（评估报告启动会签/最早评审）取最早时间
    node1 = pick_doc_node("technical_standard", {"tech_standard_sign"}, mode="latest")
    node2 = pick_doc_node("review_meeting_minutes", {"standard_review_meeting"}, mode="latest")
    # 若标准评审会议记录出现在邮件引用段中，补充抓取
    if not node2:
        m2 = [s for s in segments if s.get("action") == "standard_review_meeting" and s.get("utc8_time") and match_project(s)]
        if m2:
            m2.sort(key=lambda s: s["utc8_time"], reverse=True)
            s = m2[0]
            node2 = {
                "utc8_time": s["utc8_time"],
                "raw_time": s["raw_time"],
                "date_only": s["date_only"],
                "original_tz": s["original_tz"],
                "tz_assumption": s["tz_assumption"],
                "source": f"{s['node_id']} 消息段{s['segment_seq']} ({s['line_range']})",
                "cite_tag": f"据引用邮件（第 {s['quote_depth']} 层引用）" if s["is_quote_only"] else "据原件邮件",
                "is_ocr_or_image": False,
            }
    node4 = pick_doc_node("evaluation_sign_log", {"eval_report_sign"}, mode="earliest")
    node5 = pick_doc_node("tmg_review_minutes", {"tmg_review_meeting"}, mode="earliest")

    nodes_map = [
        ("1. 技术标准会签", node1),
        ("2. 技术标准评审会议", node2),
        ("3. 华为邮箱最早发送本项目技术应答材料", node3),
        ("4. 技术评估报告会签日志最早评审", node4),
        ("5. TMG 评审会议", node5),
    ]

    relations: list[dict[str, Any]] = []
    pair_names = [
        "会签 < 标准评审",
        "标准评审 < 技术应答最早发送",
        "技术应答最早发送 < 评估报告会签",
        "评估报告会签 < TMG 评审",
    ]
    for i in range(4):
        n_left_name, n_left = nodes_map[i]
        n_right_name, n_right = nodes_map[i + 1]
        status, detail = _cmp_times(n_left, n_right)
        relations.append(
            {
                "seq": i + 1,
                "pair": pair_names[i],
                "left_label": n_left_name,
                "left_time": n_left.get("utc8_time") if n_left else None,
                "right_label": n_right_name,
                "right_time": n_right.get("utc8_time") if n_right else None,
                "status": status,
                "detail": detail,
            }
        )

    return {
        "project_filter": project_filter,
        "org_domains": allowed_domains,
        "nodes": [{"label": lbl, "data": dat} for lbl, dat in nodes_map],
        "relations": relations,
        "conflicts": conflicts,
        "huawei_send_history": send_candidates,
        "excluded_candidates": excluded_candidates,
    }
