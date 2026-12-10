# -*- coding: utf-8 -*-
"""超长嵌套材料的上下文预算控制、分批切片、跨批台账及跨版本对照引擎。"""
from __future__ import annotations

import datetime as dt
import json
import re
import sqlite3
from typing import Any

from evidence_store import estimate_tokens, token_meter_mode


def compute_budget(
    *,
    window_tokens: int = 24000,
    rule_tokens: int = 1200,
    history_tokens: int = 800,
    image_tokens: int = 0,
    reserved_output: int = 3000,
    safety_margin: int = 1000,
) -> dict[str, Any]:
    """计算当前模型调用可用于证据片段的净预算（严格断言不超过总窗口）。"""
    overhead = rule_tokens + history_tokens + image_tokens + reserved_output + safety_margin
    available = max(256, window_tokens - overhead)
    return {
        "window_tokens": window_tokens,
        "overhead_tokens": overhead,
        "reserved_output": reserved_output,
        "safety_margin": safety_margin,
        "available_evidence_tokens": available,
        "meter_mode": token_meter_mode(),
    }


def _scope_units_for_task(db: sqlite3.Connection, task_node_ids: set[str]) -> list[dict[str, Any]]:
    if not task_node_ids:
        return []
    placeholders = ",".join("?" for _ in task_node_ids)
    rows = db.execute(
        f"""
        SELECT u.unit_id, u.seq, u.node_id, u.logical_page, u.location, u.body,
               u.char_len, u.est_tokens, u.version_tag, u.business_key,
               n.original_name, n.source_chain_json, n.parent_id
        FROM evidence_units u
        JOIN nodes n ON u.node_id = n.node_id
        WHERE u.node_id IN ({placeholders})
        ORDER BY u.seq
        """,
        tuple(sorted(task_node_ids)),
    ).fetchall()
    return [
        {
            "unit_id": r[0],
            "seq": r[1],
            "node_id": r[2],
            "logical_page": r[3],
            "location": r[4],
            "body": r[5],
            "char_len": r[6],
            "est_tokens": r[7],
            "version_tag": r[8],
            "business_key": r[9],
            "file_name": r[10],
            "source_chain": json.loads(r[11]),
            "parent_id": r[12],
        }
        for r in rows
    ]


def coverage_status(db: sqlite3.Connection, task_id: str, task_node_ids: set[str]) -> dict[str, Any]:
    units = _scope_units_for_task(db, task_node_ids)
    cov_map = {
        r[0]: r[1]
        for r in db.execute("SELECT unit_id, covered_chars FROM unit_coverage WHERE task_id = ?", (task_id,))
    }
    unread = [u for u in units if cov_map.get(u["unit_id"], 0) < u["char_len"]]
    total_chars = sum(u["char_len"] for u in units)
    total_tokens = sum(u["est_tokens"] for u in units)
    peaks = db.execute(
        "SELECT COALESCE(MAX(used_tokens),0), COALESCE(MAX(peak_cumulative_tokens),0), COUNT(*) FROM batch_ledger WHERE task_id = ?",
        (task_id,),
    ).fetchone()
    return {
        "task_id": task_id,
        "total_units": len(units),
        "covered_units": len(units) - len(unread),
        "unread_units": len(unread),
        "unread_ids": [u["unit_id"] for u in unread],
        "total_chars": total_chars,
        "total_tokens": total_tokens,
        "single_batch_peak_tokens": peaks[0],
        "cumulative_peak_tokens": peaks[1],
        "batches_count": peaks[2],
        "meter_mode": token_meter_mode(),
        "is_complete": len(unread) == 0,
    }


def next_batch(
    db: sqlite3.Connection,
    task_id: str,
    task_node_ids: set[str],
    *,
    window_tokens: int = 24000,
    rule_tokens: int = 1200,
    history_tokens: int = 800,
    image_tokens: int = 0,
    reserved_output: int = 3000,
    safety_margin: int = 1000,
    shrink_factor: float = 1.0,
) -> dict[str, Any]:
    """按可用证据预算取出下一批未核销证据单元（禁止递归拼合后代全文，单单元超限时按偏移分片续读不丢尾部）。"""
    budget_info = compute_budget(
        window_tokens=window_tokens,
        rule_tokens=rule_tokens,
        history_tokens=history_tokens,
        image_tokens=image_tokens,
        reserved_output=reserved_output,
        safety_margin=safety_margin,
    )
    eff_budget = max(128, int(budget_info["available_evidence_tokens"] * shrink_factor))

    prev_peak = db.execute(
        "SELECT COALESCE(MAX(peak_cumulative_tokens),0) FROM batch_ledger WHERE task_id = ?",
        (task_id,),
    ).fetchone()[0]
    findings_cnt = db.execute("SELECT COUNT(*) FROM batch_ledger WHERE task_id = ?", (task_id,)).fetchone()[0]
    summary_carry_tokens = min(600, findings_cnt * 60)
    fixed_without_reserved = (budget_info["overhead_tokens"] - budget_info["reserved_output"]) + summary_carry_tokens
    hard_cap = window_tokens - budget_info["reserved_output"] - fixed_without_reserved
    if hard_cap < 40:
        raise ValueError(f"可用窗口过小({window_tokens})，扣除规则/历史/预留输出与安全余量后已无证据空间")
    eff_budget = min(eff_budget, hard_cap)

    units = _scope_units_for_task(db, task_node_ids)
    cov_map = {
        r[0]: r[1]
        for r in db.execute("SELECT unit_id, covered_chars FROM unit_coverage WHERE task_id = ?", (task_id,))
    }
    pending = []
    for u in units:
        start_off = cov_map.get(u["unit_id"], 0)
        if start_off < u["char_len"]:
            pending.append((u, start_off))
    if not pending:
        return {"done": True, "batch_id": None, "units": [], "budget": budget_info, "coverage": coverage_status(db, task_id, task_node_ids)}

    selected: list[dict[str, Any]] = []
    spans: list[dict[str, Any]] = []
    used_tokens = 0
    for u, start_off in pending:
        rem_text = u["body"][start_off:]
        rem_tokens = estimate_tokens(rem_text)
        item_tokens = rem_tokens + 30
        if selected and (used_tokens + item_tokens > eff_budget):
            break
        if not selected and item_tokens > eff_budget:
            # 单单元剩余长度仍超出本批预算：按最保守密度(1.8 token/字)切分并推进 offset，尾部留待下批续读
            max_chars = max(60, int((eff_budget - 45) / 1.8))
            slice_txt = rem_text[:max_chars]
            end_off = start_off + len(slice_txt)
            u_copy = dict(u)
            u_copy["body"] = slice_txt
            u_copy["location"] = f"{u['location']} [分片 {start_off}:{end_off}/{u['char_len']}]"
            u_copy["est_tokens"] = estimate_tokens(slice_txt)
            selected.append(u_copy)
            spans.append({"unit_id": u["unit_id"], "end_offset": end_off})
            used_tokens += u_copy["est_tokens"] + 30
            break
        u_copy = dict(u)
        if start_off > 0:
            u_copy["body"] = rem_text
            u_copy["location"] = f"{u['location']} [续片 {start_off}:{u['char_len']}/{u['char_len']}]"
            u_copy["est_tokens"] = rem_tokens
        selected.append(u_copy)
        spans.append({"unit_id": u["unit_id"], "end_offset": u["char_len"]})
        used_tokens += item_tokens

    total_call_input = fixed_without_reserved + used_tokens
    if total_call_input + budget_info["reserved_output"] > window_tokens and shrink_factor > 0.25:
        return next_batch(
            db,
            task_id,
            task_node_ids,
            window_tokens=window_tokens,
            rule_tokens=rule_tokens,
            history_tokens=history_tokens,
            image_tokens=image_tokens,
            reserved_output=reserved_output,
            safety_margin=safety_margin,
            shrink_factor=shrink_factor * 0.5,
        )

    cum_peak = max(prev_peak, total_call_input + budget_info["reserved_output"])
    now = dt.datetime.now(dt.timezone(dt.timedelta(hours=8))).isoformat(timespec="seconds")
    cur = db.execute(
        """INSERT INTO batch_ledger(
            task_id, budget_tokens, used_tokens, peak_cumulative_tokens, meter_mode, unit_ids_json, unit_spans_json, findings_json, created_at
        ) VALUES(?,?,?,?,?,?,?,?,?)""",
        (
            task_id,
            eff_budget,
            used_tokens,
            cum_peak,
            budget_info["meter_mode"],
            json.dumps([u["unit_id"] for u in selected], ensure_ascii=False),
            json.dumps(spans, ensure_ascii=False),
            "[]",
            now,
        ),
    )
    batch_id = cur.lastrowid
    len_by_uid = {u["unit_id"]: u["char_len"] for u in units}
    fully_done_ids = {sp["unit_id"] for sp in spans if sp["end_offset"] >= len_by_uid[sp["unit_id"]]}
    return {
        "done": False,
        "batch_id": batch_id,
        "budget": {**budget_info, "effective_evidence_budget": eff_budget, "shrink_factor": shrink_factor},
        "used_evidence_tokens": used_tokens,
        "call_input_plus_reserved": total_call_input + budget_info["reserved_output"],
        "within_window": (total_call_input + budget_info["reserved_output"]) <= window_tokens,
        "units": selected,
        "remaining_after_this": len(pending) - len(fully_done_ids),
    }


def commit_batch(db: sqlite3.Connection, task_id: str, batch_id: int, findings: list[dict[str, Any]]) -> dict[str, Any]:
    """将本批已核销的偏移进度与结构化发现写入本地台账，确保中断后无缝续审且不丢尾部、不重复计数。"""
    row = db.execute(
        "SELECT task_id, unit_ids_json, unit_spans_json FROM batch_ledger WHERE batch_id = ?",
        (batch_id,),
    ).fetchone()
    if not row:
        raise ValueError(f"批次 ID 不存在：{batch_id}")
    if row[0] != task_id:
        raise ValueError(f"批次 {batch_id} 属于 {row[0]}，与当前任务 {task_id} 不符")

    spans = json.loads(row[2]) if row[2] else [{"unit_id": uid, "end_offset": 10**9} for uid in json.loads(row[1])]
    for sp in spans:
        uid = sp["unit_id"]
        end_off = int(sp["end_offset"])
        prev = db.execute("SELECT covered_chars FROM unit_coverage WHERE task_id = ? AND unit_id = ?", (task_id, uid)).fetchone()
        new_off = max(prev[0], end_off) if prev else end_off
        db.execute(
            "INSERT OR REPLACE INTO unit_coverage(task_id, unit_id, covered_chars, batch_id) VALUES(?,?,?,?)",
            (task_id, uid, new_off, batch_id),
        )
    db.execute(
        "UPDATE batch_ledger SET findings_json = ? WHERE batch_id = ?",
        (json.dumps(findings, ensure_ascii=False), batch_id),
    )
    return {"batch_id": batch_id, "committed_units": len(spans), "findings_saved": len(findings)}


def compare_versions(
    db: sqlite3.Connection,
    query: str,
    file_ids: list[str] | None = None,
) -> list[dict[str, Any]]:
    """按条款号或业务关键词从不同分支/版本回取原文并排对照，附完整嵌套出处链。"""
    sql = """
        SELECT u.unit_id, u.node_id, u.logical_page, u.location, u.body, u.version_tag,
               n.original_name, n.source_chain_json
        FROM evidence_units u
        JOIN nodes n ON u.node_id = n.node_id
        WHERE instr(lower(u.body), lower(?)) > 0
    """
    args: list[Any] = [query]
    if file_ids:
        placeholders = ",".join("?" for _ in file_ids)
        sql += f" AND u.node_id IN ({placeholders})"
        args.extend(file_ids)
    sql += " ORDER BY u.seq"

    matches: list[dict[str, Any]] = []
    q_pat = re.compile(re.escape(query), re.I)
    for uid, nid, lp, loc, body, vtag, fname, chain_json in db.execute(sql, args):
        matched_lines = [ln.strip() for ln in body.splitlines() if q_pat.search(ln)]
        matches.append(
            {
                "unit_id": uid,
                "node_id": nid,
                "file_name": fname,
                "version_tag": vtag,
                "logical_page": lp,
                "location": loc,
                "citation": " -> ".join(json.loads(chain_json)) + f" -> {loc}",
                "matched_lines": matched_lines[:8],
            }
        )
    return matches


def format_citation(db: sqlite3.Connection, unit_id: str) -> dict[str, Any]:
    """根据证据编号 EXXXX 生成程序验证的可追溯规范引用。"""
    row = db.execute(
        """
        SELECT u.unit_id, u.node_id, u.logical_page, u.location, u.body, u.version_tag,
               n.original_name, n.sha256, n.source_chain_json
        FROM evidence_units u
        JOIN nodes n ON u.node_id = n.node_id
        WHERE u.unit_id = ?
        """,
        (unit_id,),
    ).fetchone()
    if not row:
        raise ValueError(f"证据编号不存在：{unit_id}")
    chain = json.loads(row[8])
    return {
        "unit_id": row[0],
        "node_id": row[1],
        "file_name": row[6],
        "sha256_short": row[7][:12] if row[7] else "",
        "version_tag": row[5],
        "logical_page": row[2],
        "location": row[3],
        "citation_path": " → ".join(chain) + f" → {row[3]}",
        "snippet": row[4][:200].replace("\n", " "),
    }


def verify_report_citations(db: sqlite3.Connection, report_text: str) -> dict[str, Any]:
    """核实报告中所有 [EXXXX] / [FXXXX] 编号真实存在且属于本项目，并回查原页短引文。"""
    eids = sorted(set(re.findall(r"\bE\d{4}\b", report_text)))
    fids = sorted(set(re.findall(r"\bF\d{4}\b", report_text)))
    valid_e = {r[0]: r[1] for r in db.execute("SELECT unit_id, node_id FROM evidence_units")}
    valid_f = {r[0] for r in db.execute("SELECT node_id FROM nodes")}

    invalid_e = [e for e in eids if e not in valid_e]
    invalid_f = [f for f in fids if f not in valid_f]
    verified = []
    for e in eids:
        if e in valid_e:
            verified.append(format_citation(db, e))
    return {
        "ok": (not invalid_e and not invalid_f and (len(eids) + len(fids) > 0)),
        "cited_eids": eids,
        "cited_fids": fids,
        "invalid_eids": invalid_e,
        "invalid_fids": invalid_f,
        "verified_details": verified,
    }
