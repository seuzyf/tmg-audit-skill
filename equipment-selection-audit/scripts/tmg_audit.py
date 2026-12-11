# -*- coding: utf-8 -*-
"""equipment-selection-audit Skill 统一本地 CLI 入口。"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import sqlite3
import sys
from contextlib import closing
from pathlib import Path
from typing import Any

# 确保 UTF-8 控制台输出
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

SCRIPTS_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPTS_DIR.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from budget_batch import commit_batch, compare_versions, coverage_status, format_citation, next_batch, verify_report_citations
from evidence_store import analyze_reply_tables, build_evidence_store
from init_check import install_dependencies, load_rules_default, probe_capabilities, render_init_guide
from mail_timeline import evaluate_timeline

RULES = load_rules_default()
TASKS_BY_ID = {t["id"]: t for t in RULES["tasks"]}
TASK_ORDER = [t["id"] for t in RULES["tasks"]]
LABELS = {m["id"]: m["label"] for m in RULES["materials"]}


def _db_connect(run_dir: Path) -> sqlite3.Connection:
    db_path = run_dir / "evidence.sqlite"
    if not db_path.exists():
        raise FileNotFoundError(f"未找到证据库 {db_path}，请先执行 prepare")
    return sqlite3.connect(db_path)


def _check_freshness(db: sqlite3.Connection) -> None:
    saved_rules_sha = dict(db.execute("SELECT key, value FROM meta")).get("rules_sha256")
    if saved_rules_sha and saved_rules_sha != RULES["rules_sha256"]:
        raise ValueError("规则文件已更新，旧批次结果已失效，请重新 prepare 新批次以避免复用过期结论")


def _assignments_map(db: sqlite3.Connection) -> dict[str, tuple[str, str, int]]:
    return {r[0]: (r[1], r[2], r[3]) for r in db.execute("SELECT node_id, role, basis, is_manual FROM assignments")}


def _missing_required(task_id: str, present_roles: set[str]) -> list[str]:
    return [LABELS[r] for r in TASKS_BY_ID[task_id]["requires"] if r not in present_roles]


def _task_node_ids(db: sqlite3.Connection, task_id: str) -> set[str]:
    """获取某任务允许取证的节点范围：requires + optional + extra_evidence_roles 及它们的所有后代节点。"""
    t = TASKS_BY_ID[task_id]
    target_roles = set(t["requires"]) | set(t.get("optional", [])) | set(t.get("extra_evidence_roles", []))
    amap = _assignments_map(db)
    rows = db.execute("SELECT node_id, parent_id FROM nodes").fetchall()
    children: dict[str | None, list[str]] = {}
    for nid, pid in rows:
        children.setdefault(pid, []).append(nid)

    seeds = {nid for nid, (role, _, _) in amap.items() if role in target_roles}
    # 若某任务涉及邮件/应答但邮件作为未归类容器节点内嵌在父材料下，一并向下展开
    scope: set[str] = set()
    stack = list(seeds)
    while stack:
        cur = stack.pop()
        if cur in scope:
            continue
        scope.add(cur)
        stack.extend(children.get(cur, []))
    return scope


def _build_precheck_markdown(db: sqlite3.Connection, inventory: dict[str, Any]) -> str:
    amap = _assignments_map(db)
    present_roles = {role for role, _, _ in amap.values()}
    queued = {r[0]: r[1] for r in db.execute("SELECT task_id, partial FROM task_queue")}
    done_tasks = {r[0]: r[1] for r in db.execute("SELECT task_id, verdict FROM task_results")}

    lines = [
        "# TMG 材料预检与可触发检查清单",
        "",
        "## 一、已识别材料与文件节点摘要",
        "",
        "| 节点编号 | 文件名 | 真实格式 | 归类材料 | 识别依据 | 状态/备注 |",
        "|:---|:---|:---:|:---|:---|:---|",
    ]
    for n in inventory["nodes"]:
        nid = n["node_id"]
        if n["role_kind"] == "attachment_icon":
            continue
        role_id, basis, is_manual = amap.get(nid, (None, "", 0))
        role_lbl = LABELS.get(role_id, "未归类") if role_id else "未归类"
        if is_manual:
            basis = f"人工指定({basis})"
        note = n.get("error_reason") or ("同内容复用 " + n["content_reused_from"] if n.get("content_reused_from") else "正常可读")
        lines.append(f"| {nid} | {n['original_name']} | {n['detected_format']} | {role_lbl} | {basis or '—'} | {note} |")

    # 扫描页/OCR 提示、损坏件、仅被提及清单
    unreadable = [a for a in inventory["attachments_audit"] if a["state"] == "存在但未读"]
    mentioned_only = [a for a in inventory["attachments_audit"] if a["state"] == "仅被提及"]
    if unreadable or mentioned_only:
        lines += ["", "## 二、异常文件与缺失引用提示", ""]
        for u in unreadable:
            lines.append(f"- **存在但未读** [{u['node_id']}] `{u['name']}`：{u['reason']}（路径：`{u['source_chain']}`）")
        for m in mentioned_only:
            lines.append(f"- **仅被提及未附原件** `{m['name']}`：{m['reason']}")

    lines += [
        "",
        "## 三、14 项检查启动评估表",
        "",
        "| 检查项 | 能否启动 | 已识别的必需材料 | 缺件或可判定范围 |",
        "|:---|:---:|:---|:---|",
    ]
    for tid in TASK_ORDER:
        t = TASKS_BY_ID[tid]
        req_labels = [LABELS[r] for r in t["requires"]]
        found_reqs = [LABELS[r] for r in t["requires"] if r in present_roles]
        miss_reqs = _missing_required(tid, present_roles)
        opt_missing = [LABELS[o] for o in t.get("optional", []) if o not in present_roles]

        if not miss_reqs:
            can_start = "✅ 可启动"
            if tid in done_tasks:
                can_start = f"✅ 已完成（{done_tasks[tid]}）"
            elif tid in queued:
                can_start = "✅ 已入队就绪"
            scope_note = "必需材料齐备"
            if opt_missing:
                scope_note += f"；缺可选材料（仅影响对应子结论）：{'、'.join(opt_missing)}"
        else:
            if tid in queued and queued[tid]:
                can_start = "🟡 部分审核"
                scope_note = f"缺少：{'、'.join(miss_reqs)}（用户要求部分审核，仅输出可判定子项并标注缺口）"
            else:
                can_start = "⏸️ 暂缺材料"
                scope_note = f"缺少必需材料：{'、'.join(miss_reqs)}"
        lines.append(f"| {t['name']} (`{tid}`) | {can_start} | {'、'.join(found_reqs) if found_reqs else '无'} | {scope_note} |")

    return "\n".join(lines)


def _plan_queue(db: sqlite3.Connection, assign_args: list[str], only: list[str] | None, partial: bool) -> None:
    if db.execute("SELECT COUNT(*) FROM task_results").fetchone()[0] > 0 and (assign_args or only):
        # 仅对未完成的重新排队，若更改归类则报错
        if assign_args:
            raise ValueError("当前批次已有已完成检查结果，修改材料归类请新建审核目录或清理后复审")

    valid_roles = set(LABELS.keys()) | {"unknown"}
    for item in assign_args:
        nid, sep, role = item.partition("=")
        if not sep or role not in valid_roles:
            raise ValueError(f"无效归类参数 {item}，格式应为 F0001=材料ID（或 unknown）")
        exists = db.execute("SELECT 1 FROM nodes WHERE node_id = ?", (nid,)).fetchone()
        if not exists:
            raise ValueError(f"节点编号不存在：{nid}")
        if role == "unknown":
            db.execute("DELETE FROM assignments WHERE node_id = ?", (nid,))
        else:
            db.execute("INSERT OR REPLACE INTO assignments VALUES(?,?,?,1)", (nid, role, "人工按编号指定"))

    present_roles = {r[0] for r in db.execute("SELECT role FROM assignments")}
    db.execute("DELETE FROM task_queue")
    for pos, tid in enumerate(TASK_ORDER):
        if only and tid not in only:
            continue
        miss = _missing_required(tid, present_roles)
        if not miss or (partial and only):
            db.execute("INSERT INTO task_queue(position, task_id, partial) VALUES(?,?,?)", (pos, tid, 1 if miss else 0))


def _current_task(db: sqlite3.Connection) -> str | None:
    row = db.execute(
        "SELECT task_id FROM task_queue WHERE task_id NOT IN (SELECT task_id FROM task_results) ORDER BY position LIMIT 1"
    ).fetchone()
    return row[0] if row else None


def _cmd_init(opts: argparse.Namespace) -> None:
    install_res = None
    if opts.install_deps:
        install_res = install_dependencies(SKILL_ROOT / "requirements.txt")
    caps = probe_capabilities()
    if opts.json:
        print(
            json.dumps(
                {
                    "install_result": install_res,
                    "capabilities": caps,
                    "materials": RULES["materials"],
                    "tasks": [{"id": t["id"], "name": t["name"], "requires": t["requires"]} for t in RULES["tasks"]],
                },
                ensure_ascii=False,
                indent=2,
            )
        )
    else:
        print(render_init_guide(RULES, caps, install_result=install_res))


def _cmd_prepare(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    inputs = [Path(p) for p in opts.inputs]
    inventory = build_evidence_store(run_dir, inputs, RULES)
    with closing(_db_connect(run_dir)) as db, db:
        if opts.org_domain:
            db.execute("INSERT OR REPLACE INTO meta VALUES('org_domains', ?)", (json.dumps(opts.org_domain, ensure_ascii=False),))
        _plan_queue(db, opts.assign or [], opts.only, opts.partial)
        precheck_md = _build_precheck_markdown(db, inventory)
        (run_dir / "预检.md").write_text(precheck_md, encoding="utf-8")

        # 导出附件清单
        att_lines = [
            "# 可追溯附件清单（三态核对）",
            "",
            "| 节点编号 | 名称 | 格式 | 状态 | SHA256 | 来源路径 | 说明 |",
            "|:---|:---|:---:|:---:|:---|:---|:---|",
        ]
        for a in inventory["attachments_audit"]:
            att_lines.append(
                f"| {a['node_id']} | {a['name']} | {a['format']} | {a['state']} | {a['sha256'] or '—'} | {a['source_chain']} | {a['reason'] or '—'} |"
            )
        (run_dir / "附件清单.md").write_text("\n".join(att_lines), encoding="utf-8")
        print(precheck_md)


def _cmd_status(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    inventory = json.loads((run_dir / "inventory.json").read_text("utf-8"))
    with closing(_db_connect(run_dir)) as db:
        _check_freshness(db)
        print(_build_precheck_markdown(db, inventory))
        cur = _current_task(db)
        print(f"\n当前待审任务：{cur or '无（队列已全部完成或空队列）'}")


def _cmd_plan(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    inventory = json.loads((run_dir / "inventory.json").read_text("utf-8"))
    with closing(_db_connect(run_dir)) as db, db:
        _check_freshness(db)
        _plan_queue(db, opts.assign or [], opts.only, opts.partial)
        md = _build_precheck_markdown(db, inventory)
        (run_dir / "预检.md").write_text(md, encoding="utf-8")
        print(md)


def _cmd_inspect(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    with closing(_db_connect(run_dir)) as db:
        _check_freshness(db)
        row = db.execute(
            "SELECT node_id, original_name, detected_format, status, error_reason, source_chain_json FROM nodes WHERE node_id = ?",
            (opts.file,),
        ).fetchone()
        if not row:
            raise ValueError(f"未找到节点 {opts.file}")
        children = db.execute(
            "SELECT node_id, original_name, detected_format, logical_page, role_kind, status FROM nodes WHERE parent_id = ? ORDER BY node_id",
            (opts.file,),
        ).fetchall()
        units = db.execute(
            "SELECT unit_id, location, body FROM evidence_units WHERE node_id = ? ORDER BY seq LIMIT 10",
            (opts.file,),
        ).fetchall()
        out = {
            "node_id": row[0],
            "name": row[1],
            "format": row[2],
            "status": row[3],
            "error_reason": row[4],
            "source_chain": json.loads(row[5]),
            "direct_children": [
                {"node_id": c[0], "name": c[1], "format": c[2], "logical_page": c[3], "role_kind": c[4], "status": c[5]}
                for c in children
            ],
            "evidence_units_preview": [{"unit_id": u[0], "location": u[1], "snippet": u[2][:400]} for u in units],
        }
        print(json.dumps(out, ensure_ascii=False, indent=2))


def _cmd_next(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    with closing(_db_connect(run_dir)) as db:
        _check_freshness(db)
        tid = _current_task(db)
        if not tid:
            print(json.dumps({"done": True, "message": "队列已全部完成，可执行 report 生成最终报告"}, ensure_ascii=False))
            return
        t = TASKS_BY_ID[tid]
        scope_ids = _task_node_ids(db, tid)
        cov = coverage_status(db, tid, scope_ids)
        present_roles = {r[0] for r in db.execute("SELECT role FROM assignments")}
        miss_req = _missing_required(tid, present_roles)
        miss_opt = [LABELS[o] for o in t.get("optional", []) if o not in present_roles]

        benchmark_notice = ""
        if tid == "supplier_reply_compliance" and (
            "technical_standard" not in present_roles and "requirement_review" not in present_roles
        ):
            benchmark_notice = "由于缺少比对基准，本次仅对应答文件本身做形式审查"

        missing_required_notice = ""
        if miss_req:
            missing_required_notice = (
                "本次审核缺少以下必需材料，请在报告第一节单列「本次审核缺失的材料清单」并说明对结论的具体影响："
                + "、".join(miss_req)
            )

        payload = {
            "done": False,
            "task_id": tid,
            "name": t["name"],
            "hint": t.get("hint", ""),
            "requires": t["requires"],
            "optional": t.get("optional", []),
            "extra_evidence_roles": t.get("extra_evidence_roles", []),
            "missing_required": miss_req,
            "missing_optional": miss_opt,
            "missing_required_notice": missing_required_notice,
            "benchmark_notice": benchmark_notice,
            "scope_nodes": sorted(scope_ids),
            "coverage": cov,
            "rule": {
                "id": t["id"],
                "name": t["name"],
                "hint": t.get("hint", ""),
                "requires": t["requires"],
                "optional": t.get("optional", []),
                "sections": t["sections"],
                "inputs": t["inputs"],
                "tail": t["tail"],
            },
            "special_policies": RULES.get("special_policies", {}),
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))


def _cmd_rule(opts: argparse.Namespace) -> None:
    t = TASKS_BY_ID[opts.task]
    if opts.raw:
        parts = [
            t["sections"]["role"],
            t["sections"]["rules"],
            t["sections"]["output"],
            t.get("tail", ""),
        ]
        print("\n\n---\n\n".join(p for p in parts if p))
        return
    print(
        json.dumps(
            {
                "id": t["id"],
                "name": t["name"],
                "hint": t.get("hint", ""),
                "requires": t["requires"],
                "optional": t.get("optional", []),
                "extra_evidence_roles": t.get("extra_evidence_roles", []),
                "sections": t["sections"],
                "inputs": t["inputs"],
                "tail": t.get("tail", ""),
            },
            ensure_ascii=False,
            indent=2,
        )
    )


def _cmd_batch(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    with closing(_db_connect(run_dir)) as db, db:
        _check_freshness(db)
        tid = opts.task or _current_task(db)
        if not tid:
            raise ValueError("当前无待执行任务")
        scope_ids = _task_node_ids(db, tid)
        res = next_batch(
            db,
            tid,
            scope_ids,
            window_tokens=opts.window,
            reserved_output=opts.reserved,
            shrink_factor=(0.5 if opts.shrink else 1.0),
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))


def _cmd_commit_batch(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    findings = json.loads(opts.findings.read_text("utf-8-sig")) if opts.findings else []
    with closing(_db_connect(run_dir)) as db, db:
        _check_freshness(db)
        tid = opts.task or _current_task(db)
        if not tid:
            raise ValueError("当前无待执行任务")
        res = commit_batch(db, tid, opts.batch_id, findings)
        scope_ids = _task_node_ids(db, tid)
        res["coverage"] = coverage_status(db, tid, scope_ids)
        print(json.dumps(res, ensure_ascii=False, indent=2))


def _cmd_compare(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    with closing(_db_connect(run_dir)) as db:
        _check_freshness(db)
        res = compare_versions(db, opts.query, opts.files)
        print(json.dumps(res, ensure_ascii=False, indent=2))


def _cmd_timeline(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    with closing(_db_connect(run_dir)) as db:
        _check_freshness(db)
        meta = dict(db.execute("SELECT key, value FROM meta"))
        org_domains = opts.org_domain or (json.loads(meta["org_domains"]) if "org_domains" in meta else None)
        doc_cands = json.loads(meta.get("doc_time_candidates", "[]"))
        rows = db.execute(
            """SELECT node_id, segment_seq, quote_depth, is_quote_only, line_range, from_addr, to_addr,
                      subject, raw_time, utc8_time, date_only, original_tz, tz_assumption,
                      sender_domain, action, action_quote, projects_json, versions_json, mentioned_json, body
               FROM mail_segments ORDER BY seg_id"""
        ).fetchall()
        segs: list[dict[str, Any]] = []
        for r in rows:
            segs.append(
                {
                    "node_id": r[0],
                    "segment_seq": r[1],
                    "quote_depth": r[2],
                    "is_quote_only": bool(r[3]),
                    "line_range": r[4],
                    "from": r[5],
                    "to": r[6],
                    "subject": r[7],
                    "raw_time": r[8],
                    "utc8_time": r[9],
                    "date_only": bool(r[10]),
                    "original_tz": r[11],
                    "tz_assumption": r[12],
                    "sender_domain": r[13],
                    "action": r[14],
                    "action_quote": r[15],
                    "projects": json.loads(r[16]),
                    "versions": json.loads(r[17]),
                    "mentioned_attachments": json.loads(r[18]),
                    "body": r[19],
                    "recipient_domains": sorted({a.split("@", 1)[1] for a in (r[6] or "").lower().replace(";", ",").split(",") if "@" in a}),
                }
            )
        result = evaluate_timeline(segs, doc_cands, project_filter=opts.project, org_domains=org_domains)
        print(json.dumps(result, ensure_ascii=False, indent=2))


def _cmd_table_check(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    with closing(_db_connect(run_dir)) as db:
        _check_freshness(db)
        res = analyze_reply_tables(db, opts.files)
        print(json.dumps(res, ensure_ascii=False, indent=2))


def _cmd_cite(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    with closing(_db_connect(run_dir)) as db:
        _check_freshness(db)
        print(json.dumps(format_citation(db, opts.eid), ensure_ascii=False, indent=2))


def _cmd_record(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    body = opts.body.read_text("utf-8-sig").strip()
    if not body:
        raise ValueError("待提交的单项审核报告为空")
    with closing(_db_connect(run_dir)) as db, db:
        _check_freshness(db)
        cur = _current_task(db)
        if cur != opts.task:
            raise ValueError(f"当前待执行任务为 {cur}，与提交的 {opts.task} 不一致")
        present_roles = {r[0] for r in db.execute("SELECT role FROM assignments")}
        if opts.verdict == "通过" and _missing_required(opts.task, present_roles):
            raise ValueError("缺少必需材料时禁止将结论记录为“通过”")

        # 核实报告中引用的 [EXXXX] / [FXXXX] 编号是否全部真实存在
        check = verify_report_citations(db, body)
        if check["invalid_eids"] or check["invalid_fids"]:
            raise ValueError(f"报告包含不存在的证据编号：E={check['invalid_eids']}, F={check['invalid_fids']}")

        now = dt.datetime.now(dt.timezone(dt.timedelta(hours=8))).isoformat(timespec="seconds")
        db.execute("INSERT OR REPLACE INTO task_results VALUES(?,?,?,?)", (opts.task, opts.verdict, body, now))
        rdir = run_dir / "reports"
        rdir.mkdir(exist_ok=True)
        (rdir / f"{opts.task}.md").write_text(f"# {TASKS_BY_ID[opts.task]['name']} · {opts.verdict}\n\n{body}\n", encoding="utf-8")
        print(json.dumps({"recorded": opts.task, "verdict": opts.verdict, "citations_verified": len(check["verified_details"])}, ensure_ascii=False))


def _cmd_verify_report(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    with closing(_db_connect(run_dir)) as db:
        _check_freshness(db)
        results = db.execute("SELECT task_id, verdict, body FROM task_results").fetchall()
        report_file = run_dir / "审核报告.md"
        checks: list[dict[str, Any]] = []
        for tid, verdict, body in results:
            c = verify_report_citations(db, body)
            checks.append({"task_id": tid, "verdict": verdict, **c})
        if report_file.exists():
            c_main = verify_report_citations(db, report_file.read_text("utf-8"))
            checks.append({"task_id": "__TOTAL_REPORT__", **c_main})
        print(json.dumps({"verified_count": len(checks), "details": checks}, ensure_ascii=False, indent=2))


def _cmd_report(opts: argparse.Namespace) -> None:
    run_dir = opts.run.resolve()
    inventory = json.loads((run_dir / "inventory.json").read_text("utf-8"))
    with closing(_db_connect(run_dir)) as db:
        _check_freshness(db)
        pending = _current_task(db)
        if pending and not opts.allow_incomplete:
            raise ValueError(f"尚有未完成队列任务 {pending}，若需提前导出阶段性报告请加 --allow-incomplete")

        precheck = _build_precheck_markdown(db, inventory)
        (run_dir / "预检.md").write_text(precheck, encoding="utf-8")

        executed = db.execute(
            """SELECT q.task_id, q.partial, r.verdict, r.body
               FROM task_queue q LEFT JOIN task_results r ON q.task_id = r.task_id
               ORDER BY q.position"""
        ).fetchall()
        executed_map = {r[0]: r for r in executed}

        sections = [
            "# 设备选型流程遵从性审核总报告",
            "",
            precheck,
            "",
            "## 四、执行范围与异常/未触发汇总",
            "",
            "| 序号 | 检查项 | 执行状态 | 结论等级 | 未执行/受限说明 |",
            "|:---:|:---|:---:|:---:|:---|",
        ]
        present_roles = {r[0] for r in db.execute("SELECT role FROM assignments")}
        for idx, tid in enumerate(TASK_ORDER, 1):
            t = TASKS_BY_ID[tid]
            if tid in executed_map:
                _, partial, verdict, _ = executed_map[tid]
                if verdict:
                    st = "部分执行" if partial else "已执行"
                    note = "存在缺件，已标注受限子结论" if partial else "已完成全量核销"
                    sections.append(f"| {idx} | {t['name']} | {st} | {verdict} | {note} |")
                else:
                    sections.append(f"| {idx} | {t['name']} | 待续审（未执行） | 未执行 | 已入队但尚未提交结论 |")
            else:
                miss = _missing_required(tid, present_roles)
                reason = f"缺必需材料：{'、'.join(miss)}" if miss else "未在本次选择范围中"
                sections.append(f"| {idx} | {t['name']} | 未触发 | — | {reason} |")

        sections += ["", "## 五、已执行单项审核报告", ""]
        rdir = run_dir / "reports"
        rdir.mkdir(exist_ok=True)
        for tid, partial, verdict, body in executed:
            if verdict and body:
                tname = TASKS_BY_ID[tid]["name"]
                sections += [f"### {tname} · {verdict}", "", body, ""]
                (rdir / f"{tid}.md").write_text(f"# {tname} · {verdict}\n\n{body}\n", encoding="utf-8")

        if not any(r[2] for r in executed):
            sections.append("本次无可判定的已完成检查项，请根据预检表补充对应必需材料或调整检查范围。")

        sections += ["", "## 六、可追溯附件清单路径", "", f"- 详细清单见同目录 `附件清单.md` 与 `inventory.json`（共记录 {len(inventory['nodes'])} 个文件节点）。"]
        out_path = run_dir / "审核报告.md"
        out_path.write_text("\n".join(sections), encoding="utf-8")
        print(str(out_path))


def main() -> None:
    parser = argparse.ArgumentParser(description="设备选型流程遵从性审核 Skill 本地 CLI")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_init = sub.add_parser("init", help="初始化检查运行环境与依赖状态，并输出中文首次使用引导")
    p_init.add_argument("--json", action="store_true")
    p_init.add_argument("--install-deps", action="store_true", help="自动通过 pip 安装 requirements.txt 依赖并复检")

    p_prep = sub.add_parser("prepare", help="只读遍历输入材料、构建本地证据库并预检")
    p_prep.add_argument("inputs", nargs="+")
    p_prep.add_argument("--run", required=True, type=Path)
    p_prep.add_argument("--assign", action="append", default=[])
    p_prep.add_argument("--only", nargs="+", choices=TASK_ORDER)
    p_prep.add_argument("--partial", action="store_true")
    p_prep.add_argument("--org-domain", action="append", default=[])

    p_stat = sub.add_parser("status", help="查看当前批次预检表与断点状态")
    p_stat.add_argument("--run", required=True, type=Path)

    p_plan = sub.add_parser("plan", help="人工修正材料归类或调整执行范围")
    p_plan.add_argument("--run", required=True, type=Path)
    p_plan.add_argument("--assign", action="append", default=[])
    p_plan.add_argument("--only", nargs="+", choices=TASK_ORDER)
    p_plan.add_argument("--partial", action="store_true")

    p_insp = sub.add_parser("inspect", help="查看单个节点摘要与子对象索引")
    p_insp.add_argument("--run", required=True, type=Path)
    p_insp.add_argument("--file", required=True)

    p_next = sub.add_parser("next", help="获取当前待执行检查项与完整规则")
    p_next.add_argument("--run", required=True, type=Path)

    p_rule = sub.add_parser("rule", help="输出指定检查项与源码完全一致的完整规则")
    p_rule.add_argument("--task", choices=TASK_ORDER, required=True)
    p_rule.add_argument("--raw", action="store_true")

    p_batch = sub.add_parser("batch", help="按上下文预算取出下一批未核销证据")
    p_batch.add_argument("--run", required=True, type=Path)
    p_batch.add_argument("--task", choices=TASK_ORDER)
    p_batch.add_argument("--window", type=int, default=24000)
    p_batch.add_argument("--reserved", type=int, default=3000)
    p_batch.add_argument("--shrink", action="store_true")

    p_commit = sub.add_parser("commit-batch", help="持久化当前批核销状态与中间发现")
    p_commit.add_argument("--run", required=True, type=Path)
    p_commit.add_argument("--task", choices=TASK_ORDER)
    p_commit.add_argument("--batch-id", required=True, type=int)
    p_commit.add_argument("--findings", type=Path)

    p_cmp = sub.add_parser("compare", help="按关键词/条款号跨分支回取原文并排对照")
    p_cmp.add_argument("--run", required=True, type=Path)
    p_cmp.add_argument("--query", required=True)
    p_cmp.add_argument("--files", nargs="+")

    p_tl = sub.add_parser("timeline", help="输出结构化邮件消息段、五节点时间轴与排除候选")
    p_tl.add_argument("--run", required=True, type=Path)
    p_tl.add_argument("--project")
    p_tl.add_argument("--org-domain", action="append", default=[])

    p_tbl = sub.add_parser("table-check", help="确定性核销供应商应答表矩阵、空白格与数值差额")
    p_tbl.add_argument("--run", required=True, type=Path)
    p_tbl.add_argument("--files", nargs="+")

    p_cite = sub.add_parser("cite", help="根据证据编号 EXXXX 生成嵌套溯源引用")
    p_cite.add_argument("--run", required=True, type=Path)
    p_cite.add_argument("--eid", required=True)

    p_rec = sub.add_parser("record", help="校验证据编号并落盘当前检查项结果")
    p_rec.add_argument("--run", required=True, type=Path)
    p_rec.add_argument("--task", choices=TASK_ORDER, required=True)
    p_rec.add_argument("--verdict", choices=["通过", "异常", "存疑", "证据不足", "不适用"], required=True)
    p_rec.add_argument("--body", required=True, type=Path)

    p_ver = sub.add_parser("verify-report", help="反查已生成报告中的所有证据编号")
    p_ver.add_argument("--run", required=True, type=Path)

    p_rep = sub.add_parser("report", help="汇总导出中文预检表、总报告与单项报告")
    p_rep.add_argument("--run", required=True, type=Path)
    p_rep.add_argument("--allow-incomplete", action="store_true")

    opts = parser.parse_args()
    dispatch = {
        "init": _cmd_init,
        "prepare": _cmd_prepare,
        "status": _cmd_status,
        "plan": _cmd_plan,
        "inspect": _cmd_inspect,
        "next": _cmd_next,
        "rule": _cmd_rule,
        "batch": _cmd_batch,
        "commit-batch": _cmd_commit_batch,
        "compare": _cmd_compare,
        "timeline": _cmd_timeline,
        "table-check": _cmd_table_check,
        "cite": _cmd_cite,
        "record": _cmd_record,
        "verify-report": _cmd_verify_report,
        "report": _cmd_report,
    }
    dispatch[opts.cmd](opts)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        sys.exit(f"[ERROR] {exc}")
