# -*- coding: utf-8 -*-
"""从 llmv2 源码导入并校验统一 TMG 审核规则（兼容 timeline_check.json json 与 timeline_check.json）。"""
from __future__ import annotations

import argparse
import ast
import hashlib
import json
import re
import sys
from pathlib import Path
from typing import Any


COMPLIANCE_TERM_MAP = [
    ("流程合规", "流程遵从性"),
    ("技术合规", "流程遵从性"),
    ("合规性", "流程遵从性"),
    ("是否合规", "是否满足流程遵从性"),
    ("筛选规则合规", "筛选规则满足流程遵从性"),
    ("时间顺序合规", "时间顺序满足流程遵从性"),
    ("完全合规声明", "完全满足流程遵从性声明"),
    ("合规总报告", "流程遵从性总报告"),
    ("合规审核", "流程遵从性审核"),
    ("合规审查", "流程遵从性审查"),
    ("合规判定", "流程遵从性判定"),
    ("合规核销", "流程遵从性核销"),
    ("合规", "流程遵从性"),
]


def normalize_compliance_terms(text: str) -> str:
    """将业务文本中的“合规”平滑替换为“流程遵从性”（保护“整合规则”等跨词组合不被误伤）。"""
    if not text:
        return text
    protected = text.replace("整合规则", "__PROTECTED_MERGE_RULE__")
    for src, dst in COMPLIANCE_TERM_MAP:
        protected = protected.replace(src, dst)
    return protected.replace("__PROTECTED_MERGE_RULE__", "整合规则")


def parse_materials_ts(path: Path) -> list[dict[str, Any]]:
    """解析 src/config/materials.ts 中的 9 类材料定义。"""
    text = path.read_text("utf-8")
    m = re.search(r"export const MATERIALS\s*:\s*MaterialDef\[\]\s*=\s*\[(.*?)\];", text, re.S)
    if not m:
        raise ValueError(f"无法在 {path} 中定位 MATERIALS 定义")
    body = m.group(1)
    items: list[dict[str, Any]] = []
    for block in re.findall(r"\{([^{}]+)\}", body, re.S):
        entry: dict[str, Any] = {}
        for key in ("id", "label", "short", "desc", "accept"):
            km = re.search(rf"\b{key}\s*:\s*'([^']*)'", block)
            if km:
                entry[key] = km.group(1)
        im = re.search(r"\bisImage\s*:\s*(true|false)", block)
        if im:
            entry["isImage"] = im.group(1) == "true"
        if "id" in entry and "label" in entry:
            items.append(entry)
    if len(items) != 9:
        raise ValueError(f"材料类别数量异常：期望 9 类，实际解析 {len(items)} 类")
    return items


def parse_task_defs_ts(path: Path) -> list[dict[str, Any]]:
    """解析 src/config/auditTaskDefs.ts 中的 14 项审核任务顺序与启动依赖。"""
    text = path.read_text("utf-8")
    m = re.search(r"export const AUDIT_TASK_DEFS\s*:\s*AuditTaskDef\[\]\s*=\s*\[(.*)\];", text, re.S)
    if not m:
        raise ValueError(f"无法在 {path} 中定位 AUDIT_TASK_DEFS 定义")
    body = m.group(1)
    records = re.findall(r"\{(.*?)\n\s*\},?", body, re.S)
    tasks: list[dict[str, Any]] = []
    for rec in records:
        if "id:" not in rec:
            continue
        id_m = re.search(r"\bid\s*:\s*'([^']+)'", rec)
        name_m = re.search(r"\bname\s*:\s*'([^']+)'", rec)
        hint_m = re.search(r"\bhint\s*:\s*'([^']+)'", rec)
        req_m = re.search(r"\brequires\s*:\s*(\[[^\]]*\])", rec, re.S)
        opt_m = re.search(r"\boptional\s*:\s*(\[[^\]]*\])", rec, re.S)
        if not (id_m and name_m and req_m):
            continue
        requires = ast.literal_eval(req_m.group(1))
        optional = ast.literal_eval(opt_m.group(1)) if opt_m else []
        tasks.append(
            {
                "id": id_m.group(1),
                "name": name_m.group(1),
                "hint": hint_m.group(1) if hint_m else "",
                "requires": requires,
                "optional": optional,
            }
        )
    if len(tasks) != 14:
        raise ValueError(f"任务数量异常：期望 14 项，实际解析 {len(tasks)} 项")
    return tasks


def load_task_jsons(audit_tasks_dir: Path) -> dict[str, dict[str, Any]]:
    """加载 src/audit_tasks/*.json（兼容 'timeline_check.json json'），忽略 txt 等无关文件。"""
    loaded: dict[str, dict[str, Any]] = {}
    for file in sorted(audit_tasks_dir.iterdir()):
        if not file.is_file():
            continue
        # 显式跳过 prompt copy.txt 等非规则 JSON 文件
        if file.name.lower() in {"prompt copy.txt", "prompt.txt"}:
            continue
        is_rule_json = file.suffix.lower() == ".json" or file.name.lower() == "timeline_check.json json"
        if not is_rule_json:
            continue
        data = json.loads(file.read_text("utf-8-sig"))
        task_id = data.get("id")
        if not task_id or not isinstance(task_id, str):
            raise ValueError(f"规则文件缺少有效 id 字段：{file.name}")
        if task_id in loaded:
            raise ValueError(f"规则 id 重复：{task_id}（冲突文件：{file.name}）")
        data["_source_file"] = file.name
        loaded[task_id] = data
    return loaded


def build_and_verify(llmv2_root: Path, out_path: Path | None = None) -> dict[str, Any]:
    """构建并严格校验统一规则数据结构。"""
    materials = parse_materials_ts(llmv2_root / "src" / "config" / "materials.ts")
    material_ids = {m["id"] for m in materials}
    task_defs = parse_task_defs_ts(llmv2_root / "src" / "config" / "auditTaskDefs.ts")
    task_jsons = load_task_jsons(llmv2_root / "src" / "audit_tasks")

    if len(task_jsons) != 14:
        raise ValueError(f"JSON 规则数异常：期望 14 项，实际加载 {len(task_jsons)} 项")

    def_ids = [t["id"] for t in task_defs]
    if len(set(def_ids)) != 14:
        raise ValueError("auditTaskDefs.ts 中存在重复任务 id")
    if set(def_ids) != set(task_jsons.keys()):
        missing_json = sorted(set(def_ids) - set(task_jsons.keys()))
        extra_json = sorted(set(task_jsons.keys()) - set(def_ids))
        raise ValueError(f"任务 ID 与 JSON 不一一对应：缺 JSON={missing_json}，多余 JSON={extra_json}")

    # 附加取证与业务口径（不改变 requires 启动门槛）
    extra_evidence_map = {
        "timeline_check": ["supplier_reply_mail"],
        "standard_change_check": ["supplier_reply_mail", "review_meeting_minutes"],
    }

    unified_tasks: list[dict[str, Any]] = []
    for tdef in task_defs:
        tid = tdef["id"]
        tjson = task_jsons[tid]
        json_req = [i["id"] for i in tjson.get("inputs", []) if i.get("required") is True]
        json_opt = [i["id"] for i in tjson.get("inputs", []) if not i.get("required")]

        if json_req != tdef["requires"]:
            raise ValueError(f"{tid} 的 required 不一致：ts={tdef['requires']} vs json={json_req}")
        if json_opt != tdef["optional"]:
            raise ValueError(f"{tid} 的 optional 不一致：ts={tdef['optional']} vs json={json_opt}")
        for mid in json_req + json_opt:
            if mid not in material_ids:
                raise ValueError(f"{tid} 引用了未定义材料 ID：{mid}")

        norm_sections = {k: normalize_compliance_terms(v) for k, v in tjson["sections"].items()}
        task_entry = {
            "id": tid,
            "name": normalize_compliance_terms(tdef["name"]),
            "hint": normalize_compliance_terms(tdef["hint"]),
            "requires": tdef["requires"],
            "optional": tdef["optional"],
            "extra_evidence_roles": extra_evidence_map.get(tid, []),
            "source_json": "timeline_check.json" if tid == "timeline_check" else tjson["_source_file"],
            "sections": norm_sections,
            "inputs": tjson["inputs"],
            "tail": normalize_compliance_terms(tjson.get("tail", "")),
        }
        unified_tasks.append(task_entry)

    special_policies = {
        "org_domains_default": ["huawei.com"],
        "rule_version": "llmv2-unified-v1",
        "timeline_nodes": [
            {"seq": 1, "id": "tech_standard_sign", "label": "技术标准会签", "source_role": "technical_standard"},
            {"seq": 2, "id": "standard_review_meeting", "label": "技术标准评审会议", "source_role": "review_meeting_minutes"},
            {"seq": 3, "id": "huawei_earliest_send", "label": "华为邮箱最早向供应商发送本项目技术应答材料", "source_role": "supplier_reply_mail"},
            {"seq": 4, "id": "eval_report_earliest_sign", "label": "技术评估报告会签日志最早评审", "source_role": "evaluation_sign_log"},
            {"seq": 5, "id": "tmg_review_meeting", "label": "TMG 评审会议", "source_role": "tmg_review_minutes"},
        ],
        "exclusive_risk_tiers_cny": [
            {"min_exclusive": 50000, "max_inclusive": 300000, "approver": "直接主管"},
            {"min_exclusive": 300000, "max_inclusive": 1000000, "approver": "四级主管"},
            {"min_exclusive": 1000000, "max_inclusive": 5000000, "approver": "三级主管"},
            {"min_exclusive": 5000000, "max_inclusive": None, "approver": "二级主管"},
        ],
        "supplier_reply_priority": ["D", "C", "B", "A"],
    }

    payload: dict[str, Any] = {
        "schema_version": "1.0.0",
        "rule_version": "llmv2-unified-v1",
        "term_policy": "全部审核术语已统一为“流程遵从性”口径（保留原14项任务结构、检查点与异常阈值）",
        "source_mapping": {
            "materials": "src/config/materials.ts",
            "task_defs": "src/config/auditTaskDefs.ts",
            "task_jsons": "src/audit_tasks/*.json (排除 prompt copy.txt 与 src/equipment_audit/prompt.txt)",
        },
        "materials": materials,
        "tasks": unified_tasks,
        "special_policies": special_policies,
    }
    canonical = json.dumps(payload, ensure_ascii=False, sort_keys=True).encode("utf-8")
    payload["rules_sha256"] = hashlib.sha256(canonical).hexdigest()

    if out_path is not None:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload


def verify_rules_file(rules_path: Path) -> dict[str, Any]:
    """独立校验随包 tmg_rules.json 的完整性与唯一性。"""
    data = json.loads(rules_path.read_text("utf-8"))
    materials = data.get("materials", [])
    tasks = data.get("tasks", [])
    if len(materials) != 9:
        raise ValueError(f"材料类别数量不是 9：{len(materials)}")
    if len(tasks) != 14:
        raise ValueError(f"检查任务数量不是 14：{len(tasks)}")
    mids = {m["id"] for m in materials}
    tids = [t["id"] for t in tasks]
    if len(set(tids)) != 14:
        raise ValueError("规则任务 id 不唯一")
    for t in tasks:
        req = [i["id"] for i in t.get("inputs", []) if i.get("required") is True]
        opt = [i["id"] for i in t.get("inputs", []) if not i.get("required")]
        if req != t.get("requires"):
            raise ValueError(f"{t['id']} requires 与 inputs 不一致")
        if opt != t.get("optional", []):
            raise ValueError(f"{t['id']} optional 与 inputs 不一致")
        for mid in req + opt + t.get("extra_evidence_roles", []):
            if mid not in mids:
                raise ValueError(f"{t['id']} 引用未知材料 {mid}")
        for sec in ("role", "rules", "output"):
            if not t.get("sections", {}).get(sec):
                raise ValueError(f"{t['id']} 缺少 sections.{sec}")
    return data


def main() -> None:
    parser = argparse.ArgumentParser(description="构建并校验 TMG 统一审核规则源")
    parser.add_argument("--llmv2", type=Path, help="llmv2 源码根目录")
    parser.add_argument(
        "--out",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "rules" / "tmg_rules.json",
        help="输出的统一规则 JSON 路径",
    )
    parser.add_argument("--verify", action="store_true", help="构建后或独立校验规则文件")
    opts = parser.parse_args()

    if opts.llmv2:
        payload = build_and_verify(opts.llmv2.resolve(), opts.out.resolve())
        print(
            f"[OK] 已整合规则并写入 {opts.out.name}："
            f"{len(payload['materials'])} 类材料，{len(payload['tasks'])} 项检查，"
            f"SHA256={payload['rules_sha256'][:12]}"
        )
    if opts.verify:
        data = verify_rules_file(opts.out.resolve())
        print(
            f"[OK] 规则校验通过：{len(data['materials'])} 类材料，"
            f"{len(data['tasks'])} 项检查，版本={data['rule_version']}"
        )


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        sys.exit(f"[ERROR] {exc}")
