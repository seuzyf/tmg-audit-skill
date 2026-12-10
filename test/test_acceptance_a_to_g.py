# -*- coding: utf-8 -*-
"""tmg-audit 全套验收自动化测试（覆盖 A、B、C、D、E、F、G 全部要求）。"""
from __future__ import annotations

import json
import sqlite3
import subprocess
import sys
import tempfile
import unittest
import zipfile
from contextlib import closing
from pathlib import Path

TESTS_DIR = Path(__file__).resolve().parent
DELIVERY_DIR = TESTS_DIR.parent
SKILL_DIR = DELIVERY_DIR / "tmg-audit"
ZIP_PATH = DELIVERY_DIR / "tmg-audit.zip"
CLI_PATH = SKILL_DIR / "scripts" / "tmg_audit.py"
RULES_BUILD = SKILL_DIR / "scripts" / "build_rules.py"

sys.path.insert(0, str(TESTS_DIR))
sys.path.insert(0, str(SKILL_DIR / "scripts"))

import fixtures_builder as fb  # noqa: E402
from collector import Collector  # noqa: E402
from mail_timeline import evaluate_timeline, parse_email_segments  # noqa: E402


def run_cli(cli_path: Path, *args: str, check: bool = True) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, str(cli_path), *args],
        text=True,
        encoding="utf-8",
        capture_output=True,
        check=check,
    )


class AcceptanceTests(unittest.TestCase):
    def test_00_rules_and_init_guide(self) -> None:
        """校验随包规则、timeline_check.json json 旧源树兼容与初始化引导输出。"""
        r = subprocess.run([sys.executable, str(RULES_BUILD), "--verify"], text=True, encoding="utf-8", capture_output=True, check=True)
        self.assertIn("9 类材料，14 项检查", r.stdout)

        # 若本地存在 llmv2 源码树，补充验证兼容 d0c362f 的 'timeline_check.json json' 文件名
        import shutil
        import build_rules
        llmv2_src = DELIVERY_DIR.parent / "llmv2" / "src"
        if llmv2_src.exists():
            with tempfile.TemporaryDirectory() as tmp:
                fake_repo = Path(tmp) / "llmv2_old"
                shutil.copytree(llmv2_src, fake_repo / "src")
                tl_src = fake_repo / "src" / "audit_tasks" / "timeline_check.json"
                if tl_src.exists():
                    tl_src.rename(fake_repo / "src" / "audit_tasks" / "timeline_check.json json")
                built = build_rules.build_and_verify(fake_repo)
                self.assertEqual(len(built["tasks"]), 14)
                tl_task = next(t for t in built["tasks"] if t["id"] == "timeline_check")
                self.assertEqual(tl_task["source_json"], "timeline_check.json")

        init_res = run_cli(CLI_PATH, "init")
        self.assertIn("初始化完成", init_res.stdout)
        self.assertIn("零外部依赖开箱可用", init_res.stdout)
        self.assertIn("9 类送审材料", init_res.stdout)
        self.assertIn("14 项审核检查清单", init_res.stdout)

    def test_01_strict_rule_parity_with_llmv2(self) -> None:
        """严格校验：随包规则与 CLI rule/next 输出与 llmv2 源码（经“合规→流程遵从性”术语平滑替换）完全一致，且无残留“合规”用词。"""
        import re
        import build_rules
        packaged = json.loads((SKILL_DIR / "rules" / "tmg_rules.json").read_text("utf-8"))
        self.assertEqual(len(packaged["materials"]), 9)
        self.assertEqual(len(packaged["tasks"]), 14)

        for tpkg in packaged["tasks"]:
            cli_rule = json.loads(run_cli(CLI_PATH, "rule", "--task", tpkg["id"]).stdout)
            self.assertEqual(cli_rule["id"], tpkg["id"])
            self.assertEqual(cli_rule["name"], tpkg["name"])
            self.assertEqual(cli_rule["hint"], tpkg["hint"])
            self.assertEqual(cli_rule["requires"], tpkg["requires"])
            self.assertEqual(cli_rule["optional"], tpkg["optional"])
            self.assertEqual(cli_rule["sections"], tpkg["sections"])
            self.assertEqual(cli_rule["inputs"], tpkg["inputs"])
            self.assertEqual(cli_rule["tail"], tpkg.get("tail", ""))

        llmv2_root = DELIVERY_DIR.parent / "llmv2"
        if (llmv2_root / "src" / "config" / "materials.ts").exists():
            src_materials = build_rules.parse_materials_ts(llmv2_root / "src" / "config" / "materials.ts")
            src_defs = build_rules.parse_task_defs_ts(llmv2_root / "src" / "config" / "auditTaskDefs.ts")
            src_jsons = build_rules.load_task_jsons(llmv2_root / "src" / "audit_tasks")
            self.assertEqual(packaged["materials"], src_materials)
            self.assertEqual([t["id"] for t in packaged["tasks"]], [d["id"] for d in src_defs])
            for tdef in src_defs:
                tid = tdef["id"]
                src_j = src_jsons[tid]
                cli_rule = json.loads(run_cli(CLI_PATH, "rule", "--task", tid).stdout)
                expected_sections = {k: build_rules.normalize_compliance_terms(v) for k, v in src_j["sections"].items()}
                self.assertEqual(cli_rule["sections"], expected_sections)

        # 确认 tmg-audit 目录内不存在未替换的真实“合规”（排除 build_rules.py 的术语映射词典注释/变量定义）
        for p in SKILL_DIR.rglob("*"):
            if not p.is_file() or p.name == "build_rules.py" or "__pycache__" in p.parts:
                continue
            txt = p.read_text("utf-8")
            self.assertFalse(re.search(r"(?<!整)合规(?!则)", txt), f"{p.name} 存在未替换的“合规”用词")
            self.assertNotIn("流程流程遵从性", txt)
            self.assertNotIn("遵从性性", txt)

        # 验证 --raw 模式包含完整 role/rules/output/tail 原文
        raw_out = run_cli(CLI_PATH, "rule", "--task", "supplier_reply_compliance", "--raw").stdout
        self.assertIn("强制执行：逐格扫描协议", raw_out)
        self.assertIn("总体风险评级标准", raw_out)
        self.assertIn("审核完整性自查", raw_out)
        self.assertIn("默认采用不信任原则", raw_out)

    def test_A_recursive_attachments_dedup_and_fault_tolerance(self) -> None:
        """验收 A：同页 >=6 对象（第6个为 OLE->MSG->ZIP->应答表）、同名异容、同容多路径、坏包隔离、图标单列、会签截图保留。"""
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            xlsx_leaf = fb.make_xlsx_bytes([
                {
                    "name": "应答表",
                    "rows": [
                        ["条款", "技术指标要求", "供应商答复", "备注"],
                        ["T1", "额定流量 >= 10 L/min", "8 L/min", ""],
                        ["T2", "洁净度 Class 100", "满足", ""],
                    ],
                }
            ])
            inner_zip = fb.make_zip_bytes({"nested/应答表.xlsx": xlsx_leaf})
            msg_bytes = fb.make_msg_bytes(
                sender_name="VendorA",
                sender_email="sales@vendor-a.example",
                to="buyer@huawei.com",
                subject="A17技术应答回复",
                date_header="Fri, 11 Dec 2026 17:45:00 +0800",
                plain_body="详见附件应答包，并随附 missing_attachment.pdf（未放入包中测试仅被提及）。",
                attachments=[("应答包.zip", inner_zip)],
            )
            ole_6 = fb.make_ole_package("reply_mail.msg", msg_bytes)

            same_name_v1 = fb.make_ole_package("说明.txt", b"VERSION_ONE_CONTENT")
            same_name_v2 = fb.make_ole_package("说明.txt", b"VERSION_TWO_DIFFERENT_CONTENT")
            shared_doc = b"SHARED_SPEC_CONTENT_2026"
            shared_ole_1 = fb.make_ole_package("共享规格.txt", shared_doc)
            shared_ole_2 = fb.make_ole_package("共享规格.txt", shared_doc)
            bad_zip_bytes = b"PK\x03\x04CORRUPTED_BROKEN_ZIP_STREAM_0000"

            pptx_bytes = fb.make_pptx_bytes([
                {
                    "title": "第1页 嵌入式材料汇总",
                    "texts": ["本页包含 6 个嵌入对象与会签截图。"],
                    "ole_objects": [
                        {"name": "说明_甲", "ext": "bin", "data": same_name_v1},
                        {"name": "说明_乙", "ext": "bin", "data": same_name_v2},
                        {"name": "共享_路径1", "ext": "bin", "data": shared_ole_1},
                        {"name": "共享_路径2", "ext": "bin", "data": shared_ole_2},
                        {"name": "损坏压缩包.zip", "ext": "zip", "data": bad_zip_bytes},
                        {"name": "第6个深层对象.bin", "ext": "bin", "data": ole_6},
                    ],
                    "images": [{"filename": "会签日志截图.png", "data": fb.TINY_PNG}],
                }
            ])
            src_ppt = base / "A_嵌入演示.pptx"
            src_ppt.write_bytes(pptx_bytes)
            # 补充含 2 页正文 + 文档级嵌入附件的真实 PDF 校验
            pdf_bytes = fb.make_pdf_with_embedded(
                ["Standard Page 1 text", "Standard Page 2 text"],
                [("pdf_embedded_note.txt", b"PDF_EMBEDDED_LEAF_2026")],
            )
            src_pdf = base / "A_附带嵌入文件.pdf"
            src_pdf.write_bytes(pdf_bytes)

            run_dir = base / "run_A"
            run_cli(CLI_PATH, "prepare", str(src_ppt), str(src_pdf), "--run", str(run_dir))

            inv = json.loads((run_dir / "inventory.json").read_text("utf-8"))
            nodes = inv["nodes"]
            by_id = {n["node_id"]: n for n in nodes}

            pdf_leaf = next(n for n in nodes if n["original_name"] == "pdf_embedded_note.txt")
            self.assertEqual(pdf_leaf["status"], "ok")
            with closing(sqlite3.connect(run_dir / "evidence.sqlite")) as db:
                p_units = db.execute("SELECT logical_page, body FROM evidence_units WHERE node_id=?", (pdf_leaf["parent_id"],)).fetchall()
                self.assertEqual([u[0] for u in p_units], [1, 2])

            # 验证第6个对象的叶节点应答表被提取且数值准确
            leaf = next(n for n in nodes if n["original_name"] == "nested/应答表.xlsx")
            with closing(sqlite3.connect(run_dir / "evidence.sqlite")) as db:
                txt = db.execute("SELECT body FROM evidence_units WHERE node_id=?", (leaf["node_id"],)).fetchone()[0]
            self.assertIn("8 L/min", txt)
            self.assertIn("10 L/min", txt)

            # 完整父链与幻灯片页码
            self.assertGreaterEqual(len(leaf["source_chain"]), 5)
            ole_node = by_id[by_id[by_id[leaf["parent_id"]]["parent_id"]]["parent_id"]]
            self.assertEqual(ole_node["logical_page"], 1)

            # 同名不同内容未覆盖
            txt_nodes = [n for n in nodes if n["original_name"] == "说明.txt"]
            self.assertEqual(len(txt_nodes), 2)
            self.assertNotEqual(txt_nodes[0]["sha256"], txt_nodes[1]["sha256"])
            self.assertNotEqual(txt_nodes[0]["stored_blob"], txt_nodes[1]["stored_blob"])

            # 同内容复用解析且两条出现路径均在
            shared_nodes = [n for n in nodes if n["original_name"] == "共享规格.txt"]
            self.assertEqual(len(shared_nodes), 2)
            self.assertIsNone(shared_nodes[0]["content_reused_from"])
            self.assertEqual(shared_nodes[1]["content_reused_from"], shared_nodes[0]["node_id"])

            # 坏包报错但不阻碍第6个兄弟对象
            bad_node = next(n for n in nodes if n["original_name"] == "损坏压缩包.zip")
            self.assertEqual(bad_node["status"], "corrupted")

            # 图标单列、会签截图保留、三态附件包含仅被提及
            icons = [n for n in nodes if n["role_kind"] == "attachment_icon"]
            imgs = [n for n in nodes if n["role_kind"] == "slide_image"]
            self.assertEqual(len(icons), 6)
            self.assertEqual(len(imgs), 1)
            self.assertEqual(imgs[0]["original_name"], "会签日志截图.png")
            mentioned = [a for a in inv["attachments_audit"] if a["state"] == "仅被提及" and a["name"] == "missing_attachment.pdf"]
            self.assertEqual(len(mentioned), 1)

    def test_B_timeline_a17_quotes_timezones_and_exclusions(self) -> None:
        """验收 B：A17 两层引用采信 12月9日 14:05 +0800，覆盖独立/嵌入/HTML+纯文本去重/中英文头/跨时区/仅日期/无关发件/引用缺附件。"""
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            # 1) 独立上传含两层引用的供应商回复邮件（含纯文本 + HTML 重复表示）
            plain_chain = """我司已完成 A17 技术应答，详见附件。

-----原始邮件-----
From: vendor@supplier.com
Sent: 2026年12月10日 10:00 +0800
Subject: Re: A17 技术应答
收到确认，内部确认中。

> -----Original Message-----
> 发件人: 张工 <zhang@huawei.com>
> 收件人: vendor@supplier.com
> 发送时间: 2026年12月9日 14:05 +0800
> 主题: A17 技术应答要求 V2
> 请按本次所附 A17_V2_spec.xlsx 完成技术应答。
>
> -----原始邮件-----
> 发件人: 张工 <zhang@huawei.com>
> 收件人: vendor@supplier.com
> 发送时间: 2026年12月7日 09:20 +0800
> 主题: A17 会议排期
> 请确认周三评审是否有空。"""

            html_chain = """<p>我司已完成 A17 技术应答，详见附件。</p>
<blockquote><div>From: vendor@supplier.com</div><div>Sent: 2026年12月10日 10:00 +0800</div>
<div>Subject: Re: A17 技术应答</div><p>收到确认，内部确认中。</p>
<blockquote><div>发件人: 张工 &lt;zhang@huawei.com&gt;</div><div>收件人: vendor@supplier.com</div>
<div>发送时间: 2026年12月9日 14:05 +0800</div><div>主题: A17 技术应答要求 V2</div>
<p>请按本次所附 A17_V2_spec.xlsx 完成技术应答。</p></blockquote></blockquote>"""

            reply_eml = fb.make_eml_bytes(
                sender="vendor@supplier.com",
                to="zhang@huawei.com",
                subject="Re: A17 技术应答",
                date_header="Fri, 11 Dec 2026 17:45:00 +0800",
                plain_body=plain_chain,
                html_body=html_chain,
            )

            # 2) 另一封跨时区 (+0900) 与无关项目 B99 更早发件的邮件、及仅有日期的标准评审纪要
            tz_eml = fb.make_eml_bytes(
                sender="li@huawei.com",
                to="vendor@supplier.com",
                subject="B99 技术应答要求",
                date_header="Mon, 07 Dec 2026 08:00:00 +0900",
                plain_body="请按 B99 技术应答要求提交。",
            )
            minutes_eml = fb.make_eml_bytes(
                sender="pm@huawei.com",
                to="team@huawei.com",
                subject="技术标准评审会议纪要邮件",
                date_header="Tue, 08 Dec 2026 18:00:00 +0800",
                plain_body="会议召开时间：2026年12月8日\n技术标准评审已通过。",
            )
            tech_std = "《生产设备技术标准》\n初次会签时间：2026-12-05 10:00 +0800\n技术标准最终会签完成时间：2026-12-06 16:00 +0800\n网络安全、DFS、ESD 均具备。"
            tmg_min = "《技术评估报告 TMG 评审纪要》\nTMG 评审会议时间：2026-12-12 10:00 +0800\n项目名称：A17设备引入\n评审建议：VendorA"
            eval_ppt = fb.make_pptx_bytes([
                {"title": "生产设备技术评估报告", "texts": ["项目名称：A17设备引入", "潜在供应商、长名单、短名单、技术对比分析、决策页"]},
                {"title": "评估报告会签", "texts": ["评估报告会签最早评审时间：2026-12-11 19:00 +0800", "评估报告会签最终完成时间：2026-12-11 21:00 +0800"], "ole_objects": [{"name": "嵌入应答.eml", "ext": "eml", "data": reply_eml}]},
            ])

            inputs_dir = base / "inputs"
            inputs_dir.mkdir()
            (inputs_dir / "供应商技术应答.eml").write_bytes(reply_eml)
            (inputs_dir / "B99无关更早发件.eml").write_bytes(tz_eml)
            (inputs_dir / "技术标准评审会议纪要.eml").write_bytes(minutes_eml)
            (inputs_dir / "生产设备技术标准.txt").write_text(tech_std, "utf-8")
            (inputs_dir / "TMG评审纪要.txt").write_text(tmg_min, "utf-8")
            (inputs_dir / "生产设备技术评估报告.pptx").write_bytes(eval_ppt)

            run_dir = base / "run_B"
            run_cli(CLI_PATH, "prepare", str(inputs_dir), "--run", str(run_dir))
            tl = json.loads(run_cli(CLI_PATH, "timeline", "--run", str(run_dir), "--project", "A17").stdout)

            node1 = tl["nodes"][0]["data"]
            node4 = tl["nodes"][3]["data"]
            self.assertEqual(node1["utc8_time"], "2026-12-06T16:00:00+08:00")
            self.assertEqual(node4["utc8_time"], "2026-12-11T19:00:00+08:00")

            node3 = tl["nodes"][2]["data"]
            self.assertIsNotNone(node3)
            self.assertEqual(node3["utc8_time"], "2026-12-09T14:05:00+08:00")
            self.assertIn("huawei.com", node3["from"])
            self.assertEqual(node3["quote_depth"], 2)
            self.assertIn("据引用邮件", node3["cite_tag"])
            self.assertIn("不足以单独验证", node3["quote_warning"])

            # 验证原件与引用时间冲突时并列双方来源与时间
            segs_conflict = [
                {
                    "node_id": "F0001", "segment_seq": 1, "quote_depth": 0, "is_quote_only": False,
                    "line_range": "L1-L2", "from": "zhang@huawei.com", "to": "vendor@supplier.com",
                    "subject": "A17 技术应答", "raw_time": "2026-12-09 14:05 +0800",
                    "utc8_time": "2026-12-09T14:05:00+08:00", "date_only": False, "original_tz": "+08:00",
                    "tz_assumption": "", "sender_domain": "huawei.com", "recipient_domains": ["supplier.com"],
                    "action": "huawei_send_spec", "action_quote": "请按附件应答", "body": "请按附件应答",
                },
                {
                    "node_id": "F0002", "segment_seq": 2, "quote_depth": 1, "is_quote_only": True,
                    "line_range": "L8-L12", "from": "zhang@huawei.com", "to": "vendor@supplier.com",
                    "subject": "A17 技术应答", "raw_time": "2026-12-09 16:30 +0800",
                    "utc8_time": "2026-12-09T16:30:00+08:00", "date_only": False, "original_tz": "+08:00",
                    "tz_assumption": "", "sender_domain": "huawei.com", "recipient_domains": ["supplier.com"],
                    "action": "huawei_send_spec", "action_quote": "请按附件应答", "body": "请按附件应答",
                },
            ]
            tl_conf = evaluate_timeline(segs_conflict, [], project_filter="A17")
            self.assertEqual(len(tl_conf["conflicts"]), 1)
            self.assertEqual(tl_conf["conflicts"][0]["original_time"], "2026-12-09T14:05:00+08:00")
            self.assertEqual(tl_conf["conflicts"][0]["quoted_time"], "2026-12-09T16:30:00+08:00")

            # 节点2仅有日期不得补造时分
            node2 = tl["nodes"][1]["data"]
            self.assertTrue(node2["date_only"])
            self.assertEqual(node2["utc8_time"], "2026-12-08")

            # 排除项中应含 12-07 排期、12-11 供应商回复、B99 更早发件
            ex_reasons = " | ".join(e["reason"] for e in tl["excluded_candidates"])
            self.assertIn("排期", ex_reasons)
            self.assertIn("供应商回复", ex_reasons)
            self.assertIn("A17", ex_reasons)

            # 验证跨时区换算确定性 (+0900 08:00 -> +0800 07:00)
            b99_seg = next(e for e in tl["excluded_candidates"] if "B99" in e["subject"])
            self.assertEqual(b99_seg["utc8_time"], "2026-12-07T07:00:00+08:00")

    def test_C_precheck_boundaries_and_demo_ppt_guard(self) -> None:
        """验收 C：仅应答表可启动符合性；含应答邮件的演示 PPT 不误判为正式评估报告；补件后时间逻辑可启动且缺会签截图仅标受影响关系。"""
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            inputs_dir = base / "inputs"
            inputs_dir.mkdir()
            reply_csv = inputs_dir / "供应商应答表.csv"
            reply_csv.write_text("条款,技术规格要求,供应商答复,备注\nT1,流量 >= 10 L/min,10 L/min,\n", encoding="utf-8")

            # 含应答邮件的演示 PPT（扩展名为 .pptx，但不应被当成正式技术评估报告）
            eml = fb.make_eml_bytes(
                sender="vendor@supplier.com",
                to="zhang@huawei.com",
                subject="供应商技术应答回复",
                date_header="Fri, 11 Dec 2026 17:45:00 +0800",
                plain_body="详见附件",
            )
            demo_ppt = inputs_dir / "A17-演示材料.pptx"
            demo_ppt.write_bytes(fb.make_pptx_bytes([
                {"title": "演示材料封面", "texts": ["内部汇报演示材料"], "ole_objects": [{"name": "应答.eml", "ext": "eml", "data": eml}]}
            ]))

            run1 = base / "run_C1"
            out1 = run_cli(CLI_PATH, "prepare", str(reply_csv), str(demo_ppt), "--run", str(run1)).stdout
            # 只有 supplier_reply_compliance 可启动，依赖 tech_evaluation_report 的项必须提示缺件
            self.assertIn("供应商应答符合性 (`supplier_reply_compliance`) | ✅ 已入队就绪", out1)
            self.assertIn("时间逻辑检查 (`timeline_check`) | ⏸️ 暂缺材料", out1)
            self.assertIn("技术对比分析检查 (`tech_comparison`) | ⏸️ 暂缺材料", out1)

            # 补齐正式报告与标准评审纪要（仍缺会签截图）
            (inputs_dir / "生产设备技术评估报告.pptx").write_bytes(fb.make_pptx_bytes([
                {"title": "生产设备技术评估报告", "texts": ["潜在供应商、长名单、短名单、技术对比分析、决策页"]}
            ]))
            (inputs_dir / "技术标准评审会议纪要邮件.eml").write_bytes(fb.make_eml_bytes(
                sender="pm@huawei.com",
                to="team@huawei.com",
                subject="技术标准评审会议纪要邮件",
                date_header="Tue, 08 Dec 2026 14:00:00 +0800",
                plain_body="评审会议时间：2026-12-08 10:00 +0800",
            ))
            run2 = base / "run_C2"
            out2 = run_cli(CLI_PATH, "prepare", str(inputs_dir), "--run", str(run2)).stdout
            self.assertIn("时间逻辑检查 (`timeline_check`) | ✅ 已入队就绪", out2)
            tl = json.loads(run_cli(CLI_PATH, "timeline", "--run", str(run2)).stdout)
            # 第3/4条涉及缺失的会签日志应标“缺少证据”，而第2条（标准评审 < 技术应答）或明确缺失清晰分开
            rel_map = {r["seq"]: r for r in tl["relations"]}
            self.assertIn("缺少证据", rel_map[3]["status"])
            self.assertIn("缺少证据", rel_map[4]["status"])

    def test_D_multi_vendor_table_diff_and_resume(self) -> None:
        """验收 D：两供应商、多工作表、合并表头、空白答复、条件备注、10 vs 8 L/min 差额计算、连续执行两项与中断恢复。"""
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            inputs_dir = base / "inputs"
            inputs_dir.mkdir()
            xlsx = inputs_dir / "双供应商应答表.xlsx"
            xlsx.write_bytes(fb.make_xlsx_bytes([
                {
                    "name": "主参数表",
                    "merges": ["C1:D1", "E1:F1"],
                    "rows": [
                        ["序号", "技术指标要求", "甲供应商", "", "乙供应商", ""],
                        ["", "", "答复", "备注", "答复", "备注"],
                        ["1.1", "额定流量 >= 10 L/min", "8 L/min", "", "满足", "仅适用于标准配置"],
                        ["1.2", "ESD 接地电阻 <= 10 Ω", "", "", "满足", ""],
                        ["1.3", "辅助冷却流量 >= 10 L/min", "满足", "", "满足", "实际最大流量 7.5 L/min"],
                    ],
                },
                {
                    "name": "附属参数表",
                    "rows": [
                        ["序号", "技术指标要求", "甲供应商 / 答复", "甲供应商 / 备注", "乙供应商 / 答复", "乙供应商 / 备注"],
                        ["2.1", "功率 <= 5 kW", {"formula": "SUM(1,3)", "value": 4}, "", {"formula": "SUM(1,2)", "value": None}, ""],
                    ],
                },
            ]))
            (inputs_dir / "生产设备技术标准.txt").write_text("《生产设备技术标准》\n1.1 额定流量 >= 10 L/min\n网络安全、DFS、ESD", "utf-8")

            run_dir = base / "run_D"
            run_cli(CLI_PATH, "prepare", str(inputs_dir), "--run", str(run_dir))
            tbl = json.loads(run_cli(CLI_PATH, "table-check", "--run", str(run_dir)).stdout)
            # 共 4 条有效要求 × 2 家供应商 = 8 个应审格
            self.assertEqual(tbl["total_cells_checked"], 8)
            self.assertTrue(tbl["has_formal_benchmark"])
            self.assertEqual(sum(sh["expected_cells"] for sh in tbl["sheets"]), 8)
            self.assertEqual(tbl["sheets"][0]["vendors"]["甲供应商"]["risk_level"], "🔴 高风险")
            self.assertEqual(tbl["sheets"][0]["vendors"]["乙供应商"]["risk_level"], "🟠 中风险")
            findings = [f for sh in tbl["sheets"] for f in sh["findings"]]
            # 10 vs 8 L/min 差额 2 l/min；答复写满足但备注 7.5 L/min 升级为规则 C 且差额 2.5 l/min
            c_hits = [f for f in findings if f["rule"] == "C"]
            self.assertEqual(len(c_hits), 2)
            c_hit = next(f for f in c_hits if f["vendor"] == "甲供应商")
            self.assertEqual(c_hit["row_no"], 3)
            self.assertIn("差额 2", c_hit["detail"])
            c_remark_hit = next(f for f in c_hits if f["vendor"] == "乙供应商")
            self.assertEqual(c_remark_hit["row_no"], 5)
            self.assertIn("差额 2.5", c_remark_hit["detail"])
            # 空白答复 & 未计算公式 归入 D
            d_hits = [f for f in findings if f["rule"] == "D"]
            self.assertEqual(len(d_hits), 2)
            # 条件备注 归入 B
            b_hit = next(f for f in findings if f["rule"] == "B")
            self.assertIn("仅适用于标准配置", b_hit["remark"])

            # 连续执行两项 + 中断恢复验证（未执行项禁止报告通过）
            nxt1 = json.loads(run_cli(CLI_PATH, "next", "--run", str(run_dir)).stdout)
            self.assertEqual(nxt1["task_id"], "standard_completeness")
            body1 = base / "b1.md"
            body1.write_text("技术标准完整性检查完成，详见 [F0001] [E0001]。", "utf-8")
            run_cli(CLI_PATH, "record", "--run", str(run_dir), "--task", "standard_completeness", "--verdict", "通过", "--body", str(body1))

            # 此时还有 supplier_reply_compliance 未完成，默认 report 必须拒绝
            bad_rep = run_cli(CLI_PATH, "report", "--run", str(run_dir), check=False)
            self.assertNotEqual(bad_rep.returncode, 0)

            # 恢复继续第二项，并断言 next 返回的 rule 与随包规则逐字一致
            nxt2 = json.loads(run_cli(CLI_PATH, "next", "--run", str(run_dir)).stdout)
            self.assertEqual(nxt2["task_id"], "supplier_reply_compliance")
            pkg_rules = {t["id"]: t for t in json.loads((SKILL_DIR / "rules" / "tmg_rules.json").read_text("utf-8"))["tasks"]}
            self.assertEqual(nxt2["rule"]["sections"], pkg_rules["supplier_reply_compliance"]["sections"])
            self.assertEqual(nxt2["rule"]["inputs"], pkg_rules["supplier_reply_compliance"]["inputs"])
            self.assertEqual(nxt2["rule"]["tail"], pkg_rules["supplier_reply_compliance"]["tail"])
            body2 = base / "b2.md"
            body2.write_text("发现甲供应商 1.1 流量 8 L/min 差额 2 L/min [F0002] [E0002]。", "utf-8")
            run_cli(CLI_PATH, "record", "--run", str(run_dir), "--task", "supplier_reply_compliance", "--verdict", "异常", "--body", str(body2))

            rep_path = Path(run_cli(CLI_PATH, "report", "--run", str(run_dir)).stdout.strip())
            rep_txt = rep_path.read_text("utf-8")
            self.assertIn("技术标准完整性规范性", rep_txt)
            self.assertIn("供应商应答符合性", rep_txt)
            self.assertIn("未触发", rep_txt)

            # 规则哈希变化后，旧 run_dir 应拒绝继续复用失效结果
            with closing(sqlite3.connect(run_dir / "evidence.sqlite")) as db, db:
                db.execute("UPDATE meta SET value='OUTDATED_RULES_SHA' WHERE key='rules_sha256'")
            stale_res = run_cli(CLI_PATH, "status", "--run", str(run_dir), check=False)
            self.assertNotEqual(stale_res.returncode, 0)
            self.assertIn("失效", stale_res.stderr)

    def test_E_clean_zip_install_end_to_end(self) -> None:
        """验收 E：将 tmg-audit.zip 解压到与源码无关的干净临时目录并完整端到端运行。"""
        with tempfile.TemporaryDirectory() as tmp:
            clean = Path(tmp)
            with zipfile.ZipFile(ZIP_PATH, "r") as zf:
                zf.extractall(clean)
            installed_cli = clean / "tmg-audit" / "scripts" / "tmg_audit.py"
            self.assertTrue(installed_cli.exists())

            # 1. init 引导
            init_out = run_cli(installed_cli, "init").stdout
            self.assertIn("TMG 生产设备采购流程遵从性审核（tmg-audit）", init_out)

            # 2. 准备匿名材料并走完 prepare -> next -> batch -> commit-batch -> record -> verify-report -> report
            mats = clean / "project_A"
            mats.mkdir()
            (mats / "生产设备技术标准.txt").write_text("《生产设备技术标准》\n是否关键技术要求：是\n网络安全、DFS、ESD\n流量 >= 10 L/min", "utf-8")
            (mats / "需求评审表.txt").write_text("《生产设备引入需求评审表_机关》\n需求1：流量 >= 10 L/min", "utf-8")
            run_dir = clean / "audit_out"

            prep_out = run_cli(installed_cli, "prepare", str(mats), "--run", str(run_dir)).stdout
            self.assertIn("需求满足性检查 (`req_satisfaction`) | ✅ 已入队就绪", prep_out)

            for _ in range(2):
                nxt = json.loads(run_cli(installed_cli, "next", "--run", str(run_dir)).stdout)
                tid = nxt["task_id"]
                b = json.loads(run_cli(installed_cli, "batch", "--run", str(run_dir)).stdout)
                uid = b["units"][0]["unit_id"]
                f_file = clean / f"findings_{tid}.json"
                f_file.write_text(json.dumps([{"unit": uid, "note": "已核销"}], ensure_ascii=False), "utf-8")
                run_cli(installed_cli, "commit-batch", "--run", str(run_dir), "--task", tid, "--batch-id", str(b["batch_id"]), "--findings", str(f_file))
                draft = clean / f"draft_{tid}.md"
                draft.write_text(f"已完成 {nxt['name']} 全量核销，引用证据 [{uid}]。", "utf-8")
                run_cli(installed_cli, "record", "--run", str(run_dir), "--task", tid, "--verdict", "通过", "--body", str(draft))

            vr = json.loads(run_cli(installed_cli, "verify-report", "--run", str(run_dir)).stdout)
            self.assertTrue(all(d["ok"] for d in vr["details"]))
            rep_file = Path(run_cli(installed_cli, "report", "--run", str(run_dir)).stdout.strip())
            self.assertTrue(rep_file.exists())

    def test_F_long_context_budget_multi_batch_and_interrupt_resume(self) -> None:
        """验收 F：外层 PPT 嵌入 3 封邮件、每封多页内层 PPT（2同+1改版），>=3倍小窗口强制多批、末页变更+另一分支限定条件、跨分支对照、中断续跑零重复。"""
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            pad = "常规生产设备结构及接口说明，满足一般工业安全与接口要求。" * 24

            v1_ppt = fb.make_pptx_bytes([
                {"title": "方案V1 第1页", "texts": [pad + " 参数P1=100mm"]},
                {"title": "方案V1 第2页", "texts": [pad + " 参数P2=50Hz"]},
                {"title": "方案V1 第3页", "texts": [pad + " 参数Flow=10 L/min；通用标准交付"]},
            ])
            v2_ppt = fb.make_pptx_bytes([
                {"title": "方案V2 第1页", "texts": [pad + " 参数P1=100mm"]},
                {"title": "方案V2 第2页", "texts": [pad + " 参数P2=50Hz"]},
                {"title": "方案V2 第3页（末页变更）", "texts": [pad + " UNIQUE_PARAM_CHANGE: 参数Flow变更要求为 12 L/min"]},
            ])
            # 另一分支放影响结论的限定条件
            cond_eml = fb.make_eml_bytes(
                sender="vendorB@supplier.com",
                to="zhang@huawei.com",
                subject="补充条件说明",
                date_header="Fri, 11 Dec 2026 15:00:00 +0800",
                plain_body="CRITICAL_CONDITION_LIMIT: 我司报价方案仅在洁净室恒温22℃条件下满足精度要求，超出则不保证。",
                attachments=[("技术方案.pptx", v1_ppt, "application", "vnd.openxmlformats-officedocument.presentationml.presentation")],
            )
            eml1 = fb.make_eml_bytes(
                sender="vendorA@supplier.com",
                to="zhang@huawei.com",
                subject="V1提交",
                date_header="Thu, 10 Dec 2026 10:00:00 +0800",
                plain_body="首轮提交技术方案 V1",
                attachments=[("技术方案.pptx", v1_ppt, "application", "vnd.openxmlformats-officedocument.presentationml.presentation")],
            )
            eml2 = fb.make_eml_bytes(
                sender="zhang@huawei.com",
                to="vendorA@supplier.com",
                subject="V2变更发送",
                date_header="Fri, 11 Dec 2026 10:00:00 +0800",
                plain_body="发送改版技术方案 V2",
                attachments=[("技术方案.pptx", v2_ppt, "application", "vnd.openxmlformats-officedocument.presentationml.presentation")],
            )
            outer_ppt = base / "生产设备技术评估报告.pptx"
            outer_ppt.write_bytes(fb.make_pptx_bytes([
                {"title": "生产设备技术评估报告", "texts": ["潜在供应商、长名单、短名单、技术对比分析、决策页"]},
                {"title": "邮件汇总页", "texts": ["嵌入三封往来邮件"], "ole_objects": [
                    {"name": "邮件1.eml", "ext": "eml", "data": eml1},
                    {"name": "邮件2_条件分支.eml", "ext": "eml", "data": cond_eml},
                    {"name": "邮件3_改版.eml", "ext": "eml", "data": eml2},
                ]},
            ]))

            # 连续跑
            def run_full_batches(run_dir: Path, interrupt_after: int | None = None) -> dict:
                run_cli(CLI_PATH, "prepare", str(outer_ppt), "--run", str(run_dir), "--only", "supplier_proposal_satisfaction")
                found_texts = []
                batch_cnt = 0
                small_window = 7600  # 固定开销6000，净证据窗口1600 tokens，总证据量(>6500 tokens) >= 3倍窗口
                while True:
                    use_shrink = (batch_cnt == 1)
                    args = ["batch", "--run", str(run_dir), "--window", str(small_window), "--reserved", "3000"]
                    if use_shrink:
                        args.append("--shrink")
                    b = json.loads(run_cli(CLI_PATH, *args).stdout)
                    if b["done"]:
                        break
                    if use_shrink:
                        self.assertEqual(b["budget"]["shrink_factor"], 0.5)
                    self.assertTrue(b["within_window"], "单批输入+预留输出必须严格在预算窗口内")
                    batch_cnt += 1
                    for u in b["units"]:
                        found_texts.append(u["body"])
                    ff = run_dir / f"f_{batch_cnt}.json"
                    ff.write_text("[]", "utf-8")
                    run_cli(CLI_PATH, "commit-batch", "--run", str(run_dir), "--batch-id", str(b["batch_id"]), "--findings", str(ff))
                    if interrupt_after and batch_cnt == interrupt_after:
                        break
                if interrupt_after:
                    # 模拟中断后全新 CLI 进程从同一个 run_dir 续审剩余所有批次
                    while True:
                        b2 = json.loads(run_cli(CLI_PATH, "batch", "--run", str(run_dir), "--window", str(small_window), "--reserved", "3000").stdout)
                        if b2["done"]:
                            break
                        self.assertTrue(b2["within_window"])
                        batch_cnt += 1
                        for u in b2["units"]:
                            found_texts.append(u["body"])
                        ff = run_dir / f"f_{batch_cnt}.json"
                        ff.write_text("[]", "utf-8")
                        run_cli(CLI_PATH, "commit-batch", "--run", str(run_dir), "--batch-id", str(b2["batch_id"]), "--findings", str(ff))
                nxt = json.loads(run_cli(CLI_PATH, "next", "--run", str(run_dir)).stdout)
                cmp_res = json.loads(run_cli(CLI_PATH, "compare", "--run", str(run_dir), "--query", "Flow").stdout)
                return {"nxt": nxt, "batch_cnt": batch_cnt, "found_joined": "\n".join(found_texts), "cmp": cmp_res}

            res_cont = run_full_batches(base / "run_F_cont")
            res_int = run_full_batches(base / "run_F_int", interrupt_after=2)

            cov_c = res_cont["nxt"]["coverage"]
            cov_i = res_int["nxt"]["coverage"]
            self.assertGreaterEqual(cov_c["batches_count"], 4)
            self.assertGreaterEqual(cov_c["total_tokens"], 3 * 1600)
            self.assertTrue(cov_c["is_complete"])
            self.assertEqual(cov_c["covered_units"], cov_i["covered_units"])
            self.assertEqual(cov_c["total_units"], cov_i["total_units"])
            self.assertEqual(cov_i["unread_units"], 0)
            self.assertIn("UNIQUE_PARAM_CHANGE", res_cont["found_joined"])
            self.assertIn("CRITICAL_CONDITION_LIMIT", res_cont["found_joined"])
            # 跨版本并排对照均能同时命中 10 L/min 与 12 L/min
            cmp_joined = json.dumps(res_cont["cmp"], ensure_ascii=False)
            self.assertIn("10 L/min", cmp_joined)
            self.assertIn("12 L/min", cmp_joined)

    def test_G_ppt_logical_page_reorder_hidden_nested_and_missing_rels(self) -> None:
        """验收 G：重排/删除使编辑视图页序与 XML slideN.xml 不一致，插入隐藏页，外层第8页邮件嵌重排内层第3页关键数值，同附件双页挂载，缺 .rels 降级。"""
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            # 内层 PPT：重排使逻辑第3页对应 slide14.xml，第2页为隐藏页(slide11.xml)
            inner_pptx = fb.make_pptx_bytes([
                {"xml_slide_num": 19, "title": "内层封面", "footer_num": "1", "texts": ["INNER_PAGE_1"]},
                {"xml_slide_num": 11, "title": "内层隐藏备注页", "hidden": True, "footer_num": "99", "texts": ["INNER_HIDDEN_PAGE_2"]},
                {"xml_slide_num": 14, "title": "流量参数", "footer_num": "2", "texts": ["关键指标 FLOW_TARGET=18.5 L/min"]},
            ])
            inner_eml = fb.make_eml_bytes(
                sender="buyer@huawei.com",
                to="vendor@supplier.com",
                subject="甲方回复",
                date_header="Thu, 10 Dec 2026 11:00:00 +0800",
                plain_body="内层方案请见附件",
                attachments=[("方案V2.pptx", inner_pptx, "application", "vnd.openxmlformats-officedocument.presentationml.presentation")],
            )
            shared_att = fb.make_ole_package("通用附件.txt", b"DUAL_PAGE_MOUNT_CONTENT")

            # 外层 PPT 共 8 页（含第5页为隐藏页），XML 部件号刻意打乱；第3页和第8页同时挂载同一附件，第8页额外挂 inner_eml
            outer_slides = [
                {"xml_slide_num": 25, "title": "封面无页脚", "texts": ["OUTER_P1"]},
                {"xml_slide_num": 18, "title": "背景", "footer_num": "2", "texts": ["OUTER_P2"]},
                {"xml_slide_num": 31, "title": "第三页挂载点", "footer_num": "3", "texts": ["OUTER_P3"], "ole_objects": [{"name": "共享附件A", "ext": "bin", "data": shared_att}]},
                {"xml_slide_num": 12, "title": "需求", "footer_num": "4", "texts": ["OUTER_P4"]},
                {"xml_slide_num": 44, "title": "隐藏内部页", "hidden": True, "footer_num": "A", "texts": ["OUTER_P5_HIDDEN"]},
                {"xml_slide_num": 7, "title": "范围", "footer_num": "5", "texts": ["OUTER_P6"]},
                {"xml_slide_num": 2, "title": "评审", "footer_num": "6", "texts": ["OUTER_P7"]},
                {"xml_slide_num": 9, "title": "供应商应答", "footer_num": "7", "texts": ["OUTER_P8_TARGET"], "ole_objects": [
                    {"name": "甲方回复.eml", "ext": "eml", "data": inner_eml},
                    {"name": "共享附件B", "ext": "bin", "data": shared_att},
                ]},
            ]
            # 独立保存真值清单
            ground_truth = {
                "outer_target_logical_page": 8,
                "outer_target_xml_part": "ppt/slides/slide9.xml",
                "outer_hidden_logical_page": 5,
                "inner_target_logical_page": 3,
                "inner_target_xml_part": "ppt/slides/slide14.xml",
                "inner_hidden_logical_page": 2,
                "key_value": "18.5 L/min",
            }
            (base / "ground_truth.json").write_text(json.dumps(ground_truth, ensure_ascii=False), "utf-8")

            outer_path = base / "评估报告.pptx"
            outer_path.write_bytes(fb.make_pptx_bytes(outer_slides))
            run_dir = base / "run_G"
            run_cli(CLI_PATH, "prepare", str(outer_path), "--run", str(run_dir))

            with closing(sqlite3.connect(run_dir / "evidence.sqlite")) as db:
                row = db.execute("SELECT unit_id, logical_page FROM evidence_units WHERE instr(body, ?) > 0", (ground_truth["key_value"],)).fetchone()
                self.assertIsNotNone(row)
                self.assertEqual(row[1], ground_truth["inner_target_logical_page"])
                cite = json.loads(run_cli(CLI_PATH, "cite", "--run", str(run_dir), "--eid", row[0]).stdout)
                self.assertIn("第 8 页《供应商应答》", cite["citation_path"])
                self.assertIn("方案V2.pptx", cite["citation_path"])
                self.assertIn("第3页", cite["citation_path"])

                # 校验隐藏页计入总页数且带隐藏标记
                hidden_outer = db.execute("SELECT body FROM evidence_units WHERE logical_page=5 AND instr(body,'OUTER_P5_HIDDEN')>0").fetchone()
                self.assertIsNotNone(hidden_outer)
                self.assertIn("隐藏页", hidden_outer[0])

                # 同一附件挂载在第3页和第8页两条路径均存在
                dual_nodes = db.execute("SELECT node_id, source_chain_json FROM nodes WHERE original_name='通用附件.txt'").fetchall()
                self.assertEqual(len(dual_nodes), 2)
                chains_str = " | ".join(d[1] for d in dual_nodes)
                self.assertIn("第 3 页", chains_str)
                self.assertIn("第 8 页", chains_str)

            # 缺关系文件测试：删除第2页的 .rels，必须明确报告缺口而不猜页码
            broken_pptx = base / "缺关系报告.pptx"
            broken_pptx.write_bytes(fb.make_pptx_bytes([
                {"xml_slide_num": 1, "title": "首页", "texts": ["OK"]},
                {"xml_slide_num": 9, "title": "缺关系页", "texts": ["MISSING_RELS"], "ole_objects": [{"name": "孤立对象.bin", "ext": "bin", "data": b"ABC"}]},
            ], drop_slide_rels_idx=[2]))
            run_broken = base / "run_G_broken"
            run_cli(CLI_PATH, "prepare", str(broken_pptx), "--run", str(run_broken))
            inv_b = json.loads((run_broken / "inventory.json").read_text("utf-8"))
            self.assertTrue(any("关系" in iss or "缺少" in iss for iss in inv_b["issues"]))
            unmapped = next(n for n in inv_b["nodes"] if "oleObject" in n["original_name"])
            self.assertIsNone(unmapped["logical_page"])
            self.assertIn("缺少页关系定位", unmapped["mount_label"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
