# -*- coding: utf-8 -*-
"""Skill 初始化能力探测与中文首次使用引导模块。"""
from __future__ import annotations

import importlib.util
import json
import platform
import shutil
import sys
from pathlib import Path
from typing import Any


def _has_module(name: str) -> bool:
    return importlib.util.find_spec(name) is not None


def _find_7z() -> str | None:
    for cmd in ("7zz", "7z"):
        found = shutil.which(cmd)
        if found:
            return found
    win_default = Path(r"C:\Program Files\7-Zip\7z.exe")
    if win_default.is_file():
        return str(win_default)
    return None


def probe_capabilities() -> dict[str, Any]:
    """检测当前运行环境与各文件格式解析能力（不修改环境，不联网）。"""
    py_ver = platform.python_version()
    py_ok = sys.version_info >= (3, 10)
    seven_z = _find_7z()
    soffice = shutil.which("soffice") or shutil.which("libreoffice")

    opt_mods = {
        "pypdf": _has_module("pypdf"),
        "fitz": _has_module("fitz"),
        "openpyxl": _has_module("openpyxl"),
        "python-pptx": _has_module("pptx"),
        "extract-msg": _has_module("extract_msg"),
        "olefile": _has_module("olefile"),
        "xlrd": _has_module("xlrd"),
        "py7zr": _has_module("py7zr"),
        "rarfile": _has_module("rarfile"),
        "Pillow": _has_module("PIL"),
        "pypdfium2": _has_module("pypdfium2"),
        "rapidocr_onnxruntime": _has_module("rapidocr_onnxruntime"),
        "pytesseract": _has_module("pytesseract"),
        "easyocr": _has_module("easyocr"),
        "tiktoken": _has_module("tiktoken"),
    }

    formats = [
        {"format": "PPTX / PPTM", "ready": True, "engine": "内置 OOXML 解析引擎（按 p:sldIdLst 真实页序）", "note": "开箱即用"},
        {"format": "XLSX / XLSM / CSV", "ready": True, "engine": "内置 OOXML 表格引擎（保留合并表头与公式缓存值）", "note": "开箱即用"},
        {"format": "DOCX", "ready": True, "engine": "内置 OOXML 文档引擎（含合并单元格、文本框与页眉页脚）", "note": "开箱即用"},
        {"format": "EML / message/rfc822", "ready": True, "engine": "内置邮件与多层引用切分引擎", "note": "开箱即用"},
        {"format": "MSG / OLE2 嵌入对象 (.bin)", "ready": True, "engine": "内置 CFBF / MAPI / Ole10Native 二进制引擎", "note": "开箱即用"},
        {"format": "ZIP / TAR / TGZ / GZ", "ready": True, "engine": "内置标准库归档递归解包器", "note": "开箱即用"},
        {"format": "TXT / MD / JSON / HTML / XML / RTF", "ready": True, "engine": "内置多编码文本与 HTML/RTF 提取器", "note": "开箱即用"},
        {
            "format": "PDF（文本与嵌入文件）",
            "ready": True,
            "engine": "pypdf/PyMuPDF 增强" if (opt_mods["pypdf"] or opt_mods["fitz"]) else "内置基础 PDF 解析引擎（支持 FlateDecode 与 EmbeddedFiles）",
            "note": "复杂字体编码建议可选安装 pypdf",
        },
        {
            "format": "7z / RAR 压缩包",
            "ready": bool(seven_z or opt_mods["py7zr"] or opt_mods["rarfile"]),
            "engine": seven_z or ("py7zr/rarfile" if (opt_mods["py7zr"] or opt_mods["rarfile"]) else "未检测到 7-Zip / py7zr / rarfile"),
            "note": "缺失时遇到 .7z/.rar 将标记 missing_tool 并继续处理其他材料",
        },
        {
            "format": "旧版 .xls",
            "ready": opt_mods["xlrd"],
            "engine": "xlrd" if opt_mods["xlrd"] else "未安装 xlrd（OLE2 容器仍可识别并提示转换/补装）",
            "note": "可选安装 xlrd>=2",
        },
        {
            "format": "旧版 .ppt / .doc",
            "ready": bool(soffice),
            "engine": f"LibreOffice ({soffice})" if soffice else "未检测到 LibreOffice（OLE2 嵌入子对象仍可递归提取）",
            "note": "建议另存为 .pptx/.docx 或安装 LibreOffice",
        },
        {
            "format": "扫描件 OCR / 精准 Token 计数",
            "ready": bool(opt_mods["rapidocr_onnxruntime"] or opt_mods["pytesseract"] or opt_mods["easyocr"]),
            "engine": (
                "OCR已就绪"
                if (opt_mods["rapidocr_onnxruntime"] or opt_mods["pytesseract"] or opt_mods["easyocr"])
                else "图片/扫描页将保留原图节点并由宿主多模态视觉复核或列为缺口"
            ),
            "note": ("Token 使用 tiktoken 实测" if opt_mods["tiktoken"] else "Token 使用可配置保守预算估算"),
        },
    ]

    return {
        "python_version": py_ver,
        "python_supported": py_ok,
        "os": platform.platform(),
        "seven_z_path": seven_z,
        "soffice_path": soffice,
        "optional_modules": opt_mods,
        "formats": formats,
    }


def render_init_guide(rules: dict[str, Any], caps: dict[str, Any]) -> str:
    """生成初始化后向用户展示的中文能力清单与使用引导。"""
    lines: list[str] = [
        "# TMG 生产设备采购流程遵从性审核（tmg-audit）— 初始化完成",
        "",
        "本工具已在本地就绪：**无需启动网页服务、Node 后端、LM Studio、数据库或配置第二套模型 API**，直接在当前 AI 宿主中提供文件或项目目录即可审核。",
        "",
        "## 一、本机格式能力自检结果",
        "",
        f"- **运行环境**：Python {caps['python_version']}（{'满足 >=3.10 要求' if caps['python_supported'] else '⚠️ 建议升级至 Python 3.10+'}）｜ {caps['os']}",
        "- **核心链路状态**：✅ **零外部依赖开箱可用**（PPTX / DOCX / XLSX / EML / MSG / OLE2 / ZIP / TAR / GZ / 基础 PDF 均已内置）",
        "",
        "| 文件/容器格式 | 状态 | 当前解析引擎 | 说明 |",
        "|:---|:---:|:---|:---|",
    ]
    for fmt in caps["formats"]:
        flag = "✅ 就绪" if fmt["ready"] else "⚪ 可选增强"
        lines.append(f"| {fmt['format']} | {flag} | {fmt['engine']} | {fmt['note']} |")

    lines += [
        "",
        "> 若需支持 `.7z` / `.rar` / 旧版 `.xls` / 复杂 PDF 字体，可按需安装可选依赖或本机 7-Zip；核心审核无需额外安装即可开始。",
        "",
        "## 二、支持的 9 类送审材料（可直接提交单个文件、压缩包、邮件或整个目录）",
        "",
        "| 序号 | 材料类别 | 材料 ID | 说明 |",
        "|:---:|:---|:---|:---|",
    ]
    for idx, mat in enumerate(rules["materials"], 1):
        lines.append(f"| {idx} | {mat['label']} | `{mat['id']}` | {mat.get('desc', '—')} |")

    lines += [
        "",
        "## 三、14 项审核检查清单与启动门槛",
        "",
        "| 顺序 | 检查项 | 任务 ID | 必需启动材料（requires） |",
        "|:---:|:---|:---|:---|",
    ]
    mat_label = {m["id"]: m["label"] for m in rules["materials"]}
    for idx, task in enumerate(rules["tasks"], 1):
        reqs = "、".join(mat_label.get(r, r) for r in task["requires"])
        lines.append(f"| {idx} | {task['name']} | `{task['id']}` | {reqs} |")

    lines += [
        "",
        "## 四、接下来你可以这样直接开始（复制或改写即可）",
        "",
        "1. **全流程预检并自动审核**：",
        "   > 审核 `./项目A材料` 目录，先列出能做哪些检查、还缺什么，然后依次审核并给我总报告和单项报告。",
        "2. **仅做材料预检与附件深挖（不立刻出审核报告）**：",
        "   > 先预检 `./A17-技术评估报告.pptx` 和 `./邮件归档.zip`，看看里面都包含什么材料、能启动哪些检查。",
        "3. **只审指定检查项**：",
        "   > 对 `./项目材料` 只做「时间逻辑检查」和「供应商应答符合性」。",
        "4. **缺件时部分审核 / 按编号纠正材料归类**：",
        "   > 文件 F0003 其实是《技术标准评审会议纪要邮件》，请按此修正后，就算缺少会签截图也先做部分审核。",
        "5. **非华为邮箱域项目（显式指定组织发件域）**：",
        "   > 本项目采购方发件域为 `example.com`，请按此口径审核时间逻辑。",
        "",
        "请直接把需要审核的**文件、压缩包、邮件或项目文件夹路径**发给我。",
    ]
    return "\n".join(lines)


def load_rules_default() -> dict[str, Any]:
    rules_path = Path(__file__).resolve().parents[1] / "rules" / "tmg_rules.json"
    return json.loads(rules_path.read_text("utf-8"))


if __name__ == "__main__":
    caps = probe_capabilities()
    rules = load_rules_default()
    print(render_init_guide(rules, caps))
