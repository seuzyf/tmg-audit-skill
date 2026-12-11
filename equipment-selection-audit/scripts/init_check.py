# -*- coding: utf-8 -*-
"""设备选型流程遵从性审核 Skill（equipment-selection-audit）— 初始化依赖检测、自动安装与中文引导模块。"""
from __future__ import annotations

import importlib.util
import json
import platform
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

DEPENDENCY_SPECS: list[dict[str, str]] = [
    {"package": "pypdf>=6,<7", "module": "pypdf", "group": "recommended", "purpose": "复杂 PDF 文本、字体编码与嵌入附件解析"},
    {"package": "python-pptx>=1,<2", "module": "pptx", "group": "recommended", "purpose": "PPTX 复杂排版及图形文本辅助读取"},
    {"package": "openpyxl>=3.1,<4", "module": "openpyxl", "group": "recommended", "purpose": "XLSX/XLSM 复杂公式与大型工作簿读取"},
    {"package": "extract-msg>=0.55,<0.59", "module": "extract_msg", "group": "recommended", "purpose": "Outlook .msg 复杂 MAPI 附件与嵌套邮件解析"},
    {"package": "olefile>=0.47", "module": "olefile", "group": "recommended", "purpose": "OLE2 复合文档结构辅助解析"},
    {"package": "xlrd>=2,<3", "module": "xlrd", "group": "recommended", "purpose": "旧版 .xls 二进制工作簿读取"},
    {"package": "striprtf>=0.0.26,<1", "module": "striprtf", "group": "recommended", "purpose": "RTF 富文本文档纯净提取"},
    {"package": "Pillow>=10", "module": "PIL", "group": "recommended", "purpose": "会签日志截图与图片格式校验"},
    {"package": "pypdfium2>=4,<6", "module": "pypdfium2", "group": "recommended", "purpose": "扫描件 PDF 页面渲染为图像以供视觉复核"},
    {"package": "py7zr>=0.22", "module": "py7zr", "group": "optional", "purpose": ".7z 压缩包递归解包（本机有 7-Zip 时也可直接调用 7z）"},
    {"package": "rarfile>=4.2", "module": "rarfile", "group": "optional", "purpose": ".rar 压缩包递归解包（本机有 7-Zip 时也可直接调用 7z）"},
    {"package": "rapidocr-onnxruntime>=1.3", "module": "rapidocr_onnxruntime", "group": "optional", "purpose": "本地离线 OCR 识别扫描件及会签截图文字"},
    {"package": "tiktoken>=0.8", "module": "tiktoken", "group": "optional", "purpose": "精确 Token 计数与超长上下文预算控制"},
]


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
    """检测当前运行环境、Python 依赖包安装情况及各文件格式解析能力。"""
    py_ver = platform.python_version()
    py_ok = sys.version_info >= (3, 10)
    seven_z = _find_7z()
    soffice = shutil.which("soffice") or shutil.which("libreoffice")

    deps_status: list[dict[str, Any]] = []
    opt_mods: dict[str, bool] = {}
    for spec in DEPENDENCY_SPECS:
        ok = _has_module(spec["module"])
        opt_mods[spec["module"]] = ok
        deps_status.append({**spec, "installed": ok})

    missing_recommended = [d["package"] for d in deps_status if d["group"] == "recommended" and not d["installed"]]
    missing_optional = [d["package"] for d in deps_status if d["group"] == "optional" and not d["installed"]]

    formats = [
        {"format": "PPTX / PPTM", "ready": True, "engine": "内置 OOXML 解析引擎（按 p:sldIdLst 真实页序）" + (" + python-pptx" if opt_mods["pptx"] else ""), "note": "就绪"},
        {"format": "XLSX / XLSM / CSV", "ready": True, "engine": "内置 OOXML 表格引擎（保留合并表头与公式缓存值）" + (" + openpyxl" if opt_mods["openpyxl"] else ""), "note": "就绪"},
        {"format": "DOCX", "ready": True, "engine": "内置 OOXML 文档引擎（含合并单元格、文本框与页眉页脚）", "note": "就绪"},
        {"format": "EML / message/rfc822", "ready": True, "engine": "内置邮件与多层引用切分引擎", "note": "就绪"},
        {"format": "MSG / OLE2 嵌入对象 (.bin)", "ready": True, "engine": "extract-msg + 内置 CFBF/MAPI" if opt_mods["extract_msg"] else "内置 CFBF / MAPI / Ole10Native 二进制引擎", "note": "就绪"},
        {"format": "ZIP / TAR / TGZ / GZ", "ready": True, "engine": "内置标准库归档递归解包器", "note": "就绪"},
        {"format": "TXT / MD / JSON / HTML / XML / RTF", "ready": True, "engine": "striprtf + 内置多编码文本提取器" if opt_mods["striprtf"] else "内置文本/HTML/RTF 基础提取器", "note": "就绪"},
        {"format": "PDF（文本与嵌入文件）", "ready": True, "engine": "pypdf 增强" if opt_mods["pypdf"] else "内置基础 PDF 解析引擎（复杂字体建议装 pypdf）", "note": "已安装 pypdf" if opt_mods["pypdf"] else "建议装 pypdf"},
        {"format": "7z / RAR 压缩包", "ready": bool(seven_z or opt_mods["py7zr"] or opt_mods["rarfile"]), "engine": seven_z or ("py7zr/rarfile" if (opt_mods["py7zr"] or opt_mods["rarfile"]) else "缺少 7-Zip / py7zr / rarfile"), "note": "就绪" if (seven_z or opt_mods["py7zr"] or opt_mods["rarfile"]) else "缺少时将标记 missing_tool"},
        {"format": "旧版 .xls", "ready": opt_mods["xlrd"], "engine": "xlrd" if opt_mods["xlrd"] else "未安装 xlrd", "note": "需安装 xlrd"},
        {"format": "旧版 .ppt / .doc", "ready": bool(soffice), "engine": f"LibreOffice ({soffice})" if soffice else "未检测到 LibreOffice", "note": "建议另存为 .pptx/.docx 或安装 LibreOffice"},
        {"format": "本地 OCR / 精确 Token 计数", "ready": opt_mods["rapidocr_onnxruntime"], "engine": "rapidocr 已就绪" if opt_mods["rapidocr_onnxruntime"] else "未安装本地 OCR（图片保留原图节点供宿主视觉复核）", "note": "tiktoken 已就绪" if opt_mods["tiktoken"] else "当前使用保守字符估算"},
    ]

    return {
        "python_version": py_ver,
        "python_supported": py_ok,
        "os": platform.platform(),
        "seven_z_path": seven_z,
        "soffice_path": soffice,
        "dependencies": deps_status,
        "missing_recommended": missing_recommended,
        "missing_optional": missing_optional,
        "all_recommended_installed": len(missing_recommended) == 0,
        "optional_modules": opt_mods,
        "formats": formats,
    }


def install_dependencies(requirements_path: Path) -> dict[str, Any]:
    """调用当前 Python 环境的 pip 安装 requirements.txt 全部依赖。"""
    if not requirements_path.is_file():
        return {"ok": False, "returncode": 1, "output": f"未找到依赖文件：{requirements_path}"}
    proc = subprocess.run(
        [sys.executable, "-m", "pip", "install", "-r", str(requirements_path)],
        text=True,
        encoding="utf-8",
        errors="replace",
        capture_output=True,
    )
    return {
        "ok": proc.returncode == 0,
        "returncode": proc.returncode,
        "output": (proc.stdout + "\n" + proc.stderr).strip(),
    }


def render_init_guide(rules: dict[str, Any], caps: dict[str, Any], install_result: dict[str, Any] | None = None) -> str:
    """生成初始化后优先展示依赖状态、安装方法与中文使用引导的 Markdown。"""
    lines: list[str] = [
        "# 设备选型流程遵从性审核 Skill（equipment-selection-audit）— 初始化与环境检查",
        "",
        "本 Skill 用于在本地对生产设备采购与选型材料执行 14 项流程遵从性审核，直接提供文件、压缩包、邮件或项目目录即可工作。",
        "",
    ]
    if install_result is not None:
        status_txt = "✅ 依赖安装命令执行成功" if install_result["ok"] else "⚠️ 依赖安装未完全成功（请检查网络或手动安装）"
        lines += [f"> **依赖安装回执**：{status_txt}", ""]

    missing_cnt = len(caps["missing_recommended"])
    rec_status = "✅ 推荐依赖已全部安装就绪" if caps["all_recommended_installed"] else f"⚠️ 尚有 {missing_cnt} 项推荐依赖未安装（建议先装齐以获得完整格式支持）"
    lines += [
        "## 一、运行环境与依赖检查（请先确认依赖已安装）",
        "",
        f"- **Python 环境**：Python {caps['python_version']}（{'满足 >=3.10 要求' if caps['python_supported'] else '⚠️ 建议升级至 Python 3.10+'}）｜ {caps['os']}",
        f"- **外部工具**：7-Zip = `{caps['seven_z_path'] or '未检测到'}` ｜ LibreOffice = `{caps['soffice_path'] or '未检测到'}`",
        f"- **推荐依赖状态**：{rec_status}",
        "",
        "| 依赖包（requirements.txt） | 级别 | 用途 | 当前状态 |",
        "|:---|:---:|:---|:---:|",
    ]
    for dep in caps["dependencies"]:
        grp = "推荐安装" if dep["group"] == "recommended" else "按需扩展"
        st = "✅ 已安装" if dep["installed"] else "❌ 未安装"
        lines.append(f"| `{dep['package']}` | {grp} | {dep['purpose']} | {st} |")

    if caps["missing_recommended"] or caps["missing_optional"]:
        lines += [
            "",
            "### 依赖安装方法（首次部署请先执行）",
            "",
            "```sh",
            "# 方式 1：一键自动安装全部依赖并复检（推荐）",
            "python scripts/tmg_audit.py init --install-deps",
            "",
            "# 方式 2：使用 pip 手动安装",
            "python -m pip install -r requirements.txt",
            "```",
            "",
            "> **离线兜底说明**：若当前处于无网络/受限环境暂无法安装上述包，内置标准库解析引擎仍支持常规 `.pptx`/`.docx`/`.xlsx`/`.eml`/`.msg`/`.zip`/`.tar`/`.gz` 与基础 `.pdf`；但旧版 `.xls`、`.7z`/`.rar`（无 7-Zip 时）、复杂 PDF 字体及本地 OCR 需要装齐对应依赖。",
        ]

    lines += [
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
        "## 三、14 项流程遵从性检查清单与启动门槛",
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
        "## 四、接下来你可以这样直接开始",
        "",
        "1. **全流程预检并自动审核**：",
        "   > 使用 equipment-selection-audit 审核 `./项目A材料` 目录，先列出能做哪些检查、还缺什么，然后依次审核并给我总报告和单项报告。",
        "2. **仅做材料预检与附件深挖**：",
        "   > 先用 equipment-selection-audit 预检 `./A17-技术评估报告.pptx` 和 `./邮件归档.zip`，看看里面都包含什么材料、能启动哪些检查。",
        "3. **只审指定检查项**：",
        "   > 对 `./项目材料` 只做「时间逻辑检查」和「供应商应答符合性」。",
        "4. **缺件时部分审核 / 按编号纠正材料归类**：",
        "   > 文件 F0003 其实是《技术标准评审会议纪要邮件》，请按此修正后，就算缺少会签截图也先做部分审核。",
        "5. **指定其他采购方发件域**：",
        "   > 本项目采购方发件域为 `example.com`，请按此口径审核时间逻辑。",
        "",
        "请确认依赖已装妥后，直接把需要审核的**文件、压缩包、邮件或项目文件夹路径**发给我。",
    ]
    return "\n".join(lines)


def load_rules_default() -> dict[str, Any]:
    rules_path = Path(__file__).resolve().parents[1] / "rules" / "tmg_rules.json"
    return json.loads(rules_path.read_text("utf-8"))


if __name__ == "__main__":
    caps = probe_capabilities()
    rules = load_rules_default()
    print(render_init_guide(rules, caps))
