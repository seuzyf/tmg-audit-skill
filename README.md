# 设备选型流程遵从性审核 Skill

用于对生产设备选型与采购材料执行 **14 项流程遵从性检查**的独立本地 Skill（Skill 标识：`equipment-selection-audit`）。  
支持在本地 Python `3.10+` 环境中对 PPTX、DOCX、XLSX、EML、MSG、OLE 嵌入对象、ZIP/TAR/GZ 归档及 PDF 进行深度递归提取、邮件多层引用时间线梳理、多供应商应答表逐格核销、超长材料分批处理与证据编号回指。

---

## 一、仓库目录结构

```text
tmg-audit-skill/
├── README.md                  # 本说明文档（安装方法、依赖初始化与使用指南）
├── equipment-selection-audit.zip              # 可直接分发安装的打包 ZIP（与 equipment-selection-audit/ 内容一致）
├── equipment-selection-audit/                 # Skill 本体目录
│   ├── SKILL.md               # Skill 元数据、初始化前置检查与执行规范
│   ├── 使用指南.md            # 中文详细使用手册
│   ├── requirements.txt       # 脚本依赖清单（初始化时优先检查并安装）
│   ├── rules/                 # 随包统一规则（tmg_rules.json + assessment_protocol.md）
│   └── scripts/               # 解析、时间线、分批核销与 CLI 入口
└── test/                      # 独立测试目录（供另一台设备直接验证）
    ├── README.md              # 测试说明与用例清单
    ├── 项目A17-匿名测试材料/   # 可直接用于对话审核或命令行验证的匿名测试文件包
    ├── 参考预期输出/           # 标准运行产生的预检表、附件清单与审核报告示例
    ├── 初始化引导示例.md       # init 命令输出示例
    ├── 测试材料说明与预期结果.md
    ├── fixtures_builder.py    # 标准办公/邮件/PDF/OLE 测试样例构造器
    └── test_acceptance_a_to_g.py  # 全套自动化验收测试套件
```

---

## 二、安装方法与依赖准备（另一台设备快速部署）

### 前置条件
- **Python 3.10 及以上**（已在 Windows + Python 3.14.7 完整实测通过；macOS / Linux + Python 3.10+ 通用）。
- 支持加载本地 Skill 目录、运行 Python 脚本并按用户指定路径读写本地文件的 AI 宿主。

### 第 1 步：获取代码或压缩包

```bash
git clone https://github.com/seuzyf/tmg-audit-skill.git
cd tmg-audit-skill
```

（或者直接下载仓库根目录的 `equipment-selection-audit.zip` 并解压。）

### 第 2 步：安装脚本所需依赖（推荐先装齐）

脚本的完整解析依赖清单位于 `equipment-selection-audit/requirements.txt`（覆盖 `pypdf`、`python-pptx`、`openpyxl`、`extract-msg`、`olefile`、`xlrd`、`striprtf`、`Pillow`、`pypdfium2`，以及按需扩展的 `py7zr`、`rarfile`、`rapidocr-onnxruntime`、`tiktoken`）。

在仓库根目录执行以下命令之一即可自动检测并装齐依赖：

```bash
# 方式 A：使用初始化脚本一键检查并安装全部依赖（推荐）
python equipment-selection-audit/scripts/tmg_audit.py init --install-deps

# 方式 B：先用 pip 安装再运行 init 复检
python -m pip install -r equipment-selection-audit/requirements.txt
python equipment-selection-audit/scripts/tmg_audit.py init
```

> 若当前设备处于无网络受限环境，初始化脚本会直接标出未安装依赖与对应影响；同时内置标准库兜底解析引擎仍可处理常规 `.pptx`/`.docx`/`.xlsx`/`.eml`/`.msg`/`.zip`/`.tar`/`.gz` 及基础 `.pdf`。

### 第 3 步：安装 Skill 到 AI 宿主

将仓库中的 **`equipment-selection-audit/`** 文件夹复制到你所用 AI 宿主的 Skills 目录，确保路径下直接存在 `equipment-selection-audit/SKILL.md`：
- **项目级**：复制到当前项目工作区的 `.agents/skills/equipment-selection-audit` 或 `.skills/equipment-selection-audit`
- **全局级（Windows 示例）**：`%USERPROFILE%\.agents\skills\equipment-selection-audit` 或 `%USERPROFILE%\.gemini\config\skills\equipment-selection-audit`
- **全局级（macOS / Linux 示例）**：`~/.agents/skills/equipment-selection-audit`

已有旧版安装时，先从同一个 Skills 目录移除 `tmg-audit/`，再复制 `equipment-selection-audit/`。

---

## 三、使用用法

### 1. 在 AI 宿主对话中使用

安装并完成依赖准备后，直接在对话中输入以下自然语言指令即可：

- **首次初始化查看依赖与支持清单**：
  > 请启用设备选型流程遵从性审核 Skill（equipment-selection-audit）进行初始化检查，先确认所需依赖是否就绪，再介绍如何开始。

- **使用自带测试文件包端到端试跑**：
  > 请使用 equipment-selection-audit 审核 `./test/项目A17-匿名测试材料` 目录，先列出能做哪些检查、还缺什么，然后依次审核并给我总报告和单项报告。

- **仅做材料预检与嵌套附件排查**：
  > 先用 equipment-selection-audit 预检 `./test/项目A17-匿名测试材料/A17-生产设备技术评估报告.pptx`，看看里面嵌套了哪些附件以及能启动哪几项检查。

- **只审核指定检查项**：
  > 对 `./项目材料` 只做「时间逻辑检查」和「供应商应答符合性」。

- **缺件下部分审核 / 按编号纠正材料归类**：
  > 文件 F0004 其实是《技术标准评审会议纪要邮件》，请按此修正后，就算缺少会签截图也先做部分审核。

- **指定采购方组织发件域**：
  > 本项目采购方发件域为 `buyer-corp.com`，请按该域口径审核时间逻辑。

### 2. 在新设备上通过命令行自检

```bash
# 1) 验证初始化依赖检查与中文引导
python equipment-selection-audit/scripts/tmg_audit.py init

# 2) 运行全套自动化验收测试（约 30 秒）
python test/test_acceptance_a_to_g.py

# 3) 对自带匿名测试文件跑一次预检、时间线与表格核销
python equipment-selection-audit/scripts/tmg_audit.py prepare ./test/项目A17-匿名测试材料 --run ./tmp_run
python equipment-selection-audit/scripts/tmg_audit.py timeline --run ./tmp_run --project A17
python equipment-selection-audit/scripts/tmg_audit.py table-check --run ./tmp_run
```

---

## 四、核心能力与 14 项检查清单

### 核心能力
- **初始化前置依赖检查**：优先扫描 `requirements.txt` 中 13 个关键及扩展依赖包，支持一键 `--install-deps` 自动补齐。
- **任意深度嵌套提取与三态清单**：穿透 `PPT -> OLE -> 邮件 -> ZIP -> 应答表` 等多层结构；同内容按 SHA-256 复用且保留全部路径；图标单列、保留会签截图、隔离坏包并区分“已读 / 存在但未读 / 仅被提及”。
- **PPT 编辑视图真实页码**：按 `ppt/presentation.xml` `p:sldIdLst` 与 `.rels` 映射真实逻辑页序（计入并标注隐藏页），内层 PPT 独立编号，缺 `.rels` 明确标注缺口不猜页码。
- **邮件多层引用时间线（UTC+8）**：切分中英文 Outlook / Gmail / `>` / HTML `<blockquote>` 引用段，换算至 UTC+8（仅有日期不补时分），围绕 5 个节点核对 4 组先后关系并记录排除理由。
- **超长上下文分批与防丢尾**：按可用窗口切片、支持缩批与偏移续读（不丢尾部）、支持中断续审、跨版本并排对照与 `[EXXXX]` / `[FXXXX]` 证据全量反查。

### 9 类送审材料
`《生产设备技术标准》`、`《技术标准评审会议纪要邮件》`、`《供应商技术应答邮件》`、`《生产设备引入需求评审表_机关》`、`《生产设备技术评估报告》`、`《技术评估报告会签日志截图》`、`《技术评估报告 TMG 评审纪要》`、`《独家选型综合风险评估及决策邮件》`、`《供应商技术方案》`

### 14 项流程遵从性检查（固定执行顺序）
1. 需求满足性检查 (`req_satisfaction`)
2. 技术标准完整性规范性 (`standard_completeness`)
3. 框架设备检查 (`framework_equipment`)
4. 技术应答规格书最终版 (`spec_final_version`)
5. 供应商技术方案满足性 (`supplier_proposal_satisfaction`)
6. 技术标准变更检查 (`standard_change_check`)
7. 时间逻辑检查 (`timeline_check`)
8. 供应商应答符合性 (`supplier_reply_compliance`)
9. 潜在供应商检查 (`potential_supplier`)
10. 长名单供应商检查 (`long_list_supplier`)
11. 短名单供应商检查 (`short_list_supplier`)
12. 技术对比分析检查 (`tech_comparison`)
13. 是否经过 TMG 评审 (`tmg_review_check`)
14. 独家风险评估检查 (`exclusive_risk`)
