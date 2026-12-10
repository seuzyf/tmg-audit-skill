# tmg-audit — TMG 生产设备采购流程遵从性本地审核 Skill

`tmg-audit` 是一个可直接在本地运行的中文 AI Skill，用于对生产设备采购材料执行 **14 项 TMG 流程遵从性检查**。  
**无需启动网页服务、Node 后端、LM Studio、外部数据库或配置第二套模型 API**，只需要 Python `3.10+` 与支持本地脚本的 AI 宿主即可开箱运行。

---

## 一、核心特性

1. **零外部依赖开箱即用**：内置纯 Python 解析器，直接支持 `.pptx` / `.docx` / `.xlsx` / `.eml` / `message/rfc822` / `.msg`（MAPI）/ OLE2 嵌入对象 / `.zip` / `.tar` / `.gz` / 基础 `.pdf`（含 `/EmbeddedFiles`）/ `.csv` / `.html` / `.txt` 等格式。
2. **首次初始化自检与中文引导**：调用 `init` 时自动检测本机已就绪格式与可选增强能力，并展示 9 类材料速查、14 项检查项与示例口令。
3. **统一递归展开与三态附件核对**：支持 `PPT -> OLE -> 邮件 -> ZIP -> 应答表` 等任意深度嵌套提取；同内容按 SHA-256 复用解析且保留全部挂载路径；单列附件图标、保留会签截图、隔离坏包并区分“已读 / 存在但未读 / 仅被提及”。
4. **PPT 编辑视图真实页码映射**：严格按 `ppt/presentation.xml` 的 `p:sldIdLst` 与 `.rels` 建立逻辑页序（从 1 起算，计入并标注隐藏页），内层 PPT 独立编号，缺关系文件明确标注缺口而不猜页码。
5. **邮件多层引用时间线（UTC+8）**：切分中英文 Outlook / Gmail / `>` / HTML `<blockquote>` 引用段，去重纯文本与 HTML 重复表示，换算至 UTC+8（仅有日期不补时分），围绕 5 个时间节点核对 4 组先后关系并列出排除理由。
6. **超长上下文分批与防丢尾**：按可用窗口预算切片、本地持久化跨批核销台账（单单元超窗按偏移分片续读不丢尾部），支持中断续审、跨版本并排对照与 `[EXXXX]` / `[FXXXX]` 证据编号全量反查。

---

## 二、仓库目录结构

```text
tmg-audit-skill/
├── README.md                  # 本说明文档（安装方法、使用指南与跨设备验证）
├── tmg-audit.zip              # 可直接分发安装的打包 ZIP（与 tmg-audit/ 内容一致）
├── tmg-audit/                 # Skill 本体目录
│   ├── SKILL.md               # Skill 元数据与执行规范
│   ├── 使用指南.md            # 中文详细使用手册
│   ├── requirements-optional.txt  # 可选增强依赖（核心功能无需安装）
│   ├── rules/                 # 随包统一规则（tmg_rules.json + assessment_protocol.md）
│   └── scripts/               # 零依赖本地解析、时间线、分批核销与 CLI 入口
└── test/                      # 独立测试目录（供另一台设备直接验证）
    ├── README.md              # 测试说明与用例清单
    ├── 项目A17-匿名测试材料/   # 可直接用于对话审核或命令行验证的匿名测试文件包
    ├── 参考预期输出/           # 标准运行产生的预检表、附件清单与审核报告示例
    ├── 初始化引导示例.md       # init 命令预期输出示例
    ├── 测试材料说明与预期结果.md
    ├── fixtures_builder.py    # 标准办公/邮件/PDF/OLE 测试样例构造器
    └── test_acceptance_a_to_g.py  # 覆盖 A–G 全套验收的自动化测试套件
```

---

## 三、安装方法（另一台设备快速部署）

### 前置条件
- **Python 3.10 及以上**（已在 Windows + Python 3.14.7 零外部依赖环境完整实测通过；macOS / Linux + Python 3.10+ 通用）。
- 一个支持加载本地 Skill 目录、运行 Python 脚本并按用户指定路径只读访问文件的 AI 宿主。

### 方式 A：通过 Git 克隆安装（推荐）

```bash
git clone https://github.com/seuzyf/tmg-audit-skill.git
cd tmg-audit-skill
```

将仓库中的 **`tmg-audit/`** 文件夹复制到你所用 AI 宿主的 Skills 目录中，确保宿主加载路径下存在 `tmg-audit/SKILL.md`：
- **通用项目级**：复制到你当前工作区的 `.agents/skills/tmg-audit` 或 `.skills/tmg-audit`
- **全局用户级（Windows 示例）**：复制到 `%USERPROFILE%\.agents\skills\tmg-audit` 或 `%USERPROFILE%\.gemini\config\skills\tmg-audit`
- **全局用户级（macOS / Linux 示例）**：复制到 `~/.agents/skills/tmg-audit`

### 方式 B：通过压缩包安装

直接解压仓库根目录的 `tmg-audit.zip` 到宿主的 Skills 目录即可（解压后应为 `<skills_dir>/tmg-audit/SKILL.md`）。

### 可选增强安装（按需，非必需）

核心功能无需安装任何第三方库。若测试或实际材料包含 `.7z`/`.rar`、旧版 `.xls`、或需要本地 OCR / 精确 `tiktoken` 计数，可按需安装：

```bash
pip install -r tmg-audit/requirements-optional.txt
```

（若本机已安装 `7-Zip`，程序会自动调用 `7z` CLI 处理 `.7z`/`.rar`。）

---

## 四、使用用法

### 1. 在 AI 宿主对话中使用（推荐）

安装完成并新建对话后，可以直接发送以下自然语言指令：

- **首次初始化查看能力与材料清单**：
  > 请启用 tmg-audit 初始化并介绍我能怎么开始审核。

- **使用自带的测试文件包进行完整试跑**：
  > 请用 tmg-audit 审核 `./test/项目A17-匿名测试材料` 目录，先列出能做哪些检查、还缺什么，然后依次审核并给我总报告和单项报告。

- **仅做材料预检与附件深挖**：
  > 先用 tmg-audit 预检 `./test/项目A17-匿名测试材料/A17-生产设备技术评估报告.pptx`，看看里面嵌套了哪些附件以及能启动哪几项检查。

- **只审核指定检查项**：
  > 对 `./项目材料` 只做「时间逻辑检查」和「供应商应答符合性」。

- **缺件下部分审核 / 按编号纠正材料归类**：
  > 文件 F0004 其实是《技术标准评审会议纪要邮件》，请按此修正后，就算缺少会签截图也先做部分审核。

- **指定非华为采购方发件域**：
  > 本次采购方发件域为 `buyer-corp.com`，请按该域口径审核时间逻辑。

### 2. 在新设备上通过命令行自检（验证环境与安装）

```bash
# 1) 验证初始化自检与中文引导输出
python tmg-audit/scripts/tmg_audit.py init

# 2) 运行内置全套 A–G 验收测试（无需联网、不依赖外部测试数据）
python test/test_acceptance_a_to_g.py

# 3) 对自带的匿名测试文件跑一次本地预检与时间线/表格提取
python tmg-audit/scripts/tmg_audit.py prepare ./test/项目A17-匿名测试材料 --run ./tmp_run
python tmg-audit/scripts/tmg_audit.py timeline --run ./tmp_run --project A17
python tmg-audit/scripts/tmg_audit.py table-check --run ./tmp_run
```

---

## 五、14 项检查项与 9 类送审材料一览

### 9 类送审材料
`《生产设备技术标准》`、`《技术标准评审会议纪要邮件》`、`《供应商技术应答邮件》`、`《生产设备引入需求评审表_机关》`、`《生产设备技术评估报告》`、`《技术评估报告会签日志截图》`、`《技术评估报告 TMG 评审纪要》`、`《独家选型综合风险评估及决策邮件》`、`《供应商技术方案》`

### 14 项流程遵从性检查（按固定顺序执行）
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

---

## 六、格式与环境客观限制

- **旧版二进制 Office（`.doc`/`.ppt`/`.xls`）**：可识别类型并抢救内部 OLE 嵌入对象，但主体正文需转换为 `.docx`/`.pptx`/`.xlsx` 或在本机安装 LibreOffice / `xlrd`。
- **`.7z`/`.rar`**：依赖本机 `7-Zip` 或 `py7zr`/`rarfile`；缺失时会在预检清单标记 `missing_tool` 并继续处理其余文件。
- **加密文件与扫描件/截图**：加密 PDF/ZIP 标记为 `encrypted`；纯图片扫描页及会签截图默认保留原图/占位节点由支持多模态的 AI 宿主视觉复核或列为证据缺口。
