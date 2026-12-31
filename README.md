# 🏥 `nursing-proposal-writer` — 江苏省专科护士开题/结业报告及临床护理科研标书通用 AI 技能群

[![Version](https://img.shields.io/badge/version-3.0.0-blue.svg)](#)
[![Standard](https://img.shields.io/badge/standard-江苏省专科护士双基地体例_%7C_市局院级护理标书-success.svg)](#)
[![Designs](https://img.shields.io/badge/study_designs-17类全专科研究范式-orange.svg)](#)
[![Automation](https://img.shields.io/badge/docx_automation-上标修复_%7C_六合一体检_%7C_官方三线表排版-brightgreen.svg)](#)
[![Privacy](https://img.shields.io/badge/privacy-Zero--PII_严格脱敏屏蔽-critical.svg)](#)
[![Compatible](https://img.shields.io/badge/compatible-Antigravity_%7C_Claude_Code_%7C_Codex_CLI_%7C_Gemini_CLI-purple.svg)](#)

> 👋 **零基础临床护士请先看这里**：不懂代码、不想记术语？请直接打开 👉 **[《📘 小白保姆级使用说明书（复制话术即用）》](./小白使用说明书.md)**！
> 
告诉你的智能体：请帮我安装这个skill https://github.com/DiazepamG/nursing-proposal-writer

**初心：skill不是许愿池，它可以帮你省下不必要浪费的时间，但是不能帮你编造伪科学的科研问题，也不会一键生成你的课题成果，从0-1的过程，是你自己的事。**





---

## 📖 项目简介

本项目面向**江苏省各专科护士培训基地（手术室、急危重症 ICU、急诊急救、儿科/新生儿、妇产/助产、骨科、肿瘤、心血管、糖尿病、老年、中医、伤口造口失禁、血液净化、麻醉、消毒供应、康复及护理管理等全专科通用）**的结业报告与开题报告撰写，同时兼容**医院院级课题、市卫生健康委及市/区科技局临床护理科研标书（“写本子”）**。

技能群在 **33 份省级专科护士真实开题/结业报告全样本（1,303 页）脱敏方法学提炼**的基础上，深度融合了 `ChineseResearchLaTeX` 国自然标书技能族的**临床医学推理式立项、参考文献 L1–L3 三层防伪核验、研究内容 S-T-V 闭环编排、工作基础条件对位与风险兜底、以及 P0–P2 模拟专家函评质控体系**，实现“格式零违规、方法不串台、统计可复算、隐私零泄露”。

---

## 🗂️ GitHub 仓库目录结构（Skill Suite Layout）

```text
nursing-proposal-writer/                        # 主技能根目录（全局技能名保持不变）
├── 小白使用说明书.md                            # 【零门槛上手】给临床护士的大白话用法指南与 5 大复制即用话术
├── README.md                                   # 技能群总览、工作流图、模块说明与推荐 Prompt 模板
├── SKILL.md                                    # 【核心主控 Skill】任务分流、隐私脱敏、双基地体例、17类路由与15项红线
├── scripts/                                    # 【Word (.docx) 自动化排版与确定性校验三剑客】
│   ├── docx_builder_utils.py                   # 工具 1：宋体+TNR双字体绑定、前置无页码+正文从1起算、三线表与原生路线图组件
│   ├── format_docx_citations.py                # 工具 2：引文角标自动右上标化、连号合并、标点前移、平排例外保护与只读检查
│   └── audit_proposal_docx.py                  # 工具 3：六合一只读硬指标体检（三级经费算账/引文双向对账/题目/附录/PII/断链）
└── references/                                 # 【按需渐进加载的子技能参考专册群】
    ├── study-designs-guide.md                  # 专册 1：17 类临床护理研究设计方法学、样本量公式、统计判据与专科分类伦理
    ├── argumentation-and-qc.md                 # 专册 2：临床立项推理、L1-L3 引用防伪、9大真本子排雷与 P0-P2 专家函评
    ├── templates-and-appendices.md             # 专册 3：全脱敏前置页、三级配平经费表与高频附录（Delphi/访谈/OSCE/SOP）骨架
    └── defense-and-qa.md                       # 专册 4：5~8分钟开题答辩PPT 10页黄金配比、逐字讲稿与17类设计评委追问防御库
```

---

## 🔄 推荐工作流（End-to-End Workflow）

```mermaid
flowchart LR
    A["1. 任务与三开关识别<br/>(全套结业 vs 纯开题<br/>11章 vs 12章体例)"] --> B["2. 17类研究设计路由<br/>(study-designs-guide<br/>方法配方 + 专科分类伦理)"]
    B --> C["3. 推理式立项与三层引文核验<br/>(argumentation-and-qc<br/>破除拼盘 + L1~L3防伪)"]
    C --> D["4. 官方版式构建与自动上标<br/>(docx_builder_utils +<br/>format_docx_citations)"]
    D --> E["5. 六合一硬指标确定性体检<br/>(audit_proposal_docx<br/>经费算账/对账/PII/断链拦截)"]
    E --> F["6. 开题答辩PPT与评委追问防御<br/>(defense-and-qa<br/>5分钟讲稿 + 必杀题应答)"]
```

---

## 🧩 技能群模块清单与推荐 Prompt 模板

### 1. [`SKILL.md`](./SKILL.md) — 专科护士开题/结业报告主控编排器（入口 Skill）

- **状态**：✅ 稳定（v3.0.0）
- **类型**：📝 核心主控（默认激活）
- **功能**：统一接管新写、重构、润色、只读审查四类任务；强制执行**零个人信息（PII）隐私屏蔽**；自动路由江苏省不同基地的**十一章经典版 / 十二章科研基地版**体例及 **15 类研究设计**；执行 Word 官方排版契约、三级经费配平与完稿 15 项红线自检。
- **使用场景**：从零起草结业报告全套包或纯开题正文、按基地模板转换体例、对已有草稿做保真重构或语言消肿润色。
- **推荐 Prompt 模板**：

```text
请使用 nursing-proposal-writer 起草开题报告：
- 专科方向：[如：重症护理 / 儿科护理 / 手术室护理 / 中医护理]
- 课题题目：[填入课题全称]
- 文档模式：模式 1（结业报告全套包，含学习体会与附录）/ 模式 2（纯开题报告正文）
- 基地体例：体例 A（经典十一章，双表制经费）/ 体例 B（十二章含理论基础与预期结果，三列经费简表）
- 研究设计：[如：D03 潜在剖面分析 LPA / D04 解释性序列混合研究 / D10 Meta+机器学习+SHAP预测模型 / D13 ADDIE培训方案构建+防污染类实验]
- 已有材料与约束：优先调用本地已核实文献库，缺失的医院行政数据与个人信息一律用 [待补充：XXX] 脱敏占位，严禁编造文献或数据。
```

---

### 2. [`references/study-designs-guide.md`](./references/study-designs-guide.md) — 17 类临床护理研究设计方法学、统计引擎与专科伦理库

- **状态**：✅ 稳定（v3.0.0）
- **类型**：📐 方法学与伦理专册（写第三章、核算样本量、选统计方法、定制专科伦理条款时加载）
- **功能**：提供覆盖临床护理全谱系 **17 类研究设计（`D01`～`D17`）**的正向结构配方（Positive Recipes）与**全专科 6 大特殊场景分类医学伦理审查标准话术**（儿科分龄双签、本院护士去行政化防胁迫、回顾性病历免除知情同意、ICU/麻醉期代理人同意、对照组期满补偿、量表版权授权）。
- **覆盖的 17 类研究设计**：
  - **观察性、机制与纵向轨迹类**：`D01` 横断面多元回归、`D02` SEM 中介/调节模型、`D03` LCA/LPA 潜类别/潜剖面异质性、`D16` LCGA/LGMM 纵向潜类别增长轨迹研究；
  - **混合、质性与需求类**：`D04` 解释性序列混合研究（`QUAN → qual`）、`D05` 独立质性研究与患者旅程地图（Patient Journey Map）、`D06` Kano / 改进版 Kano 服务需求与 Better-Worse 矩阵研究；
  - **工具研发与跨文化类**：`D07` 本土专科量表/风险工具编制（含 ROC 风险分级）、`D08` 国外量表 Brislin 汉化与跨文化调适；
  - **风险预测模型类**：`D09` 传统 Logistic / LASSO / 列线图预测模型、`D10` PROSPERO Meta 分析驱动 + 多算法机器学习 + SHAP 可解释预测模型；
  - **临床试验与器械创新类**：`D11` 双臂/多臂梯度/析因 RCT（含物理设备参数与中医适宜技术专项规范）、`D12` 护理专利/改良器械非劣效或优效临床验证；
  - **方案构建、敏感指标与循证转化类**：`D13` 理论指导下的护理干预/培训方案构建（ADDIE/Miller/格林模式 + Delphi + AHP 赋权 + 防污染类实验 + OSCE 三联考核）、`D14` 关键节点控制 SOP / 社会网络分析（SNA）质量改进类实验、`D15` 最佳证据总结与 JBI 临床循证实践转化、`D17` Donabedian 三维质量结构专科护理敏感质量指标体系构建与实证查检。
- **推荐 Prompt 模板**：

```text
请调用 nursing-proposal-writer（加载 references/study-designs-guide.md）：
针对课题《[课题名称]》，按 [D07 本土量表编制 / D10 Meta+机器学习预测模型 / D11 中医适宜技术多臂RCT] 配方，撰写“三、研究方法及技术路线”，列出完整的样本量计算公式与文献参数占位、统计软件及判据阈值，并给出技术路线图节点序列。
```

---

### 3. [`references/argumentation-and-qc.md`](./references/argumentation-and-qc.md) — 医学立项推理、三层引文核验与模拟专家评审器

- **状态**：✅ 稳定（v3.0.0）
- **类型**：🔍 论证与质控专册（写立项依据、只读标书体检、模拟函评挑刺时加载）
- **功能**：破除“概念拼盘”与“张三研究了、李四发现了”流水账；严格把关 15 类设计的因果主张边界；执行参考文献 **L1 存在性 / L2 元数据 / L3 单句语义支持**三层核验；内置 **33 份真本子提炼的 Top 9 高频硬伤扫描器（含角标未上标/标点外置排查）**，输出标准 `P0 / P1 / P2` 专家评审诊断报告。
- **推荐 Prompt 模板**：

```text
请使用 nursing-proposal-writer 的只读审查（QC）模式（加载 references/argumentation-and-qc.md）：
对附件/路径中的开题报告草稿进行模拟专家函评，全程只读不改原稿。重点扫描：立项推理缺口、因果越界、样本量与统计错配、表2经费子项加总、附录量表串台、Word交叉引用断链及个人隐私（PII）残留，输出【给过/有条件通过/不给过】结论、P0/P1/P2 问题清单及最小可行修改序列。
```

---

### 4. [`references/templates-and-appendices.md`](./references/templates-and-appendices.md) — 全脱敏前置页、三级配平经费表与附录骨架库

- **状态**：✅ 稳定（v3.0.0）
- **类型**：📋 模板专册（生成模式 1 前置页、第七章经费表、文末附录套件时加载）
- **功能**：提供 100% 剥离个人隐私信息的标准化表格与附录骨架，包括结业报告封面与 1 页式学员信息表、4 个月四段式通用学习体会、双表制与三列简表制三级配平经费模板、Delphi 四部分专家函询表（含 `Cs/Ca` 量化赋值表）、质性访谈知情同意书与三线表提纲、OSCE 考生/SP/考官三联考核表及节点 SOP 四级条目表。

---

### 5. [`references/defense-and-qa.md`](./references/defense-and-qa.md) — 开题答辩 5～8 分钟汇报与 17 类设计评委必杀追问防御专册

- **状态**：✅ 稳定（v3.0.0）
- **类型**：🎤 答辩衔接专册（交完本子准备开题 PPT、口头汇报逐字稿与专家质询模拟时加载）
- **功能**：内置 **5～8 分钟开题答辩 PPT 黄金 10 页配比表与字数语速控制契约**，以及覆盖全部 17 类研究设计的**基地专家高频必杀追问与“结论先行→方法依据→落地保障”三段式满分应答库**（如横断面因果边界、LPA vs 传统聚类、混合研究防“两张皮”、EFA/CFA 禁共用同批样本、机器学习床旁落地、同科类实验防污染、纵向失访 FIML 处理等）。
- **推荐 Prompt 模板**：

```text
请使用 nursing-proposal-writer（加载 references/defense-and-qa.md）：
基于我当前的开题报告，生成一份 5 分钟（约 1100 字）的开题答辩口头汇报逐字稿（标注对应 PPT 页码 P1~P10），并模拟 5 道基地医疗/护理/统计评委最可能针对我这项研究设计提出的刁钻追问及高分应答话术。
```

---

### 6. `scripts/` — Word (`.docx`) 自动化排版与确定性校验三剑客

- **状态**：✅ 稳定（v3.0.0，均已通过正反用例端到端单元测试）
- **类型**：🔧 Python 自动化引擎
- **三大脚本职责**：
  1. **[`scripts/docx_builder_utils.py`](./scripts/docx_builder_utils.py)**：底层强制绑定中文 `w:eastAsia="宋体/黑体"` 与西文 `Times New Roman`（根治生成 Word 中文变“等线”）、实现模式 1“前置节无页码 + 从学习体会第 1 页重置为 `1` 的底部居中页码”、一键生成标准学术三线表（顶底 `1.5 pt`、表头下 `0.75 pt`、无竖线）及自带“撰写/发表论文”禁词拦截的 Word 原生单向箭头技术路线图。
  2. **[`scripts/format_docx_citations.py`](./scripts/format_docx_citations.py)**：自动将正文/表格中平排未上标的引文（含跨 XML Run 断裂角标）转为右上标、合并连续序号 `[1,2,3] -> [1-3]`、将句末标点外置角标 `。[4,5]` 自动移至标点内侧、智能保护 GB/T 7714“文献[X]”平排例外与段落内 OMML 数学公式，支持 `--check-only` 只读检查。
  3. **[`scripts/audit_proposal_docx.py`](./scripts/audit_proposal_docx.py)**：全程只读，0.5 秒完成 **6 大确定性硬指标体检**——① 第七章表 1/表 2 父子科目与跨表三级自动算账；② `参考文献` 位置、近 5 年占比及正文角标“有引无著/有著无引/乱序”双向对账；③ 内封与正文题目逐字比对；④ 正文 `详见附录 X` 与文末附录双向对账及空壳附录拦截；⑤ 手机号/座机/邮箱/身份证 PII 隐私扫描；⑥ 交叉引用断链 `Error: Reference source not found` 与流程图文本框禁词扫描。
- **调用示例**：

```powershell
# 1. 只读全量硬指标体检（QC 模式必跑，不改原稿）
python scripts/audit_proposal_docx.py draft.docx
python scripts/format_docx_citations.py draft.docx --check-only

# 2. 一键把旧稿未上标的引文修复为规范右上标并复检
python scripts/format_docx_citations.py draft.docx -o draft_fixed.docx
python scripts/audit_proposal_docx.py draft_fixed.docx
```

---

## ⚙️ 安装与跨平台部署

审核通过后，按以下目录部署即可在各 Agent 运行时直接唤醒（技能名固定为 `nursing-proposal-writer`）：

| 运行环境 | 部署路径 | 触发方式 |
| :--- | :--- | :--- |
| **Google Antigravity** | `C:\Users\Administrator\.gemini\config\skills\nursing-proposal-writer\` | 自然语言提及“写本子/开题报告/结业报告/审本子”自动激活 |
| **Claude Code** | `~/.claude/skills/nursing-proposal-writer/` | 自然语言自动匹配 `description` 触发 |
| **OpenAI Codex / Gemini CLI** | `~/.agents/skills/nursing-proposal-writer/` | `/nursing-proposal-writer` 或自然语言触发 |
