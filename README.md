# AI Process Analyzer · AI流程适配性分析工程师

> **企业级流程AI适配性分析框架** — 基于AI First原则，对业务流程说明文档进行系统性AI适配性评估，生成完整的分析报告（Excel + PDF双格式输出）。

[![Version](https://img.shields.io/badge/version-1.0.0-blue)]()
[![Framework](https://img.shields.io/badge/framework-Claude%20Code%20Skill-purple)]()
[![Language](https://img.shields.io/badge/language-Python%203.10%2B-green)]()
[![License](https://img.shields.io/badge/license-MIT-orange)]()

---

## 📋 概述

**AI Process Analyzer** 是一个面向企业流程管理团队的 AI 赋能诊断工具。它能够：

- 📄 读取企业 L4/L5 级业务流程说明书（.docx），自动提取活动节点与流程结构
- 🔍 对每个活动节点进行 **六维度AI适配性评分**，判定AI介入深度
- 🗺️ 生成包含 **AI适配性总览、能力映射、实施路线图、数据就绪度评估、投入产出测算** 的完整分析报告
- 🎯 设计 **AI Agent + 数据治理 + 权责固化 + 费用管理** 的闭环落地行动计划

### 适用场景

| 场景 | 说明 |
|------|------|
| **流程数字化转型** | 评估现有流程各环节的AI取代/增强潜力 |
| **AI项目立项** | 为AI赋能项目提供量化决策依据和优先级排序 |
| **流程再造** | 基于AI能力重新设计人机协同的流程链路 |
| **ROI测算** | 量化AI投入产出，支持投资决策 |

---

## 🚀 快速开始

### 环境要求

- **Claude Code** 环境（支持 Skill 框架）
- **Python 3.10+**
- 依赖：`python-docx`, `openpyxl`, `reportlab`（自动检测，缺失会提示安装）
- 操作系统：Windows / macOS / Linux（中文环境）

### 安装

将本仓库克隆到 Claude Code 的 skills 目录下：

```bash
# 进入 Claude Code skills 目录
cd ~/.claude/skills/

# 克隆仓库
git clone https://github.com/your-org/ai-process-analyzer.git

# 或手动下载解压到该目录
```

### 验证安装

```bash
# 检查目录结构
ls -la ~/.claude/skills/ai-process-analyzer/

# 应看到以下结构
ai-process-analyzer/
├── SKILL.md
├── reference/
├── scripts/
└── templates/
```

---

## 📖 使用方法

### 方式一：在 Claude Code 中直接调用（推荐）

在 Claude Code 对话中：

```
/ai-process-analyzer 请分析这份流程文档的AI适配性
```

或直接描述任务：

```
用 ai-process-analyzer 分析一下 [流程文档.docx] 的 AI 适配性，生成 Excel 和 PDF 报告
```

系统会自动：
1. 读取流程文档中的活动节点信息
2. 对每个节点进行六维度评分
3. 生成完整的分析报告

### 方式二：使用命令行脚本

```bash
# 分析流程文档，指定企业名称
python scripts/generate_report.py ./流程说明书.docx A公司

# 仅生成Excel报告
python scripts/generate_report.py ./流程说明书.docx --format excel

# 指定自定义输出目录
python scripts/generate_report.py ./流程说明书.docx --output ./reports/
```

### 方式三：使用模板快速上手

```bash
# 查看模板示例
ls templates/

# 基于模板生成分析
python scripts/generate_report.py templates/template_process.docx "A公司"
```

---

## 📂 输入规范

### 支持的流程文档格式

| 属性 | 要求 |
|------|------|
| **文档格式** | Microsoft Word (.docx) |
| **流程级别** | L4（跨职能泳道图+活动表）或 L5（含节点编号/描述/角色/输入输出/KCP） |
| **语言** | 中文（主要支持）或 English |
| **推荐内容** | 活动节点列表（编号+名称+描述+角色+输入+输出）、决策分支逻辑、流程接口 |

### 模板示例

仓库附带一份脱敏后的流程文档模板 `templates/template_process.docx`，可作为流程文档编写的参考格式。

该模板包含：
- ✅ 流程目的与范围
- ✅ 术语定义表
- ✅ 活动节点明细（编号/名称/描述/角色/输入/输出）
- ✅ 决策分支逻辑
- ✅ 角色职责矩阵

---

## 📊 输出规范

每次分析生成 **2 份文件**：

### 1. Excel 分析报告（.xlsx）

包含 **7 个 Sheet**：

| Sheet | 内容 | 关键列 |
|-------|------|--------|
| **Sheet 1** AI适配性总览矩阵 | 逐节点分析总表 | 节点/名称/适配性/原因/替代比例/评分 |
| **Sheet 2** AI能力-活动详细映射 | AI能力 × 节点的P/S矩阵 | 11类AI能力 × 所有节点的标记 |
| **Sheet 3** AI赋能流程链路与实施路线图 | **双轨并行**实施计划 | 阶段/优先级/重构链路/AI赋能说明/周期/前置依赖/预估人天/KPI |
| **Sheet 4** 数据就绪度评估 | 13节点数据地基检查 | 数据项/来源/状态(已有/需治理/需新建)/治理工作量/Owner/风险 |
| **Sheet 5** 投入产出与人机责任矩阵 | ROI + 权责边界 | 年处理量/当前人天/AI后人天/节省/AI边界/人类权力/协作模式 |
| **Sheet 6** AI赋能后续落地行动计划 | 可执行任务包 | AI Agent设计/数据治理工作包/权责固化/费用管理（均指定部门+人+时限）|
| **Sheet 7** 人天估算标准参考 | 估算方法论依据 | 类比法/参数法/专家法 + 复杂度分级 + 行业对标 |

### 2. PDF 结构化报告（.pdf）

一章不多，一章不少——**10 章正文 + 5 个附录**：

| 章节 | 核心内容 |
|------|---------|
| 封面 + 目录 | 企业名、报告名、版本、日期 |
| 第1章 执行摘要 | 核心发现、评估结论一览、核心建议 |
| 第2章 流程概述 | 流程基本信息、双路径说明、13节点列表 |
| 第3章 AI适配性分析总览 | 六维度方法论、评分标准、适配性分布 |
| 第4章 逐节点详细分析（核心章节） | 每个节点统一模板：评估结论/AI能力/数据就绪度/人机协作 |
| 第5章 AI能力映射矩阵 | 11类AI能力定义表 + 节点-能力映射 |
| 第6章 实施路线图 | 双轨并行策略 + 四阶段计划 + 前置依赖 |
| 第7章 数据就绪度评估 | 数据现状 + 治理工作计划 |
| 第8章 投入产出与人机责任 | 年度ROI测算 + AI决策边界 + 四种协作模式 |
| 第9章 风险与建议 | 核心风险 + 应对措施 + 投资回报总结 |
| 第10章 AI赋能后续落地行动计划 | AI Agent设计/6大数据治理工作包/权责固化三步走/AI费用管理 |
| 附录A-E | 方法论详解/人天估算标准/术语表/参考文档/版本记录 |

---

## 🧠 方法论

### 六维度评分模型

对每个活动节点从 6 个维度评分（1-5分），加权计算综合得分：

```
综合评分 = 规则明确性×25% + 数据可获得性×20% 
         + (6-风险敏感度)×20% + (6-人员判断附加值)×15%
         + 自动化可行性×10% + (6-合规约束)×10%
```

### 适配性判定规则

| 判定 | 条件 | 含义 |
|------|------|------|
| 🟢 **完全AI驱动** | 综合分≥4.0 且 风险敏感度≤2 | AI全自动执行，人仅处理异常 |
| 🔵 **AI辅助+人类决策** | 综合分 2.5~4.0 | AI做分析/起草，人做最终决策 |
| ⚪ **不适用AI** | 综合分<2.5 或 合规约束=5 | 必须人工处理 |

### 11 类 AI 能力映射

| 编号 | AI能力 | 典型应用 |
|------|--------|---------|
| C01 | 规则引擎 (Rule Engine) | 条件判断、权限验证、自动化触发 |
| C02 | 自然语言处理 (NLP) | 文本理解、内容生成、语义分析 |
| C03 | 计算机视觉 (CV) | 图像/视频中的元素识别与定位 |
| C04 | OCR文字识别 | 截图/PDF/扫描件文字提取 |
| C05 | 预测分析 (Predictive Analytics) | 趋势预测、价值评估、高峰排程 |
| C06 | 知识图谱 (Knowledge Graph) | 实体关系推理、依赖链路追踪 |
| C07 | RPA (机器人流程自动化) | 跨系统状态变更、数据搬运 |
| C08 | 异常检测 (Anomaly Detection) | 违规模式发现、异常行为识别 |
| C09 | 推荐引擎 (Recommendation Engine) | 策略推荐、优先级排序 |
| C10 | 流程挖掘 (Process Mining) | 流程效率分析、瓶颈识别 |
| C11 | 大语言模型 (LLM) | 摘要生成、审核Copilot、报告起草 |

### 双轨并行策略

```
轨道A：自动化轨                    轨道B：AI基建轨
┌────────────────────┐             ┌────────────────────┐
│ 规则引擎 + RPA      │   并行不悖  │ 知识图谱 + CV + LLM │
│ 低风险、高就绪度    │ ←───────→  │ 高价值、需数据治理  │
│ 1-2个月可见收益     │             │ 3-6个月可见收益     │
└────────────────────┘             └────────────────────┘
```

### 人天估算参考

采用三种方法相互校验：**类比估算法**（参照历史数据） / **参数估算法**（基于驱动因子） / **专家判断法**（Delphi法）。

复杂度分级：

| 类型 | 简单 | 中等 | 复杂 | 极复杂 |
|------|------|------|------|--------|
| 数据治理类 | 3-8人天 | 10-20人天 | 20-40人天 | 40-80人天 |
| 系统开发类 | 5-15人天 | 15-30人天 | 30-60人天 | 60-120人天 |
| 组织变革类 | 3-5人天 | 5-15人天 | 15-30人天 | 30-60人天 |

详见 `reference/人天估算标准.md`。

---

## 📁 项目结构

```
ai-process-analyzer/
├── SKILL.md                          # 技能定义文件（Claude Code入口）
├── reference/
│   └── 人天估算标准.md               # 人天估算参考标准与依据
├── scripts/
│   ├── generate_report.py            # 主分析脚本（可参数化传入企业名）
│   ├── generate_template_pdf.py      # PDF模板生成器
│   └── create_templates.py           # 模板初始化工具
├── templates/
│   ├── template_process.docx         # 流程说明书脱敏模板（示例）
│   ├── template_analysis.xlsx        # Excel分析模板（7个Sheet）
│   └── template_report.pdf           # PDF报告模板（示例）
├── README.md                         # 本文件
└── LICENSE                           # 开源协议
```

---

## 🛠️ 定制化

### 企业品牌定制

如果需要将输出报告的企业名称和品牌色替换为你的企业：

1. 在 `scripts/generate_report.py` 中修改 `COMPANY_DEFAULT` 和 `BRAND_DEPT` 常量
2. 在 `scripts/generate_template_pdf.py` 中修改 `COMPANY` 和 `DEPT` 变量
3. 可通过命令行参数传入：`python generate_report.py ./流程.docx "你的公司名"`

### 输出语言

目前主要支持中文。英文版本的输出模板在开发中，可通过设置 `LANGUAGE=en` 切换。

### 报告结构定制

- **Excel**：直接修改 `scripts/create_templates.py` 中的 Sheet 定义
- **PDF**：直接修改 `scripts/generate_template_pdf.py` 中的章节构建函数

---

## 📋 使用示例

### 示例 1：分析销售合同审批流程

```bash
# 输入：销售合同审批流程.docx
python scripts/generate_report.py ./销售合同审批流程.docx "某科技公司"
```

**输出示例（摘要）：**
```
读取到 8 个活动节点
节点01 - 发起合同申请  → AI辅助+人类决策 (3.5/5)
节点02 - 法务合规审查  → AI辅助+人类决策 (2.9/5)
节点03 - 合同条款审批  → 不适用AI (2.2/5)
...
Summary: {'完全AI驱动': 1, 'AI辅助+人类决策': 6, '不适用AI': 1}
完整报告已生成：./销售合同审批流程_AI适配性分析_20260616.xlsx
```

### 示例 2：分析采购付款流程

```bash
python scripts/generate_report.py ./采购付款流程.docx
```

---

## 🤝 贡献指南

欢迎贡献！请遵循以下步骤：

1. Fork 本仓库
2. 创建功能分支：`git checkout -b feature/amazing-feature`
3. 提交变更：`git commit -m 'feat: Add amazing feature'`
4. 推送到分支：`git push origin feature/amazing-feature`
5. 提交 Pull Request

### 开发规范

- 遵循现有代码风格（PEP 8）
- 中文注释，关键函数附带英文 docstring
- 新功能请附测试用例
- 更新相关文档

---

## 📄 License

本项目采用 MIT 协议授权。详见 [LICENSE](LICENSE) 文件。

---

## 📬 联系与支持

- **问题反馈**：请提交 [GitHub Issues](https://github.com/your-org/ai-process-analyzer/issues)
- **功能建议**：欢迎通过 Issues 或 Discussions 讨论
- **企业内部部署**：请联系项目维护团队获取支持

---

## 🙏 致谢

- 本工具基于 Claude Code Skill 框架构建
- 方法论文献参考：AI First Framework (Accenture), Process Mining Handbook (van der Aalst)
- 行业对标数据参考：Gartner AI Maturity Model, McKinsey AI adoption metrics

---

<p align="center">
  <sub>Made with ❤️ for process management teams everywhere</sub>
</p>
