# Excel Table Generator Skill (`excel-table-generator`)

一个用于 AI Agent 的可复用技能（Skill），能够根据自然语言需求自动设计并生成排版专业、带动态公式与示例数据的 Microsoft Excel（`.xlsx`）表格文件。

## 技能介绍

### 核心能力

- **按场景自动设计表结构**：内置四大高频表格模板蓝图，自动匹配字段与汇总逻辑：
  - **项目与任务管理**：排期表、里程碑计划、进度跟踪、待办清单（含 `COUNTA` / `COUNTIF` / `AVERAGE` 进度统计）。
  - **财务与数据统计**：预算表、报销单、费用台账、KPI 汇总（输入列与计算列分离，内置 `SUM` / `SUMIF` / 占比与差异公式）。
  - **对比与整理矩阵**：竞品分析、技术选型对比、供应商评估、信息台账（支持 `SUMPRODUCT` 加权评分）。
  - **学术论文对比表**：默认涵盖标题、年份与会议、研究问题、核心方法、数据集、关键指标、优点、局限性与原文链接，针对长文本自动换行排版。
- **动态公式优先**：所有汇总、均值、占比与计数均写入标准英文 Excel 公式，避免硬编码，兼容各语言版本 Excel 与 LibreOffice。
- **即开即用的示例数据**：当用户仅描述需求未提供明细时，自动填充 3-6 行贴合场景的示例数据；当用户提供真实数据或论文资料时，严格按原数据填充不虚构。
- **中文友好排版**：按中文字符 2 倍宽度计算列宽并自动估算多行行高，搭配深蓝表头、斑马纹、条件格式徽章、冻结窗格与自动筛选。
- **复杂需求先确认**：简单单表直接出成品；涉及多工作表、复杂评分规则或模糊需求时先输出字段方案确认，减少返工。

### 触发条件

当用户提出生成、设计或制作表格、排期表、预算表、对比矩阵、论文对比表、Excel 模板等需求，且未明确要求 Google Sheets、CSV 或纯聊天 Markdown 表格时自动触发。

---

## 仓库目录结构

```text
excel-table-generator/
├── README.md                                 # 技能介绍、配置与使用说明
├── LICENSE                                   # MIT 开源协议
├── .gitignore                                # Git 忽略规则
└── skills/
    └── excel-table-generator/
        └── SKILL.md                          # 技能核心定义文件（YAML Frontmatter + 指令）
```

> 目录遵循标准 `skills/<skill-name>/SKILL.md` 规范，方便通过 Skills CLI 或主流 AI Agent 平台直接导入。

---

## 上传到 GitHub 步骤

### 方式一：使用 Git 命令行上传

1. 解压 `excel-table-generator-github.zip`，进入解压后的 `excel-table-generator` 目录。
2. 在 GitHub 上新建一个空仓库（例如 `excel-table-generator`，不要勾选自动生成 README）。
3. 在本地终端运行以下命令：

```bash
cd excel-table-generator
git init
git add .
git commit -m "feat: add excel-table-generator skill"
git branch -M main
git remote add origin https://github.com/<你的GitHub用户名>/excel-table-generator.git
git push -u origin main
```

### 方式二：GitHub 网页直接上传

1. 在 GitHub 新建空仓库后，点击页面上的 **uploading an existing file**。
2. 将解压后的 `README.md`、`LICENSE`、`.gitignore` 以及 `skills` 文件夹直接拖入上传区域。
3. 填写提交信息（如 `Initial commit: add excel-table-generator skill`），点击 **Commit changes** 即可。

---

## 安装与配置说明

### 1. 在支持 Skills 的 AI 助手中导入

- **网页/客户端 UI 导入**：在技能管理页面选择「导入技能 / Upload Skill」，直接上传 `skills/excel-table-generator/SKILL.md` 文件（或整个仓库 ZIP 包）。
- **通过 GitHub 仓库导入**：上传到 GitHub 后，支持 `skills` CLI 的环境可直接运行：

```bash
npx skills add <你的GitHub用户名>/excel-table-generator --skill excel-table-generator
```

- **本地 Agent 目录配置**：如果你使用本地 Agent 框架，将 `skills/excel-table-generator/` 文件夹复制到对应工具的 `skills/` 目录即可自动加载。

### 2. 本地运行环境依赖（供 Agent 执行生成脚本使用）

该技能通过 Python 生成 `.xlsx` 文件，执行环境需具备：

- **Python 3.9+**
- **openpyxl**（必需）：

```bash
pip install openpyxl
```

- **LibreOffice**（可选，推荐）：用于在无头模式下自动重算公式缓存并导出 PDF/PNG 预览图。

### 3. 自定义配置方法

你可以直接编辑 `skills/excel-table-generator/SKILL.md` 定制默认行为：

- **调整触发词**：修改顶部 YAML frontmatter 中的 `description` 字段，增减中英文关键词。
- **修改默认配色与字体**：在 `### 4. Build and Style the .xlsx File` 中替换主色（默认 `#1F4E78`）、斑马纹颜色（默认 `#F7F9FC`）或默认字体。
- **扩展自定义表格类型**：在 `### 2. Design the Table Blueprint by Type` 中新增你的专属表格蓝图（如测试用例表、CRM 客户跟进表等）。

---

## 使用示例

安装并启用后，可直接用自然语言测试：

- **学术论文对比**：「帮我做一份大语言模型微调方向的论文对比表，先包含常见方法、数据集和优缺点维度」
- **项目排期跟踪**：「帮我生成一个 Q2 移动 App 上线项目排期表，包含负责人、优先级、状态和自动完成率统计」
- **预算与费用统计**：「帮我做一份部门季度市场活动预算表，按渠道分类并自动计算预算差异和占比」
- **方案/竞品对比**：「帮我做一份 4 款主流向量数据库的选型对比表，带加权评分公式」

---

## License

本项目采用 [MIT License](./LICENSE) 开源协议。
