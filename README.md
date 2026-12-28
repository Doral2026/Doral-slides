# Doral Slides (`Doral-slides`)

**One prompt → fully editable PowerPoint (.pptx): modular layout, theme & charts, rendered by python-pptx.**

中文 | [English](./README.en.md)

模块化、原生可编辑优先的 AI 演示文稿 Skill：支持将文档、大纲、实景图片或纯主题直接编译为原生 `.pptx`——独立可编辑文本框、带内嵌 Excel 数据的原生图表、原生表格、演讲者备注与过渡效果。

> **🧩 适用客户端**：本 Skill 遵循通用 Agent Skills 规范，**Trae CN · Qoder · WorkBuddy · Claude Code · Codex · Cursor** 等任意支持 Skills 的 Agent 客户端均可使用——将本仓库 `skills/<技能目录>/`（或根目录的 `SKILL.md` + `references/` + `scripts/`）装入对应客户端的技能目录即可，安装路径细节见各客户端文档。

## 核心特性

- **用户意志最高优先级**：严格锁定用户指定的演示顺序、页数、文案与图片指派；仅在未提供大纲时启用内置场景骨架。
- **12 场景 × 12 主题完全解耦**：内置 12 大高频场景与 12 套 Design Token 视觉主题，支持任意交叉混搭及自定义品牌色覆盖。
- **真·原生可编辑输出**：通过语义化 JSON 蓝图（`deck.json`）+ `python-pptx` 原生引擎直接渲染，双击图表即可编辑底层 Excel 数据，避免整页贴图或坐标错位。
- **实景图片优先构图**：自动检测上传图片的宽高比并按无损等比裁切（`cover` / `contain`）排布，绝不拉伸变形。
- **多画幅 + 存量模板复用**：支持 `16:9`、`4:3`、`3:4`、`1:1`、`9:16` 与 `A4`；支持传入 `--template existing.pptx` 保留原母版并注入新内容。
- **交付前排版体检**：导出前自动校验 JSON 结构、图片路径、WCAG 对比度、字数密度与相邻版式重复度。

## 内置示例（3 场景 × 3 主题）

| 示例目录 | 场景 | 视觉主题 | 亮点 |
|---|---|---|---|
| `examples/01-yangtze-finless-porpoise/` | 行业 / 生态观察报告 | `institutional_emerald`（深翠绿） | 7 页；带 Excel 数据的原生图表、原生表格、图形化生态封面 |
| `examples/02-lumenos-product-launch/` | 产品发布 / 科技宣讲 | `midnight_tech`（暗夜科技） | 6 页；暗色优先节奏、多系列时延图表、双栏架构页 |
| `examples/03-qiyun-brand-book/` | 精品品牌展示 | `warm_editorial`（暖纸杂志画报） | 5 页；暖纸杂志配色、图形化分栏版式、四季四联卡片 |

### 成品预览

| 长江江豚生态观察 | LumenOS 产品发布 | 栖云山舍品牌手册 |
|:---:|:---:|:---:|
| <img src="examples/01-yangtze-finless-porpoise/preview.png" width="420"> | <img src="examples/02-lumenos-product-launch/preview.png" width="420"> | <img src="examples/03-qiyun-brand-book/preview.png" width="420"> |

## 仓库结构

```text
Doral-slides/
├── skills/doral-slides/              # 可直接安装的 Agent Skill 完整目录
│   ├── SKILL.md
│   ├── references/
│   │   ├── scenarios.md              # 12 大场景叙事骨架
│   │   ├── themes.md                 # 12 套视觉主题 Token
│   │   └── blueprint-schema.md       # deck.json 语义蓝图契约
│   └── scripts/
│       ├── ingest_sources.py         # 多源资料与图片分析
│       ├── lint_deck.py              # 交付前排版体检
│       └── build_pptx.py             # 原生可编辑 PPTX 渲染引擎
├── examples/
│   ├── 01-yangtze-finless-porpoise/  # 案例 1：深翠绿生态观察（7 页）
│   ├── 02-lumenos-product-launch/    # 案例 2：暗夜科技产品发布（6 页）
│   └── 03-qiyun-brand-book/          # 案例 3：暖纸杂志品牌手册（5 页）
├── requirements.txt
├── LICENSE
└── README.md
```

## 快速开始

### 1. 安装 Python 依赖（Python 3.10+）

```bash
pip install -r requirements.txt
```

### 2. 校验并构建任意示例

```bash
python3 skills/doral-slides/scripts/lint_deck.py examples/01-yangtze-finless-porpoise/deck.json
python3 skills/doral-slides/scripts/build_pptx.py examples/01-yangtze-finless-porpoise/deck.json --out output.pptx
```

### 3. 安装为 AI Agent Skill

将 `skills/doral-slides/` 复制到你的 Agent 技能目录（例如 `~/.agents/skills/doral-slides/` 或 `.claude/skills/doral-slides/`），或在发布到 GitHub 后通过 CLI 安装：

```bash
npx skills add <your-github-username>/Doral-slides
```

## 许可与使用说明

- **代码与 Skill 规范**：基于 **MIT License** 发布（见 [`LICENSE`](./LICENSE)）。可自由用于**个人与商业**用途，允许修改与再分发，只需保留版权声明，并按“原样”提供、不附带任何担保。
- **示例素材**：`examples/` 中的全部数据与文案均为模拟演示数据，仅用于演示。用于生产或商业发布时，请替换为经核实的数据与已获授权的素材。

## 🧰 更多顺手工具（Doral 出品）
## 🧰 More handy tools (by Doral)

| Repo | What it does |
|---|---|
| [Doral-pdf-to-pptx](https://github.com/Doral2026/Doral-pdf-to-pptx) | Turn NotebookLM-style AI slide PDFs into fully editable PPTX |
| [Doral-slides](https://github.com/Doral2026/Doral-slides) | One prompt → fully editable .pptx deck (python-pptx) |
| [Doral-plain-voice](https://github.com/Doral2026/Doral-plain-voice) | Strip AI tone, rewrite like a human (Chinese & English) |
| [Doral-art-poster](https://github.com/Doral2026/Doral-art-poster) | 22 tested art-poster prompt styles, auto-routed |
| [cailun-skill](https://github.com/Doral2026/cailun-skill) | Distill course videos into searchable notes & docs |
| [paoding-skill](https://github.com/Doral2026/paoding-skill) | Distill messy folders & docs into SOP skills |
| [Doral-Addictive-Storytelling](https://github.com/Doral2026/Doral-Addictive-Storytelling) | Audit & rewrite short-video scripts |
| [Doral-ai-daily-gzh](https://github.com/Doral2026/Doral-ai-daily-gzh) | AI news → WeChat article, automated pipeline |
| [Doral-colab-model-suite](https://github.com/Doral2026/Doral-colab-model-suite) | WAV2LIP & IndexTTS suites on Google Colab |

> 全套索引见 [doral.asia](https://doral.asia) · 官网首页 [github.com/Doral2026](https://github.com/Doral2026)

## 关于作者

**多乐Doral** — 专注为办公人群与企业老板打造顺手的 AI 智能体工作台、RAG 知识库、业务台账与实用 Agent Skills。

- GitHub：[https://github.com/Doral2026](https://github.com/Doral2026)
- 微信：`DORAL2026`

---

<!-- Crafted by Doral (多乐) · github.com/Doral2026 · 搬运请保留本署名与 LICENSE / Keep this attribution and the LICENSE when mirroring. -->
<p align="right"><sub>Crafted with ♥ by <a href="https://github.com/Doral2026">Doral</a></sub></p>