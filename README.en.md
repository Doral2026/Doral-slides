# Doral Slides (`Doral-slides`)

English | [中文](./README.md)

Modular, editable-first AI presentation skill that turns documents, outlines, images, or topics into **100% native PowerPoint (`.pptx`)** decks—with editable text, native charts carrying embedded Excel data, native tables, speaker notes, and slide transitions.

> 模块化、原生可编辑优先的 AI 演示文稿 Skill：支持将文档、大纲、实景图片或纯主题直接编译为原生 `.pptx`（独立可编辑文本框、带内嵌 Excel 数据的原生图表、原生表格、演讲者备注与过渡效果）。

> **🧩 Compatible clients**: This skill follows the universal Agent Skills spec and works in **Trae CN, Qoder, WorkBuddy, Claude Code, Codex, Cursor** — any agent client that supports Skills. Load the `skills/<dir>/` folder (or `SKILL.md` + `references/` + `scripts/`) into your client's skills directory.

## Core Features

- **User-First Override（用户意志最高优先级）**：严格锁定用户指定的演示顺序、页数、文案与图片指派；仅在未提供大纲时启用内置场景骨架。
- **12 Scenarios × 12 Themes Decoupled（场景与视觉完全解耦）**：内置 12 大高频场景与 12 套 Design Token 视觉主题，支持任意交叉混搭及自定义品牌色覆盖。
- **Editable-First Native Output（真·原生可编辑）**：通过语义化 JSON 蓝图（`deck.json`）+ `python-pptx` 原生引擎直接渲染，双击图表即可编辑底层 Excel 数据，避免整页贴图或坐标错位。
- **Asset-First Image Composition（实景图片优先构图）**：自动检测上传图片的宽高比并按无损等比裁切（`cover` / `contain`）排布，绝不拉伸变形。
- **Multi-Canvas & Template Hydration（多画幅 + 存量模板复用）**：支持 `16:9`、`4:3`、`3:4`、`1:1`、`9:16` 与 `A4`；支持传入 `--template existing.pptx` 保留原母版注入新内容。
- **Deterministic Preflight Linter（交付前排版体检）**：导出前自动校验 JSON 结构、图片路径、WCAG 对比度、字数密度与相邻版式重复度。

## Included Showcase Examples (3 Scenarios × 3 Themes)

| Example Directory | Scenario | Visual Theme | Highlights |
|---|---|---|---|
| `examples/01-yangtze-finless-porpoise/` | Industry / Ecology Report | `institutional_emerald`（深翠绿） | 7 slides, native chart with Excel data, native table, graphic emerald cover |
| `examples/02-lumenos-product-launch/` | Product Launch / Tech Pitch | `midnight_tech`（暗夜科技） | 6 slides, dark-first cadence, multi-series latency chart, two-column architecture |
| `examples/03-qiyun-brand-book/` | Boutique Brand Showcase | `warm_editorial`（暖纸杂志画报） | 5 slides, warm editorial palette, graphic split panel, seasonal quad cards |

### Rendered Previews

| Yangtze Finless Porpoise Report | LumenOS Product Launch | Qiyun Brand Book |
|:---:|:---:|:---:|
| <img src="examples/01-yangtze-finless-porpoise/preview.png" width="420"> | <img src="examples/02-lumenos-product-launch/preview.png" width="420"> | <img src="examples/03-qiyun-brand-book/preview.png" width="420"> |

## Repository Structure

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

## Quick Start

### 1. Install Python Dependencies (Python 3.10+)

```bash
pip install -r requirements.txt
```

### 2. Validate and Build Any Example

```bash
python3 skills/doral-slides/scripts/lint_deck.py examples/01-yangtze-finless-porpoise/deck.json
python3 skills/doral-slides/scripts/build_pptx.py examples/01-yangtze-finless-porpoise/deck.json --out output.pptx
```

### 3. Install as an AI Agent Skill

Copy `skills/doral-slides/` into your Agent's skills directory (for example `~/.agents/skills/doral-slides/` or `.claude/skills/doral-slides/`), or install via CLI once published on GitHub:

```bash
npx skills add <your-github-username>/Doral-slides
```

## License & Usage Notice

- **Code & Skill Specifications**: Licensed under the **MIT License** (see [`LICENSE`](./LICENSE)). Free for both **personal and commercial use**, modification, and redistribution, with copyright notice retained and provided "as is" without warranty.
- **Example Assets**: All figures and copy in `examples/` are simulated demonstration data for demo purposes only. Replace with verified data and licensed assets for production or commercial publications.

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

## About the Author

**Doral (`多乐Doral`)** — builds practical AI agent workbenches, RAG knowledge bases, business ledgers and reusable Agent Skills for office teams and business owners.

- GitHub: [https://github.com/Doral2026](https://github.com/Doral2026)
- WeChat: `DORAL2026`

---

<!-- Crafted by Doral (多乐) · github.com/Doral2026 · 搬运请保留本署名与 LICENSE / Keep this attribution and the LICENSE when mirroring. -->
<p align="right"><sub>Crafted with ♥ by <a href="https://github.com/Doral2026">Doral</a></sub></p>
