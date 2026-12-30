# pptx-compare

**把两份 PowerPoint 的差别，用能核对的数据讲清楚。**

一份是原生可编辑的 PPT，一份是整页图片贴出来的 PPT——肉眼看几乎一样，
但下游谁能改、改得动吗？`pptx-compare` 读取 `.pptx` 内部的 XML，输出逐页对照、
配色/字体/图表差异、缺失清单和可执行的改进建议。

- 只读解析，**绝不修改**源文件
- 核心脚本**零第三方依赖**（只用 Python 标准库），不用装 python-pptx
- 同时给出 Markdown 报告与机器可读 JSON
- 可作为 WorkBuddy / Claude Code 等 AI Agent 的 **Skill** 直接装上使用

---

## 目录

- [它能回答什么](#它能回答什么)
- [快速开始](#快速开始)
- [输出长什么样](#输出长什么样)
- [作为 AI Agent Skill 使用](#作为-ai-agent-skill-使用)
- [工作原理](#工作原理)
- [判读规则速查](#判读规则速查)
- [项目结构](#项目结构)
- [自测](#自测)
- [常见问题](#常见问题)
- [License](#license)

---

## 它能回答什么

| 问题 | 靠什么判定 |
|---|---|
| 两份 PPT 是不是同一种生产方式？ | 每页形状数、图片覆盖面积、是否含原生文本/表格/图表 |
| 我们的 PPT 比样例少了什么？ | 逐页文本 diff + 图表类型 / 表格 / 页数差 |
| 我们的图表是原生对象还是画出来的？ | 扫 `ppt/charts/chartN.xml` 是否存在，识别 `barChart/pieChart/...` |
| 配色是不是同一套体系？ | 全局 srgbClr 计数，取 Top 色做集合比对 |
| 字体有没有统一？中文会不会掉回宋体？ | 读 `a:latin` / `a:ea` typeface 分别统计 |
| 版式密度够不够？ | 平均形状数/页、每页文本字数 |
| 逐页差在哪？ | 按页序号对齐，输出形状数、字数、文本相似度 |

---

## 快速开始

```bash
# 1) 生成两份示例 deck（可选，只为快速看效果）
pip install python-pptx
python scripts/make_sample_decks.py --outdir examples

# 2) 解析单份 PPT，看摘要
python scripts/extract_pptx.py examples/baseline_native.pptx --summary

# 3) 对比两份 PPT，出报告
python scripts/compare_pptx.py \
    examples/baseline_native.pptx \
    examples/target_imagebased.pptx \
    -o report.md \
    --json diff.json
```

`compare_pptx.py` 的参数：

| 参数 | 说明 |
|---|---|
| `baseline` / `target` | 两份 `.pptx`，或 `extract_pptx.py` 导出的 `.json` |
| `--baseline-side A\|B` | 以哪一份为基准，默认 A（第一个参数） |
| `-o, --output` | Markdown 报告输出路径；不给就打到 stdout |
| `--json` | 差异字典输出路径，便于二次加工 |
| `--title` | 报告标题 |
| `--max-text` | 每个文本块保留字符数，默认 240 |

---

## 输出长什么样

完整示例见 [`examples/sample_report.md`](examples/sample_report.md)，节选：

```markdown
## 一、总体判断

| 维度 | 基准 | 目标 |
|---|---|---|
| 页数 | 8 | 5 |
| 生产方式 | 原生可编辑型 | 整页图片型 |
| 原生可编辑页 / 整页图片页 | 8 / 0 | 0 / 5 |
| 平均形状数/页 | 7.2 | 1.0 |
| 文本字数 | 353 | 0 |
| 原生图表 | barChart×1 | 无 |
| 表格 / 图片 | 1 / 0 | 0 / 5 |

**⚠️ 最大差异是生产方式**：基准「原生可编辑型」，目标「整页图片型」。
这不是样式好坏的问题，而是交付物能不能被下游继续编辑的问题，应作为首要差距处理。

## 四、缺失项清单（相对基准）

| 优先级 | 项目 | 说明 | 影响 |
|---|---|---|---|
| P0 | 生产方式不同 | 基准为「原生可编辑型」，目标为「整页图片型」 | 可编辑性/改稿成本不在一个量级 |
| P0 | 缺少原生图表 | 基准含 barChart，目标无任何原生图表对象 | 图表不可编辑、无法换数 |
```

报告固定五段：**总体判断 → 逐页对照 → 配色/字体/图表 → 缺失项清单 → 改进方向**。

---

## 作为 AI Agent Skill 使用

`SKILL.md` 是给 Agent 读的工作说明。把本仓库放到 Agent 的技能目录即可：

| 宿主 | 技能目录 |
|---|---|
| WorkBuddy | `~/.workbuddy/skills/pptx-compare/` |
| Claude Code | `~/.claude/skills/pptx-compare/` |
| 通用 | 任意 SKILL.md 约定目录 |

安装（WorkBuddy 示例）：

```bash
git clone https://github.com/<owner>/pptx-compare.git ~/.workbuddy/skills/pptx-compare
```

装好后可以直接对 Agent 说：

> 对比一下 `我们.pptx` 和 `样例.pptx`，找出差距并给改进方向。

Agent 会按 `SKILL.md` 的流程走：先 `extract_pptx.py` 取事实，再按判读规则给结论。

---

## 工作原理

`.pptx` 本质是一个 zip + 一堆 XML，所以**不需要 python-pptx**：

```
ppt/
├── presentation.xml          # 页数、画布尺寸、幻灯片顺序
├── theme/theme1.xml          # 主题色（clrScheme）、主题字体（fontScheme）
├── slides/slideN.xml         # 每页形状：sp / pic / graphicFrame(table|chart)
├── charts/chartN.xml         # 原生图表：barChart / pieChart / ...
└── notesSlides/              # 备注
```

四个命名空间就够用：

| 前缀 | 含义 |
|---|---|
| `a` | drawingml/main —— 形状、文本、颜色、坐标 |
| `p` | presentationml/main —— 页面结构 |
| `r` | relationships —— 部件之间的引用 |
| `c` | chart —— 图表类型与系列 |

关键取值：

- 坐标：`a:off` / `a:ext`，单位 EMU，`÷914400` 得英寸
- 字号：`a:rPr/@sz`，单位 1/100 磅
- 颜色：`a:solidFill/a:srgbClr/@val`（主题色需回落到 `theme1.xml` 的 `clrScheme`）
- 字体：`a:rPr/a:latin` 与 `a:rPr/a:ea` **要分别看**——中文只设 latin 会掉回宋体

更细的说明见 [`docs/methodology.md`](docs/methodology.md)。

---

## 判读规则速查

| 观察到的现象 | 结论 |
|---|---|
| 每页只有 1 个 `pic`，面积接近整页 | **整页图片型**：内容不可编辑，等于把 PPT 当图片集 |
| 每页几十~上百个 `sp`，有真实文本 | **原生可编辑型**：可改字、可换数 |
| 有 `graphicFrame` 且 `graphicData/@uri` 以 `/table` 结尾 | 原生表格 |
| 有 `graphicFrame` 且 uri 以 `/chart` 结尾，且 `ppt/charts/` 存在 | 原生图表，可换数 |
| `chart_types` 为空但页面里明显有"图" | 图表是手绘形状/图片，不可编辑 |
| 主题色是 Office 默认蓝 `#4472C4`，形状填充却各不相同 | 没建统一品牌 token |
| 只出现 `latin` 没有 `ea` | 中文会回退字体，跨机器排版易错位 |
| 平均形状数/页 < 5 且字数少 | 版式偏空，单页信息量不足 |

---

## 项目结构

```
pptx-compare/
├── SKILL.md                  # 给 Agent 的技能说明（安装即用）
├── README.md / README.en.md  # 文档
├── CHANGELOG.md
├── LICENSE                   # MIT
├── scripts/
│   ├── extract_pptx.py       # 只读解析 → JSON（仅标准库）
│   ├── compare_pptx.py       # 两份 JSON → Markdown 报告 + 差异 JSON
│   ├── make_sample_decks.py  # 生成两份示例 deck（需要 python-pptx）
│   └── selftest.py           # 端到端自测
├── docs/
│   └── methodology.md        # 提取与判读方法论
├── examples/
│   ├── baseline_native.pptx  # 示例：原生可编辑型
│   ├── target_imagebased.pptx# 示例：整页图片型
│   ├── sample_report.md      # 示例报告
│   └── sample_diff.json      # 示例差异 JSON
└── .github/workflows/ci.yml  # CI：跑自测
```

---

## 自测

```bash
python scripts/selftest.py
```

会生成样例 deck → 解析 → 对比 → 断言 19 项关键结论（页数、图表识别、
生产方式判定、报告结构完整性等），全部通过时退出码为 0。

CI 会在每次 push / PR 时自动跑一遍。

---

## 常见问题

**Q：一定要装 python-pptx 吗？**
不用。`extract_pptx.py` 和 `compare_pptx.py` 只用标准库。只有生成示例 deck
（`make_sample_decks.py`）和跑自测需要 `python-pptx` 与 `Pillow`。

**Q：中文路径能处理吗？**
能。`zipfile` 直接吃 Unicode 路径，不需要转码。

**Q：能不能比较超过两份？**
当前 CLI 是两两比较。批量场景请对每对分别跑，再汇总 `diff.json`。

**Q：会不会动到我的 PPT？**
不会。全程只读打开 zip，不解压到磁盘、不写回源文件。

**Q：报告结论能直接当结论用吗？**
报告只陈述**可核对的事实**（形状数、字数、色值、图表类型）。内容优劣的判断
仍需结合业务语境——这是刻意的设计，避免工具越权下结论。

---

## License

MIT © pptx-compare contributors
