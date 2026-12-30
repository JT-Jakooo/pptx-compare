# Changelog

本项目遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/)，
版本号遵循 [语义化版本](https://semver.org/lang/zh-CN/)。

## [1.0.0] - 2026-12-29

首个公开版本。由 2026-09-02 的一次实际 PPT 评审工作流沉淀而成：
在对比“我们做的 PPT”和“参考样例 PPT”时，把当时手工写的
`analysis/extract_pptx.py` 解析范式抽成可复用的技能。

### 新增

- `scripts/extract_pptx.py`：只读解析 `.pptx` → 结构化 JSON。
  仅依赖标准库（`zipfile` + `xml.etree`），不修改源文件。
  提取主题色/主题字体、逐页形状（文本/图片/表格/图表/组合）、
  文本与 run 级样式、坐标尺寸、原生图表类型与系列、演讲者备注。
- `scripts/compare_pptx.py`：两份 deck → 五段式 Markdown 报告 + 差异 JSON。
  包含总体判断、逐页对照、配色/字体/图表比对、缺失项清单（P0/P1/P2）、改进方向。
- `scripts/make_sample_decks.py`：生成两份可复现的示例 deck
  （原生可编辑型 8 页 / 整页图片型 5 页），用于演示与回归。
- `scripts/selftest.py`：端到端自测，19 项断言覆盖解析、判定与报告完整性。
- `SKILL.md`：面向 AI Agent 的技能说明，支持 WorkBuddy / Claude Code 等宿主的
  skills 目录直接安装。
- `docs/methodology.md`：OOXML 提取口径、页级生产方式判定规则与报告结构说明。
- CI：`.github/workflows/ci.yml` 在每次 push / PR 自动跑自测。

### 已知限制

- `compare_pptx.py` 一次比较两份 deck，批量场景需两两跑再汇总 JSON。
- 只解析 `.pptx`，`.potx` / `.ppsx` 需要扩展路径映射（见方法论文档的扩展点）。
- 报告只陈述可核对的事实，内容优劣的业务判断留给使用者。
