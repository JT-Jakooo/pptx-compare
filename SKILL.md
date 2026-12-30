---
name: pptx-compare
description: 对比两份（或多份）PowerPoint .pptx 的结构化差异——内容结构、版式密度、配色、字体、字号、图表/形状类型、信息层级。适用于"我们的 PPT vs 参考样例 PPT"式评审、竞品分析、版本回溯。纯只读解析，不修改源文件。优先用于：比较演示文稿、找设计/内容差距、生成对比分析报告。
agent_created: true
version: 1.0.0
license: MIT
---

# pptx-compare · PPT 结构化对比

## 何时用

用户要比较两份 PPT（如"我们做的 vs 附件样例"）、做差距分析、或评审某 PPT 是否"足够像成品"。

**不适用**：需要主观审美判断、逐帧视觉比对、或要修改 PPT 的场景（本技能只读）。

## 前置检查

1. 确认两份 `.pptx` 路径存在；路径可含中文，无需转码。
2. 优先运行脚本拿事实，**不要**凭肉眼猜"这份是不是图片版"。

## 工作流（三步）

### 第 1 步 · 取事实

```bash
python scripts/extract_pptx.py <deck.pptx> --summary          # 终端摘要
python scripts/extract_pptx.py <deck.pptx> -o <deck.json>     # 完整 JSON
```

核心脚本只用 Python 标准库，**不需要** python-pptx。

### 第 2 步 · 跑对比

```bash
python scripts/compare_pptx.py <baseline.pptx> <target.pptx> \
    -o report.md --json diff.json --title "我们的PPT vs 样例"
```

`--baseline-side A|B` 控制谁是基准（默认 A）。基准 = 你希望目标去对齐的那一份。

### 第 3 步 · 写结论

读 `report.md`，按下面顺序给用户结论：**先说生产方式差异 → 再说缺失清单 → 最后给改进方向**。

## 核心方法（只读解析 .pptx XML）

.pptx 本质是 zip + XML。用 Python 标准库 `zipfile` + `xml.etree` 即可提取，无需安装 python-pptx。

### 提取脚本要点（analysis/extract_pptx.py 范式）
- 命名空间：`a`=drawingml/main, `p`=presentationml/main, `r`=relationships, `c`=chart。
- 主题：`ppt/theme/theme1.xml` 取 `<a:clrScheme>`（dk1/lt1/accent1-6）与 `<a:fontScheme>`（majorFont/minorFont）。
- 每页：`ppt/slides/slideN.xml`，按 `sp`(文本形)/`pic`(图片)/`graphicFrame`(图表/表格/SmartArt) 遍历。
- 文本：`<a:r>/<a:t>`；字体：`<a:rPr sz= size*100, b=>` + `<a:latin typeface>`/`<a:ea>`；填充：`<a:spPr>/<a:solidFill>/<a:srgbClr val>`。
- 坐标：`<a:xfrm>/<a:off x,y>` + `<a:ext cx,cy>`，单位 EMU，÷914400 得英寸。
- 图表类型：扫 `ppt/charts/chartN.xml` 内 `c:barChart/c:pieChart/...`（无该目录=无原生图表，可视化多为手绘形状）。

## 关键判读

- 每页 `shapes` 数极少（如恒为 1 且 type='pic'）→ **整页图片型 PPT（不可编辑）**，与"原生可编辑 PPT（每页数十~数百文本形状）"是生产方式的本质差异，应作为首要差距指出。
- 主题色为 Office 默认（蓝 #4472C4 等）但形状填充自定义 → 未建统一品牌 token。
- chart_types 为空但页内有"图" → 多为形状/SVG 手绘，PPT 内不可编辑。
- 只有 `a:latin` 没有 `a:ea` → 中文会回退字体，跨机器排版易错位。

## 输出建议

给三块：①差异对比（内容/版式/配色字体/图表视觉/信息层级 + 量化表）②缺失项清单（优先级表）③改进方向（可操作）。若对方是"同一项目两种渲染"，先点明此前提再比细节。

脚本已经自动生成这五段（总体判断 / 逐页对照 / 配色字体图表 / 缺失清单 / 改进方向），
你可以在其基础上补充业务判断，而不是重新造轮子。

## 注意

- 中文路径直接传 zipfile 可读。
- 大 deck 单页形状可达 200+，打印摘要时截断每页文本（如前 240 字）。
- 解析只给结构/样式事实；内容优劣判断需结合业务与评审标准——不要越过这条线直接下"好/坏"结论。
- 全程只读：不解压到磁盘、不写回源文件。
