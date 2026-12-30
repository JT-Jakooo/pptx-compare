# 方法论：怎么把 .pptx 拆成可核对的事实

本文记录 `pptx-compare` 的提取口径与判读规则。目标很明确：
**脚本只输出事实，结论由人和 Agent 在事实之上做判断。**

---

## 一、为什么要只读解析 XML

`.pptx` 是一个 OPC 包（zip + XML）。直接用 python-pptx 也能读，但：

| 需求 | python-pptx | 标准库直读 XML |
|---|---|---|
| 只读、不改源文件 | ✅ | ✅ |
| 零安装依赖 | ❌ | ✅ |
| 精确拿到主题色 / 主题字体 | 部分支持（拿不到 theme1.xml 全量） | ✅ |
| 区分 latin / ea 字体 | ✅ | ✅（且能发现"只设了 latin"） |
| 识别"整页图片型"页 | 需自行遍历 | ✅（`pic` 覆盖面积） |

所以核心解析走标准库路线，python-pptx 只在**生成示例 deck**时用到。

---

## 二、OOXML 结构速查

```
[Content_Types].xml
_rels/.rels
ppt/
├── presentation.xml              # <p:sldSz> 画布尺寸；<p:sldIdLst> 页序
├── _rels/presentation.xml.rels   # rId → slideN.xml
├── theme/theme1.xml              # <a:clrScheme> / <a:fontScheme>
├── slides/
│   ├── slide1.xml
│   └── _rels/slide1.xml.rels     # rId → layout / notesSlide / image / chart
├── charts/chart1.xml             # 原生图表
├── slideLayouts/slideLayout1.xml # <p:sldLayout type="title|obj|twoObj|...">
└── notesSlides/notesSlide1.xml
```

### 命名空间

| 前缀 | URI 尾部 | 用途 |
|---|---|---|
| `a` | drawingml/2006/main | 形状、文本、颜色、坐标、字体 |
| `p` | presentationml/2006/main | 幻灯片结构、形状树 |
| `r` | officeDocument/2006/relationships | 引用关系 |
| `c` | drawingml/2006/chart | 图表类型与系列 |

### 关键取值

| 要什么 | 从哪取 | 换算 |
|---|---|---|
| 画布尺寸 | `p:sldSz/@cx,@cy` | EMU ÷ 914400 = 英寸 |
| 形状位置 | `p:spPr/a:xfrm/a:off@x,y` | 同上 |
| 形状大小 | `p:spPr/a:xfrm/a:ext@cx,cy` | 同上 |
| 文本 | `p:txBody//a:r/a:t` | 拼接 |
| 字号 | `a:rPr/@sz` | ÷100 = 磅 |
| 粗体 | `a:rPr/@b` | `1` = 粗 |
| 西文字体 | `a:rPr/a:latin/@typeface` | 原样 |
| 中文字体 | `a:rPr/a:ea/@typeface` | 原样，**与 latin 必须分开看** |
| 填充色 | `p:spPr/a:solidFill/a:srgbClr/@val` | 原样为 RGB hex |
| 线条色 | `p:spPr/a:ln/a:solidFill/a:srgbClr/@val` | 同上 |
| 主题色 | `theme1.xml` → `a:clrScheme/*` | `srgbClr/@val` 或 `sysClr/@lastClr` |
| 主题字体 | `theme1.xml` → `a:fontScheme/a:majorFont/a:latin` | 原样 |
| 表格 | `a:graphic/a:graphicData[@uri$="/table"]/a:tbl` | 行数 = `a:tr` 数，列数 = 首行 `a:tc` 数 |
| 图表 | `a:graphic/a:graphicData[@uri$="/chart"]/c:chart/@r:id` | 经 rels 找到 `ppt/charts/chartN.xml` |
| 图表类型 | `c:chartSpace/c:chart/c:plotArea/*` | 标签名去掉 `Chart` 后缀即类型 |

---

## 三、页级判定：生产方式

这是整个工具最重要的一个判定，因为它决定的不是"好不好看"，而是"下游能不能改"。

### 三类页

| 类型 | 判定条件 |
|---|---|
| **整页图片页** | 该页只有 `pic` 形状；或图片覆盖 ≥70% 画布且无文字/表格/图表 |
| **原生可编辑页** | 非图片页，且含真实可编辑内容（文字 / 原生表格 / 原生图表） |
| **混合页** | 其余情况 |

### 整份 deck 的生产方式

| 条件 | 结论 |
|---|---|
| 图片页占比 ≥ 60% | 整页图片型 |
| 原生可编辑页占比 ≥ 60% | 原生可编辑型 |
| 其它 | 混合型 |

> 实战里最常见的"看起来一样但完全不同"就是这一类：
> 我们的 deck 每页 50~222 个原生文本形状，样例每页只有 1 张图——
> 两者不是"设计得像不像"的问题，而是**生产方式**的差异。

---

## 四、视觉体系判定

### 配色
- 统计所有形状的 `solidFill` 与 `ln` 颜色，Top N 做集合比对。
- 主题色来自 `theme1.xml`，形状上的实际色值才是"这套 deck 真正用了什么颜色"。
- 若主题色是 Office 默认（`#4472C4` 等）而形状填充五花八门 → **没有品牌 token**。

### 字体
- `latin` 与 `ea` 分开统计。只设 `latin` 的中文会回退到宋体/系统衬线体，
  字宽度量随之变化，导到别的机器上排版就散。
- 字号分布：把所有 run 的 `sz` 汇总，看层级是不是收敛（通常 3~5 档）。

### 图表
- `ppt/charts/` 目录不存在 ⇒ 没有原生图表。
- 页面里明显有图但 `chart_types` 为空 ⇒ 图表是手绘形状或图片，数据换不了。

---

## 五、文本比对

- 归一化：去空白、去换行差异，避免纯排版噪声干扰判断。
- 按页序号对齐，逐页用 `difflib.SequenceMatcher` 算相似度并抽取
  "基准有、目标没有"的文本块，作为**内容缺口**候选。
- 相似度低但双方页数对齐 → 结构相同、内容不同；
  相似度高 → 基本是同一份东西的两个版本。

---

## 六、报告结构

固定五段，便于人工复核与后续加工：

1. **总体判断** —— 页数、生产方式、平均形状数、字数、图表/表格/图片数、主题字体
2. **逐页对照** —— 形状数、字数、标题候选、文本相似度；页数不对齐时标"仅基准有/仅目标有"
3. **配色 / 字体 / 图表** —— 三组集合比对（共有 / 各自独有）
4. **缺失项清单** —— P0/P1/P2 分级，每条给"说明 + 影响"
5. **改进方向** —— 从上面的事实推导出的可执行动作

缺失项优先级：

| 级别 | 含义 |
|---|---|
| P0 | 生产方式不同、缺原生图表 —— 影响交付物可用性 |
| P1 | 表格/页数/内容缺口 —— 影响叙事完整性 |
| P2 | 配色/字体/密度/字数 —— 影响观感与一致性 |

---

## 七、边界与诚实原则

- 脚本**只描述可验证的事实**：形状数、字数、色值、字体名、图表类型。
- "哪个更好"是业务判断，工具不越权下结论，只把判断需要的证据摆齐。
- 全程只读：不写回源文件、不解压到磁盘、不产生副作用。

---

## 八、扩展点

| 想加什么 | 改哪儿 |
|---|---|
| 支持 .potx / .ppsx | `extract_pptx.py` 的 `ppt/` 路径解析（其余复用） |
| 读演讲者备注参与比对 | `notes` 字段已提取，比对层再加一列 |
| 输出 HTML 报告 | 复用 `build_diff()` 的 JSON，加一层渲染即可 |
| 接入 Skill 的自动调用 | `SKILL.md` 的工作流已写清，改动只需补一条 |

新增能力请同步跑 `scripts/selftest.py`，并把断言补进去。
