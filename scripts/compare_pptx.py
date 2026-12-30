#!/usr/bin/env python3
"""compare_pptx.py - 对比两份（或多份）.pptx 的结构化差异，产出 Markdown 报告。

仅依赖 Python 标准库；解析逻辑复用同目录的 extract_pptx.py。

用法：
    python compare_pptx.py baseline.pptx target.pptx -o report.md
    python compare_pptx.py baseline.pptx target.pptx --baseline B --json diff.json
    python compare_pptx.py a.json b.json            # 也可以直接喂 extract 出来的 JSON

报告结构（默认三块，可按需取用）：
    1. 总体判断  —— 生产方式（原生可编辑 / 整页图片型 / 混合）、密度、字数
    2. 差异明细  —— 逐页对照、内容文本 diff、配色、字体字号、图表/表格/图片
    3. 缺失清单  —— 相对基准缺失的内容与结构（带优先级）
    4. 改进方向  —— 由上面的事实推导出的可执行建议
"""

from __future__ import annotations

import argparse
import difflib
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from extract_pptx import extract, _norm_text  # noqa: E402


# --------------------------------------------------------------------------- #
# 派生指标
# --------------------------------------------------------------------------- #
def production_mode(deck: dict) -> str:
    """判断整份 deck 的生产方式。"""
    st = deck["deck_stats"]
    total = deck["slides_count"] or 1
    image_ratio = st["full_image_pages"] / total
    native_ratio = st["native_editable_pages"] / total
    if image_ratio >= 0.6:
        return "整页图片型"
    if native_ratio >= 0.6:
        return "原生可编辑型"
    return "混合型"


def slide_text_lines(slide: dict) -> list[str]:
    """把一页拆成可比对的文本行。"""
    lines = []
    for sh in slide["shapes"]:
        for raw in (sh.get("text") or "").splitlines():
            line = _norm_text(raw)
            if line:
                lines.append(line)
    return lines


def text_diff(base_lines: list[str], target_lines: list[str], limit: int = 6) -> dict:
    """返回基准有 / 目标缺的文本块（去重、取样）。"""
    matcher = difflib.SequenceMatcher(a=base_lines, b=target_lines, autojunk=False)
    only_base, only_target = [], []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag in ("delete", "replace"):
            only_base.extend(base_lines[i1:i2])
        if tag in ("insert", "replace"):
            only_target.extend(target_lines[j1:j2])

    def dedup(seq):
        seen, out = set(), []
        for s in seq:
            if s not in seen:
                seen.add(s)
                out.append(s)
        return out

    return {
        "only_in_baseline": dedup(only_base)[:limit],
        "only_in_target": dedup(only_target)[:limit],
        "baseline_line_count": len(base_lines),
        "target_line_count": len(target_lines),
        "similarity": round(matcher.ratio(), 3),
    }


def _pct(n: int, d: int) -> str:
    return f"{n}/{d} ({n / d:.0%})" if d else "-"


def _fmt_charts(chart_types: dict) -> str:
    """把 {'barChart': 1} 渲染成 'barChart×1'。"""
    if not chart_types:
        return "无"
    return "、".join(f"{k}×{v}" for k, v in chart_types.items())


# --------------------------------------------------------------------------- #
# 报告生成
# --------------------------------------------------------------------------- #
def build_diff(base: dict, target: dict) -> dict:
    """产出机器可读的差异字典。"""
    b_st, t_st = base["deck_stats"], target["deck_stats"]

    per_slide = []
    for i in range(max(base["slides_count"], target["slides_count"])):
        bs = base["slides"][i] if i < base["slides_count"] else None
        ts = target["slides"][i] if i < target["slides_count"] else None
        entry = {"index": i + 1}
        if bs and ts:
            entry.update({
                "baseline_shapes": bs["shape_count"],
                "target_shapes": ts["shape_count"],
                "baseline_text_chars": bs["text_chars"],
                "target_text_chars": ts["text_chars"],
                "baseline_types": bs["type_counts"],
                "target_types": ts["type_counts"],
                "baseline_title": bs["title_candidate"],
                "target_title": ts["title_candidate"],
                "text": text_diff(slide_text_lines(bs), slide_text_lines(ts)),
            })
        else:
            entry["status"] = "only_in_baseline" if bs else "only_in_target"
            entry["title"] = (bs or ts)["title_candidate"]
        per_slide.append(entry)

    def palette_only(deck, other):
        other_colors = {c["color"] for c in other["deck_stats"]["palette_top"]}
        return [c for c in deck["deck_stats"]["palette_top"] if c["color"] not in other_colors]

    b_colors = {c["color"] for c in b_st["palette_top"]}
    t_colors = {c["color"] for c in t_st["palette_top"]}
    b_fonts = {f["font"] for f in b_st["typefaces_top"]}
    t_fonts = {f["font"] for f in t_st["typefaces_top"]}
    b_sizes = {s["pt"] for s in b_st["font_sizes_top"]}
    t_sizes = {s["pt"] for s in t_st["font_sizes_top"]}

    diff = {
        "baseline": {"file": base["file_name"], "mode": production_mode(base),
                     "slides": base["slides_count"], "stats": b_st},
        "target": {"file": target["file_name"], "mode": production_mode(target),
                   "slides": target["slides_count"], "stats": t_st},
        "mode_changed": production_mode(base) != production_mode(target),
        "per_slide": per_slide,
        "colors": {
            "baseline_only": sorted(b_colors - t_colors),
            "target_only": sorted(t_colors - b_colors),
            "shared": sorted(b_colors & t_colors),
        },
        "fonts": {
            "baseline_only": sorted(b_fonts - t_fonts),
            "target_only": sorted(t_fonts - b_fonts),
            "shared": sorted(b_fonts & t_fonts),
        },
        "font_sizes": {
            "baseline_only": sorted(b_sizes - t_sizes),
            "target_only": sorted(t_sizes - b_sizes),
            "shared": sorted(b_sizes & t_sizes),
        },
        "charts": {
            "baseline": b_st["chart_types"],
            "target": t_st["chart_types"],
        },
        "tables": {"baseline": b_st["total_tables"], "target": t_st["total_tables"]},
        "pictures": {"baseline": b_st["total_pictures"], "target": t_st["total_pictures"]},
        "pages": {
            "baseline": base["slides_count"],
            "target": target["slides_count"],
            "delta": target["slides_count"] - base["slides_count"],
        },
        "theme_colors": {
            "baseline": base["theme"].get("colors", {}),
            "target": target["theme"].get("colors", {}),
        },
    }
    return diff


def build_missing_list(base: dict, target: dict, diff: dict) -> list[dict]:
    """相对基准缺失的内容与结构，按影响面排优先级。"""
    items: list[dict] = []
    b_st, t_st = base["deck_stats"], target["deck_stats"]

    if diff["mode_changed"]:
        items.append({
            "priority": "P0",
            "item": "生产方式不同",
            "detail": f"基准为「{production_mode(base)}」，目标为「{production_mode(target)}」",
            "impact": "目标的可编辑性/后续改稿成本与基准不在一个量级",
        })
    if diff["charts"]["baseline"] and not diff["charts"]["target"]:
        items.append({
            "priority": "P0",
            "item": "缺少原生图表",
            "detail": f"基准含 {', '.join(diff['charts']['baseline'])}，目标无任何原生图表对象",
            "impact": "图表为手绘形状或图片，数据不可编辑、无法换数",
        })
    if diff["tables"]["baseline"] > diff["tables"]["target"]:
        items.append({
            "priority": "P1",
            "item": "表格数量偏少",
            "detail": f"基准 {diff['tables']['baseline']} 个，目标 {diff['tables']['target']} 个",
            "impact": "需要结构化呈现的对比/清单类内容表达力不足",
        })
    if diff["pages"]["delta"] != 0:
        items.append({
            "priority": "P1",
            "item": "页数不一致",
            "detail": f"基准 {diff['pages']['baseline']} 页，目标 {diff['pages']['target']} 页（差 {diff['pages']['delta']:+d}）",
            "impact": "信息颗粒度或叙事节奏与基准不同",
        })

    text_gaps = []
    for entry in diff["per_slide"]:
        if entry.get("status"):
            continue
        t = entry.get("text", {})
        for line in t.get("only_in_baseline", []):
            text_gaps.append((entry["index"], line))
    if text_gaps:
        items.append({
            "priority": "P1",
            "item": "内容缺口",
            "detail": f"{len(text_gaps)} 处基准有、目标没有的文本块，例如 P{text_gaps[0][0]}「{text_gaps[0][1][:40]}」",
            "impact": "叙事完整性弱于基准",
        })
    if diff["colors"]["baseline_only"]:
        items.append({
            "priority": "P2",
            "item": "配色体系不同",
            "detail": f"基准独有色 {', '.join(diff['colors']['baseline_only'][:6])}",
            "impact": "视觉识别度与品牌一致性弱",
        })
    if diff["fonts"]["baseline_only"] or diff["fonts"]["target_only"]:
        items.append({
            "priority": "P2",
            "item": "字体不统一",
            "detail": f"基准独有 {diff['fonts']['baseline_only'] or '无'}；目标独有 {diff['fonts']['target_only'] or '无'}",
            "impact": "排版气质与基准不一致，跨机器渲染还可能错位",
        })
    if t_st["avg_shapes_per_slide"] < 5:
        items.append({
            "priority": "P2",
            "item": "版式密度过低",
            "detail": f"目标平均 {t_st['avg_shapes_per_slide']} 形状/页（基准 {b_st['avg_shapes_per_slide']}）",
            "impact": "单页信息量少，观感偏空",
        })
    if b_st["total_text_chars"] and t_st["total_text_chars"] < b_st["total_text_chars"] * 0.6:
        items.append({
            "priority": "P2",
            "item": "文字量明显偏少",
            "detail": f"基准 {b_st['total_text_chars']} 字，目标 {t_st['total_text_chars']} 字",
            "impact": "论据密度不足，汇报时说服力弱",
        })
    return items


def build_suggestions(base: dict, target: dict, diff: dict, missing: list[dict]) -> list[str]:
    out = []
    b_mode, t_mode = production_mode(base), production_mode(target)
    if b_mode == "原生可编辑型" and t_mode != "原生可编辑型":
        out.append("**优先改原生构建**：当前是"
                   f"「{t_mode}」，建议以 python-pptx / PptxGenJS 直接写形状、表格、图表，"
                   "让交付物可编辑、可改数，而不是把整页渲染成图片再贴进去。")
    if diff["charts"]["baseline"] and not diff["charts"]["target"]:
        out.append("**补原生图表**：基准里有的"
                   f" {', '.join(diff['charts']['baseline'])}，目标用形状手绘代替；"
                   "改为原生 chart 对象后数据可直接替换。")
    if len(target["deck_stats"]["palette_top"]) > 8:
        out.append("**收敛配色**：把零散色值沉淀成一套品牌 token（主色/辅色/中性色），"
                   "再统一到各页，避免出现十几个一次性颜色。")
    if len(target["deck_stats"]["typefaces_top"]) > 3:
        out.append("**收敛字体**：中英文分别固定一款（Windows 优先：微软雅黑 / 思源黑体），"
                   "并同时设置 latin + ea 字体，避免回退到宋体导致的字宽变化。")
    if t_mode == "原生可编辑型" and target["deck_stats"]["avg_shapes_per_slide"] < 8:
        out.append("**提升版式密度**：把每页要点拆成卡片/流程/表格等可编辑版式，"
                   "避免单页只有标题加两三行文字。")
    if missing:
        top = [m["item"] for m in missing if m["priority"] in ("P0", "P1")]
        if top:
            out.append("**按优先级补齐**：" + "、".join(dict.fromkeys(top)) + "。")
    if not out:
        out.append("两份 PPT 的结构、生产方式与视觉体系基本一致，无结构性问题；"
                   "后续只需在内容准确性与叙事顺序上打磨。")
    return out


def render_report(base: dict, target: dict, diff: dict, missing: list[dict],
                  suggestions: list[str], title: str = "") -> str:
    b_st, t_st = base["deck_stats"], target["deck_stats"]
    L: list[str] = []
    default_title = "PPT 结构化对比：{} vs {}".format(base["file_name"], target["file_name"])
    L.append(f"# {title or default_title}")
    L.append("")
    L.append(f"> 生成工具：pptx-compare（只读解析 .pptx，不修改源文件）")
    L.append("")

    # 1 总体判断
    L.append("## 一、总体判断")
    L.append("")
    L.append("| 维度 | 基准 | 目标 |")
    L.append("|---|---|---|")
    L.append(f"| 文件 | {base['file_name']} | {target['file_name']} |")
    L.append(f"| 页数 | {base['slides_count']} | {target['slides_count']} |")
    L.append(f"| 生产方式 | {production_mode(base)} | {production_mode(target)} |")
    L.append(f"| 原生可编辑页 / 整页图片页 | {b_st['native_editable_pages']} / {b_st['full_image_pages']} "
             f"| {t_st['native_editable_pages']} / {t_st['full_image_pages']} |")
    L.append(f"| 平均形状数/页 | {b_st['avg_shapes_per_slide']} | {t_st['avg_shapes_per_slide']} |")
    L.append(f"| 文本字数 | {b_st['total_text_chars']} | {t_st['total_text_chars']} |")
    L.append(f"| 原生图表 | {_fmt_charts(b_st['chart_types'])} | {_fmt_charts(t_st['chart_types'])} |")
    L.append(f"| 表格 / 图片 | {b_st['total_tables']} / {b_st['total_pictures']} | "
             f"{t_st['total_tables']} / {t_st['total_pictures']} |")
    L.append(f"| 主题字体 | {base['theme'].get('fonts', {}).get('majorFont', {}).get('latin', '-')} "
             f"| {target['theme'].get('fonts', {}).get('majorFont', {}).get('latin', '-')} |")
    L.append("")
    if diff["mode_changed"]:
        L.append(f"**⚠️ 最大差异是生产方式**：基准「{production_mode(base)}」，目标「{production_mode(target)}」。"
                 "这不是样式好坏的问题，而是交付物能不能被下游继续编辑的问题，应作为首要差距处理。")
    else:
        L.append("两份文件的生产方式一致（"
                 f"{production_mode(base)}），差距主要在内容与视觉参数上。")
    L.append("")

    # 2 逐页对照
    L.append("## 二、逐页对照")
    L.append("")
    L.append("| 页 | 基准形状 | 目标形状 | 基准字数 | 目标字数 | 标题候选 | 文本相似度 |")
    L.append("|---|---|---|---|---|---|---|")
    for entry in diff["per_slide"]:
        if entry.get("status"):
            who = "仅基准有" if entry["status"] == "only_in_baseline" else "仅目标有"
            L.append(f"| P{entry['index']} | - | - | - | - | {entry.get('title', '')}（{who}） | - |")
            continue
        t = entry.get("text", {})
        sim = t.get("similarity")
        L.append(f"| P{entry['index']} | {entry['baseline_shapes']} | {entry['target_shapes']} "
                 f"| {entry['baseline_text_chars']} | {entry['target_text_chars']} "
                 f"| {entry['baseline_title'] or entry['target_title']} | {sim if sim is not None else '-'} |")
    L.append("")

    # 3 视觉体系
    L.append("## 三、配色 / 字体 / 图表")
    L.append("")
    L.append("**配色**")
    L.append("")
    L.append(f"- 基准 Top 色：{', '.join(c['color'] for c in b_st['palette_top'][:8]) or '无'}")
    L.append(f"- 目标 Top 色：{', '.join(c['color'] for c in t_st['palette_top'][:8]) or '无'}")
    L.append(f"- 仅基准有：{', '.join(diff['colors']['baseline_only'][:10]) or '无'}")
    L.append(f"- 仅目标有：{', '.join(diff['colors']['target_only'][:10]) or '无'}")
    L.append("")
    L.append("**字体与字号**")
    L.append("")
    L.append(f"- 基准字体：{', '.join(f['font'] for f in b_st['typefaces_top'][:6]) or '无'}")
    L.append(f"- 目标字体：{', '.join(f['font'] for f in t_st['typefaces_top'][:6]) or '无'}")
    L.append(f"- 仅基准字号：{', '.join(str(s) for s in diff['font_sizes']['baseline_only'][:8]) or '无'}")
    L.append(f"- 仅目标字号：{', '.join(str(s) for s in diff['font_sizes']['target_only'][:8]) or '无'}")
    L.append("")
    L.append("**图表 / 表格 / 图片**")
    L.append("")
    L.append(f"- 基准图表类型：{', '.join(diff['charts']['baseline']) or '无原生图表'}"
             f"；目标：{', '.join(diff['charts']['target']) or '无原生图表'}")
    L.append(f"- 表格：基准 {diff['tables']['baseline']} → 目标 {diff['tables']['target']}；"
             f"图片：基准 {diff['pictures']['baseline']} → 目标 {diff['pictures']['target']}")
    L.append("")

    # 4 缺失清单
    L.append("## 四、缺失项清单（相对基准）")
    L.append("")
    if missing:
        L.append("| 优先级 | 项目 | 说明 | 影响 |")
        L.append("|---|---|---|---|")
        for m in missing:
            L.append(f"| {m['priority']} | {m['item']} | {m['detail']} | {m['impact']} |")
    else:
        L.append("未发现结构性缺失项。")
    L.append("")

    # 5 改进方向
    L.append("## 五、改进方向")
    L.append("")
    for i, s in enumerate(suggestions, 1):
        L.append(f"{i}. {s}")
    L.append("")
    L.append("---")
    L.append("")
    L.append("*本报告由结构化解析得出，只描述可验证的事实；内容优劣的最终判断需结合业务语境。*")
    return "\n".join(L)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _load(path: str) -> dict:
    if path.lower().endswith(".json"):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return extract(path)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="对比两份 .pptx 的结构化差异")
    ap.add_argument("baseline", help="基准 .pptx（或 extract 出的 .json）")
    ap.add_argument("target", help="待评估 .pptx（或 extract 出的 .json）")
    ap.add_argument("-o", "--output", help="Markdown 报告输出路径")
    ap.add_argument("--json", dest="json_out", help="差异字典输出路径")
    ap.add_argument("--baseline-side", choices=["A", "B"], default="A",
                    help="以哪一份为基准（默认 A，即第一个参数）")
    ap.add_argument("--title", default="", help="报告标题")
    ap.add_argument("--max-text", type=int, default=240, help="解析时每块保留字符数")
    args = ap.parse_args(argv)

    for p in (args.baseline, args.target):
        if not os.path.isfile(p):
            print(f"找不到文件: {p}", file=sys.stderr)
            return 2

    a = _load(args.baseline)
    b = _load(args.target)
    base, target = (a, b) if args.baseline_side.upper() == "A" else (b, a)

    diff = build_diff(base, target)
    missing = build_missing_list(base, target, diff)
    suggestions = build_suggestions(base, target, diff, missing)
    report = render_report(base, target, diff, missing, suggestions, args.title)

    if args.output:
        os.makedirs(os.path.dirname(os.path.abspath(args.output)) or ".", exist_ok=True)
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(report)
        print(f"报告已写出: {args.output}")
    else:
        print(report)

    if args.json_out:
        os.makedirs(os.path.dirname(os.path.abspath(args.json_out)) or ".", exist_ok=True)
        payload = dict(diff)
        payload["missing"] = missing
        payload["suggestions"] = suggestions
        with open(args.json_out, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        print(f"差异 JSON 已写出: {args.json_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
