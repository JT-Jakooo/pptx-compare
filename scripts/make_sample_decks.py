#!/usr/bin/env python3
"""make_sample_decks.py - 生成两份可复现的示例 PPTX，用于演示与自测。

A 份：baseline_native.pptx  —— 原生可编辑型（文字形状、表格、原生图表）
B 份：target_imagebased.pptx —— 整页图片型（每页一张全幅 PNG）

依赖：python-pptx（仅生成样例时需要；对比脚本本身只用标准库）
用法：
    python make_sample_decks.py --outdir examples
"""

from __future__ import annotations

import argparse
import os

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Emu, Inches, Pt

INK = RGBColor(0x1F, 0x2A, 0x33)
TEAL = RGBColor(0x17, 0x8C, 0x8C)
GOLD = RGBColor(0xC9, 0x9A, 0x2E)
PAPER = RGBColor(0xF6, 0xF3, 0xEC)
GRAY = RGBColor(0x6B, 0x74, 0x7C)


def _slide_size(prs):
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)


def _blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _text(slide, x, y, w, h, text, size=24, bold=False, color=INK, align=None):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    if align is not None:
        p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    # 同时设置 latin + ea，保证中文不回退到宋体
    rpr = run._r.get_or_add_rPr()
    from pptx.oxml.ns import qn
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", "Microsoft YaHei")
    return box


def _rect(slide, x, y, w, h, fill, line=None):
    from pptx.enum.shapes import MSO_SHAPE
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(1)
    shp.shadow.inherit = False
    return shp


def build_baseline(path: str) -> None:
    """原生可编辑型样例：8 页，含标题页、要点页、双栏对比、表格、原生图表。"""
    prs = Presentation()
    _slide_size(prs)

    # P1 封面
    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, INK)
    _text(s, 1.0, 2.4, 11.3, 1.2, "归安智服 · AI 数字人系统", 44, True, PAPER)
    _text(s, 1.0, 3.8, 11.3, 0.8, "Web PPT 原生可编辑版（示例基线）", 22, False, TEAL)

    # P2 目录
    s = _blank(prs)
    _text(s, 0.9, 0.7, 8, 0.8, "目录", 32, True, INK)
    for i, item in enumerate(["业务定位与痛点", "产品全景与链路", "数据闭环与护栏", "交付节奏与指标"]):
        _rect(s, 0.9, 1.8 + i * 1.2, 11.5, 0.9, PAPER)
        _text(s, 1.2, 2.0 + i * 1.2, 11, 0.6, f"0{i+1}  {item}", 20, False, INK)

    # P3 痛点（要点页）
    s = _blank(prs)
    _text(s, 0.9, 0.7, 8, 0.8, "四个现实痛点", 32, True, INK)
    for i, (t, d) in enumerate([
        ("话术断层", "人工与 AI 交接处重复描述，信息衰减"),
        ("响应不可控", "情绪敏感场景缺少分级话术策略"),
        ("数据断点", "会话结果未回流，模型缺少迭代样本"),
        ("合规缺口", "话术留痕与敏感词拦截缺少统一口径"),
    ]):
        x = 0.9 + (i % 2) * 5.9
        y = 1.9 + (i // 2) * 2.2
        _rect(s, x, y, 5.4, 1.8, PAPER, GRAY)
        _text(s, x + 0.3, y + 0.25, 4.8, 0.5, t, 22, True, TEAL)
        _text(s, x + 0.3, y + 0.85, 4.8, 0.8, d, 15, False, GRAY)

    # P4 双栏对比
    s = _blank(prs)
    _text(s, 0.9, 0.7, 8, 0.8, "人工数字人 vs AI 数字人", 32, True, INK)
    _rect(s, 0.9, 1.9, 5.4, 4.6, PAPER, GRAY)
    _text(s, 1.2, 2.1, 4.8, 0.5, "人工数字人", 22, True, INK)
    for i, t in enumerate(["成本随服务量线性上升", "话术一致性依赖个人", "7×24 需排班", "交付周期长"]):
        _text(s, 1.2, 2.8 + i * 0.85, 4.8, 0.6, f"· {t}", 16, False, GRAY)
    _rect(s, 7.0, 1.9, 5.4, 4.6, TEAL)
    _text(s, 7.3, 2.1, 4.8, 0.5, "AI 数字人", 22, True, PAPER)
    for i, t in enumerate(["边际成本递减", "话术可配置可复用", "7×24 无需排班", "交付周期短"]):
        _text(s, 7.3, 2.8 + i * 0.85, 4.8, 0.6, f"· {t}", 16, False, PAPER)

    # P5 表格
    s = _blank(prs)
    _text(s, 0.9, 0.7, 8, 0.8, "产品形态与价格口径", 32, True, INK)
    rows, cols = 4, 3
    table = s.shapes.add_table(rows, cols, Inches(0.9), Inches(1.9), Inches(11.5), Inches(3.4)).table
    data = [
        ["形态", "场景", "口径"],
        ["白事", "咨询与安抚", "政府指导价"],
        ["喜事", "司仪与流程", "市场调节价"],
        ["商业", "品牌数字人", "定制报价"],
    ]
    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r, c)
            cell.text = data[r][c]
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(16)
                    run.font.bold = (r == 0)
                    run.font.color.rgb = PAPER if r == 0 else INK

    # P6 原生图表
    s = _blank(prs)
    _text(s, 0.9, 0.7, 8, 0.8, "训练前后幻觉率对比", 32, True, INK)
    cd = CategoryChartData()
    cd.categories = ["通用模型", "加护栏后"]
    cd.add_series("幻觉率 %", (18.4, 4.9))
    chart = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1.2), Inches(1.9),
                               Inches(10.5), Inches(4.6), cd).chart
    chart.has_legend = False
    chart.plots[0].series[0].format.fill.solid()
    chart.plots[0].series[0].format.fill.fore_color.rgb = TEAL

    # P7 团队分工
    s = _blank(prs)
    _text(s, 0.9, 0.7, 8, 0.8, "团队分工", 32, True, INK)
    for i, (role, owner) in enumerate([("产品", "产品组"), ("算法", "算法组"), ("运营", "运营组"), ("合规", "风控组")]):
        x = 0.9 + (i % 2) * 5.9
        y = 1.9 + (i // 2) * 2.2
        _rect(s, x, y, 5.4, 1.8, PAPER, GRAY)
        _text(s, x + 0.3, y + 0.25, 4.8, 0.5, role, 20, True, GOLD)
        _text(s, x + 0.3, y + 0.9, 4.8, 0.6, owner, 16, False, GRAY)

    # P8 结尾
    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, INK)
    _text(s, 1.0, 2.8, 11.3, 1.0, "谢谢 · 欢迎评审", 40, True, PAPER)
    _text(s, 1.0, 4.0, 11.3, 0.7, "示例基线 deck，由 pptx-compare 项目自动生成", 18, False, TEAL)

    prs.save(path)


def _slide_png(path: str, index: int, title: str, lines: list[str]) -> None:
    """生成一张"整页内容"的 PNG（模拟网页/画布导出的整页图）。"""
    from PIL import Image, ImageDraw

    w, h = 1920, 1080
    img = Image.new("RGB", (w, h), (31, 42, 51))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, w, 14], fill=(23, 140, 140))
    d.rectangle([140, 300, 140 + 900, 316], fill=(201, 154, 46))
    y = 380
    for ln in lines:
        d.rectangle([140, y, 140 + 1500, y + 14], fill=(120, 132, 140))
        y += 54
    d.text((140, 200), f"P{index}  {title}", fill=(246, 243, 236))
    img.save(path)


def build_target(path: str, tmpdir: str) -> None:
    """整页图片型样例：5 页，每页只有一张全幅图片。"""
    os.makedirs(tmpdir, exist_ok=True)
    prs = Presentation()
    _slide_size(prs)
    pages = [
        ("封面", ["AI 数字人系统", "整页图片导出版"]),
        ("业务痛点", ["话术断层", "响应不可控", "数据断点"]),
        ("产品全景", ["双数字人协同", "四步闭环链路"]),
        ("训练效果", ["幻觉率 18.4% -> 4.9%"]),
        ("结尾", ["欢迎评审"]),
    ]
    for i, (title, lines) in enumerate(pages, 1):
        png = os.path.join(tmpdir, f"slide{i}.png")
        _slide_png(png, i, title, lines)
        s = _blank(prs)
        s.shapes.add_picture(png, Emu(0), Emu(0), width=prs.slide_width, height=prs.slide_height)
    prs.save(path)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="生成 pptx-compare 的示例 deck")
    ap.add_argument("--outdir", default="examples", help="输出目录")
    args = ap.parse_args(argv)

    os.makedirs(args.outdir, exist_ok=True)
    base = os.path.join(args.outdir, "baseline_native.pptx")
    target = os.path.join(args.outdir, "target_imagebased.pptx")
    build_baseline(base)
    build_target(target, os.path.join(args.outdir, "_tmp_png"))
    print(f"已生成: {base}")
    print(f"已生成: {target}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
