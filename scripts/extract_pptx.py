#!/usr/bin/env python3
"""extract_pptx.py - 只读解析 .pptx，输出结构化 JSON。

仅依赖 Python 标准库（zipfile + xml.etree），不安装 python-pptx 也能跑，
也永远不会修改源文件。

用法：
    python extract_pptx.py deck.pptx -o deck.json      # 导出完整 JSON
    python extract_pptx.py deck.pptx --summary          # 终端打印摘要
    python extract_pptx.py deck.pptx --summary --json   # 同时导出

设计原则：
  1. 解析 .pptx = 解析 zip 里的 XML。命名空间固定四类：
       a = drawingml/main    p = presentationml/main
       r = relationships     c = chart
  2. 只读：全程不写源文件、不解压到磁盘。
  3. 结构事实与主观评价分离：脚本只输出"事实"，结论由 compare_pptx.py 推导。
"""

from __future__ import annotations

import argparse
import collections
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
EMU_PER_INCH = 914400


# --------------------------------------------------------------------------- #
# 基础工具
# --------------------------------------------------------------------------- #
def _tag(el: ET.Element) -> str:
    """返回不含命名空间的标签名。"""
    return el.tag.rsplit("}", 1)[-1]


def _ns(el: ET.Element) -> str:
    """返回元素的命名空间前缀（a / p / r / c / 其它）。"""
    uri = el.tag[1:].split("}", 1)[0] if el.tag.startswith("{") else ""
    for prefix, known in NS.items():
        if known == uri:
            return prefix
    return uri


def emu_to_in(value) -> float:
    try:
        return round(float(value) / EMU_PER_INCH, 3)
    except (TypeError, ValueError):
        return 0.0


def _parse_xml(zf: zipfile.ZipFile, path: str):
    try:
        return ET.fromstring(zf.read(path))
    except (KeyError, ET.ParseError):
        return None


def _rels_map(zf: zipfile.ZipFile, part_path: str) -> dict:
    """返回 part 的 _rels 映射 {rId: target}，target 已转成相对 zip 根的路径。"""
    base = os.path.dirname(part_path)
    rels_path = f"{base}/_rels/{os.path.basename(part_path)}.rels"
    root = _parse_xml(zf, rels_path)
    out = {}
    if root is None:
        return out
    for rel in root:
        target = rel.get("Target", "")
        mode = rel.get("TargetMode", "")
        if mode == "External":
            continue
        if target.startswith("/"):
            resolved = target.lstrip("/")
        else:
            resolved = os.path.normpath(os.path.join(base, target)).replace("\\", "/")
        out[rel.get("Id", "")] = resolved
    return out


def _resolve(base_part: str, target: str) -> str:
    base = os.path.dirname(base_part)
    if target.startswith("/"):
        return target.lstrip("/")
    return os.path.normpath(os.path.join(base, target)).replace("\\", "/")


# --------------------------------------------------------------------------- #
# 颜色 / 字体 / 文本
# --------------------------------------------------------------------------- #
def _color_of(container: ET.Element) -> str | None:
    """从一个容器里找首个实色（srgbClr / sysClr），返回 #RRGGBB 或 None。"""
    if container is None:
        return None
    for child in container:
        tag = _tag(child)
        if tag == "srgbClr":
            val = child.get("val")
            if val:
                return f"#{val.upper()}"
        elif tag == "sysClr":
            val = child.get("lastClr")
            if val:
                return f"#{val.upper()}"
    return None


def _fill_of(sp_pr: ET.Element) -> str | None:
    if sp_pr is None:
        return None
    solid = sp_pr.find("a:solidFill", NS)
    if solid is not None:
        return _color_of(solid)
    if sp_pr.find("a:noFill", NS) is not None:
        return "none"
    if sp_pr.find("a:gradFill", NS) is not None:
        return "gradient"
    if sp_pr.find("a:blipFill", NS) is not None:
        return "image"
    return None


def _line_of(sp_pr: ET.Element) -> str | None:
    if sp_pr is None:
        return None
    ln = sp_pr.find("a:ln", NS)
    if ln is None:
        return None
    solid = ln.find("a:solidFill", NS)
    return _color_of(solid) if solid is not None else None


def _xfrm_of(sp_pr: ET.Element) -> dict | None:
    """取 spPr/xfrm 的 off+ext（子元素会在 group 里换算成 chOff/chExt）。"""
    if sp_pr is None:
        return None
    xfrm = sp_pr.find("a:xfrm", NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return {
        "x": emu_to_in(off.get("x")),
        "y": emu_to_in(off.get("y")),
        "w": emu_to_in(ext.get("cx")),
        "h": emu_to_in(ext.get("cy")),
        "rot": int(xfrm.get("rot") or 0) / 60000.0,
    }


def _runs_of(tx_body: ET.Element, max_text: int) -> tuple[str, list[dict], int]:
    """提取文本、run 级样式列表、字符数。"""
    if tx_body is None:
        return "", [], 0
    pieces, runs, total = [], [], 0
    for para in tx_body.findall("a:p", NS):
        for node in para:
            tag = _tag(node)
            if tag not in ("r", "fld"):
                continue
            t_el = node.find("a:t", NS)
            text = t_el.text or "" if t_el is not None else ""
            if not text:
                continue
            total += len(text)
            pieces.append(text)
            rpr = node.find("a:rPr", NS)
            style = {
                "text": text[:max_text],
                "size_pt": round(int(rpr.get("sz")) / 100, 1) if rpr is not None and rpr.get("sz") else None,
                "bold": (rpr.get("b") == "1") if rpr is not None else None,
                "latin": None,
                "ea": None,
            }
            if rpr is not None:
                lat = rpr.find("a:latin", NS)
                ea = rpr.find("a:ea", NS)
                if lat is not None:
                    style["latin"] = lat.get("typeface")
                if ea is not None:
                    style["ea"] = ea.get("typeface")
            runs.append(style)
    return "".join(pieces), runs, total


def _norm_text(s: str) -> str:
    """归一化：去空白、去掉常见的装饰性差异，便于比较。"""
    return re.sub(r"\s+", "", s or "")


# --------------------------------------------------------------------------- #
# 形状解析
# --------------------------------------------------------------------------- #
def _shape_name(el: ET.Element) -> str:
    for path in ("p:nvSpPr/p:cNvPr", "p:nvPicPr/p:cNvPr", "p:nvGraphicFramePr/p:cNvPr",
                 "p:nvCxnSpPr/p:cNvPr", "p:nvGrpSpPr/p:cNvPr"):
        node = el.find(path, NS)
        if node is not None:
            return node.get("name", "")
    return ""


def _shape_id(el: ET.Element) -> int | None:
    for path in ("p:nvSpPr/p:cNvPr", "p:nvPicPr/p:cNvPr", "p:nvGraphicFramePr/p:cNvPr",
                 "p:nvCxnSpPr/p:cNvPr", "p:nvGrpSpPr/p:cNvPr"):
        node = el.find(path, NS)
        if node is not None and node.get("id"):
            try:
                return int(node.get("id"))
            except ValueError:
                return None
    return None


def _parse_sp_tree(sp_tree: ET.Element, zf: zipfile.ZipFile, part_path: str,
                   rels: dict, max_text: int, depth: int = 0) -> list[dict]:
    """遍历 spTree 的直接子元素，输出形状列表。组合形状会递归展开。"""
    shapes: list[dict] = []
    for el in list(sp_tree):
        tag = _tag(el)
        if tag in ("nvGrpSpPr", "grpSpPr"):
            continue

        base = {"name": _shape_name(el), "id": _shape_id(el), "depth": depth}

        if tag == "sp":
            sp_pr = el.find("p:spPr", NS)
            tx_body = el.find("p:txBody", NS)
            text, runs, chars = _runs_of(tx_body, max_text)
            shapes.append({
                **base,
                "type": "sp",
                "bbox": _xfrm_of(sp_pr),
                "fill": _fill_of(sp_pr),
                "line": _line_of(sp_pr),
                "text": text[:max_text],
                "text_chars": chars,
                "runs": runs[:40],
            })

        elif tag == "pic":
            sp_pr = el.find("p:spPr", NS)
            blip = el.find("p:blipFill/a:blip", NS)
            embed = blip.get(f"{{{NS['r']}}}embed") if blip is not None else None
            img_target = rels.get(embed) if embed else None
            shapes.append({
                **base,
                "type": "pic",
                "bbox": _xfrm_of(sp_pr),
                "fill": _fill_of(sp_pr),
                "line": _line_of(sp_pr),
                "image_part": img_target,
                "text": "",
                "text_chars": 0,
                "runs": [],
            })

        elif tag == "graphicFrame":
            sp_pr = el.find("p:xfrm", NS)
            bbox = None
            if sp_pr is not None:
                off = sp_pr.find("a:off", NS)
                ext = sp_pr.find("a:ext", NS)
                if off is not None and ext is not None:
                    bbox = {"x": emu_to_in(off.get("x")), "y": emu_to_in(off.get("y")),
                            "w": emu_to_in(ext.get("cx")), "h": emu_to_in(ext.get("cy")), "rot": 0.0}
            graphic_data = el.find("a:graphic/a:graphicData", NS)
            uri = graphic_data.get("uri", "") if graphic_data is not None else ""
            kind = "graphicFrame"
            table_info = None
            chart_info = None
            if uri.endswith("/table"):
                kind = "table"
                tbl = graphic_data.find("a:tbl", NS)
                if tbl is not None:
                    rows = tbl.findall("a:tr", NS)
                    cols = len(rows[0].findall("a:tc", NS)) if rows else 0
                    cells = []
                    for tr in rows:
                        row = []
                        for tc in tr.findall("a:tc", NS):
                            txt, _, _ = _runs_of(tc.find("a:txBody", NS), max_text)
                            row.append(_norm_text(txt)[:60])
                            cells.append(_norm_text(txt)[:60])
                        table_info = {"rows": len(rows), "cols": cols, "cells": row}
            elif uri.endswith("/chart"):
                kind = "chart"
                chart_ref = graphic_data.find("c:chart", NS)
                rid = chart_ref.get(f"{{{NS['r']}}}id") if chart_ref is not None else None
                chart_part = rels.get(rid) if rid else None
                chart_info = _chart_info(zf, chart_part) if chart_part else None
            shapes.append({
                **base,
                "type": kind,
                "bbox": bbox,
                "fill": None,
                "line": None,
                "text": "",
                "text_chars": 0,
                "runs": [],
                "table": table_info,
                "chart": chart_info,
            })

        elif tag == "cxnSp":
            sp_pr = el.find("p:spPr", NS)
            shapes.append({
                **base,
                "type": "cxnSp",
                "bbox": _xfrm_of(sp_pr),
                "fill": _fill_of(sp_pr),
                "line": _line_of(sp_pr),
                "text": "",
                "text_chars": 0,
                "runs": [],
            })

        elif tag == "grpSp":
            sp_pr = el.find("p:grpSpPr", NS)
            shapes.append({
                **base,
                "type": "grpSp",
                "bbox": _xfrm_of(sp_pr),
                "fill": _fill_of(sp_pr),
                "line": _line_of(sp_pr),
                "text": "",
                "text_chars": 0,
                "runs": [],
            })
            inner = el.find("p:spTree", NS)
            if inner is not None:
                shapes.extend(_parse_sp_tree(inner, zf, part_path, rels, max_text, depth + 1))
    return shapes


def _chart_info(zf: zipfile.ZipFile, chart_part: str) -> dict:
    """读 chart XML，识别图表类型与系列。"""
    root = _parse_xml(zf, chart_part)
    if root is None:
        return {}
    plot = root.find(".//c:plotArea", NS)
    types = []
    if plot is not None:
        for child in plot:
            tag = _tag(child)
            if tag.endswith("Chart"):
                types.append(tag)
    series = []
    for ser in root.findall(".//c:ser", NS):
        tx = ser.find("c:tx//c:v", NS)
        cats = ser.find("c:cat//c:v", NS)
        vals = ser.find("c:val//c:v", NS)
        series.append({
            "name": (tx.text or "") if tx is not None else "",
            "categories": (cats.text or "")[:80] if cats is not None else "",
            "values": (vals.text or "")[:80] if vals is not None else "",
        })
    return {"types": types, "series_count": len(series), "series": series[:6]}


# --------------------------------------------------------------------------- #
# 主题 / 幻灯片 / 备注
# --------------------------------------------------------------------------- #
def _theme_info(zf: zipfile.ZipFile, slide_paths: list[str]) -> dict:
    theme_part = None
    if slide_paths:
        rels = _rels_map(zf, slide_paths[0])
        layout = rels.get(next(iter(rels.values()), ""), "")
        if layout:
            layout_rels = _rels_map(zf, layout)
            for target in layout_rels.values():
                if "theme" in target:
                    theme_part = target
                    break
    if theme_part is None:
        candidates = [n for n in zf.namelist() if n.startswith("ppt/theme/") and n.endswith(".xml")]
        theme_part = candidates[0] if candidates else None
    root = _parse_xml(zf, theme_part) if theme_part else None
    if root is None:
        return {}

    colors = {}
    scheme = root.find(".//a:clrScheme", NS)
    if scheme is not None:
        for child in scheme:
            val = _color_of(child)
            if val:
                colors[_tag(child)] = val

    fonts = {}
    fscheme = root.find(".//a:fontScheme", NS)
    if fscheme is not None:
        for kind in ("majorFont", "minorFont"):
            node = fscheme.find(f"a:{kind}", NS)
            if node is None:
                continue
            entry = {}
            for script in ("latin", "ea", "cs"):
                sub = node.find(f"a:{script}", NS)
                if sub is not None and sub.get("typeface"):
                    entry[script] = sub.get("typeface")
            fonts[kind] = entry
    return {"theme_part": theme_part, "colors": colors, "fonts": fonts}


def _layout_type(zf: zipfile.ZipFile, slide_path: str, rels: dict) -> str:
    for target in rels.values():
        if "slideLayout" in target and target.endswith(".xml"):
            root = _parse_xml(zf, target)
            if root is not None:
                return root.get("type", "") or "custom"
    return ""


def _notes_text(zf: zipfile.ZipFile, slide_path: str, rels: dict, max_text: int) -> str:
    for target in rels.values():
        if "notesSlide" in target and target.endswith(".xml"):
            root = _parse_xml(zf, target)
            if root is None:
                return ""
            pieces = []
            for para in root.findall(".//a:p", NS):
                txt = "".join((t.text or "") for t in para.findall(".//a:t", NS))
                if txt.strip():
                    pieces.append(txt.strip())
            return "\n".join(pieces)[:max_text * 2]
    return ""


def _slide_title(slide: dict) -> str:
    """用页面里第一个非空文本块当标题候选。"""
    for sh in slide["shapes"]:
        if sh.get("text") and sh["text"].strip():
            return sh["text"].strip().splitlines()[0][:60]
    return ""


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def extract(pptx_path: str, max_text: int = 240) -> dict:
    zf = zipfile.ZipFile(pptx_path)
    try:
        pres = _parse_xml(zf, "ppt/presentation.xml")
        pres_rels = _rels_map(zf, "ppt/presentation.xml")

        slide_paths = []
        if pres is not None:
            for sld_id in pres.findall(".//p:sldIdLst/p:sldId", NS):
                rid = sld_id.get(f"{{{NS['r']}}}id")
                if rid and rid in pres_rels:
                    slide_paths.append(pres_rels[rid])

        slide_w, slide_h = 0.0, 0.0
        if pres is not None:
            sz = pres.find("p:sldSz", NS)
            if sz is not None:
                slide_w = emu_to_in(sz.get("cx"))
                slide_h = emu_to_in(sz.get("cy"))

        slides = []
        for idx, path in enumerate(slide_paths, 1):
            root = _parse_xml(zf, path)
            rels = _rels_map(zf, path)
            shapes = []
            if root is not None:
                sp_tree = root.find(".//p:cSld/p:spTree", NS)
                if sp_tree is not None:
                    shapes = _parse_sp_tree(sp_tree, zf, path, rels, max_text)

            type_counts = collections.Counter(s["type"] for s in shapes)
            chart_types = []
            for s in shapes:
                if s.get("chart"):
                    chart_types.extend(s["chart"].get("types", []))

            text_chars = sum(s.get("text_chars", 0) for s in shapes)
            slide_area = slide_w * slide_h or 1.0
            covered = 0.0
            for s in shapes:
                bb = s.get("bbox")
                if bb and s["type"] == "pic":
                    covered += bb["w"] * bb["h"]
            picture_ratio = round(min(covered / slide_area, 1.0), 3)

            has_table_or_chart = any(s["type"] in ("table", "chart") for s in shapes)
            picture_only = bool(shapes) and all(s["type"] == "pic" for s in shapes)
            # 整页图片页：整页就是一张图，或图片铺满且没有其它内容元素
            image_page = picture_only or (
                picture_ratio >= 0.7 and not has_table_or_chart and text_chars == 0
            )
            # 原生可编辑页：含有真正可编辑的内容（文字 / 表格 / 图表）
            native_page = (not image_page) and (text_chars > 0 or has_table_or_chart)

            slides.append({
                "index": idx,
                "layout": _layout_type(zf, path, rels),
                "shape_count": len(shapes),
                "type_counts": dict(type_counts),
                "text_chars": text_chars,
                "title_candidate": _slide_title({"shapes": shapes}),
                "picture_area_ratio": picture_ratio,
                "picture_only": picture_only,
                "image_page": image_page,
                "native_page": native_page,
                "shapes": shapes,
                "notes": _notes_text(zf, path, rels, max_text),
            })

        theme = _theme_info(zf, slide_paths)

        # 汇总统计
        palette = collections.Counter()
        typefaces = collections.Counter()
        sizes = collections.Counter()
        all_chart_types = collections.Counter()
        total_shapes = 0
        total_text = 0
        for sl in slides:
            total_shapes += sl["shape_count"]
            total_text += sl["text_chars"]
            for s in sl["shapes"]:
                fill = s.get("fill")
                if fill and fill not in ("none", "gradient", "image"):
                    palette[fill] += 1
                line = s.get("line")
                if line:
                    palette[line] += 1
                for run in s.get("runs", []):
                    tf = run.get("latin") or run.get("ea")
                    if tf:
                        typefaces[tf] += 1
                    if run.get("size_pt"):
                        sizes[run["size_pt"]] += 1
                if s.get("chart"):
                    for t in s["chart"].get("types", []):
                        all_chart_types[t] += 1

        native_pages = sum(1 for sl in slides if sl["native_page"])
        image_pages = sum(1 for sl in slides if sl["image_page"])
        mixed_pages = len(slides) - native_pages - image_pages

        return {
            "file": os.path.abspath(pptx_path),
            "file_name": os.path.basename(pptx_path),
            "size_bytes": os.path.getsize(pptx_path),
            "slide_size_in": [slide_w, slide_h],
            "slides_count": len(slides),
            "theme": theme,
            "deck_stats": {
                "total_shapes": total_shapes,
                "avg_shapes_per_slide": round(total_shapes / len(slides), 1) if slides else 0,
                "total_text_chars": total_text,
                "native_editable_pages": native_pages,
                "full_image_pages": image_pages,
                "mixed_pages": mixed_pages,
                "palette_top": [{"color": c, "count": n} for c, n in palette.most_common(12)],
                "typefaces_top": [{"font": f, "count": n} for f, n in typefaces.most_common(10)],
                "font_sizes_top": [{"pt": s, "count": n} for s, n in sorted(sizes.items(), key=lambda kv: -kv[1])[:12]],
                "chart_types": dict(all_chart_types),
                "total_tables": sum(1 for sl in slides for s in sl["shapes"] if s["type"] == "table"),
                "total_pictures": sum(1 for sl in slides for s in sl["shapes"] if s["type"] == "pic"),
            },
            "slides": slides,
        }
    finally:
        zf.close()


def print_summary(data: dict) -> None:
    st = data["deck_stats"]
    print(f"文件      : {data['file_name']}  ({data['size_bytes']/1024:.0f} KB)")
    print(f"页数      : {data['slides_count']}   画布: {data['slide_size_in'][0]} x {data['slide_size_in'][1]} in")
    print(f"形状总数  : {st['total_shapes']}  (平均 {st['avg_shapes_per_slide']}/页)")
    print(f"文本字数  : {st['total_text_chars']}")
    print(f"原生可编辑页: {st['native_editable_pages']} | 整页图片页: {st['full_image_pages']} | 混合页: {st['mixed_pages']}")
    print(f"图表类型  : {st['chart_types'] or '无原生图表'}   表格: {st['total_tables']}   图片: {st['total_pictures']}")
    print("-" * 60)
    for sl in data["slides"][:12]:
        kinds = ",".join(f"{k}:{v}" for k, v in sl["type_counts"].items())
        print(f"P{sl['index']:>2} 形状{sl['shape_count']:>3} 字数{sl['text_chars']:>5}  "
              f"图片占比{sl['picture_area_ratio']:.2f}  [{kinds}]  {sl['title_candidate'][:28]}")
    if data["slides_count"] > 12:
        print(f"...（共 {data['slides_count']} 页）")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="只读解析 .pptx 为结构化 JSON")
    ap.add_argument("pptx", help="输入 .pptx 路径")
    ap.add_argument("-o", "--output", help="输出 JSON 路径（默认打印到 stdout 的 --json 结果）")
    ap.add_argument("--json", action="store_true", help="把 JSON 打到 stdout")
    ap.add_argument("--summary", action="store_true", help="打印人类可读摘要")
    ap.add_argument("--max-text", type=int, default=240, help="每个文本块最多保留字符数")
    args = ap.parse_args(argv)

    if not os.path.isfile(args.pptx):
        print(f"找不到文件: {args.pptx}", file=sys.stderr)
        return 2

    data = extract(args.pptx, max_text=args.max_text)

    if args.output:
        os.makedirs(os.path.dirname(os.path.abspath(args.output)) or ".", exist_ok=True)
        with open(args.output, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print(f"已写出: {args.output}")

    if args.json:
        json.dump(data, sys.stdout, ensure_ascii=False, indent=2)
        print()
    if args.summary or not (args.output or args.json):
        print_summary(data)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
