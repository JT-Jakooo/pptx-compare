#!/usr/bin/env python3
"""selftest.py - 端到端自测：生成样例 deck → 解析 → 对比 → 断言关键结论。

用法：
    python scripts/selftest.py
退出码 0 表示全部通过。
"""

from __future__ import annotations

import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from extract_pptx import extract                      # noqa: E402
from compare_pptx import build_diff, build_missing_list, build_suggestions, render_report  # noqa: E402

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, condition: bool, detail: str = "") -> None:
    RESULTS.append((name, bool(condition), detail))


def main() -> int:
    tmp = tempfile.mkdtemp(prefix="pptx-compare-selftest-")
    base_path = os.path.join(tmp, "baseline_native.pptx")
    target_path = os.path.join(tmp, "target_imagebased.pptx")

    # 1) 造样例
    try:
        from make_sample_decks import build_baseline, build_target
        build_baseline(base_path)
        build_target(target_path, os.path.join(tmp, "png"))
        check("样例 deck 生成", os.path.isfile(base_path) and os.path.isfile(target_path))
    except ImportError as e:
        check("样例 deck 生成（需要 python-pptx）", False, str(e))
        return _print_report()

    # 2) 解析
    a = extract(base_path)
    b = extract(target_path)
    check("基线页数 = 8", a["slides_count"] == 8, f"实际 {a['slides_count']}")
    check("目标页数 = 5", b["slides_count"] == 5, f"实际 {b['slides_count']}")
    check("基线识别到原生图表", bool(a["deck_stats"]["chart_types"]), str(a["deck_stats"]["chart_types"]))
    check("基线识别到表格", a["deck_stats"]["total_tables"] >= 1, str(a["deck_stats"]["total_tables"]))
    check("基线识别到主题色", len(a["theme"].get("colors", {})) >= 6)
    check("目标每页均为整页图片", b["deck_stats"]["full_image_pages"] == 5,
          f"实际 {b['deck_stats']['full_image_pages']}")
    check("目标形状密度低", b["deck_stats"]["avg_shapes_per_slide"] <= 1.5,
          f"实际 {b['deck_stats']['avg_shapes_per_slide']}")
    check("基线形状密度高", a["deck_stats"]["avg_shapes_per_slide"] >= 5,
          f"实际 {a['deck_stats']['avg_shapes_per_slide']}")

    # 3) 差异与报告
    diff = build_diff(a, b)
    check("检出生产方式差异", diff["mode_changed"], f"{diff['baseline']['mode']} vs {diff['target']['mode']}")
    check("逐页对照页数一致", len(diff["per_slide"]) == max(a["slides_count"], b["slides_count"]))

    missing = build_missing_list(a, b, diff)
    check("缺失清单非空", len(missing) > 0, f"{len(missing)} 条")
    check("缺失清单含 P0 项", any(m["priority"] == "P0" for m in missing))

    suggestions = build_suggestions(a, b, diff, missing)
    check("改进建议非空", len(suggestions) > 0)

    report_md = render_report(a, b, diff, missing, suggestions, title="自测报告")
    for section in ("总体判断", "逐页对照", "缺失项清单", "改进方向"):
        check(f"报告含「{section}」", section in report_md)
    out = os.path.join(tmp, "report.md")
    with open(out, "w", encoding="utf-8") as f:
        f.write(report_md)
    check("报告落盘成功", os.path.getsize(out) > 1000, f"{os.path.getsize(out)} bytes")

    return _print_report()


def _print_report() -> int:
    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print("=" * 60)
    for name, ok, detail in RESULTS:
        mark = "PASS" if ok else "FAIL"
        print(f"[{mark}] {name}" + (f"  ({detail})" if detail else ""))
    print("=" * 60)
    print(f"{passed}/{len(RESULTS)} 项通过")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
