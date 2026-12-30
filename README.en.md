# pptx-compare

**Explain the difference between two PowerPoint decks with data you can verify.**

One deck is natively editable; the other is a stack of full-page images. They look
almost identical — but which one can your team actually edit? `pptx-compare` reads
the XML inside `.pptx` files and reports page-by-page differences, colour/font/chart
gaps, a prioritised missing-items list, and concrete improvement suggestions.

- Read-only — **never modifies** the source files
- Core scripts have **zero third-party dependencies** (Python standard library only)
- Emits both a Markdown report and machine-readable JSON
- Ships as an installable **Skill** for WorkBuddy / Claude Code and friends

---

## What it answers

| Question | How it is decided |
|---|---|
| Are the two decks built the same way? | shapes per page, image coverage, presence of native text/tables/charts |
| What is our deck missing vs. the reference? | per-page text diff + chart types / tables / page-count deltas |
| Are charts native objects or hand-drawn? | scan `ppt/charts/chartN.xml`, detect `barChart/pieChart/...` |
| Do both decks use the same colour system? | global `srgbClr` counts, Top-colour set comparison |
| Are fonts unified? Will CJK fall back to a serif? | read `a:latin` and `a:ea` typefaces separately |
| Is the layout dense enough? | average shapes/page, characters/page |
| Where exactly do pages diverge? | align by page index → shape counts, word counts, text similarity |

---

## Quick start

```bash
# 1) optional: generate two sample decks
pip install python-pptx
python scripts/make_sample_decks.py --outdir examples

# 2) inspect a single deck
python scripts/extract_pptx.py examples/baseline_native.pptx --summary

# 3) compare two decks
python scripts/compare_pptx.py \
    examples/baseline_native.pptx \
    examples/target_imagebased.pptx \
    -o report.md \
    --json diff.json
```

CLI options for `compare_pptx.py`:

| Flag | Meaning |
|---|---|
| `baseline` / `target` | two `.pptx` files, or two JSON files produced by `extract_pptx.py` |
| `--baseline-side A\|B` | which file is the reference (default: A) |
| `-o, --output` | Markdown report path; prints to stdout if omitted |
| `--json` | path for the machine-readable diff |
| `--title` | report title |
| `--max-text` | characters kept per text block (default 240) |

---

## Sample output

Full example: [`examples/sample_report.md`](examples/sample_report.md).

```markdown
## 一、总体判断

| 维度 | 基准 | 目标 |
|---|---|---|
| 生产方式 | 原生可编辑型 | 整页图片型 |
| 平均形状数/页 | 7.2 | 1.0 |
| 原生图表 | barChart×1 | 无 |

**⚠️ 最大差异是生产方式**：基准「原生可编辑型」，目标「整页图片型」。
```

Five fixed sections: **overall verdict → page-by-page table → colours/fonts/charts →
missing-items list → recommendations**.

---

## Use it as an Agent Skill

`SKILL.md` is the agent-facing playbook. Drop the repo into your agent's skills
directory:

| Host | Skills directory |
|---|---|
| WorkBuddy | `~/.workbuddy/skills/pptx-compare/` |
| Claude Code | `~/.claude/skills/pptx-compare/` |
| Generic | any directory following the SKILL.md convention |

```bash
git clone https://github.com/<owner>/pptx-compare.git ~/.workbuddy/skills/pptx-compare
```

Then just ask your agent:

> Compare `ours.pptx` with `reference.pptx`, list the gaps and how to close them.

---

## How it works

A `.pptx` is a zip full of XML, so `python-pptx` is not required:

```
ppt/
├── presentation.xml          # slide count, canvas size, slide order
├── theme/theme1.xml          # colour scheme + font scheme
├── slides/slideN.xml         # shapes: sp / pic / graphicFrame(table|chart)
├── charts/chartN.xml         # native charts
└── notesSlides/              # speaker notes
```

Four namespaces cover everything:

| Prefix | Meaning |
|---|---|
| `a` | drawingml/main — shapes, text, colours, geometry |
| `p` | presentationml/main — slide structure |
| `r` | relationships — part references |
| `c` | chart — chart types and series |

Key values:

- Geometry: `a:off` / `a:ext` in EMU, `÷914400` for inches
- Font size: `a:rPr/@sz` in 1/100 pt
- Colour: `a:solidFill/a:srgbClr/@val` (theme colours resolve via `theme1.xml`)
- Fonts: read `a:latin` **and** `a:ea` separately — setting only `latin` lets CJK
  fall back to a serif and shifts every line

More detail: [`docs/methodology.md`](docs/methodology.md).

---

## Heuristic cheat sheet

| Observation | Conclusion |
|---|---|
| One `pic` per page covering ~the whole slide | **image-based deck** — content is not editable |
| Dozens–hundreds of `sp` with real text per page | **natively editable deck** |
| `graphicFrame` with `graphicData/@uri` ending in `/table` | native table |
| `graphicFrame` with uri ending in `/chart` and `ppt/charts/` present | native chart, data can be swapped |
| Empty `chart_types` but slides clearly show "charts" | charts are hand-drawn shapes/images |
| Theme colour is Office default blue `#4472C4` while fills vary | no unified brand token |
| Only `latin`, no `ea` | CJK font fallback → layout drift across machines |
| < 5 shapes/page and low word count | sparse layout, not enough content per slide |

---

## Project layout

```
pptx-compare/
├── SKILL.md                  # agent playbook (install and go)
├── README.md / README.en.md
├── CHANGELOG.md
├── LICENSE                   # MIT
├── scripts/
│   ├── extract_pptx.py       # read-only parse → JSON (stdlib only)
│   ├── compare_pptx.py       # two JSONs → Markdown report + diff JSON
│   ├── make_sample_decks.py  # generate sample decks (needs python-pptx)
│   └── selftest.py           # end-to-end self test
├── docs/methodology.md
├── examples/                 # sample decks, sample report, sample diff
└── .github/workflows/ci.yml
```

---

## Self test

```bash
python scripts/selftest.py
```

Generates sample decks → parses → compares → asserts 19 key outcomes (page counts,
chart detection, production-mode classification, report completeness). Exit code 0
means everything passed. CI runs it on every push and PR.

---

## FAQ

**Do I need python-pptx?**
Not for the comparison itself — `extract_pptx.py` and `compare_pptx.py` use the
standard library only. Sample-deck generation and the self test need `python-pptx`
and `Pillow`.

**Does it handle CJK paths?**
Yes. `zipfile` handles Unicode paths directly.

**Can it compare more than two files?**
The CLI compares two at a time. For batches, run it pairwise and aggregate the
`diff.json` outputs.

**Will it touch my PPT?**
No. The source zip is opened read-only; nothing is unpacked to disk or written back.

**Can I use the report as the final verdict?**
The report only states **verifiable facts** (shape counts, word counts, colour
values, chart types). Judging content quality still needs business context — that
separation is intentional.

---

## License

MIT © pptx-compare contributors
