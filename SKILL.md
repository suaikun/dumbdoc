---
name: dumbdoc
description: >-
  Make AI write deliberately plain, concise, unadorned Word (.docx) documents, lab reports,
  homework, and technical reports — stripping corporate blue headers, colored badges, zebra
  striping, decorative borders, and AI prose clichés ("变笨/降智/去AI味/朴素排版").
  Use this skill whenever generating, filling in, or editing a Word (.docx) document unless
  the user explicitly asks for colorful or decorative styling.
---

# dumbdoc — Make AI Write Plain, Human-Looking Word Docs

When generating or editing `.docx` documents, actively suppress AI's default habit of **over-formatting** (corporate blue headers, colored status badges, zebra striping, decorative dividers, dark terminal mockups) and **over-writing** (bloated filler prose, inflated transitions, unsolicited summary sections). Produce a plain, concise Word document that looks genuinely human-written and strictly respects any provided template.

## 1. Plain Formatting Hard Rules（排版降智硬规则）

1. **Single unified font（单一字体）**
   - Use one font across the entire document (title, headings, body, tables, captions, and code snippets).
   - Default for English documents: **Times New Roman**; for Chinese documents: **宋体 (`SimSun`)**; or strictly inherit the font of the user's `.docx` template.
   - Never mix multiple fonts (e.g., Calibri/微软雅黑 + Consolas + Arial) in the same report.
2. **Pure black text on white background（纯黑白零配色）**
   - All text color MUST be `#000000` (or Word `auto`). Background MUST be `#FFFFFF`.
   - **Forbidden**: colored headings, colored bottom borders under headings, dark/colored table header fills, zebra-striped rows, red/green pass-fail cell shading, gray shaded code boxes, colored callout cards, emojis.
3. **Basic grid tables only（最简细黑线表格）**
   - Use plain thin black borders (`val="single", sz="4", color="000000"`).
   - Header row: **bold + centered**, white background (no fill).
   - Data rows: regular weight, white background, compact padding.
4. **Restrained font-size hierarchy（克制字号层级）**
   - Document Title: 15pt (小三), bold, centered
   - Heading 1: 12pt (小四), bold, left-aligned
   - Heading 2: 10.5pt (五号), bold, left-aligned
   - Body text: 10.5pt (五号), regular, 1.15 line spacing
   - Tables / captions / code snippets: 8.5–9pt (小五), regular
5. **Strict template fidelity（严守原模板结构）**
   - If the user provides a `.docx` template, preserve its exact section numbers, headings, and table columns.
   - **Do NOT add** unsolicited cover pages, environment/metadata overview tables, executive summaries, tables of contents, or "future outlook" sections.
6. **Plain figures only（配图朴素且不凑数）**
   - Self-drawn diagrams (flowcharts, CFGs, architecture diagrams) MUST use white background, thin black lines, and the same font—no pastel cards or colored banners.
   - Never render terminal text into fake "dark-mode macOS/VSCode window" screenshots.
   - Include only essential, task-required screenshots; avoid redundant captures.

## 2. Concise & Human Writing Rules（内容减脂与去 AI 味）

1. **Right-sized length（够用即止）**
   - If a requirement says "at least N items" (e.g., ≥ 25 test cases), provide `N` or `N + 1` solid items instead of inflating to 35–40.
   - Keep table cells short (phrases or 1–2 concise sentences), never multi-paragraph essays inside a cell.
2. **Strip AI clichés & structural shells（去 AI 腔）**
   - Avoid English AI clichés: *delve into, comprehensive overview, it is worth noting, testament to, robust framework, leverage, pivotal role, tapestry, seamlessly, ever-evolving, in conclusion*.
   - Avoid Chinese AI clichés: *综上所述、值得注意的是、显而易见、不可否认、不仅……而且……、全面覆盖、深度剖析、全方位、显著提升、核心抓手、闭环、矩阵、赋能、痛点、里程碑*.
   - Avoid repeating `**Bold Label:** explanation` across 3+ consecutive paragraphs.
   - State facts, parameters, observed results, root causes, and fixes plainly and directly. End concisely without grandiose wrap-ups.

## 3. Helper Library, Auditor & One-Click `--strip` Cleaner

Use the bundled [scripts/dumbdoc.py](./scripts/dumbdoc.py) (requires `python-docx`):

- **Generate a plain `.docx` in Python:**
  ```python
  from dumbdoc import (
      create_plain_doc, add_title, add_h1, add_h2,
      add_text, add_code, add_plain_table, add_figure
  )
  ```
- **Audit any `.docx` for AI formatting & cliché residue:**
  ```bash
  python scripts/dumbdoc.py path/to/report.docx
  ```
- **One-click strip an existing over-formatted `.docx` back to plain B&W:**
  ```bash
  python scripts/dumbdoc.py messy_ai_report.docx --strip
  ```

## 4. Pre-Delivery Verification

Before delivering any `.docx`, run `python scripts/dumbdoc.py <report.docx>` and review [references/anti_ai_checklist.md](./references/anti_ai_checklist.md) to ensure zero unintended styling or cliché warnings.
