---
name: plain-docx-report
description: >-
  Write and format Word (.docx) documents, lab reports, homework, and technical reports
  in a deliberately plain, concise, unadorned human style ("变笨/去AI味/朴素排版").
  Use this skill whenever the user asks to generate, fill in, or edit a Word (.docx)
  report, experiment report, coursework, or plain document — unless the user explicitly
  requests a decorative, colorful, or corporate-styled layout.
---

# Plain Docx Report（让 Word 报告“变笨”的朴素排版与去 AI 味技能）

When generating or editing `.docx` documents, actively suppress AI's default habit of **over-formatting** (corporate blue headers, colored status badges, zebra striping, decorative dividers, dark terminal mockups) and **over-writing** (bloated filler prose, inflated transitions, unnecessary summary sections). Produce a clean, plain, human-looking Word document that strictly respects any provided template.

## 1. Plain Formatting Hard Rules（排版降智硬规则）

1. **Single unified font（单一字体）**
   - Use one font across the entire document (titles, headings, body, tables, captions, and code snippets).
   - Default for Chinese documents: **宋体 (`SimSun`)**; for English-only documents: **Times New Roman** (or strictly inherit the font of the user's `.docx` template).
   - Never mix 微软雅黑 + Consolas + Arial + 黑体 in the same report.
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
   - Tables / captions / inline code: 8.5–9pt (小五), regular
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
   - Avoid Chinese AI clichés: *综上所述、值得注意的是、显而易见、不可否认、不仅……而且……、全面覆盖、深度剖析、全方位、显著提升、核心抓手、闭环、矩阵、赋能、痛点、里程碑*.
   - Avoid English AI clichés: *delve into, comprehensive overview, it is worth noting, testament to, robust, leverage, pivotal, tapestry, seamlessly, in conclusion*.
   - Avoid repeating `**Bold Label:** explanation` across 3+ consecutive paragraphs.
   - State facts, parameters, observed results, root causes, and fixes plainly and directly. End concisely without grandiose wrap-ups.

## 3. Helper Module & Automated Plainness Linter

Use the bundled helper module [scripts/plain_docx_helper.py](./scripts/plain_docx_helper.py) to generate `.docx` files with locked-in plain black-and-white defaults (requires `python-docx`):

```python
from plain_docx_helper import (
    create_plain_doc, add_title, add_h1, add_h2,
    add_text, add_code, add_plain_table, add_figure
)

doc = create_plain_doc()
add_title(doc, "实验报告标题")
add_h1(doc, "1. 实验内容")
add_text(doc, "简要说明实验步骤和结果。")
add_plain_table(doc, ["编号", "测试项", "结果"], [["1", "正常流程", "通过"]], col_widths_cm=[2, 10, 5])
doc.save("report.docx")
```

## 4. Pre-Delivery Verification（交付前自动校验）

After generating or editing any `.docx`, run the built-in linter and review [references/anti_ai_checklist.md](./references/anti_ai_checklist.md):

```bash
python scripts/plain_docx_helper.py path/to/report.docx
```

The linter checks:
- Non-black text colors (`w:color`)
- Non-white paragraph/table cell shadings (`w:shd`)
- Mixed fonts (`w:rFonts`)
- Common Chinese/English AI cliché buzzwords

Deliver the document only after all unintended styling/cliché warnings are resolved.
