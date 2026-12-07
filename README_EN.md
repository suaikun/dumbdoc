# plain-docx-report

**Make AI write deliberately plain, unadorned Word (`.docx`) reports — stop over-formatted corporate tables, colored badges, zebra rows, and bloated AI prose.**

[中文文档](./README.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](./LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent_Skill-SKILL.md-black.svg)](./SKILL.md)

![Before and After Comparison](./assets/before-after.png)

---

## Why?

When you ask an AI agent to produce a `.docx` lab report, coursework, or technical memo, it almost always over-engineers the styling and prose:

- **Corporate SaaS formatting**: dark blue table headers, accent underlines under headings, green/red status cells, zebra striping, shaded code boxes, and fake dark-mode terminal screenshots.
- **Unsolicited bloat**: extra cover pages, "Executive Summary" boxes, metadata tables not present in the original template, and padded bullet counts.
- **Obvious AI prose**: *"comprehensive overview", "it is worth noting", "delve into", "seamlessly", "pivotal role"* (and their Chinese equivalents like *综上所述、值得注意的是、赋能闭环*).

Existing `humanizer` skills only clean plain text, while `docx` skills push *more* corporate polish. **`plain-docx-report`** combines **deliberately plain formatting rules**, **concise writing rules**, a **locked-down `python-docx` helper**, and an **automated `.docx` XML plainness linter**.

---

## Features

- **Hard Plain-Formatting Rules ([SKILL.md](./SKILL.md))**: Single unified font (`SimSun` for Chinese / `Times New Roman` for English, or inherit the user's template), pure `#000000` text on `#FFFFFF` background, thin black grid tables, strict template fidelity.
- **Anti-Bloat Prose Guidelines**: Hit requirements without padding, keep table cells short, strip AI clichés and repetitive bold-prefix paragraphs.
- **Plain `.docx` Helper & CLI Linter ([scripts/plain_docx_helper.py](./scripts/plain_docx_helper.py))**:
  - Generates clean black-and-white `.docx` files via `python-docx`.
  - Audits any `.docx` file's XML for non-black text colors, cell/paragraph shadings, colored paragraph borders, mixed fonts, and AI clichés.

---

## Installation

Works with any tool supporting the open **Agent Skills (`SKILL.md`)** standard:

```bash
# Universal CLI (skills.sh)
npx skills add suaikun/plain-docx-report

# Google Antigravity (global)
git clone https://github.com/suaikun/plain-docx-report ~/.gemini/config/skills/plain-docx-report

# Claude Code (global)
git clone https://github.com/suaikun/plain-docx-report ~/.claude/skills/plain-docx-report

# Project-local (Cursor / Codex / Antigravity)
git clone https://github.com/suaikun/plain-docx-report .agents/skills/plain-docx-report
```

---

## Run the Demo & Linter

```bash
pip install python-docx

# Generate a sample plain report and audit it
python examples/demo.py

# Audit any existing .docx file for AI formatting & cliché residue
python scripts/plain_docx_helper.py path/to/report.docx
```

## License

[MIT](./LICENSE)
