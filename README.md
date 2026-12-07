# dumbdoc

**Make AI write deliberately "dumb", plain Word (`.docx`) docs — no corporate blue headers, colored badges, zebra rows, or AI slop.**

[简体中文](./README_ZH.md) | **English**

[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](./LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent_Skill-SKILL.md-black.svg)](./SKILL.md)
[![Install via skills.sh](https://img.shields.io/badge/npx_skills_add-suaikun%2Fdumbdoc-black.svg)](#installation)

![Before and After Comparison](./assets/before-after-en.png)

---

## Why `dumbdoc`?

Everyone builds AI skills to make Word documents look like McKinsey pitch decks. Meanwhile, when you ask an AI agent to write a **lab report, coursework, or plain technical doc**, it hands back something that screams *"AI wrote this!"* from across the room:

- **Over-formatted corporate styling**: dark blue table headers, accent underlines under headings, green/red pass-fail cells, zebra striping, gray shaded code boxes, fake dark-mode terminal screenshots.
- **Unsolicited bloat**: extra cover pages, "Executive Summary" cards, metadata tables that weren't in the template, and padded 40-row tables when 25 were asked for.
- **AI prose clichés**: *"comprehensive overview", "it is worth noting", "delve into", "seamlessly", "pivotal role"* (and Chinese equivalents like *综上所述、值得注意的是、全面覆盖、闭环赋能*).

Existing `humanizer` skills only rewrite plain text, while `docx` skills push *more* decoration. **`dumbdoc`** goes the opposite way: **plain formatting rules + anti-bloat writing rules + a locked-down `python-docx` helper + a CLI `.docx` auditor & one-click `--strip` cleaner.**

---

## Features

1. **Agent Skill ([SKILL.md](./SKILL.md))**
   - **Single unified font**: `Times New Roman` (English) or `SimSun / 宋体` (Chinese), or strictly inherit the user's `.docx` template.
   - **Pure black & white**: `#000000` text on `#FFFFFF` background. Zero colored headers, fills, badges, zebra stripes, or accent borders.
   - **Strict template fidelity**: Follows the exact sections and table columns of any provided `.docx` template—no unsolicited cover pages or "future outlook" fluff.
   - **Concise human prose**: Short table cells, direct facts, zero AI buzzwords.
2. **CLI AI-Smell Auditor ([scripts/dumbdoc.py](./scripts/dumbdoc.py))**
   - Inspects any `.docx` file's raw OOXML (`word/document.xml`) for non-black text colors, cell/paragraph shadings, colored borders, mixed fonts, and English/Chinese AI clichés.
3. **One-Click `--strip` Cleaner**
   - Already have an over-formatted AI `.docx`? Strip all colors, cell fills, decorative borders, and mixed fonts in one command:
   ```bash
   python scripts/dumbdoc.py messy_report.docx --strip
   ```

---

## Installation

Works with any tool supporting the open **Agent Skills (`SKILL.md`)** standard:

### Universal CLI (Recommended)

```bash
npx skills add suaikun/dumbdoc
```

### Manual Install

- **Claude Code (global)**
  ```bash
  git clone https://github.com/suaikun/dumbdoc ~/.claude/skills/dumbdoc
  ```
- **Google Antigravity (global)**
  ```bash
  git clone https://github.com/suaikun/dumbdoc ~/.gemini/config/skills/dumbdoc
  ```
- **Project-local (Cursor / Codex / Windsurf / Antigravity)**
  ```bash
  git clone https://github.com/suaikun/dumbdoc .agents/skills/dumbdoc
  ```

Once installed, just ask your agent to write or edit a Word report normally, or invoke it explicitly:

> *"Use `dumbdoc` to fill in `lab_report.docx` cleanly with no fancy formatting."*

---

## Standalone CLI Usage (No Agent Required)

```bash
pip install python-docx

# Generate a sample plain report & audit it
python examples/demo.py

# Audit any existing .docx for AI over-formatting & clichés
python scripts/dumbdoc.py path/to/report.docx

# One-click strip an existing fancy .docx into plain black-and-white
python scripts/dumbdoc.py messy.docx --strip -o clean.docx --font "Times New Roman"
```

Example output:

```text
[STRIP] Cleaned -> clean.docx (unified font: Times New Roman)
[PASS] clean.docx looks plain and human!
```

---

## Repository Layout

```text
dumbdoc/
├── SKILL.md                         # Agent Skill instructions & trigger rules
├── scripts/
│   └── dumbdoc.py                   # Plain .docx generator + CLI auditor + --strip cleaner
├── references/
│   └── anti_ai_checklist.md         # Pre-delivery 3-part plainness checklist
├── examples/
│   └── demo.py                      # Demo generator, auditor, and --strip test
├── assets/
│   ├── before-after-en.png          # English Before/After comparison
│   └── before-after-zh.png          # Chinese Before/After comparison
├── README.md                        # English README
├── README_ZH.md                     # Chinese README
└── LICENSE                          # MIT
```

## Contributing

PRs and issues are welcome—especially new cliché patterns, academic presets (e.g., three-line tables), or stricter OOXML checks.

## License

[MIT](./LICENSE)
