# dumbdoc Pre-Delivery Checklist（朴素排版与去 AI 味自检清单）

Run this quick check before delivering any `.docx` document:

## 1. Plain Formatting（格式零花哨）
- [ ] Single unified font across the whole document (`Times New Roman` for English, `SimSun / 宋体` for Chinese, or inherit template font)
- [ ] Pure black `#000000` text on `#FFFFFF` background (no colored headings, no red/green text)
- [ ] Basic thin black grid tables (no blue/dark headers, no zebra striping, no red/green pass-fail fills)
- [ ] No colored bottom borders under headings, no gray shaded code boxes
- [ ] `python scripts/dumbdoc.py <report.docx>` returns `[PASS]` (or run `--strip` to wash an existing file)

## 2. Structure & Length（不加戏不注水）
- [ ] Strict fidelity to original template headings and table columns (no unsolicited cover page, executive summary, metadata overview table, or "future outlook")
- [ ] Right-sized length (e.g., if "at least 25 items" is requested, provide 25–26 solid items, not 40)
- [ ] Concise table cells (short phrases or 1–2 sentences)
- [ ] Essential screenshots only (no fake dark-mode terminal window mockups, no redundant captures)

## 3. Human Prose（去 AI 腔）
- [ ] Stripped English AI clichés: *delve into, it is worth noting, comprehensive overview, testament to, tapestry, seamlessly, pivotal role, robust framework, ever-evolving, in conclusion*
- [ ] Stripped Chinese AI clichés: *综上所述、值得注意的是、显而易见、不可否认、不仅……而且……、全面覆盖、深度剖析、全方位、显著提升、核心抓手、闭环、矩阵、赋能、痛点*
- [ ] No repetitive `**Bold Label:** explanation` pattern across 3+ consecutive paragraphs
- [ ] Concise, factual ending without grandiose wrap-up statements
