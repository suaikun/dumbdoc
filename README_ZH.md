# dumbdoc（降智文档）

**让 AI 写的 Word（`.docx`）报告“变笨”——告别深蓝表头、红绿徽章、斑马纹和 AI 废话，一键回归朴素纯黑白排版。**

[English](./README.md) | **简体中文**

[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](./LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent_Skill-SKILL.md-black.svg)](./SKILL.md)
[![Install via skills.sh](https://img.shields.io/badge/npx_skills_add-suaikun%2Fdumbdoc-black.svg)](#快速安装)

![Before and After Comparison](./assets/before-after-zh.png)

---

## 为什么做 `dumbdoc`？

让 AI 帮忙写实验报告、课程作业或技术文档时，最尴尬的不是写错，而是**排版“过于精美”、一眼 AI 味**：

- **企业白皮书式过度排版**：深蓝色表头、标题下的蓝色装饰线、红/绿“通过/未通过”高亮单元格、斑马纹、灰色阴影代码块、深色伪终端截图。
- **擅自加戏、疯狂注水**：原模板只要 5 个章节，AI 偏要加上封面、环境总览表、执行摘要和“展望未来”；要求不少于 25 条用例，它硬凑 40 条。
- **满篇 AI 套话**：*“综上所述”“值得注意的是”“全面覆盖”“深度剖析”“形成闭环”*……

开源社区里 `humanizer` 类 Skill 只管改纯文本，`docx` 类 Skill 则都在教 AI 把 Word 排得更花哨。**`dumbdoc` 反其道而行之：给 AI 套上“排版降智 + 内容减脂 + XML 自动质检 + 一键 `--strip` 洗白”四重工具。**

---

## 核心功能

1. **Agent Skill 硬约束（[SKILL.md](./SKILL.md)）**
   - **单一字体**：全文锁死同一种字体（中文默认宋体，英文默认 Times New Roman，或严格沿用原模板）。
   - **纯黑白零配色**：全文 `#000000` 黑字 + `#FFFFFF` 白底，严禁彩色标题、彩色表头底纹、红绿状态高亮、斑马纹、阴影代码块与彩色装饰线。
   - **严守原模板**：严格按模板原有章节和表头填写，不擅自加封面、总览表、目录与展望。
   - **内容减脂**：够用即止，表格写短句，清除中英文高频 AI 腔与机械加粗前缀排比。
2. **Word “AI 味”自动检测器（[scripts/dumbdoc.py](./scripts/dumbdoc.py)）**
   - 直接扫描 `.docx` 底层 XML，检测非黑文字、非白底纹、彩色装饰线、混用字体与 AI 腔套话。
3. **一键 `--strip` 洗白现有文档（无需 Agent 也能用）**
   - 手头已经有 AI 生成的花哨 Word？一行命令直接洗成纯黑白宋体细黑线表格：
   ```bash
   python scripts/dumbdoc.py 花哨报告.docx --strip
   ```

---

## 快速安装

支持所有兼容开放 **Agent Skills（`SKILL.md`）** 标准的工具：

### 方式一：使用 `skills` CLI 一键安装（推荐）

```bash
npx skills add suaikun/dumbdoc
```

### 方式二：手动安装

- **Google Antigravity（全局生效）**
  ```bash
  git clone https://github.com/suaikun/dumbdoc ~/.gemini/config/skills/dumbdoc
  ```
- **Claude Code（全局生效）**
  ```bash
  git clone https://github.com/suaikun/dumbdoc ~/.claude/skills/dumbdoc
  ```
- **项目级（Cursor / Codex / Windsurf / Antigravity 通用）**
  ```bash
  git clone https://github.com/suaikun/dumbdoc .agents/skills/dumbdoc
  ```

安装后正常让 AI 写或改 Word 报告即可自动触发，也可以直接说：

> “用 `dumbdoc` 技能，按原模板朴素地完成这份实验报告。”

---

## 命令行独立使用（检测 & 一键洗白）

依赖：`pip install python-docx`

```bash
# 运行示例：生成一份朴素报告并自动检测
python examples/demo.py

# 检测任意 .docx 的 AI 过度排版与套话痕迹
python scripts/dumbdoc.py report.docx

# 一键洗白现有花哨 .docx（自动识别中英文默认宋体 / Times New Roman，也可用 --font 指定）
python scripts/dumbdoc.py messy.docx --strip -o clean.docx --font 宋体
```

输出示例：

```text
[STRIP] Cleaned -> clean.docx (unified font: 宋体)
[PASS] clean.docx looks plain and human!
```

---

## 欢迎贡献

欢迎提 Issue / PR 补充中英文 AI 套话词库、高校课程论文预设（如三线表）或更细的 XML 清洗规则。

## License

[MIT](./LICENSE)
