# plain-docx-report

**让 AI 写的 Word（`.docx`）报告“变笨”——告别深蓝表头、红绿徽章、斑马纹和 AI 废话，一键回归朴素纯黑白排版。**

[English Documentation](./README_EN.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](./LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent_Skill-SKILL.md-black.svg)](./SKILL.md)

![Before and After Comparison](./assets/before-after.png)

---

## 为什么做这个 Skill？

让 AI 帮忙写实验报告、课程作业或技术文档时，经常会遇到一种“过度精致”的尴尬：

- **一眼假的企业风配色**：深蓝色表头、标题下的蓝色装饰线、红/绿“通过/未通过”高亮单元格、斑马纹、灰色阴影代码块、深色伪终端截图。
- **过度扩写与擅自加戏**：原模板只要 5 个章节，AI 偏要加上封面、环境总览表、执行摘要和“展望未来”；要求不少于 25 条用例，它硬凑 40 条。
- **满篇 AI 腔**：*“综上所述”“值得注意的是”“全面覆盖”“深度剖析”“形成闭环”*……

目前开源社区里的 `humanizer` 类 Skill 只管改纯文本，而 `docx` 类 Skill 反而致力于把 Word 排成“企业白皮书”。**`plain-docx-report`** 专门解决这个空白：**给 AI 套上“排版降智 + 内容减脂 + XML 自动质检”三重硬约束。**

---

## 核心能力

1. **排版“降智”硬规则（[SKILL.md](./SKILL.md)）**
   - **单一字体**：全文（标题、正文、表格、图注、代码）锁死统一字体（中文默认宋体，英文默认 Times New Roman，或严格沿用原模板）。
   - **纯黑白零配色**：全文 `#000000` 黑字 + `#FFFFFF` 白底，严禁彩色标题、彩色表头底纹、红绿状态高亮、斑马纹、阴影框与彩色装饰线。
   - **最简表格**：标准白底细黑线网格，仅表头加粗居中。
   - **严守模板**：不擅自新增原模板没有的封面、总览表、目录与展望段落。
   - **内容减脂**：够用即止，表格只写短句，禁用高频中英文 AI 腔套话和连续加粗前缀排比。
2. **代码级锁死朴素样式（[scripts/plain_docx_helper.py](./scripts/plain_docx_helper.py)）**
   - 提供轻量 `python-docx` 封装（`create_plain_doc`、`add_plain_table`、`add_code`、`add_figure` 等），从代码层面保证零花哨样式。
3. **Word“AI 味”自动检测器（CLI Linter）**
   - 交付前可一键扫描任意 `.docx` 的底层 XML，检测非黑文字、非白底纹、彩色段落装饰线、字体混用与常见 AI 套话：

```bash
python scripts/plain_docx_helper.py path/to/your_report.docx
```

---

## 快速安装

支持所有兼容开放 **Agent Skills（`SKILL.md`）** 标准的工具：

### 方式一：使用 `skills` CLI 一键安装（推荐）

```bash
npx skills add suaikun/plain-docx-report
```

### 方式二：手动安装到常用 Agent

- **Google Antigravity（全局生效）**
  ```bash
  git clone https://github.com/suaikun/plain-docx-report ~/.gemini/config/skills/plain-docx-report
  ```
- **Claude Code（全局生效）**
  ```bash
  git clone https://github.com/suaikun/plain-docx-report ~/.claude/skills/plain-docx-report
  ```
- **项目级（Cursor / Codex / Antigravity 通用）**
  ```bash
  git clone https://github.com/suaikun/plain-docx-report .agents/skills/plain-docx-report
  ```

安装后，在对话中正常让 AI 写或修改 Word 实验报告/作业即可自动触发；也可显式指定：

> “请使用 `plain-docx-report` 技能，按原模板完成这份实验报告。”

---

## 本地试跑示例与检测器

依赖：`pip install python-docx`

```bash
# 生成一份朴素 Word 示例报告并自动体检
python examples/demo.py

# 对任意现有 .docx 文件检测“AI 过度排版”与套话痕迹
python scripts/plain_docx_helper.py examples/sample_plain_report.docx
```

检测通过时会输出：

```text
[PASS] examples/sample_plain_report.docx 通过朴素排版与去 AI 味检查！
```

---

## 目录结构

```text
plain-docx-report/
├── SKILL.md                          # Agent Skill 主指令与触发规则
├── scripts/
│   └── plain_docx_helper.py          # 朴素 .docx 生成辅助库 + CLI AI 痕迹检测器
├── references/
│   └── anti_ai_checklist.md          # 交付前 3 维度自检清单
├── examples/
│   └── demo.py                       # 一键生成与检测示例
├── assets/
│   └── before-after.png              # 排版前后对比图
└── LICENSE                           # MIT
```

## 欢迎贡献

欢迎提交 PR 或 Issue 补充更多中英文 AI 套话词库、高校论文/实验报告朴素模板预设或更细粒度的 XML 检测规则。

## License

[MIT](./LICENSE)
