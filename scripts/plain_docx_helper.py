# -*- coding: utf-8 -*-
"""
plain_docx_helper.py — 朴素 Word (.docx) 生成与“AI味”自动检测工具。

特性：
1. 生成锁死纯朴素样式：单一字体（默认宋体）、纯黑文字 (#000000)、纯白背景、细黑线基础网格表格，零彩色装饰。
2. 内置 CLI 校验器：检测任意 .docx 中残留的彩色文字、单元格/段落底纹、字体混用与常见 AI 腔套话。

用法（命令行检测）：
    python scripts/plain_docx_helper.py path/to/report.docx
"""
import sys
import zipfile
import xml.etree.ElementTree as ET
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

BLACK = RGBColor(0, 0, 0)
DEFAULT_FONT = "宋体"

AI_CLICHES_ZH = [
    "综上所述", "值得注意的是", "显而易见", "不可否认", "总而言之",
    "深度剖析", "全面覆盖", "全方位", "显著提升", "核心抓手",
    "闭环", "矩阵", "赋能", "痛点", "里程碑", "广阔的优化空间",
]

AI_CLICHES_EN = [
    "delve into", "it is worth noting", "comprehensive overview",
    "testament to", "tapestry", "seamlessly", "pivotal role",
]


def _apply_font(run, font_name=DEFAULT_FONT, size=10.5, bold=False):
    run.font.name = font_name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(attr), font_name)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = BLACK


def _set_plain_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def _set_cell_margins(cell, top=40, bottom=40, left=60, right=60):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def create_plain_doc(margin_cm=2.0):
    """创建标准 A4 朴素空白文档。"""
    doc = Document()
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(margin_cm)
        section.bottom_margin = Cm(margin_cm)
        section.left_margin = Cm(margin_cm)
        section.right_margin = Cm(margin_cm)
    return doc


def add_title(doc, text, font_name=DEFAULT_FONT):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(10)
    _apply_font(p.add_run(text), font_name=font_name, size=15, bold=True)
    return p


def add_h1(doc, text, font_name=DEFAULT_FONT):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    _apply_font(p.add_run(text), font_name=font_name, size=12, bold=True)
    return p


def add_h2(doc, text, font_name=DEFAULT_FONT):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    _apply_font(p.add_run(text), font_name=font_name, size=10.5, bold=True)
    return p


def add_text(doc, text, space_after=3, font_name=DEFAULT_FONT, first_line_indent_cm=0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if first_line_indent_cm:
        p.paragraph_format.first_line_indent = Cm(first_line_indent_cm)
    _apply_font(p.add_run(text), font_name=font_name, size=10.5, bold=False)
    return p


def add_code(doc, code_text, font_name=DEFAULT_FONT):
    """纯文本缩进代码段，无底纹、无边框。"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.line_spacing = 1.05
    _apply_font(p.add_run(code_text), font_name=font_name, size=9, bold=False)
    return p


def add_plain_table(
    doc,
    headers,
    rows,
    col_widths_cm=None,
    font_size=9,
    font_name=DEFAULT_FONT,
    center_first_col=True,
):
    """纯白底、细黑线网格表格，仅表头加粗居中，无任何底色填充。"""
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_plain_borders(tbl)

    tbl.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        _set_cell_margins(cell)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        _apply_font(p.add_run(str(h)), font_name=font_name, size=font_size, bold=True)

    for i, row_data in enumerate(rows):
        tbl.rows[i + 1]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for j, val in enumerate(row_data):
            cell = tbl.cell(i + 1, j)
            _set_cell_margins(cell)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            if center_first_col and j == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _apply_font(p.add_run(str(val)), font_name=font_name, size=font_size, bold=False)

    if col_widths_cm:
        for row in tbl.rows:
            for j, w in enumerate(col_widths_cm):
                row.cells[j].width = Cm(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(2)
    return tbl


def add_figure(doc, image_path, caption=None, width_in=5.2, font_name=DEFAULT_FONT):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(1 if caption else 4)
    if caption:
        p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(image_path, width=Inches(width_in))

    if caption:
        pc = doc.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.space_before = Pt(0)
        pc.paragraph_format.space_after = Pt(4)
        _apply_font(pc.add_run(caption), font_name=font_name, size=9, bold=False)
    return p


def audit_docx_plainness(docx_path):
    """检测 .docx 是否存在“AI 过度排版”或典型 AI 腔套话。"""
    issues = []
    with zipfile.ZipFile(docx_path) as z:
        xml_bytes = z.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    w_ns = f"{{{ns['w']}}}"

    # 1. Non-black text colors
    colors = set()
    for c in root.findall(".//w:color", ns):
        val = c.attrib.get(f"{w_ns}val", "")
        if val and val.upper() not in ("000000", "AUTO"):
            colors.add(val.upper())
    if colors:
        issues.append(f"[颜色] 存在非黑色文字: {sorted(colors)}")

    # 2. Non-white cell/paragraph shading
    shds = set()
    for s in root.findall(".//w:shd", ns):
        fill = s.attrib.get(f"{w_ns}fill", "")
        if fill and fill.upper() not in ("FFFFFF", "AUTO"):
            shds.add(fill.upper())
    if shds:
        issues.append(f"[底纹] 存在非白色单元格或段落填充色: {sorted(shds)}")

    # 3. Colored decorative paragraph borders
    p_borders = set()
    for pb in root.findall(".//w:pBdr/*", ns):
        col = pb.attrib.get(f"{w_ns}color", "")
        if col and col.upper() not in ("000000", "AUTO"):
            p_borders.add(col.upper())
    if p_borders:
        issues.append(f"[装饰线] 存在彩色段落边框/下划线: {sorted(p_borders)}")

    # 4. Mixed fonts
    fonts = set()
    for rf in root.findall(".//w:rFonts", ns):
        for attr in ("eastAsia", "ascii", "hAnsi"):
            f = rf.attrib.get(f"{w_ns}{attr}", "")
            if f:
                fonts.add(f)
    if len(fonts) > 2:
        issues.append(f"[字体] 文档混用了超过 2 种字体: {sorted(fonts)}")

    # 5. AI cliché buzzwords
    full_text = "".join(t.text for t in root.findall(".//w:t", ns) if t.text)
    full_text_lower = full_text.lower()
    hit_zh = [w for w in AI_CLICHES_ZH if w in full_text]
    hit_en = [w for w in AI_CLICHES_EN if w in full_text_lower]
    if hit_zh or hit_en:
        issues.append(f"[文风] 检测到典型 AI 套话: {hit_zh + hit_en}")

    return issues


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python plain_docx_helper.py <file.docx>")
        sys.exit(1)
    target = sys.argv[1]
    found = audit_docx_plainness(target)
    if not found:
        print(f"[PASS] {target} 通过朴素排版与去 AI 味检查！")
        sys.exit(0)
    else:
        print(f"[WARN] {target} 发现 {len(found)} 项疑似 AI 痕迹：")
        for item in found:
            print("  -", item)
        sys.exit(2)
