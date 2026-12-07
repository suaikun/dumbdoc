# -*- coding: utf-8 -*-
"""
dumbdoc.py — Plain Word (.docx) generator, AI-slop auditor, and one-click --strip cleaner.

Usage:
    # 1. Audit any .docx for AI over-formatting & cliché residue
    python scripts/dumbdoc.py report.docx

    # 2. One-click strip an existing over-formatted .docx back to plain black-and-white
    python scripts/dumbdoc.py report.docx --strip
    python scripts/dumbdoc.py report.docx --strip -o clean.docx --font "Times New Roman"
"""
import argparse
import os
import re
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
DEFAULT_FONT_ZH = "宋体"
DEFAULT_FONT_EN = "Times New Roman"

AI_CLICHES_ZH = [
    "综上所述", "值得注意的是", "显而易见", "不可否认", "总而言之",
    "深度剖析", "全面覆盖", "全方位", "显著提升", "核心抓手",
    "闭环", "矩阵", "赋能", "痛点", "里程碑", "广阔的优化空间",
]

AI_CLICHES_EN = [
    "delve into", "it is worth noting", "comprehensive overview",
    "testament to", "tapestry", "seamlessly", "pivotal role",
    "in conclusion,", "robust framework", "ever-evolving",
]


def _apply_font(run, font_name=DEFAULT_FONT_ZH, size=10.5, bold=False):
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
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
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
    old = tcPr.find(qn("w:tcMar"))
    if old is not None:
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


# ==================== Generator API ====================

def create_plain_doc(margin_cm=2.0):
    """Create a clean A4 blank Word document."""
    doc = Document()
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(margin_cm)
        section.bottom_margin = Cm(margin_cm)
        section.left_margin = Cm(margin_cm)
        section.right_margin = Cm(margin_cm)
    return doc


def add_title(doc, text, font_name=DEFAULT_FONT_ZH):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(10)
    _apply_font(p.add_run(text), font_name=font_name, size=15, bold=True)
    return p


def add_h1(doc, text, font_name=DEFAULT_FONT_ZH):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    _apply_font(p.add_run(text), font_name=font_name, size=12, bold=True)
    return p


def add_h2(doc, text, font_name=DEFAULT_FONT_ZH):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    _apply_font(p.add_run(text), font_name=font_name, size=10.5, bold=True)
    return p


def add_text(doc, text, space_after=3, font_name=DEFAULT_FONT_ZH, first_line_indent_cm=0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if first_line_indent_cm:
        p.paragraph_format.first_line_indent = Cm(first_line_indent_cm)
    _apply_font(p.add_run(text), font_name=font_name, size=10.5, bold=False)
    return p


def add_code(doc, code_text, font_name=DEFAULT_FONT_ZH):
    """Plain indented code block with no background shading or borders."""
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
    font_name=DEFAULT_FONT_ZH,
    center_first_col=True,
):
    """White-background, thin-black-grid table with bold centered headers only."""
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


def add_figure(doc, image_path, caption=None, width_in=5.2, font_name=DEFAULT_FONT_ZH):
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


# ==================== One-Click --strip Cleaner ====================

def _detect_default_font(doc):
    sample = []
    for p in doc.paragraphs[:30]:
        sample.append(p.text)
    for t in doc.tables[:3]:
        for row in t.rows[:5]:
            for cell in row.cells:
                sample.append(cell.text)
    joined = "".join(sample)
    if re.search(r"[\u4e00-\u9fff]", joined):
        return DEFAULT_FONT_ZH
    return DEFAULT_FONT_EN


def _strip_paragraph(p, font_name):
    pPr = p._p.find(qn("w:pPr"))
    if pPr is not None:
        for tag in ("w:shd", "w:pBdr"):
            el = pPr.find(qn(tag))
            if el is not None:
                pPr.remove(el)
    for r in p.runs:
        r.font.color.rgb = BLACK
        r.font.name = font_name
        rPr = r._element.get_or_add_rPr()
        for tag in ("w:shd", "w:highlight"):
            el = rPr.find(qn(tag))
            if el is not None:
                rPr.remove(el)
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        for attr in ("w:eastAsia", "w:ascii", "w:hAnsi", "w:cs"):
            rFonts.set(qn(attr), font_name)


def strip_docx(input_path, output_path=None, font_name=None):
    """Strip corporate colors, cell fills, decorative borders, and mixed fonts from any .docx."""
    doc = Document(input_path)
    target_font = font_name or _detect_default_font(doc)

    for p in doc.paragraphs:
        _strip_paragraph(p, target_font)

    for tbl in doc.tables:
        _set_plain_borders(tbl)
        tblPr = tbl._tbl.find(qn("w:tblPr"))
        if tblPr is not None:
            shd = tblPr.find(qn("w:shd"))
            if shd is not None:
                tblPr.remove(shd)
        for row in tbl.rows:
            for cell in row.cells:
                tcPr = cell._tc.find(qn("w:tcPr"))
                if tcPr is not None:
                    for tag in ("w:shd", "w:tcBorders"):
                        el = tcPr.find(qn(tag))
                        if el is not None:
                            tcPr.remove(el)
                for p in cell.paragraphs:
                    _strip_paragraph(p, target_font)

    if output_path is None:
        base, ext = os.path.splitext(input_path)
        output_path = f"{base}.dumbdoc{ext}"
    doc.save(output_path)
    return output_path, target_font


# ==================== Plainness & AI-Slop Auditor ====================

def audit_docx(docx_path):
    """Audit a .docx file for AI over-formatting (colors, fills, mixed fonts) and AI clichés."""
    issues = []
    with zipfile.ZipFile(docx_path) as z:
        xml_bytes = z.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    w_ns = f"{{{ns['w']}}}"

    colors = set()
    for c in root.findall(".//w:color", ns):
        val = c.attrib.get(f"{w_ns}val", "")
        if val and val.upper() not in ("000000", "AUTO"):
            colors.add(val.upper())
    if colors:
        issues.append(f"[Color] Non-black text colors found / 存在非黑色文字: {sorted(colors)}")

    shds = set()
    for s in root.findall(".//w:shd", ns):
        fill = s.attrib.get(f"{w_ns}fill", "")
        if fill and fill.upper() not in ("FFFFFF", "AUTO"):
            shds.add(fill.upper())
    if shds:
        issues.append(f"[Shading] Non-white cell or paragraph fills found / 存在非白色底纹: {sorted(shds)}")

    p_borders = set()
    for pb in root.findall(".//w:pBdr/*", ns):
        col = pb.attrib.get(f"{w_ns}color", "")
        if col and col.upper() not in ("000000", "AUTO"):
            p_borders.add(col.upper())
    if p_borders:
        issues.append(f"[Border] Colored decorative paragraph borders found / 存在彩色装饰线: {sorted(p_borders)}")

    fonts = set()
    for rf in root.findall(".//w:rFonts", ns):
        for attr in ("eastAsia", "ascii", "hAnsi"):
            f = rf.attrib.get(f"{w_ns}{attr}", "")
            if f:
                fonts.add(f)
    if len(fonts) > 2:
        issues.append(f"[Fonts] Too many mixed fonts (>2) / 字体混用过多: {sorted(fonts)}")

    full_text = "".join(t.text for t in root.findall(".//w:t", ns) if t.text)
    full_lower = full_text.lower()
    hit_zh = [w for w in AI_CLICHES_ZH if w in full_text]
    hit_en = [w for w in AI_CLICHES_EN if w in full_lower]
    if hit_zh or hit_en:
        issues.append(f"[Prose] AI clichés detected / 检测到 AI 套话: {hit_zh + hit_en}")

    return issues


def main():
    parser = argparse.ArgumentParser(
        description="dumbdoc — Audit or strip AI over-formatting from Word (.docx) files."
    )
    parser.add_argument("docx", help="Path to the .docx file")
    parser.add_argument(
        "--strip",
        action="store_true",
        help="Strip colors, fills, decorative borders, and unify font into a clean copy",
    )
    parser.add_argument("-o", "--output", help="Output path when using --strip")
    parser.add_argument("--font", help="Unified font name for --strip (auto-detects SimSun / Times New Roman)")
    args = parser.parse_args()

    target = args.docx
    if args.strip:
        out_path, used_font = strip_docx(target, args.output, args.font)
        print(f"[STRIP] Cleaned -> {out_path} (unified font: {used_font})")
        target = out_path

    found = audit_docx(target)
    if not found:
        print(f"[PASS] {target} looks plain and human!")
        sys.exit(0)
    else:
        print(f"[WARN] {target} has {len(found)} AI-smell warning(s):")
        for item in found:
            print("  -", item)
        sys.exit(2)


if __name__ == "__main__":
    main()
