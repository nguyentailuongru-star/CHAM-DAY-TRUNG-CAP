# -*- coding: utf-8 -*-
"""Thư viện sinh tệp Word (.docx) dùng chung cho dự án Tin học trung cấp 57 giờ.
Mở được trên Word 2013: chỉ dùng style có sẵn, bảng thường, không dùng tính năng mới."""
import re
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT = "Times New Roman"


def _set_font(style, size, bold=None, color=None):
    style.font.name = FONT
    style.font.size = Pt(size)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(a), FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rfonts.get(qn(a)) is not None:
            del rfonts.attrib[qn(a)]
    if bold is not None:
        style.font.bold = bold
    if color is not None:
        style.font.color.rgb = RGBColor.from_string(color)


def new_doc(landscape=False, header_text="HỌC VIỆN PCCC VÀ CNCH – KHOA 2 · MÔN TIN HỌC (TRÌNH ĐỘ TRUNG CẤP)"):
    d = Document()
    s = d.sections[0]
    s.page_height, s.page_width = Cm(29.7), Cm(21.0)
    if landscape:
        s.orientation = WD_ORIENT.LANDSCAPE
        s.page_width, s.page_height = Cm(29.7), Cm(21.0)
    s.top_margin = s.bottom_margin = Cm(2)
    s.left_margin, s.right_margin = Cm(2.5), Cm(1.5)
    st = d.styles
    _set_font(st["Normal"], 13)
    st["Normal"].paragraph_format.space_after = Pt(4)
    st["Normal"].paragraph_format.line_spacing = 1.15
    for name, size in (("Title", 16), ("Heading 1", 14), ("Heading 2", 13), ("Heading 3", 13)):
        _set_font(st[name], size, bold=True, color="000000")
        st[name].paragraph_format.space_before = Pt(8)
        st[name].paragraph_format.space_after = Pt(4)
    st["Title"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    st["Heading 3"].font.italic = True
    for name in ("List Bullet", "List Number", "Table Grid"):
        _set_font(st[name], 13 if name != "Table Grid" else 12)
    if header_text:
        hp = s.header.paragraphs[0]
        hp.text = header_text
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for r in hp.runs:
            r.font.size = Pt(9)
            r.font.italic = True
    # số trang ở chân trang
    fp = s.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _field(fp, "PAGE")
    return d


def _field(paragraph, code):
    r = paragraph.add_run()
    for tag, attr in (("w:fldChar", "begin"), ("w:instrText", None), ("w:fldChar", "separate")):
        el = OxmlElement(tag)
        if attr:
            el.set(qn("w:fldCharType"), attr)
        else:
            el.set(qn("xml:space"), "preserve")
            el.text = code
        r._r.append(el)
    t = OxmlElement("w:t")
    t.text = "1"
    r._r.append(t)
    e = OxmlElement("w:fldChar")
    e.set(qn("w:fldCharType"), "end")
    r._r.append(e)


def add_runs(par, text, size=None):
    """Hỗ trợ **đậm** và _nghiêng_ đơn giản."""
    for part in re.split(r"(\*\*[^*]+\*\*|__[^_]+__|`[^`]+`)", text):
        if not part:
            continue
        if part.startswith("`"):
            r = par.add_run(part[1:-1]); r.font.name = "Consolas"
            r.font.size = Pt((size or 13) - 1.5)
            continue
        if part.startswith("**"):
            r = par.add_run(part[2:-2]); r.bold = True
        elif part.startswith("__"):
            r = par.add_run(part[2:-2]); r.italic = True
        else:
            r = par.add_run(part)
        if size:
            r.font.size = Pt(size)
    return par


def title(d, text, sub=None):
    d.add_paragraph(text, style="Title")
    if sub:
        p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(sub); r.italic = True


def h(d, text, level=1):
    return d.add_heading(text, level=level)


def p(d, text, style=None, align=None, size=None):
    par = d.add_paragraph(style=style)
    add_runs(par, text, size)
    if align == "center":
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "justify":
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return par


def bullets(d, items, numbered=False):
    for it in items:
        p(d, it, style="List Number" if numbered else "List Bullet")


def _shade(cell, hexcolor):
    tcpr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), hexcolor)
    tcpr.append(sh)


def _repeat_header(row):
    trpr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader"); el.set(qn("w:val"), "true")
    trpr.append(el)


def table(d, header, rows, widths=None, size=11, shade="D9E2F3"):
    t = d.add_table(rows=1, cols=len(header))
    t.style = d.styles["Table Grid"]
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0]
    _repeat_header(hdr)
    for i, txt in enumerate(header):
        c = hdr.cells[i]; c.text = ""
        add_runs(c.paragraphs[0], f"**{txt}**", size)
        _shade(c, shade)
    for row in rows:
        cells = t.add_row().cells
        for i, txt in enumerate(row):
            cells[i].text = ""
            lines = str(txt).split("\n")
            add_runs(cells[i].paragraphs[0], lines[0], size)
            for ln in lines[1:]:
                add_runs(cells[i].add_paragraph(), ln, size)
    if widths:
        t.autofit = False
        for i, w in enumerate(widths):
            t.columns[i].width = Cm(w)
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    d.add_paragraph()
    return t


def save(d, path, author="Khoa 2 - Học viện PCCC và CNCH", subject="Môn học Tin học - trung cấp"):
    cp = d.core_properties
    cp.author = author; cp.last_modified_by = author; cp.subject = subject
    cp.title = cp.title or ""
    d.save(str(path))
