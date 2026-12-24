# -*- coding: utf-8 -*-
"""Constructivist Word helpers for 《下一阶》 second proposal."""
import re
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from docx_kit import (
    fmt_run as _fmt_run, add_inline as _old_add_inline,
    set_cell_bg, set_cell_margins, set_cell_valign, set_cell_borders,
    set_table_borders, set_table_cell_margins, set_repeat_header,
    set_cant_split, set_row_height, set_table_width, set_col_width,
    set_para_border, add_page_field, add_bottom_rule, add_hyperlink,
    normalize_document,
)

# palette — more print / less screen than the first proposal
PAPER = "F3EEE3"
CREAM = "FAF5E9"
INK = "121210"
RED = "D63223"
RED_DARK = "A62418"
MUTED = "6E6559"
LINE = "C4B7A1"
PALE = "EDE4D5"
WHITE = "FFFCF5"
GREEN = "1A6B50"
EA_BODY = "微软雅黑"
EA_HEAD = "微软雅黑"
ASCII_BODY = "Arial"
ASCII_HEAD = "Arial"
ASCII_MONO = "Consolas"


def _rgb(h):
    return RGBColor.from_string(h.replace("#", "").upper())


_RICH_RE = re.compile(r"(\*\*.+?\*\*|\^\^.+?\^\^|\[\[\d+(?:[\-–,，、]\d+)*\]\])")


def rich(paragraph, text, size=10.2, color=INK, bold=False, ea=EA_BODY,
         ascii_name=ASCII_BODY, italic=False, char_spacing=None):
    pos = 0
    for m in _RICH_RE.finditer(text):
        if m.start() > pos:
            _fmt_run(paragraph.add_run(text[pos:m.start()]), size, bold, color, ea, ascii_name, italic)
        tok = m.group(0)
        if tok.startswith("**"):
            _fmt_run(paragraph.add_run(tok[2:-2]), size, True, color, ea, ascii_name, italic)
        elif tok.startswith("^^"):
            _fmt_run(paragraph.add_run(tok[2:-2]), size, True, RED, ea, ascii_name, italic)
        else:
            _fmt_run(paragraph.add_run(tok[2:-2].strip()), max(6.5, size - 3), True, RED_DARK,
                     EA_HEAD, ASCII_HEAD).font.superscript = True
        pos = m.end()
    if pos < len(text):
        _fmt_run(paragraph.add_run(text[pos:]), size, bold, color, ea, ascii_name, italic)
    return paragraph


def setup_doc(title, subject, header_right, footer_left="坏了，AI没绷住 ｜ 2026.12", brand="下一阶 / NEXT STEP"):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.95); sec.bottom_margin = Cm(1.8)
    sec.left_margin = Cm(2.05); sec.right_margin = Cm(2.05)
    sec.header_distance = Cm(0.72); sec.footer_distance = Cm(0.7)
    sec.different_first_page_header_footer = True

    # cream paper background (Word honours this in page view / PDF export)
    bg = OxmlElement("w:background")
    bg.set(qn("w:color"), PAPER)
    doc.element.insert(0, bg)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = ASCII_BODY
    normal.font.size = Pt(10.2)
    normal.font.color.rgb = _rgb(INK)
    rPr = normal.element.get_or_add_rPr()
    rF = rPr.find(qn("w:rFonts"))
    if rF is None:
        rF = OxmlElement("w:rFonts"); rPr.append(rF)
    rF.set(qn("w:ascii"), ASCII_BODY); rF.set(qn("w:hAnsi"), ASCII_BODY)
    rF.set(qn("w:eastAsia"), EA_BODY); rF.set(qn("w:cs"), ASCII_BODY)
    normal.paragraph_format.line_spacing = 1.46
    normal.paragraph_format.space_after = Pt(3.5)
    normal.paragraph_format.space_before = Pt(0)

    for name, size, color, before, after in [
        ("Heading 1", 27, INK, 0, 4),
        ("Heading 2", 14.2, INK, 11, 4),
        ("Heading 3", 11.2, INK, 7, 2),
    ]:
        st = styles[name]
        st.font.name = ASCII_HEAD; st.font.size = Pt(size); st.font.bold = True
        st.font.color.rgb = _rgb(color)
        rPr = st.element.get_or_add_rPr()
        rF = rPr.find(qn("w:rFonts"))
        if rF is None:
            rF = OxmlElement("w:rFonts"); rPr.append(rF)
        rF.set(qn("w:ascii"), ASCII_HEAD); rF.set(qn("w:hAnsi"), ASCII_HEAD)
        rF.set(qn("w:eastAsia"), EA_HEAD); rF.set(qn("w:cs"), ASCII_HEAD)
        st.paragraph_format.space_before = Pt(before); st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True
        st.paragraph_format.line_spacing = 1.18

    def add_style(name, base="Normal"):
        s = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH); s.base_style = styles[base]; return s

    st = add_style("Kicker2")
    st.font.size = Pt(8.4); st.font.bold = True; st.font.color.rgb = _rgb(RED_DARK)
    st.paragraph_format.space_before = Pt(1); st.paragraph_format.space_after = Pt(2)
    st.paragraph_format.keep_with_next = True; st.paragraph_format.line_spacing = 1.0

    st = add_style("Deck2")
    st.font.size = Pt(11.1); st.font.color.rgb = _rgb("4E4338")
    st.paragraph_format.line_spacing = 1.56; st.paragraph_format.space_after = Pt(5)

    st = add_style("Caption2")
    st.font.name = ASCII_HEAD; st.font.size = Pt(8.1); st.font.color.rgb = _rgb(MUTED)
    st.paragraph_format.line_spacing = 1.35; st.paragraph_format.space_after = Pt(5)
    st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    st = add_style("Source2")
    st.font.name = ASCII_HEAD; st.font.size = Pt(7.4); st.font.color.rgb = _rgb("837667")
    st.paragraph_format.line_spacing = 1.28; st.paragraph_format.space_after = Pt(4)

    st = add_style("Bullet2")
    st.font.size = Pt(10.2); st.font.color.rgb = _rgb(INK)
    st.paragraph_format.left_indent = Cm(0.58); st.paragraph_format.first_line_indent = Cm(-0.37)
    st.paragraph_format.line_spacing = 1.46; st.paragraph_format.space_after = Pt(2.4)

    st = add_style("TOCMain2")
    st.font.name = ASCII_BODY; st.font.size = Pt(11.0); st.font.bold = True; st.font.color.rgb = _rgb(INK)
    st.paragraph_format.line_spacing = 1.25; st.paragraph_format.space_after = Pt(4.5)

    st = add_style("TOCSub2")
    st.font.name = ASCII_BODY; st.font.size = Pt(9.2); st.font.color.rgb = _rgb("5A4F43")
    st.paragraph_format.left_indent = Cm(0.55); st.paragraph_format.line_spacing = 1.17
    st.paragraph_format.space_after = Pt(1.2)

    cp = doc.core_properties
    cp.title = title; cp.subject = subject; cp.author = "坏了，AI没绷住"
    cp.last_modified_by = "坏了，AI没绷住"
    cp.keywords = "AI教育产品, 不服, 思辨性写作, 高中语文"
    cp.comments = "AI教育课程作品，第三案《不服》；配30秒实机演示。"

    hp = sec.header.paragraphs[0]
    hp.paragraph_format.space_after = Pt(0)
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(16.9), WD_TAB_ALIGNMENT.RIGHT)
    _fmt_run(hp.add_run("■ "), size=7, bold=True, color=RED, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    _fmt_run(hp.add_run(brand), size=8, bold=True, color=INK, ea=EA_HEAD, ascii_name=ASCII_HEAD, char_spacing=.3)
    hp.add_run("\t")
    _fmt_run(hp.add_run(header_right), size=7.3, color=MUTED, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    add_bottom_rule(hp, color=INK, sz=5, space=3)

    fp = sec.footer.paragraphs[0]
    fp.paragraph_format.space_before = Pt(2)
    fp.paragraph_format.tab_stops.add_tab_stop(Cm(16.9), WD_TAB_ALIGNMENT.RIGHT)
    _fmt_run(fp.add_run(footer_left), size=7.2, color=MUTED, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    fp.add_run("\t")
    add_page_field(fp, font_color=RED_DARK, size=8.5)

    for part in (sec.first_page_header, sec.first_page_footer):
        part.paragraphs[0].text = ""
    return doc


def P(doc, text="", size=10.2, color=INK, bold=False, align=None, before=0, after=3.5,
      line=1.46, indent=0, keep=False, style=None, ea=EA_BODY, ascii_name=ASCII_BODY,
      page_break_before=False, italic=False, char_spacing=None):
    par = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    pf = par.paragraph_format
    pf.space_before = Pt(before); pf.space_after = Pt(after); pf.line_spacing = line
    if align == "center": par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right": par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "justify": par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif align == "left": par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if indent: pf.left_indent = Cm(indent)
    pf.keep_with_next = keep
    pf.page_break_before = page_break_before
    if text:
        rich(par, text, size=size, color=color, bold=bold, ea=ea, ascii_name=ascii_name, italic=italic, char_spacing=char_spacing)
    return par


def B(doc, text, size=10.2, color=INK, dot_color=RED, after=2.4):
    par = doc.add_paragraph(style="Bullet2")
    _fmt_run(par.add_run("■  "), size=5.5, bold=True, color=dot_color, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    rich(par, text, size=size, color=color)
    par.paragraph_format.space_after = Pt(after)
    return par


def H1(doc, number, title, kicker=None, deck=None, page_break_before=False):
    if kicker is not None:
        p = P(doc, kicker, style="Kicker2", after=2, page_break_before=page_break_before, keep=True)
    else:
        p = P(doc, "", after=0, page_break_before=page_break_before)
    h = doc.add_paragraph(style="Heading 1")
    h.paragraph_format.space_before = Pt(0); h.paragraph_format.space_after = Pt(4)
    if number is not None and str(number) != "":
        _fmt_run(h.add_run(str(number).zfill(2)), size=33, bold=True, color=RED, ea=EA_HEAD,
                 ascii_name=ASCII_HEAD, char_spacing=-.5)
        _fmt_run(h.add_run("　 "), size=11, color=INK, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    _fmt_run(h.add_run(title), size=28.5, bold=True, color=INK, ea=EA_HEAD, ascii_name=ASCII_HEAD,
             char_spacing=-.6)
    add_bottom_rule(h, color=INK, sz=14, space=5)
    if deck:
        P(doc, deck, style="Deck2", after=5)
    return h


def H2(doc, text, after=3):
    h = doc.add_paragraph(style="Heading 2")
    h.paragraph_format.space_before = Pt(10); h.paragraph_format.space_after = Pt(after)
    _fmt_run(h.add_run("■ "), size=8, bold=True, color=RED, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    rich(h, text, size=14.4, color=INK, bold=True, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    add_bottom_rule(h, color=LINE, sz=4, space=1)
    return h


def H3(doc, text, after=1):
    h = doc.add_paragraph(style="Heading 3")
    _fmt_run(h.add_run(text), size=11.4, bold=True, color=INK, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    return h


def _cell_par(cell, text, size=8.8, bold=False, color=INK, align=None, line=1.28, after=0, ea=EA_BODY, ascii_name=ASCII_BODY):
    par = cell.paragraphs[0]
    par.paragraph_format.space_after = Pt(after); par.paragraph_format.space_before = Pt(0)
    par.paragraph_format.line_spacing = line
    if align == "center": par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right": par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "left": par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    rich(par, text, size=size, color=color, bold=bold, ea=ea, ascii_name=ascii_name)
    return par


def table(doc, headers, rows, widths, fs=8.8, hs=8.6, header_fill=INK, header_color=CREAM,
          zebra=True, align_center=None, first_col_bold=True, after=4, margin=64,
          accent_col=None, no_borders=False, total_width=None):
    ncol = len(headers) if headers else len(rows[0])
    nrow = len(rows) + (1 if headers else 0)
    t = doc.add_table(rows=nrow, cols=ncol)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for i, w in enumerate(widths): set_col_width(t, i, w)
    set_table_width(t, sum(widths))
    set_table_cell_margins(t, top=margin, bottom=margin, left=82, right=82)
    if no_borders:
        b = t._tbl.tblPr.find(qn("w:tblBorders"))
        if b is not None: t._tbl.tblPr.remove(b)
    else:
        set_table_borders(t, {
            "top": ("single", 8, INK), "bottom": ("single", 8, INK),
            "left": None, "right": None,
            "insideH": ("single", 4, "BBAE9A"), "insideV": None,
        })
    r0 = 0
    if headers:
        row = t.rows[0]; set_repeat_header(row); set_cant_split(row); r0 = 1
        for j, htxt in enumerate(headers):
            c = row.cells[j]; set_cell_bg(c, header_fill); set_cell_valign(c, "center")
            set_cell_margins(c, top=margin + 10, bottom=margin + 10, left=88, right=88)
            _cell_par(c, htxt, size=hs, bold=True, color=header_color,
                      align="center" if (align_center is None or align_center[j]) else "left",
                      line=1.18, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    for i, rowdata in enumerate(rows):
        row = t.rows[r0 + i]; set_cant_split(row)
        for j, val in enumerate(rowdata):
            c = row.cells[j]; set_cell_valign(c, "center")
            if accent_col is not None and j == accent_col: set_cell_bg(c, "F4D6CB")
            elif zebra and i % 2 == 1: set_cell_bg(c, "EEE4D4")
            align = "center" if (align_center is None or align_center[j]) else "left"
            _cell_par(c, str(val), size=fs, bold=(first_col_bold and j == 0), color=INK,
                      align=align, line=1.28)
    sp = doc.add_paragraph(); sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(after)
    sp.paragraph_format.line_spacing = Pt(1.5)
    return t


def callout(doc, title, body, fill=INK, accent=RED, title_color=RED, body_color=CREAM,
            title_size=9.8, body_size=9.9, width=16.9, after=4, border=True, title_bold=True):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    set_col_width(t, 0, width); set_table_width(t, width)
    set_table_cell_margins(t, top=115, bottom=115, left=155, right=145)
    # no outer border; left accent bar only
    b = t._tbl.tblPr.find(qn("w:tblBorders"))
    if b is not None: t._tbl.tblPr.remove(b)
    c = t.rows[0].cells[0]; set_cant_split(t.rows[0]); set_cell_bg(c, fill)
    set_cell_valign(c, "center")
    if accent is not None:
        set_cell_borders(c, {"left": ("single", 37, accent), "top": None, "bottom": None, "right": None})
    first = c.paragraphs[0]; first.paragraph_format.space_after = Pt(0); first.paragraph_format.line_spacing = 1.25
    if title:
        rich(first, title, size=title_size, color=title_color, bold=title_bold, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    if body:
        par = c.add_paragraph() if title else first
        par.paragraph_format.space_before = Pt(2 if title else 0); par.paragraph_format.space_after = Pt(0)
        par.paragraph_format.line_spacing = 1.45
        parts = body.split("\n")
        for k, txt in enumerate(parts):
            if k: par.add_run().add_break()
            rich(par, txt, size=body_size, color=body_color)
    sp = doc.add_paragraph(); sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(after)
    sp.paragraph_format.line_spacing = Pt(1.5)
    return t


def picture(doc, path, width_cm, caption=None, source=None, after=4, before=3):
    par = doc.add_paragraph(); par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.paragraph_format.space_before = Pt(before); par.paragraph_format.space_after = Pt(1.5)
    par.paragraph_format.line_spacing = 1.0; par.paragraph_format.keep_with_next = True
    par.add_run().add_picture(path, width=Cm(width_cm))
    if caption:
        cp = doc.add_paragraph(style="Caption2")
        # caption number/mark
        if "　" in caption:
            a, b = caption.split("　", 1)
            _fmt_run(cp.add_run(a + "　"), size=8.1, bold=True, color=RED_DARK, ea=EA_HEAD, ascii_name=ASCII_HEAD)
            rich(cp, b, size=8.1, color=MUTED, ea=EA_HEAD, ascii_name=ASCII_HEAD)
        else:
            rich(cp, caption, size=8.1, color=MUTED, ea=EA_HEAD, ascii_name=ASCII_HEAD)
        cp.paragraph_format.space_after = Pt(1.5 if not source else 0)
        if source:
            sp = doc.add_paragraph(style="Caption2")
            rich(sp, source, size=7.1, color="837667", ea=EA_HEAD, ascii_name=ASCII_HEAD)
            sp.paragraph_format.space_after = Pt(after)
    else:
        par.paragraph_format.space_after = Pt(after)
    return par


def toc_entry(doc, label, page, sub=False):
    par = doc.add_paragraph(style="TOCSub2" if sub else "TOCMain2")
    par.paragraph_format.tab_stops.add_tab_stop(Cm(16.85), WD_TAB_ALIGNMENT.RIGHT,
                                               WD_TAB_LEADER.DOTS)
    # label: chapter numbers red maybe for main
    if not sub and "　" in label:
        a, b = label.split("　", 1)
        _fmt_run(par.add_run(a + "　"), size=12.5, bold=True, color=RED, ea=EA_HEAD, ascii_name=ASCII_HEAD)
        rich(par, b, size=11.0, color=INK, bold=True, ea=EA_BODY, ascii_name=ASCII_BODY)
    else:
        rich(par, label, size=9.2 if sub else 11.0, color="5A4F43" if sub else INK, bold=not sub)
    _fmt_run(par.add_run("\t" + (str(page).zfill(2) if isinstance(page, int) else str(page))),
             size=9.0 if sub else 9.6, bold=False, color=RED_DARK if not sub else MUTED,
             ea=EA_HEAD, ascii_name=ASCII_MONO)
    return par


def spacer(doc, pts=3):
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(pts)
    p.paragraph_format.line_spacing = Pt(1.5); return p


def rule(doc, color=INK, sz=5, before=2, after=4):
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(before); p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = Pt(1); set_para_border(p, "bottom", sz=sz, color=color, space=1); return p
