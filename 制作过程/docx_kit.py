# -*- coding: utf-8 -*-
"""Small helper layer for the two designed Word deliverables."""
import re
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.shared import OxmlElement as OE
from docx.enum.text import WD_COLOR_INDEX
from docx.enum.dml import MSO_THEME_COLOR
from docx.opc.constants import RELATIONSHIP_TYPE as RT

# ---------- palette ----------
INK = "1E1915"
MUTED = "756B60"
ORANGE = "F36B2B"
ORANGE_DARK = "C74D15"
ORANGE_SOFT = "FFE0CB"
YELLOW = "F3C548"
YELLOW_SOFT = "FFF2C0"
GREEN = "16765A"
GREEN_SOFT = "E1F2E9"
RED = "C8422F"
RED_SOFT = "FBE4DD"
PAPER = "F7F0E3"
PAPER_DEEP = "EEE3CD"
WHITE = "FFFDF7"
LINE = "D8CCBA"
PALE = "FBFAF6"

EA_HEAD = "微软雅黑"
EA_BODY = "宋体"
ASCII_BODY = "Times New Roman"
ASCII_HEAD = "Arial"
ASCII_MONO = "Consolas"


def _rgb(hex_color):
    return RGBColor.from_string(hex_color.replace("#", "").upper())


def _set_rfonts(run, ea, ascii_name):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), ascii_name)
    rFonts.set(qn("w:hAnsi"), ascii_name)
    rFonts.set(qn("w:eastAsia"), ea)
    rFonts.set(qn("w:cs"), ascii_name)


def fmt_run(run, size=10.5, bold=False, color=INK, ea=EA_BODY, ascii_name=ASCII_BODY,
            italic=False, underline=False, all_caps=False, char_spacing=None):
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.underline = underline
    run.font.color.rgb = _rgb(color)
    _set_rfonts(run, ea, ascii_name)
    if all_caps:
        run.font.all_caps = True
    if char_spacing is not None:
        rPr = run._element.get_or_add_rPr()
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(int(char_spacing * 20)))
        rPr.append(sp)
    return run


_INLINE_RE = re.compile(r"(\*\*.+?\*\*|\[\[\d+(?:[\-–,，、]\d+)*\]\])")


def add_inline(paragraph, text, size=10.5, color=INK, ea=EA_BODY,
               ascii_name=ASCII_BODY, bold=False, italic=False, char_spacing=None,
               sup_color=ORANGE_DARK):
    """Add text supporting **bold** and [[n]] superscript citations."""
    pos = 0
    for m in _INLINE_RE.finditer(text):
        if m.start() > pos:
            fmt_run(paragraph.add_run(text[pos:m.start()]), size, bold, color, ea,
                    ascii_name, italic, char_spacing=char_spacing)
        tok = m.group(0)
        if tok.startswith("**"):
            fmt_run(paragraph.add_run(tok[2:-2]), size, True, color, ea,
                    ascii_name, italic, char_spacing=char_spacing)
        else:
            fmt_run(paragraph.add_run(tok[2:-2].strip()), max(6.5, size - 3), True,
                    sup_color, EA_HEAD, ASCII_HEAD, char_spacing=0).font.superscript = True
        pos = m.end()
    if pos < len(text):
        fmt_run(paragraph.add_run(text[pos:]), size, bold, color, ea, ascii_name,
                italic, char_spacing=char_spacing)


def _get_or_make(parent, tag):
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        parent.append(el)
    return el


def set_cell_bg(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = _get_or_make(tcPr, "w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill.replace("#", "").upper())


def set_cell_margins(cell, top=80, bottom=80, left=100, right=100):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = _get_or_make(tcPr, "w:tcMar")
    for k, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = tcMar.find(qn("w:" + k))
        if el is None:
            el = OxmlElement("w:" + k)
            tcMar.append(el)
        el.set(qn("w:w"), str(v))
        el.set(qn("w:type"), "dxa")


def set_cell_valign(cell, val="center"):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER if val == "center" else WD_ALIGN_VERTICAL.TOP


def set_cell_borders(cell, edges):
    """edges: dict {'left': ('single', 18, ORANGE), ...} or ('nil', ...)\n"""
    tcPr = cell._tc.get_or_add_tcPr()
    tcB = _get_or_make(tcPr, "w:tcBorders")
    for edge, spec in edges.items():
        el = tcB.find(qn("w:" + edge))
        if el is None:
            el = OxmlElement("w:" + edge)
            tcB.append(el)
        if spec is None:
            el.set(qn("w:val"), "nil")
        else:
            val, sz, color = spec
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color.replace("#", "").upper())


def set_table_borders(table, edges):
    tblPr = table._tbl.tblPr
    tblBorders = _get_or_make(tblPr, "w:tblBorders")
    for edge, spec in edges.items():
        el = tblBorders.find(qn("w:" + edge))
        if el is None:
            el = OxmlElement("w:" + edge)
            tblBorders.append(el)
        if spec is None:
            el.set(qn("w:val"), "nil")
        else:
            val, sz, color = spec
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color.replace("#", "").upper())


def set_table_cell_margins(table, top=80, bottom=80, left=110, right=110):
    tblPr = table._tbl.tblPr
    tblMar = _get_or_make(tblPr, "w:tblCellMar")
    for k, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = tblMar.find(qn("w:" + k))
        if el is None:
            el = OxmlElement("w:" + k)
            tblMar.append(el)
        el.set(qn("w:w"), str(v))
        el.set(qn("w:type"), "dxa")


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)


def set_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def set_row_height(row, cm, exact=False):
    trPr = row._tr.get_or_add_trPr()
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(int(Cm(cm).twips)))
    trHeight.set(qn("w:hRule"), "exact" if exact else "atLeast")
    trPr.append(trHeight)


def set_table_width(table, cm):
    tblPr = table._tbl.tblPr
    tblW = _get_or_make(tblPr, "w:tblW")
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(Cm(cm).twips)))


def set_col_width(table, idx, cm):
    table.columns[idx].width = Cm(cm)
    for row in table.rows:
        row.cells[idx].width = Cm(cm)


def set_para_border(paragraph, edge="bottom", sz=8, color=ORANGE, space=4):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = _get_or_make(pPr, "w:pBdr")
    el = pBdr.find(qn("w:" + edge))
    if el is None:
        el = OxmlElement("w:" + edge)
        pBdr.append(el)
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), str(sz))
    el.set(qn("w:space"), str(space))
    el.set(qn("w:color"), color.replace("#", "").upper())


def shade_paragraph(paragraph, fill):
    pPr = paragraph._p.get_or_add_pPr()
    shd = _get_or_make(pPr, "w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill.replace("#", "").upper())


def add_page_field(paragraph, font_color=MUTED, size=8.5):
    run = paragraph.add_run()
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = " PAGE "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:t")
    fldChar3.text = "1"
    fldChar4 = OxmlElement("w:fldChar")
    fldChar4.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)
    run._r.append(fldChar4)
    fmt_run(run, size=size, color=font_color, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    return run


def add_bottom_rule(paragraph, color=INK, sz=4, space=3):
    set_para_border(paragraph, "bottom", sz=sz, color=color, space=space)


def add_hyperlink(paragraph, text, url, color=ORANGE_DARK, underline=True, size=8.6,
                  ea=EA_BODY, ascii_name=ASCII_BODY):
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), ascii_name)
    rFonts.set(qn("w:hAnsi"), ascii_name)
    rFonts.set(qn("w:eastAsia"), ea)
    rFonts.set(qn("w:cs"), ascii_name)
    rPr.append(rFonts)
    color_el = OxmlElement("w:color")
    color_el.set(qn("w:val"), color.replace("#", "").upper())
    rPr.append(color_el)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(size * 2))); rPr.append(sz)
    szcs = OxmlElement("w:szCs"); szcs.set(qn("w:val"), str(int(size * 2))); rPr.append(szcs)
    if underline:
        u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text; new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink


def setup_document(title, subject, author="坏了，AI没绷住",
                   header_left="反讲台 · 标准答案吐槽大会",
                   header_right="AI 教育产品方案  /  坏了，AI没绷住",
                   footer_left="坏了，AI没绷住  ｜  2026.12"):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.05)
    sec.bottom_margin = Cm(1.9)
    sec.left_margin = Cm(2.15)
    sec.right_margin = Cm(2.15)
    sec.header_distance = Cm(0.8)
    sec.footer_distance = Cm(0.8)
    sec.different_first_page_header_footer = True

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = ASCII_BODY
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = _rgb(INK)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts"); rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), ASCII_BODY)
    rFonts.set(qn("w:hAnsi"), ASCII_BODY)
    rFonts.set(qn("w:eastAsia"), EA_BODY)
    normal.paragraph_format.line_spacing = 1.45
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.space_before = Pt(0)

    for name, size, color, ea, asc, before, after in [
        ("Heading 1", 24, INK, EA_HEAD, ASCII_HEAD, 0, 7),
        ("Heading 2", 13.5, INK, EA_HEAD, ASCII_HEAD, 10, 4),
        ("Heading 3", 11.2, INK, EA_HEAD, ASCII_HEAD, 7, 2),
    ]:
        st = styles[name]
        st.font.name = asc
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = _rgb(color)
        rPr = st.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts"); rPr.append(rFonts)
        rFonts.set(qn("w:ascii"), asc); rFonts.set(qn("w:hAnsi"), asc)
        rFonts.set(qn("w:eastAsia"), ea); rFonts.set(qn("w:cs"), asc)
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True
        st.paragraph_format.line_spacing = 1.15

    # custom paragraph styles
    def add_style(name, base="Normal"):
        st = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = styles[base]
        return st

    st = add_style("Kicker")
    st.font.size = Pt(8.5); st.font.bold = True; st.font.color.rgb = _rgb(ORANGE_DARK)
    st.paragraph_format.space_before = Pt(2); st.paragraph_format.space_after = Pt(4)
    st.paragraph_format.line_spacing = 1.0; st.paragraph_format.keep_with_next = True

    st = add_style("Deck")
    st.font.size = Pt(11); st.font.color.rgb = _rgb("51473D")
    st.paragraph_format.line_spacing = 1.58; st.paragraph_format.space_after = Pt(5)

    st = add_style("CaptionCN")
    st.font.name = ASCII_HEAD; st.font.size = Pt(8.2); st.font.color.rgb = _rgb(MUTED)
    st.paragraph_format.line_spacing = 1.3; st.paragraph_format.space_after = Pt(6)
    st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    st.paragraph_format.keep_with_next = False

    st = add_style("SourceCN")
    st.font.name = ASCII_HEAD; st.font.size = Pt(7.5); st.font.color.rgb = _rgb("8D7F6D")
    st.paragraph_format.line_spacing = 1.25; st.paragraph_format.space_after = Pt(4)

    st = add_style("BulletCN")
    st.font.size = Pt(10.5); st.font.color.rgb = _rgb(INK)
    st.paragraph_format.left_indent = Cm(0.58); st.paragraph_format.first_line_indent = Cm(-0.35)
    st.paragraph_format.line_spacing = 1.45; st.paragraph_format.space_after = Pt(2.5)

    st = add_style("TableText")
    st.font.size = Pt(8.8); st.font.color.rgb = _rgb(INK)
    st.paragraph_format.line_spacing = 1.25; st.paragraph_format.space_after = Pt(0)

    st = add_style("TOCItem")
    st.font.name = ASCII_BODY; st.font.size = Pt(10.5); st.font.color.rgb = _rgb(INK)
    st.paragraph_format.line_spacing = 1.28; st.paragraph_format.space_after = Pt(2.5)

    st = add_style("TOCSub")
    st.font.name = ASCII_BODY; st.font.size = Pt(9.2); st.font.color.rgb = _rgb("5C5044")
    st.paragraph_format.left_indent = Cm(0.55); st.paragraph_format.line_spacing = 1.18
    st.paragraph_format.space_after = Pt(0.7)

    cp = doc.core_properties
    cp.title = title
    cp.subject = subject
    cp.author = author
    cp.last_modified_by = author
    cp.keywords = "AI教育产品, 反讲台, 标准答案吐槽大会, 历史材料分析, 批判性思维"
    cp.comments = "课程作品；含可离线交互样例。"

    # header / footer (not on cover)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.paragraph_format.space_after = Pt(0)
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(16.7), WD_TAB_ALIGNMENT.RIGHT)
    fmt_run(hp.add_run(header_left), size=8, bold=True, color=MUTED,
            ea=EA_HEAD, ascii_name=ASCII_HEAD, char_spacing=0.2)
    hp.add_run("\t")
    fmt_run(hp.add_run(header_right), size=7.5, color=MUTED,
            ea=EA_HEAD, ascii_name=ASCII_HEAD)
    add_bottom_rule(hp, color="C6B69F", sz=4, space=3)

    ftr = sec.footer
    fp = ftr.paragraphs[0]
    fp.paragraph_format.space_before = Pt(2)
    fp.paragraph_format.tab_stops.add_tab_stop(Cm(16.7), WD_TAB_ALIGNMENT.RIGHT)
    fmt_run(fp.add_run(footer_left), size=7.5, color=MUTED,
            ea=EA_HEAD, ascii_name=ASCII_HEAD, char_spacing=0.15)
    fp.add_run("\t")
    add_page_field(fp, font_color=MUTED, size=8)
    # first page header/footer explicitly blank
    for part in (sec.first_page_header, sec.first_page_footer):
        part.paragraphs[0].text = ""
    return doc


def p(doc, text="", size=10.5, color=INK, bold=False, align=None, before=0, after=4,
      line=1.45, indent=0, keep=False, style=None, ea=EA_BODY, ascii_name=ASCII_BODY,
      page_break_before=False, italic=False, char_spacing=None):
    par = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    pf = par.paragraph_format
    pf.space_before = Pt(before); pf.space_after = Pt(after)
    pf.line_spacing = line
    if align == "center": par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right": par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "justify": par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif align == "left": par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if indent: pf.left_indent = Cm(indent)
    par.paragraph_format.keep_with_next = keep
    par.paragraph_format.page_break_before = page_break_before
    if text:
        add_inline(par, text, size=size, color=color, bold=bold, ea=ea,
                   ascii_name=ascii_name, italic=italic, char_spacing=char_spacing)
    return par


def bullet(doc, text, color=INK, dot_color=ORANGE, size=10.5, after=2.5):
    par = doc.add_paragraph(style="BulletCN")
    fmt_run(par.add_run("●  "), size=6.0, bold=True, color=dot_color, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    add_inline(par, text, size=size, color=color)
    par.paragraph_format.space_after = Pt(after)
    return par


def h1(doc, number, title, kicker=None, page_break_before=True, deck=None):
    if kicker is not None:
        par = p(doc, kicker, style="Kicker", after=3, page_break_before=page_break_before, keep=True)
    else:
        par = p(doc, "", after=0, page_break_before=page_break_before)
    h = doc.add_paragraph(style="Heading 1")
    h.paragraph_format.space_before = Pt(0)
    h.paragraph_format.space_after = Pt(5)
    if number is not None and str(number) != "":
        numtxt = str(number).zfill(2) if str(number).isdigit() else str(number)
        fmt_run(h.add_run(numtxt), size=14, bold=True, color=ORANGE, ea=EA_HEAD, ascii_name=ASCII_HEAD)
        fmt_run(h.add_run("　" + title), size=23, bold=True, color=INK, ea=EA_HEAD, ascii_name=ASCII_HEAD, char_spacing=0.2)
    else:
        fmt_run(h.add_run(title), size=23, bold=True, color=INK, ea=EA_HEAD, ascii_name=ASCII_HEAD, char_spacing=0.2)
    add_bottom_rule(h, color=INK, sz=10, space=5)
    if deck:
        p(doc, deck, style="Deck", after=8)
    return h


def h2(doc, text, after=4):
    par = doc.add_paragraph(style="Heading 2")
    par.paragraph_format.space_after = Pt(after)
    add_inline(par, text, size=13.2, color=INK, bold=True, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    add_bottom_rule(par, color="D5C8B5", sz=4, space=2)
    return par


def h3(doc, text, after=2):
    par = doc.add_paragraph(style="Heading 3")
    add_inline(par, text, size=11.0, color=INK, bold=True, ea=EA_HEAD, ascii_name=ASCII_HEAD)
    return par


def _cell_par(cell, text, size=8.8, bold=False, color=INK, align=None, line=1.25,
              ea=EA_BODY, ascii_name=ASCII_BODY, after=0, before=0):
    # use first paragraph if empty
    par = cell.paragraphs[0]
    par.paragraph_format.space_after = Pt(after)
    par.paragraph_format.space_before = Pt(before)
    par.paragraph_format.line_spacing = line
    if align == "center": par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right": par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "left": par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_inline(par, text, size=size, color=color, bold=bold, ea=ea, ascii_name=ascii_name)


def data_table(doc, headers, rows, widths, font_size=8.8, header_size=8.8,
               header_fill=INK, header_color=WHITE, zebra=True, align_center=None,
               first_col_bold=True, row_height=None, header_height=None,
               after=4, before=2, cell_margin=70, accent_col=None, no_borders=False):
    ncol = len(headers) if headers else len(rows[0])
    nrow = len(rows) + (1 if headers else 0)
    t = doc.add_table(rows=nrow, cols=ncol)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for i, w in enumerate(widths):
        set_col_width(t, i, w)
    set_table_width(t, sum(widths))
    set_table_cell_margins(t, top=cell_margin, bottom=cell_margin, left=85, right=85)
    if no_borders:
        borders = {e: None for e in ("top", "left", "bottom", "right", "insideH", "insideV")}
    else:
        borders = {
            "top": ("single", 5, INK), "left": ("single", 4, LINE),
            "bottom": ("single", 5, INK), "right": ("single", 4, LINE),
            "insideH": ("single", 4, "C8B9A3"), "insideV": ("single", 4, "C8B9A3"),
        }
    set_table_borders(t, borders)
    r0 = 0
    if headers:
        row = t.rows[0]
        set_repeat_header(row)
        set_cant_split(row)
        r0 = 1
        for j, htxt in enumerate(headers):
            c = row.cells[j]
            set_cell_bg(c, header_fill)
            set_cell_valign(c, "center")
            set_cell_margins(c, top=cell_margin + 10, bottom=cell_margin + 10, left=90, right=90)
            _cell_par(c, htxt, size=header_size, bold=True, color=header_color,
                      align="center" if (align_center is None or align_center[j]) else "left",
                      line=1.2, ea=EA_HEAD, ascii_name=ASCII_HEAD)
        if header_height:
            set_row_height(row, header_height)
    for i, rowdata in enumerate(rows):
        row = t.rows[r0 + i]
        set_cant_split(row)
        if row_height:
            set_row_height(row, row_height)
        for j, val in enumerate(rowdata):
            c = row.cells[j]
            set_cell_valign(c, "center")
            if zebra and i % 2 == 1:
                set_cell_bg(c, "F9F4EA")
            if accent_col is not None and j == accent_col:
                set_cell_bg(c, ORANGE_SOFT)
            align = "center" if (align_center is None or align_center[j]) else "left"
            _cell_par(c, str(val), size=font_size,
                      bold=(first_col_bold and j == 0),
                      color=INK, align=align, line=1.27)
    # spacing after table: add empty small para (python-docx needs separation)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.line_spacing = 1.0
    sp.paragraph_format.space_after = Pt(after)
    for r in sp.runs: r.font.size = Pt(1)
    sp.paragraph_format.line_spacing = Pt(1.5)
    return t


def callout(doc, title, body, fill=YELLOW_SOFT, accent=ORANGE, title_color=INK,
            body_color=INK, title_size=10, body_size=10, width=16.7,
            after=6, icon=None, title_ea=EA_HEAD, body_ea=EA_BODY):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    set_col_width(t, 0, width)
    set_table_width(t, width)
    set_table_cell_margins(t, top=130, bottom=130, left=170, right=160)
    set_table_borders(t, {
        "top": None, "bottom": None, "right": None,
        "left": ("single", 26, accent), "insideH": None, "insideV": None
    })
    c = t.rows[0].cells[0]
    set_cant_split(t.rows[0])
    set_cell_bg(c, fill)
    set_cell_valign(c, "top")
    # add paragraph for title
    first = c.paragraphs[0]
    first.paragraph_format.space_after = Pt(0)
    first.paragraph_format.line_spacing = 1.25
    if title:
        add_inline(first, title, size=title_size, color=title_color, bold=True, ea=title_ea, ascii_name=ASCII_HEAD)
    if body:
        if title:
            par = c.add_paragraph()
            par.paragraph_format.space_before = Pt(2)
        else:
            par = first
        par.paragraph_format.space_after = Pt(0)
        par.paragraph_format.line_spacing = 1.47
        # support simple line breaks via \n
        parts = body.split("\n")
        for k, ptxt in enumerate(parts):
            if k > 0:
                par.add_run().add_break()
            add_inline(par, ptxt, size=body_size, color=body_color, ea=body_ea)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(after)
    sp.paragraph_format.line_spacing = Pt(1.5)
    return t


def picture(doc, path, width_cm, caption=None, source=None, after=5, space_before=4,
            border_color=None):
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.paragraph_format.space_before = Pt(space_before)
    par.paragraph_format.space_after = Pt(2)
    par.paragraph_format.line_spacing = 1.0
    par.paragraph_format.keep_with_next = True
    run = par.add_run()
    run.add_picture(path, width=Cm(width_cm))
    if caption:
        cp = doc.add_paragraph(style="CaptionCN")
        add_inline(cp, caption, size=8.2, color=MUTED, ea=EA_HEAD, ascii_name=ASCII_HEAD)
        cp.paragraph_format.space_after = Pt(2 if not source else 0)
        if source:
            sp = doc.add_paragraph(style="CaptionCN")
            add_inline(sp, source, size=7.2, color="8D7F6D", ea=EA_HEAD, ascii_name=ASCII_HEAD)
            sp.paragraph_format.space_after = Pt(after)
    else:
        par.paragraph_format.space_after = Pt(after)
    return par


def page_break_before_para(par):
    par.paragraph_format.page_break_before = True
    return par


def spacer(doc, pts=4):
    pp = doc.add_paragraph()
    pp.paragraph_format.space_after = Pt(pts)
    pp.paragraph_format.space_before = Pt(0)
    pp.paragraph_format.line_spacing = Pt(1)
    return pp


def thin_rule(doc, color=INK, sz=6, space_before=2, space_after=4):
    par = doc.add_paragraph()
    par.paragraph_format.space_before = Pt(space_before)
    par.paragraph_format.space_after = Pt(space_after)
    set_para_border(par, "bottom", sz=sz, color=color, space=1)
    par.paragraph_format.line_spacing = Pt(1)
    return par


def toc_line(doc, label, page, sub=False, dot=True):
    par = doc.add_paragraph(style="TOCSub" if sub else "TOCItem")
    par.paragraph_format.tab_stops.add_tab_stop(Cm(16.65), WD_TAB_ALIGNMENT.RIGHT,
                                               WD_TAB_LEADER.DOTS if dot else WD_TAB_LEADER.SPACES)
    fmt_run(par.add_run(label), size=9.2 if sub else 10.5, bold=False,
            color="5C5044" if sub else INK, ea=EA_BODY, ascii_name=ASCII_BODY)
    fmt_run(par.add_run("\t" + (str(page).zfill(2) if isinstance(page, int) else str(page))),
            size=8.8 if sub else 9.5, bold=not sub, color=ORANGE_DARK if not sub else MUTED,
            ea=EA_HEAD, ascii_name=ASCII_MONO)
    return par


def add_textbox_line(par, text, **kwargs):
    return add_inline(par, text, **kwargs)


# OOXML requires child elements in schema order. python-docx inserts its own
# elements correctly, but helper functions that create borders / spacing must
# be normalised before saving, otherwise Word or LibreOffice may silently
# ignore some direct formatting (e.g. a table's "no border" instruction).
_ORDER = {
    "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split(),
    "rPr": "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath".split(),
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription".split(),
    "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange".split(),
    "trPr": "cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange".split(),
} 


def _reorder_schema(root):
    for tag, order in _ORDER.items():
        idx = {qn("w:" + x): i for i, x in enumerate(order)}
        for el in root.iter(qn("w:" + tag)):
            kids = list(el)
            kids.sort(key=lambda c: idx.get(c.tag, 999))
            for c in kids:
                el.remove(c)
            for c in kids:
                el.append(c)


def normalize_document(doc):
    roots = [doc.element]
    for sec in doc.sections:
        for part in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            roots.append(part._element)
    for root in roots:
        _reorder_schema(root)
