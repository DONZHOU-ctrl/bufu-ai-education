# -*- coding: utf-8 -*-
"""Build the simplified, plain-spoken reflection for 《不服》.

This replaces the old designed-to-the-eyeballs reflection with a plain
essay: black text on white, one red rule, no cover art, no tables, no callouts.
"""
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.shared import Cm, Pt

from docx_kit import add_page_field, fmt_run, normalize_document, set_para_border

BASE = Path(__file__).resolve().parent
ROOT = BASE.parent
TEXT = BASE / "reflection_text_v4.md"
OUT = ROOT / "交付文件" / "与AI合作完成本作品的反思.docx"

INK = "171614"
RED = "B3261E"
MUTED = "6C665C"
BODY_SIZE = 12.0
BODY_FONT = "宋体"
HEAD_FONT = "黑体"
LATIN_BODY = "Georgia"
LATIN_HEAD = "Arial"


def _rich(paragraph, text, size=BODY_SIZE, color=INK, bold=False,
          ea=BODY_FONT, latin=LATIN_BODY):
    """Add text with **bold** spans."""
    chunks = text.split("**")
    for i, chunk in enumerate(chunks):
        if not chunk:
            continue
        fmt_run(paragraph.add_run(chunk), size=size, bold=(bold or i % 2 == 1),
                color=color, ea=ea, ascii_name=latin)
    return paragraph


def _body(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Pt(BODY_SIZE * 2)
    pf.space_before = Pt(0)
    pf.space_after = Pt(4.5)
    pf.line_spacing = 1.6
    pf.keep_together = True
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _rich(p, text)
    return p


def _heading(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(19)
    pf.space_after = Pt(9)
    pf.line_spacing = 1.12
    pf.keep_with_next = True
    fmt_run(p.add_run(text), size=20, bold=True, color=INK,
            ea=HEAD_FONT, ascii_name=LATIN_HEAD)
    set_para_border(p, "bottom", sz=6, color=RED, space=5)
    return p


def _setup(doc):
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.9)
    sec.right_margin = Cm(2.9)
    sec.header_distance = Cm(0.85)
    sec.footer_distance = Cm(0.8)
    sec.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    normal.font.size = Pt(BODY_SIZE)
    normal.font.name = "Times New Roman"
    normal.paragraph_format.line_spacing = 1.6
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)

    # Running header: only from the first content page onward.
    hp = sec.header.paragraphs[0]
    hp.paragraph_format.space_after = Pt(0)
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(15.2), WD_TAB_ALIGNMENT.RIGHT)
    fmt_run(hp.add_run("不服 / THE OBJECTION"), size=8, bold=True,
            color=INK, ea=HEAD_FONT, ascii_name=LATIN_HEAD, char_spacing=0.3)
    hp.add_run("\t")
    fmt_run(hp.add_run("反思：认个错，再把事做成"), size=8, color=MUTED,
            ea=HEAD_FONT, ascii_name=LATIN_HEAD)
    set_para_border(hp, "bottom", sz=4, color=RED, space=3)

    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt_run(fp.add_run("— "), size=9, color=MUTED, ea=HEAD_FONT,
            ascii_name=LATIN_HEAD)
    add_page_field(fp, font_color=MUTED, size=9)
    fmt_run(fp.add_run(" —"), size=9, color=MUTED, ea=HEAD_FONT,
            ascii_name=LATIN_HEAD)

    # First page (cover): no running header; credits at the foot.
    sec.first_page_header.paragraphs[0].text = ""
    ffp = sec.first_page_footer.paragraphs[0]
    ffp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fmt_run(ffp.add_run("坏了，AI没绷住  /  2026 年 12 月"), size=9.2,
            color=MUTED, ea=HEAD_FONT, ascii_name=LATIN_HEAD)


def _cover(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(0)
    fmt_run(p.add_run("AI 教育课程作品 · 第三案"), size=10.5, bold=True,
            color=RED, ea=HEAD_FONT, ascii_name=LATIN_HEAD, char_spacing=0.4)
    set_para_border(p, "bottom", sz=12, color=RED, space=10)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(135)
    p.paragraph_format.space_after = Pt(30)
    p.paragraph_format.line_spacing = 1.08
    fmt_run(p.add_run("认个错，"), size=50, bold=True, color=INK,
            ea=HEAD_FONT, ascii_name=LATIN_HEAD, char_spacing=-1.0)
    p.add_run().add_break()
    fmt_run(p.add_run("再把事做成"), size=50, bold=True, color=INK,
            ea=HEAD_FONT, ascii_name=LATIN_HEAD, char_spacing=-1.0)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    fmt_run(p.add_run("——《不服》与 AI 合作的反思"), size=18, color=INK,
            ea=HEAD_FONT, ascii_name=LATIN_HEAD)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(115)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.55
    fmt_run(p.add_run("这不是表扬稿。"), size=15, bold=True, color=RED,
            ea=HEAD_FONT, ascii_name=LATIN_HEAD)
    p.add_run().add_break()
    fmt_run(p.add_run("就是把想错的地方，一条一条说清楚。"), size=15,
            color=INK, ea=HEAD_FONT, ascii_name=LATIN_HEAD)

    doc.add_page_break()


def build():
    blocks = [b.strip() for b in TEXT.read_text(encoding="utf-8").split("\n\n") if b.strip()]

    doc = Document()
    _setup(doc)
    cp = doc.core_properties
    cp.title = "认个错，再把事做成：《不服》与 AI 合作的反思"
    cp.subject = "AI 教育课程作品，第三案，高中语文·思辨性写作；协作反思"
    cp.author = "坏了，AI没绷住"
    cp.last_modified_by = "坏了，AI没绷住"
    cp.keywords = "AI 教育产品, 不服, 思辨性写作, 高中语文"
    cp.comments = "AI 教育课程作品，第三案《不服》；协作反思（口语版）。"

    _cover(doc)
    for block in blocks:
        text = "".join(line.strip() for line in block.splitlines())
        if text.startswith("## "):
            _heading(doc, text[3:].strip())
        else:
            _body(doc, text)

    normalize_document(doc)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    print(OUT)
    return OUT


if __name__ == "__main__":
    build()
