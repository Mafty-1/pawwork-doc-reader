# -*- coding: utf-8 -*-
"""行进版文档的统一排版：内容只写正文块，样式统一由这里出。"""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

FONT, HEI, KAI = "宋体", "黑体", "楷体"
GREY = RGBColor(0x44, 0x44, 0x44)
DIM = RGBColor(0x6b, 0x6b, 0x6b)


def make_doc(path, title, subtitle, meta, body):
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.5)
    s.top_margin = s.bottom_margin = Cm(2.2)

    nm = doc.styles["Normal"]
    nm.font.name = FONT
    nm.font.size = Pt(10.5)
    nm.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    nm.paragraph_format.line_spacing = 1.4
    nm.paragraph_format.space_after = Pt(5)

    def cn(r, name):
        r.font.name = name
        r._element.rPr.rFonts.set(qn("w:eastAsia"), name)

    # 标题区
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.space_before = Pt(4)
    t.paragraph_format.space_after = Pt(3)
    r = t.add_run(title)
    r.bold = True
    r.font.size = Pt(19)
    cn(r, HEI)

    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.space_after = Pt(2)
    r = t.add_run(subtitle)
    r.font.size = Pt(12.5)
    cn(r, KAI)

    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.space_after = Pt(13)
    r = t.add_run(meta)
    r.font.size = Pt(9)
    r.font.color.rgb = DIM
    cn(r, FONT)

    for kind, *rest in body:
        if kind == "h1":
            num, txt = rest
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.space_before = Pt(15)
            pf.space_after = Pt(7)
            pf.keep_with_next = True
            r = p.add_run((num + "　" if num else "") + txt)
            r.bold = True
            r.font.size = Pt(12.5)
            cn(r, HEI)
            p._p.get_or_add_pPr().append(parse_xml(
                '<w:pBdr %s><w:bottom w:val="single" w:sz="6" w:space="4" w:color="999999"/>'
                '</w:pBdr>' % nsdecls("w")))
        elif kind == "h2":
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.space_before = Pt(9)
            pf.space_after = Pt(3)
            pf.keep_with_next = True
            r = p.add_run(rest[0])
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.color.rgb = GREY
            cn(r, HEI)
        elif kind == "p":
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Cm(0.74)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(rest[0])
            r.font.size = Pt(10.5)
            cn(r, FONT)
        elif kind == "brk":
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.left_indent = Cm(1.0)
            pf.right_indent = Cm(0.6)
            pf.space_before = Pt(6)
            pf.space_after = Pt(7)
            p._p.get_or_add_pPr().append(parse_xml(
                '<w:pBdr %s><w:left w:val="single" w:sz="12" w:space="8" w:color="B0A99A"/>'
                '</w:pBdr>' % nsdecls("w")))
            r = p.add_run("〔断点〕")
            r.bold = True
            r.font.size = Pt(9)
            r.font.color.rgb = DIM
            cn(r, HEI)
            r = p.add_run(rest[0])
            r.font.size = Pt(9.5)
            r.font.color.rgb = GREY
            cn(r, KAI)
        elif kind == "small":
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.left_indent = Cm(0.74)
            pf.space_after = Pt(4)
            r = p.add_run(rest[0])
            r.font.size = Pt(9.5)
            r.font.color.rgb = DIM
            cn(r, KAI)

    doc.save(path)
    return path
