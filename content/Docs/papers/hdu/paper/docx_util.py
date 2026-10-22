# -*- coding: utf-8 -*-
"""杭州电子科技大学本科毕业论文 Word 版式工具。"""

import re

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor, Twips

CITE_RE = re.compile(r"\[(\d+(?:\s*[,，\-–]\s*\d+)*)\]")
HEADER_TEXT = "杭州电子科技大学本科毕业论文"


def clear_paragraph(paragraph):
    element = paragraph._p
    for child in list(element):
        if child.tag != qn("w:pPr"):
            element.remove(child)


def set_run_font(run, cn="宋体", en="Times New Roman", size=12, bold=False, superscript=False):
    run.bold = bold
    run.italic = False
    run.font.size = Pt(size)
    run.font.name = en
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.font.superscript = superscript
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), en)
    rFonts.set(qn("w:hAnsi"), en)
    rFonts.set(qn("w:cs"), en)
    rFonts.set(qn("w:eastAsia"), cn)
    color = rPr.find(qn("w:color"))
    if color is None:
        color = OxmlElement("w:color")
        rPr.append(color)
    color.set(qn("w:val"), "000000")


def _spacing(paragraph, *, before=0, after=0, line=400, rule="exact", before_lines=None, after_lines=None):
    pPr = paragraph._p.get_or_add_pPr()
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:before"), str(before))
    spacing.set(qn("w:after"), str(after))
    spacing.set(qn("w:line"), str(line))
    spacing.set(qn("w:lineRule"), rule)
    if before_lines is None:
        if qn("w:beforeLines") in spacing.attrib:
            del spacing.attrib[qn("w:beforeLines")]
    else:
        spacing.set(qn("w:beforeLines"), str(before_lines))
    if after_lines is None:
        if qn("w:afterLines") in spacing.attrib:
            del spacing.attrib[qn("w:afterLines")]
    else:
        spacing.set(qn("w:afterLines"), str(after_lines))


def _indent(paragraph, first_chars=200, left=0):
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:left"), str(left))
    ind.set(qn("w:firstLineChars"), str(first_chars))
    if first_chars:
        ind.set(qn("w:firstLine"), "480")
    else:
        ind.set(qn("w:firstLine"), "0")


def add_text(paragraph, text, cn="宋体", en="Times New Roman", size=12, bold=False):
    """写入正文，并把 [1] 或 [1,2] 设为上标。"""
    pos = 0
    for match in CITE_RE.finditer(text):
        if match.start() > pos:
            run = paragraph.add_run(text[pos:match.start()])
            set_run_font(run, cn, en, size, bold=bold)
        run = paragraph.add_run("[" + re.sub(r"\s+", "", match.group(1)) + "]")
        set_run_font(run, cn, en, size, bold=bold, superscript=True)
        pos = match.end()
    if pos < len(text):
        run = paragraph.add_run(text[pos:])
        set_run_font(run, cn, en, size, bold=bold)
    return paragraph


def body(doc, text, size=12, indent=True, bold=False, center=False, cn="宋体"):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(20)
    _spacing(p, before=0, after=0, line=400, rule="exact")
    _indent(p, 200 if indent else 0)
    add_text(p, text, cn=cn, size=size, bold=bold)
    return p


def title_line(doc, text, size=16, cn="黑体", center=True, before_lines=200, after_lines=200, bold=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    _spacing(p, before=0, after=0, line=240, rule="auto", before_lines=before_lines, after_lines=after_lines)
    _indent(p, 0)
    run = p.add_run(text)
    set_run_font(run, cn, "Times New Roman", size, bold=bold)
    return p


def heading(doc, text, level):
    p = doc.add_paragraph(style=f"Heading {level}")
    clear_paragraph(p)
    if level == 1:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(p, before=0, after=0, line=240, rule="auto", before_lines=200, after_lines=200)
        size = 16
    elif level == 2:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        _spacing(p, before=120, after=60, line=360, rule="auto")
        size = 14
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        _spacing(p, before=80, after=40, line=360, rule="auto")
        size = 12
    _indent(p, 0)
    run = p.add_run(text)
    set_run_font(run, "黑体", "Times New Roman", size, bold=True)
    pPr = p._p.get_or_add_pPr()
    outline = pPr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        pPr.append(outline)
    outline.set(qn("w:val"), str(level - 1))
    return p


def caption(doc, text, above=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(p, before=60 if above else 40, after=80 if above else 120, line=240, rule="auto")
    _indent(p, 0)
    add_text(p, text, cn="宋体", size=10.5)
    return p


def figure(doc, path, cap, width_cm=14.6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(p, before=120, after=0, line=240, rule="auto")
    _indent(p, 0)
    run = p.add_run()
    run.add_picture(path, width=Cm(width_cm))
    caption(doc, cap, above=False)


def equation(doc, path, number, width_cm=12.2):
    table = doc.add_table(rows=1, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_width(table, 15.0)
    widths = [1.4, 12.2, 1.4]
    row = table.rows[0]
    for i, w in enumerate(widths):
        row.cells[i].width = Cm(w)
        _set_cell_width(row.cells[i], w)
        for para in row.cells[i].paragraphs:
            _spacing(para, before=40, after=40, line=240, rule="auto")
            _indent(para, 0)
    mid = row.cells[1].paragraphs[0]
    mid.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = mid.add_run()
    run.add_picture(path, width=Cm(width_cm))
    right = row.cells[2].paragraphs[0]
    right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = right.add_run(number)
    set_run_font(r, "宋体", "Times New Roman", 10.5)
    _clear_table_borders(table)
    _keep_with_next(table)


def note(doc, text):
    return body(doc, text, size=10.5, indent=False)


def reference(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _spacing(p, before=0, after=0, line=400, rule="exact")
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:left"), "420")
    ind.set(qn("w:hanging"), "420")
    ind.set(qn("w:firstLineChars"), "0")
    add_text(p, text, size=12)
    return p


def _set_table_width(table, width_cm):
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(int(width_cm * 567)))
    tblW.set(qn("w:type"), "dxa")
    jc = tblPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        tblPr.append(jc)
    jc.set(qn("w:val"), "center")


def _set_cell_width(cell, width_cm):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)
    tcW.set(qn("w:w"), str(int(width_cm * 567)))
    tcW.set(qn("w:type"), "dxa")
    vAlign = tcPr.find(qn("w:vAlign"))
    if vAlign is None:
        vAlign = OxmlElement("w:vAlign")
        tcPr.append(vAlign)
    vAlign.set(qn("w:val"), "center")


def _clear_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = borders.find(qn(f"w:{edge}"))
        if el is None:
            el = OxmlElement(f"w:{edge}")
            borders.append(el)
        el.set(qn("w:val"), "nil")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")


def _set_cell_border(cell, edge, val="single", sz="8", color="000000"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    borders = tcPr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcPr.append(borders)
    el = borders.find(qn(f"w:{edge}"))
    if el is None:
        el = OxmlElement(f"w:{edge}")
        borders.append(el)
    el.set(qn("w:val"), val)
    el.set(qn("w:sz"), sz)
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), color)


def _keep_with_next(table):
    for row in table.rows[:-1]:
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)


def three_line_table(doc, headers, rows, col_widths=None, font=9, first_col_left=True):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    width = 15.0
    _set_table_width(table, width)
    if col_widths is None:
        col_widths = [width / len(headers)] * len(headers)
    _clear_table_borders(table)

    def fill(cell, text, bold=False, left=False):
        raw = text
        if raw.startswith("**") and raw.endswith("**") and len(raw) > 4:
            bold = True
            raw = raw[2:-2]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if left else WD_ALIGN_PARAGRAPH.CENTER
        _spacing(p, before=20, after=20, line=240, rule="auto")
        _indent(p, 0)
        add_text(p, raw, size=font, bold=bold)

    for j, head in enumerate(headers):
        cell = table.rows[0].cells[j]
        _set_cell_width(cell, col_widths[j])
        fill(cell, head, bold=True, left=(first_col_left and j == 0))
        _set_cell_border(cell, "top", sz="12")
        _set_cell_border(cell, "bottom", sz="6")
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            cell = table.rows[i + 1].cells[j]
            _set_cell_width(cell, col_widths[j])
            fill(cell, value, left=(first_col_left and j == 0))
            if i == len(rows) - 1:
                _set_cell_border(cell, "bottom", sz="12")
    return table


def info_table(doc, pairs, col1=3.2, col2=11.8, font=12, cn="宋体"):
    table = doc.add_table(rows=len(pairs), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_width(table, col1 + col2)
    for i, (k, v) in enumerate(pairs):
        for j, text in enumerate((k, v)):
            cell = table.rows[i].cells[j]
            w = col1 if j == 0 else col2
            _set_cell_width(cell, w)
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if j == 0 else WD_ALIGN_PARAGRAPH.LEFT
            _spacing(p, before=60, after=60, line=360, rule="auto")
            _indent(p, 0)
            run = p.add_run(text)
            set_run_font(run, cn, "Times New Roman", font, bold=(j == 0))
            for edge, sz in (("top", "4"), ("left", "4"), ("bottom", "4"), ("right", "4")):
                _set_cell_border(cell, edge, sz=sz)
    return table


def configure_section(section, header_text, page_numbers=False, start=None, margins="thesis"):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    if margins == "proposal":
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)
        section.gutter = Cm(0)
    else:
        section.top_margin = Cm(3.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.0)
        section.gutter = Cm(1.0)
    section.header_distance = Cm(2.0)
    section.footer_distance = Cm(1.0)
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    hp = section.header.paragraphs[0]
    clear_paragraph(hp)
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(hp, before=0, after=0, line=240, rule="auto")
    _indent(hp, 0)
    if header_text:
        run = hp.add_run(header_text)
        set_run_font(run, "宋体", "Times New Roman", 10.5)
    fp = section.footer.paragraphs[0]
    clear_paragraph(fp)
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(fp, before=0, after=0, line=240, rule="auto")
    _indent(fp, 0)
    if page_numbers:
        _add_page_field(fp)
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if start is not None:
        if pgNumType is None:
            pgNumType = OxmlElement("w:pgNumType")
            sectPr.append(pgNumType)
        pgNumType.set(qn("w:start"), str(start))
    elif pgNumType is not None and qn("w:start") in pgNumType.attrib:
        del pgNumType.attrib[qn("w:start")]


def _add_page_field(paragraph):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(end)
    set_run_font(run, "Times New Roman", "Times New Roman", 10.5)


def add_toc(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _indent(p, 0)
    _spacing(p, before=0, after=0, line=400, rule="exact")

    run = p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run._r.append(fld_begin)

    run2 = p.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    run2._r.append(instr)

    run3 = p.add_run()
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    run3._r.append(separate)

    run4 = p.add_run("打开文档后若目录未显示页码，请在 Word 中右键此处，选择“更新域”，再选择“更新整个目录”。")
    set_run_font(run4, "宋体", "Times New Roman", 12)

    run5 = p.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run5._r.append(fld_end)


def enable_update_fields(doc):
    settings = doc.settings.element
    node = settings.find(qn("w:updateFields"))
    if node is None:
        node = OxmlElement("w:updateFields")
        settings.append(node)
    node.set(qn("w:val"), "true")


def setup_heading_styles(doc):
    specs = {1: 16, 2: 14, 3: 12}
    for level, size in specs.items():
        style = doc.styles[f"Heading {level}"]
        style.font.bold = True
        style.font.italic = False
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.font.size = Pt(size)
        style.font.name = "Times New Roman"
        rPr = style.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn("w:ascii"), "Times New Roman")
        rFonts.set(qn("w:hAnsi"), "Times New Roman")
        rFonts.set(qn("w:eastAsia"), "黑体")
        rFonts.set(qn("w:cs"), "Times New Roman")
        color = rPr.find(qn("w:color"))
        if color is None:
            color = OxmlElement("w:color")
            rPr.append(color)
        color.set(qn("w:val"), "000000")


def new_doc():
    doc = Document()
    setup_heading_styles(doc)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "宋体")
    rFonts.set(qn("w:cs"), "Times New Roman")
    enable_update_fields(doc)
    return doc


def add_section(doc):
    return doc.add_section(WD_SECTION.NEW_PAGE)
