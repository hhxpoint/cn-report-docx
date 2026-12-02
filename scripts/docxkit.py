# -*- coding: utf-8 -*-
"""DOCX 构建工具：封面、标题、正文、三线表、插图、页码。"""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_BREAK


# ---------------------------------------------------------------- 低层工具
def _set_run_font(run, cn="宋体", en="Times New Roman", size=None,
                  bold=None, color=None, italic=None):
    run.font.name = en
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), cn)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = RGBColor(*color)


def _spacing(p, before=0, after=0, line=1.5, rule="multiple"):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if rule == "multiple":
        pf.line_spacing = line
    else:
        pf.line_spacing = Pt(line)


def _para_border_bottom(p, sz=4, color="000000"):
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    pPr.append(pbdr)


def _add_field(paragraph, instr, cn="宋体", size=9):
    run = paragraph.add_run()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), cn)
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    run._r.addnext(fld)


def _cell_borders(cell, **kw):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge, val in kw.items():
        el = OxmlElement("w:%s" % edge)
        if val is None:
            el.set(qn("w:val"), "nil")
        else:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(val[0]))
            el.set(qn("w:color"), val[1])
        borders.append(el)
    tcPr.append(borders)


def _table_borders(table, top=12, bottom=12):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge, sz in (("top", top), ("bottom", bottom), ("left", 0),
                     ("right", 0), ("insideH", 0), ("insideV", 0)):
        el = OxmlElement("w:%s" % edge)
        if sz == 0:
            el.set(qn("w:val"), "nil")
        else:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)


def _cell_margins(table, l=0.10, r=0.10, t=0.04, b=0.04):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for edge, v in (("top", t), ("left", l), ("bottom", b), ("right", r)):
        el = OxmlElement("w:%s" % edge)
        el.set(qn("w:w"), str(int(v * 567)))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def _cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    trPr.append(el)


def _repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    trPr.append(el)


# ---------------------------------------------------------------- 文档初始化
def new_doc(margin=(2.4, 2.5, 2.4, 2.5), body_size=12, line=1.5, indent=True):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(margin[0])
    sec.bottom_margin = Cm(margin[1])
    sec.left_margin = Cm(margin[2])
    sec.right_margin = Cm(margin[3])
    sec.header_distance = Cm(1.4)
    sec.footer_distance = Cm(1.4)

    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(body_size)
    st._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    pf = st.paragraph_format
    pf.line_spacing = line
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if indent:
        pf.first_line_indent = Pt(body_size * 2)

    # 标题样式统一改为黑体、黑色
    for name, size in (("Heading 1", 16), ("Heading 2", 14), ("Heading 3", 12)):
        s = doc.styles[name]
        s.font.name = "Times New Roman"
        s.font.size = Pt(size)
        s.font.bold = True
        s.font.color.rgb = RGBColor(0, 0, 0)
        s._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        s.paragraph_format.first_line_indent = Pt(0)
        s.paragraph_format.space_before = Pt(12)
        s.paragraph_format.space_after = Pt(8)
        s.paragraph_format.line_spacing = 1.5
    return doc


# ---------------------------------------------------------------- 结构元素
def h1(doc, text, align="left", page_break=False, size=16, before=0, after=10,
       numbering=False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
    _spacing(p, before=before, after=after, line=1.4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    _set_run_font(r, cn="黑体", size=size, bold=True, color=(0, 0, 0))
    return p


def h2(doc, text, align="left", size=14, before=10, after=6):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
    _spacing(p, before=before, after=after, line=1.4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    _set_run_font(r, cn="黑体", size=size, bold=True, color=(0, 0, 0))
    return p


def h3(doc, text, align="left", size=12, before=8, after=4):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
    _spacing(p, before=before, after=after, line=1.4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    _set_run_font(r, cn="黑体", size=size, bold=True, color=(0, 0, 0))
    return p


def p_(doc, text, indent=True, align="justify", size=12, line=1.5, before=0, after=0,
       bold=False, cn="宋体", color=None, spacing_rule="multiple"):
    par = doc.add_paragraph()
    par.alignment = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "left": WD_ALIGN_PARAGRAPH.LEFT,
                     "center": WD_ALIGN_PARAGRAPH.CENTER,
                     "right": WD_ALIGN_PARAGRAPH.RIGHT}[align]
    _spacing(par, before=before, after=after, line=line, rule=spacing_rule)
    par.paragraph_format.first_line_indent = Pt(size * 2) if indent else Pt(0)
    _add_rich(par, text, cn=cn, size=size, bold=bold, color=color)
    return par


def _add_rich(par, text, cn="宋体", size=12, bold=False, color=None):
    """支持 **加粗** 与 `等宽` 两种行内标记。"""
    i = 0
    buf = ""
    while i < len(text):
        if text.startswith("**", i):
            j = text.find("**", i + 2)
            if j > 0:
                if buf:
                    _set_run_font(par.add_run(buf), cn=cn, size=size, bold=bold, color=color)
                    buf = ""
                _set_run_font(par.add_run(text[i + 2:j]), cn=cn, size=size, bold=True, color=color)
                i = j + 2
                continue
        if text[i] == "`":
            j = text.find("`", i + 1)
            if j > 0:
                if buf:
                    _set_run_font(par.add_run(buf), cn=cn, size=size, bold=bold, color=color)
                    buf = ""
                _set_run_font(par.add_run(text[i + 1:j]), cn="宋体", en="Consolas",
                              size=size - 0.5, bold=bold, color=color)
                i = j + 1
                continue
        buf += text[i]
        i += 1
    if buf:
        _set_run_font(par.add_run(buf), cn=cn, size=size, bold=bold, color=color)


def bullets(doc, items, size=12, marker="（%d）", line=1.5, hang=1.55, out=0.72):
    for k, it in enumerate(items, 1):
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _spacing(par, line=line)
        par.paragraph_format.left_indent = Cm(hang)
        par.paragraph_format.first_line_indent = Cm(-hang + (hang - out))
        _add_rich(par, marker % k + it, size=size)


def numlist(doc, items, size=12, line=1.5, cn="宋体"):
    for k, it in enumerate(items, 1):
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _spacing(par, line=line)
        par.paragraph_format.left_indent = Cm(0.9)
        par.paragraph_format.first_line_indent = Cm(-0.9)
        _set_run_font(par.add_run("%d） " % k), cn=cn, size=size)
        _add_rich(par, it, size=size, cn=cn)


def fig(doc, path, caption, width_cm=14.6, space_before=4, space_after=6, note=None,
        max_h=11.2):
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(par, before=space_before, after=2, line=1.0, rule="exact")
    par.paragraph_format.keep_with_next = True
    par.paragraph_format.first_line_indent = Pt(0)
    par.paragraph_format.line_spacing = 1.0
    try:
        from PIL import Image
        with Image.open(path) as im:
            wpx, hpx = im.size
        if width_cm * hpx / wpx > max_h:
            width_cm = max_h * wpx / hpx
    except Exception:
        pass
    par.add_run().add_picture(path, width=Cm(width_cm))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(cap, before=0, after=space_after, line=1.2)
    cap.paragraph_format.first_line_indent = Pt(0)
    _set_run_font(cap.add_run(caption), cn="宋体", size=10.5, bold=False, color=(0x22, 0x22, 0x22))
    if note:
        _set_run_font(cap.add_run("\n" + note), cn="宋体", size=9, color=(0x55, 0x55, 0x55))
    return par


def table(doc, headers, rows, caption=None, widths=None, size=10.5,
          align="center", header_bold=True, first_col_align="center",
          space_after=10, note=None, row_height=None):
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(cp, before=8, after=3, line=1.2)
        cp.paragraph_format.first_line_indent = Pt(0)
        cp.paragraph_format.keep_with_next = True
        _set_run_font(cp.add_run(caption), cn="宋体", size=10.5, bold=True)

    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    _table_borders(t, top=12, bottom=12)
    _cell_margins(t, l=0.10, r=0.10, t=0.05, b=0.05)

    hdr = t.rows[0]
    _cant_split(hdr)
    _repeat_header(hdr)
    for i, htxt in enumerate(headers):
        cell = hdr.cells[i]
        cell.text = ""
        par = cell.paragraphs[0]
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(par, before=1.4, after=1.4, line=1.05)
        par.paragraph_format.first_line_indent = Pt(0)
        r = par.add_run(htxt)
        _set_run_font(r, cn="宋体", size=size, bold=header_bold)
        _cell_borders(cell, top=None, bottom=(6, "000000"), left=None, right=None)

    for row in rows:
        tr = t.add_row()
        _cant_split(tr)
        for i, val in enumerate(row):
            cell = tr.cells[i]
            cell.text = ""
            par = cell.paragraphs[0]
            par.alignment = (WD_ALIGN_PARAGRAPH.LEFT if i and align == "left"
                             else WD_ALIGN_PARAGRAPH.CENTER)
            _spacing(par, before=0.6, after=0.6, line=1.05)
            par.paragraph_format.first_line_indent = Pt(0)
            _add_rich(par, str(val), size=size)

    # 整表不跨页：除末行外，所有单元格段落设置“与下段同页”
    for row in t.rows[:-1]:
        for cell in row.cells:
            for par in cell.paragraphs:
                par.paragraph_format.keep_with_next = True

    if widths:
        for i, w in enumerate(widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)
    if note:
        np_ = doc.add_paragraph()
        np_.alignment = WD_ALIGN_PARAGRAPH.LEFT
        _spacing(np_, before=2, after=space_after, line=1.1)
        np_.paragraph_format.first_line_indent = Pt(0)
        _set_run_font(np_.add_run(note), cn="宋体", size=9, color=(0x55, 0x55, 0x55))
    else:
        sp = doc.add_paragraph()
        _spacing(sp, before=0, after=space_after, line=1.0, rule="exact")
        sp.paragraph_format.first_line_indent = Pt(0)
        _set_run_font(sp.add_run(""), size=1)
    return t


def formula_line(doc, text, size=12, before=4, after=4):
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(par, before=before, after=after, line=1.4)
    par.paragraph_format.first_line_indent = Pt(0)
    _set_run_font(par.add_run(text), cn="宋体", en="Cambria Math", size=size)
    return par


def quote_block(doc, text, size=11, cn="宋体"):
    """左侧竖线的强调块。"""
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _spacing(par, before=6, after=6, line=1.4)
    par.paragraph_format.left_indent = Cm(0.7)
    par.paragraph_format.right_indent = Cm(0.4)
    par.paragraph_format.first_line_indent = Pt(0)
    pPr = par._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "8")
    left.set(qn("w:color"), "808080")
    pbdr.append(left)
    pPr.append(pbdr)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), "F5F5F5")
    pPr.append(shd)
    _add_rich(par, text, size=size, cn=cn)
    return par


def page_number_footer(sec, size=9, prefix="- ", suffix=" -"):
    footer = sec.footer
    par = footer.paragraphs[0]
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.paragraph_format.first_line_indent = Pt(0)
    r = par.add_run(prefix)
    _set_run_font(r, size=size)
    _add_field(par, " PAGE ", size=size)
    r2 = par.add_run(suffix)
    _set_run_font(r2, size=size)


def header_text(sec, text, size=9, border=False, align="center"):
    hdr = sec.header
    par = hdr.paragraphs[0]
    par.alignment = (WD_ALIGN_PARAGRAPH.CENTER if align == "center"
                     else WD_ALIGN_PARAGRAPH.RIGHT)
    par.paragraph_format.first_line_indent = Pt(0)
    r = par.add_run(text)
    _set_run_font(r, cn="宋体", size=size, color=(0x33, 0x33, 0x33))
    if border:
        _para_border_bottom(par, sz=4)


# ---------------------------------------------------------------- 封面
def _spacer(doc, cm):
    sp = doc.add_paragraph()
    sp.paragraph_format.first_line_indent = Pt(0)
    _spacing(sp, before=0, after=0, line=cm * 28.35, rule="exact")
    _set_run_font(sp.add_run(""), size=1)


def cover(doc, title=("计算机组成原理", "大作业"), info=None,
          college="计算机科学与技术学院", date="2026 年 12 月",
          title_size=38, top=1.4, style="classic", subtitle=None, rule=False):
    """第 1 节：封面（无页眉页脚）。"""
    info = info or {}
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True

    # 成绩框
    t = doc.add_table(rows=1, cols=2)
    t.autofit = False
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    _cell_margins(t, l=0.15, r=0.15, t=0.05, b=0.05)
    c0, c1 = t.rows[0].cells
    c0.width = Cm(4.4)
    c1.width = Cm(2.4)
    for c in (c0, c1):
        _cell_borders(c, top=(4, "000000"), left=(4, "000000"),
                      bottom=(4, "000000"), right=(4, "000000"))
    par = c0.paragraphs[0]
    par.paragraph_format.first_line_indent = Pt(0)
    _spacing(par, before=4, after=4, line=1.0)
    _set_run_font(par.add_run("成绩："), cn="宋体", size=12)
    par2 = c1.paragraphs[0]
    par2.paragraph_format.first_line_indent = Pt(0)
    _spacing(par2, before=4, after=4, line=1.0)

    _spacer(doc, top + 2.4)
    for i, line in enumerate(title):
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(par, before=4 if i else 0, after=4, line=1.18)
        par.paragraph_format.first_line_indent = Pt(0)
        _set_run_font(par.add_run(line), cn="黑体", size=title_size, bold=True)

    if rule:
        rp = doc.add_paragraph()
        rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(rp, before=14, after=6, line=1.0, rule="exact")
        rp.paragraph_format.first_line_indent = Pt(0)
        rp.paragraph_format.left_indent = Cm(2.6)
        rp.paragraph_format.right_indent = Cm(2.6)
        _para_border_bottom(rp, sz=8, color="000000")

    if subtitle:
        sp = doc.add_paragraph()
        sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(sp, before=6, after=4, line=1.3)
        sp.paragraph_format.first_line_indent = Pt(0)
        _set_run_font(sp.add_run(subtitle), cn="楷体", size=14, color=(0x33, 0x33, 0x33))

    _spacer(doc, 1.4 if subtitle else 2.4)

    fields = [("课程名称：", "计算机组成原理"), ("姓　　名：", info.get("name", "")),
              ("专　　业：", info.get("major", "")), ("班　　级：", info.get("cls", "")),
              ("学　　号：", info.get("sid", ""))]
    t2 = doc.add_table(rows=len(fields), cols=2)
    t2.autofit = False
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    _cell_margins(t2, l=0.05, r=0.05, t=0.10, b=0.10)
    for i, (k, v) in enumerate(fields):
        r0 = t2.rows[i]
        c0, c1 = r0.cells
        c0.width = Cm(3.9)
        c1.width = Cm(7.2)
        par = c0.paragraphs[0]
        par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        par.paragraph_format.first_line_indent = Pt(0)
        _spacing(par, before=5, after=5, line=1.35)
        _set_run_font(par.add_run(k), cn="黑体", size=13.5, bold=True)
        par2 = c1.paragraphs[0]
        par2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par2.paragraph_format.first_line_indent = Pt(0)
        _spacing(par2, before=5, after=5, line=1.35)
        _set_run_font(par2.add_run(v), cn="宋体", size=13)
        _cell_borders(c1, bottom=(6, "000000"), top=None, left=None, right=None)

    _spacer(doc, 2.4 if (subtitle or rule) else 3.2)
    for txt, sz, cnn in ((college, 15, "黑体"), (date, 13, "宋体")):
        par = doc.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(par, before=4, after=4, line=1.2)
        par.paragraph_format.first_line_indent = Pt(0)
        _set_run_font(par.add_run(txt), cn=cnn, size=sz, bold=(sz > 13))


def start_body(doc, header="计算机组成原理大作业", page_from=1, header_border=True):
    """新建一节作为正文，带页眉页脚，页码从 page_from 起。"""
    from docx.enum.section import WD_SECTION
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    sec.top_margin = Cm(2.4)
    sec.bottom_margin = Cm(2.4)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.5)
    sec.header.is_linked_to_previous = False
    sec.footer.is_linked_to_previous = False
    if header:
        header_text(sec, header, border=header_border)
    page_number_footer(sec)
    if page_from != 1:
        sectPr = sec._sectPr
        el = OxmlElement("w:pgNumType")
        el.set(qn("w:start"), str(page_from))
        sectPr.append(el)
    return sec
