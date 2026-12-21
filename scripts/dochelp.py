# -*- coding: utf-8 -*-
"""Shared docx layout helpers for Chinese thesis / course reports.

Two template families:
- 说明书模板 (font-spec.md): 中文宋体 / 西文 Times New Roman / 标题黑体,
  小四 12pt, 1.5 倍行距, 首行缩进 2 字符, A4 + 3.17/2.54cm margins,
  cover pages + Word TOC field with cached page numbers + section-based
  page numbering (front matter unnumbered, body restarts at 1).
- 课程设计报告模板 (report-spec.md): A4 + 四边 2.5cm, 正文小四宋体单倍行距,
  题目 3号黑体居中, 一/二级标题宋体小四靠左加粗/不加粗, 两级目录
  (一级黑体小四、二级宋体小四、1.5 倍行距), 参考文献标题黑体小四段前 1 行、
  正文五号宋体/TNR 单倍行距. Use new_report_doc / report_title / report_h1 /
  report_h2 / body(line=1.0) / toc(title_font=...) / refs.
"""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FIG_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       'work_tps/extracted/archived/assets')


def set_run_font(run, east='宋体', latin='Times New Roman', size=12,
                 bold=False, color=None):
    run.font.name = latin
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rpr.append(rf)
    rf.set(qn('w:ascii'), latin)
    rf.set(qn('w:hAnsi'), latin)
    rf.set(qn('w:eastAsia'), east)


rfont = set_run_font


def _fmt_para(p, line=1.5, before=0, after=0, first=True):
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if first:
        ppr = p._p.get_or_add_pPr()
        ind = ppr.find(qn('w:ind'))
        if ind is None:
            ind = OxmlElement('w:ind')
            ppr.append(ind)
        ind.set(qn('w:firstLineChars'), '200')
        ind.set(qn('w:firstLine'), '480')


def new_doc(margin_tb=2.54, margin_lr=3.17):
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(margin_lr)
    s.top_margin = s.bottom_margin = Cm(margin_tb)
    return doc


def new_report_doc():
    """课程设计报告：A4，上下左右各 2.5cm 页边距（report-spec.md）。"""
    return new_doc(margin_tb=2.5, margin_lr=2.5)


# ---------------------------------------------------------------- headings

def h1(doc, text, page_break=True):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(14)
    pf.space_after = Pt(8)
    if page_break:
        pf.page_break_before = True
    set_run_font(p.add_run(text), east='黑体', size=15, bold=True)
    return p


def h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.4
    set_run_font(p.add_run(text), east='黑体', size=13, bold=True)
    return p


def h3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.3
    set_run_font(p.add_run(text), east='黑体', size=12, bold=True)
    return p


# ------ 课程设计报告变体（report-spec.md）：3号黑体题目 + 两级宋体标题

def report_title(doc, text):
    """论文题目：3号(16pt)黑体，居中。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(12)
    pf.first_line_indent = Pt(0)
    set_run_font(p.add_run(text), east='黑体', size=16, bold=True)
    return p


def report_h1(doc, text, page_break=False):
    """一级大标题：小四宋体，靠左，加粗（report-spec.md）。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(12)
    pf.space_after = Pt(6)
    pf.first_line_indent = Pt(0)
    if page_break:
        pf.page_break_before = True
    set_run_font(p.add_run(text), east='宋体', size=12, bold=True)
    return p


def report_h2(doc, text):
    """二级大标题：小四宋体，靠左，不加粗（report-spec.md）。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)
    pf.first_line_indent = Pt(0)
    set_run_font(p.add_run(text), east='宋体', size=12, bold=False)
    return p


# -------------------------------------------------------------------- body

def body(doc, text, bold_label=None, size=12, line=1.5, first=True,
         before=0, after=0):
    p = doc.add_paragraph()
    _fmt_para(p, line=line, before=before, after=after, first=first)
    if bold_label:
        set_run_font(p.add_run(bold_label), size=size, bold=True)
    if text:
        set_run_font(p.add_run(text), size=size)
    return p


def _label_para(doc, label, rest, size, cap=True):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.3
    pf.space_before = Pt(3)
    pf.space_after = Pt(3)
    pf.first_line_indent = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run(label), east='黑体', size=size, bold=True)
    set_run_font(p.add_run(rest), size=size, bold=True)
    return p


def caption(doc, text, size=10.5):
    return _label_para(doc, '图', text, size, cap=True)


def tcaption(doc, text, size=10.5):
    return _label_para(doc, '表', text, size, cap=True)


# ------------------------------------------------------------------- table

def table(doc, header, rows, widths_cm=None, font_size=10.5):
    data = [list(header)] + [list(r) for r in rows]
    t = doc.add_table(rows=len(data), cols=len(data[0]))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = 'Table Grid'
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            para = t.cell(i, j).paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.line_spacing = 1.15
            para.paragraph_format.space_before = Pt(1.5)
            para.paragraph_format.space_after = Pt(1.5)
            set_run_font(para.add_run(str(val)), size=font_size, bold=(i == 0))
    if widths_cm:
        for j, w in enumerate(widths_cm):
            for r in t.rows:
                r.cells[j].width = Cm(w)
    return t


# ------------------------------------------------------------------- image

def add_img(doc, filename, width_cm):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    path = os.path.join(FIG_DIR, filename)
    if not os.path.exists(path):
        alt = os.path.join(FIG_DIR, 'assets-island-roam', filename)
        path = alt if os.path.exists(alt) else path
    p.add_run().add_picture(path, width=Cm(width_cm))
    return p


def img(doc, base, filename, w_cm):
    """img(doc, assets_dir, filename, width_cm)"""
    return add_img(doc, os.path.join(base, filename), w_cm)


def img_pair(doc, base, f1, f2, c1, c2, w_cm=5.8):
    """Two images side by side in a borderless 2-col table with sub-captions."""
    t = doc.add_table(rows=1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = t._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement('w:' + edge)
        el.set(qn('w:val'), 'none')
        borders.append(el)
    tblPr.append(borders)
    for idx, (fn, center) in enumerate(((f1, c1), (f2, c2))):
        cell = t.cell(0, idx)
        cell.width = Cm(7.4)
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_before = Pt(2)
        para.paragraph_format.space_after = Pt(1)
        para.add_run().add_picture(os.path.join(base, fn), width=Cm(w_cm))
        sub = cell.add_paragraph()
        sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        sub.paragraph_format.space_before = Pt(0)
        sub.paragraph_format.space_after = Pt(2)
        set_run_font(sub.add_run(center), size=9)
    return t


# -------------------------------------------------------------- math/code

def eq(doc, num, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.2
    pf.space_before = Pt(4)
    pf.space_after = Pt(4)
    pf.first_line_indent = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p.add_run(text), latin='Times New Roman', size=12)
    r = p.add_run('\t(%s)' % num)
    set_run_font(r, latin='Times New Roman', size=12)
    ppr = p._p.get_or_add_pPr()
    tabs = OxmlElement('w:tabs')
    tab = OxmlElement('w:tab')
    tab.set(qn('w:val'), 'right')
    tab.set(qn('w:pos'), '8504')
    tabs.append(tab)
    ppr.append(tabs)
    return p


def code(doc, text, size=8.5):
    """Code block: ONE paragraph, line breaks between lines (same visual layout,
    fewer paragraphs so aspose eval can load full chunks)."""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.05
    pf.space_before = Pt(0)
    pf.space_after = Pt(8)
    pf.first_line_indent = Pt(0)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'F5F5F5')
    p._p.get_or_add_pPr().append(shd)
    lines = text.strip('\n').split('\n')
    for i, ln in enumerate(lines):
        if i:
            p.add_run().add_break()
        set_run_font(p.add_run(ln if ln else ' '), latin='Consolas', size=size)
    return p


# ------------------------------------------------------------- cover pages
# Faithful rebuild of the template .doc covers (logo banner image, tracked
# labels, underlined fill-in slots). Template junk titles replaced by real
# ones; 姓名/学号/成员/指导老师 slots left blank for the user. Each cover
# ends with an explicit page break.

LOGO = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                    '..', 'assets', 'logo.png')   # 放置本校校徽横幅图片

INFO_UNITS = 31          # halfwidth units of the underlined fill-in field


def _cjk_units(s):
    u = 0
    for ch in s:
        u += 1 if ord(ch) < 0x2E80 else 2
    return u


def _blank(doc, size=16, count=1, line=1.0):
    for _ in range(count):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = line
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.first_line_indent = Pt(0)
        set_run_font(p.add_run(' '), size=size)


def _logo(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(6)
    pf.first_line_indent = Pt(0)
    p.add_run().add_picture(LOGO, width=Cm(10.65))


def _cover_title(doc, subtitle):
    for txt in ('　《3D图形程序设计》', '   ' + subtitle):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.line_spacing = 1.2
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.first_line_indent = Pt(0)
        set_run_font(p.add_run(txt), east='宋体', latin='宋体', size=32, bold=True)


def _info_line(doc, label, value):
    """label (5em tracked) + underlined fill-in field with value centered on it.
    Uses ideographic spaces so every renderer draws the underline to the edges."""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Cm(2.53)
    pf.line_spacing = 1.6
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(0)
    set_run_font(p.add_run(label), east='宋体', latin='宋体', size=16)
    vu = _cjk_units(value)
    side = max(2, (INFO_UNITS - vu) // 2)
    right = max(2, INFO_UNITS - vu - side)
    for txt in ('\u00a0' * side, value, '\u00a0' * right):
        r = p.add_run(txt)
        set_run_font(r, east='宋体', latin='宋体', size=16)
        r.font.underline = True


def _cover_date(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing = 1.6
    pf.first_line_indent = Pt(0)
    set_run_font(p.add_run('   ' + text), east='宋体', latin='宋体', size=16)


def cover_jieke(doc, title='Island Roam 高级光照与后处理'):
    """结课作品说明书封面（复刻模板）：校徽+标题+信息栏+日期，单页."""
    _blank(doc, count=3)
    _logo(doc)
    _blank(doc, count=2)
    _cover_title(doc, '结课作品说明书')
    _blank(doc, count=9)
    _info_line(doc, '题　　目：', title)
    _info_line(doc, '专　　业：', '数字媒体技术')
    _info_line(doc, '姓　　名：', '')
    _info_line(doc, '学　　号：', '')
    _blank(doc, count=2)
    _cover_date(doc, '2026 年 12 月')
    doc.add_page_break()


def cover_keshe(doc, title='Island Roam 的交互与游戏逻辑'):
    """课程设计说明书封面（复刻模板）：两页——编号/校徽/标题 + 信息栏/日期."""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Cm(9.63)
    pf.line_spacing = 1.0
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(0)
    set_run_font(p.add_run('编号：'), east='宋体', latin='宋体', size=10.5)
    r = p.add_run('\u00a0' * 15)
    set_run_font(r, east='宋体', latin='宋体', size=10.5)
    r.font.underline = True
    _blank(doc, count=3)
    _logo(doc)
    _blank(doc, count=2)
    _cover_title(doc, '课程设计说明书')
    doc.add_page_break()
    _blank(doc, count=3)
    _info_line(doc, '题　　目：', title)
    _info_line(doc, '专　　业：', '数字媒体技术')
    _info_line(doc, '小组成员：', '')
    _info_line(doc, '指导老师：', '')
    _blank(doc, count=5)
    _cover_date(doc, '2026 年 12 月 6 日')
    doc.add_page_break()


# ------------------------------------------------------------------- TOC
# Word TOC field (TOC \o "1-2" \h \z \u, dirty) with cached result lines;
# page numbers are placeholder '000' runs, replaced by finalize_docx.py.

PAGE_SLOT = '000'


def _raw_run(child):
    r = OxmlElement('w:r')
    r.append(child)
    return r


def toc(doc, entries, title='目    录', title_size=15, title_font='宋体',
        level_fonts=None, line_spacing=1.3):
    """Word TOC field with cached entries (placeholder page numbers '000').

    默认参数 = 原说明书模板（宋体标题/条目 10.5pt，1.3 行距）；
    课程设计报告模板用：title_font='黑体', title_size=16,
    level_fonts={1: ('黑体', 12), 2: ('宋体', 12)}, line_spacing=1.5.
    """
    level_fonts = level_fonts or {}
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(8)
    pf.first_line_indent = Pt(0)
    set_run_font(p.add_run(title), east=title_font, size=title_size, bold=True)

    paras = []
    for lvl, text in entries:
        ep = doc.add_paragraph()
        epf = ep.paragraph_format
        epf.line_spacing = line_spacing
        epf.space_before = Pt(0)
        epf.space_after = Pt(1)
        epf.first_line_indent = Pt(0)
        if lvl == 2:
            epf.left_indent = Cm(0.74)
        epf.tab_stops.add_tab_stop(Cm(15.2), WD_TAB_ALIGNMENT.RIGHT,
                                   WD_TAB_LEADER.DOTS)
        east, sz = level_fonts.get(lvl, ('宋体', 10.5))
        set_run_font(ep.add_run(text), east=east, size=sz)
        set_run_font(ep.add_run('\t'), east=east, size=sz)
        set_run_font(ep.add_run(PAGE_SLOT), east=east, size=sz)
        paras.append(ep)

    # field begin + instr + separate at start of first entry para
    first_p = paras[0]._p
    ppr = first_p.find(qn('w:pPr'))
    idx = 1 if ppr is not None else 0
    begin = OxmlElement('w:fldChar')
    begin.set(qn('w:fldCharType'), 'begin')
    begin.set(qn('w:dirty'), 'true')
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = ' TOC \\o "1-2" \\h \\z \\u '
    sep = OxmlElement('w:fldChar')
    sep.set(qn('w:fldCharType'), 'separate')
    for el in (begin, instr, sep):
        first_p.insert(idx, _raw_run(el))
        idx += 1
    # field end at end of last entry para
    end = OxmlElement('w:fldChar')
    end.set(qn('w:fldCharType'), 'end')
    paras[-1]._p.append(_raw_run(end))
    return paras


# ------------------------------------------------------------- references

def refs(doc, items, heading='参考文献'):
    """参考文献：标题黑体小四加粗（段前空1行/段后0行）+ 正文五号宋体/TNR单倍行距."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(12)        # 1 行（小四 12pt）
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(0)
    ppr = p._p.get_or_add_pPr()
    sp = ppr.find(qn('w:spacing'))
    if sp is not None:
        sp.set(qn('w:beforeLines'), '100')   # 段前空 1 行（Word 原生“行”单位）
        sp.set(qn('w:afterLines'), '0')
    set_run_font(p.add_run(heading), east='黑体', size=12, bold=True)
    out = []
    for item in items:
        ep = doc.add_paragraph()
        ep.alignment = WD_ALIGN_PARAGRAPH.LEFT
        epf = ep.paragraph_format
        epf.line_spacing = 1.0
        epf.space_before = Pt(0)
        epf.space_after = Pt(0)
        epf.first_line_indent = Pt(0)
        set_run_font(ep.add_run(item), east='宋体', latin='Times New Roman',
                     size=10.5)
        out.append(ep)
    return p, out


# ------------------------------------------------- section & page numbering

def start_body_section(doc):
    """Split: section 0 = cover+TOC (no page numbers), section 1 = body,
    page numbers restart at 1 with a centered PAGE footer."""
    from docx.enum.section import WD_SECTION
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    pg = OxmlElement('w:pgNumType')
    pg.set(qn('w:start'), '1')
    sec._sectPr.append(pg)
    sec.footer.is_linked_to_previous = False
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)
    begin = OxmlElement('w:fldChar')
    begin.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = ' PAGE '
    sep = OxmlElement('w:fldChar')
    sep.set(qn('w:fldCharType'), 'separate')
    txt = OxmlElement('w:t')
    txt.text = '1'
    end = OxmlElement('w:fldChar')
    end.set(qn('w:fldCharType'), 'end')
    for el in (begin, instr, sep, txt, end):
        r = fp.add_run()
        r._element.append(el)
        set_run_font(r, size=10.5)
    return sec
