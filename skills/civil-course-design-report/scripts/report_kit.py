# -*- coding: utf-8 -*-
"""
土木工程课程设计极简黑白 Word (.docx) 报告构建工具库
特性：
- 原生 Word OMML 公式构建器（Cambria Math + 宋体）
- 自动识别中文/英文下标（如 M_中,d、f_y、A_s,min）
- 通用高校封面（自动检测 resources/school_logo.{png,jpg,jpeg}，无校徽时自动生成纯文字封面）
- 可选 Word 自动目录页 + 简洁页眉页脚
- 标准全框黑白表格（跨页重复表头、行不跨页断开、无尾段防空白页）
"""
import os
import re
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import qn, nsdecls

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
BLACK = RGBColor(0, 0, 0)

def find_default_logo():
    res_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'resources'))
    for fname in ('school_logo.png', 'school_logo.jpg', 'school_logo.jpeg'):
        p = os.path.join(res_dir, fname)
        if os.path.exists(p):
            return p
    return None

# ---------------- OMML 原生公式构建器 ----------------
def _esc(s):
    return str(s).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

def mr(text, italic=False):
    sty = '' if italic else '<m:rPr><m:sty m:val="p"/></m:rPr>'
    return (
        f'<m:r>{sty}<w:rPr>'
        f'<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:eastAsia="宋体"/>'
        f'<w:sz w:val="21"/></w:rPr><m:t xml:space="preserve">{_esc(text)}</m:t></m:r>'
    )

def mi(text):
    return mr(text, italic=True)

def msub(base, sub):
    return f'<m:sSub><m:e>{base}</m:e><m:sub>{sub}</m:sub></m:sSub>'

def msup(base, sup):
    return f'<m:sSup><m:e>{base}</m:e><m:sup>{sup}</m:sup></m:sSup>'

def msubsup(base, sub, sup):
    return f'<m:sSubSup><m:e>{base}</m:e><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup></m:sSubSup>'

def mfrac(num, den):
    return f'<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>'

def msqrt(expr):
    return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{expr}</m:e></m:rad>'

def mparen(expr, l='(', r=')'):
    return f'<m:d><m:dPr><m:begChr m:val="{_esc(l)}"/><m:endChr m:val="{_esc(r)}"/></m:dPr><m:e>{expr}</m:e></m:d>'

def add_omml(doc, inner_xml):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(3)
    p._p.append(parse_xml(f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{inner_xml}</m:oMath>'))
    return p

# ---------------- 字体、标题与正文 ----------------
def set_font(run, name='宋体', size=10.5, bold=False):
    run.font.name = name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = BLACK

def add_runs(p, text, name='宋体', size=10.5, bold=False):
    pat = re.compile(r'([A-Za-zα-ωΑ-Ω])_([A-Za-z0-9\u4e00-\u9fff,]+)')
    pos = 0
    for m in pat.finditer(text):
        if m.start() > pos:
            set_font(p.add_run(text[pos:m.start()]), name, size, bold)
        set_font(p.add_run(m.group(1)), name, size, bold)
        rs = p.add_run(m.group(2))
        set_font(rs, name, size, bold)
        rs.font.subscript = True
        pos = m.end()
    if pos < len(text):
        set_font(p.add_run(text[pos:]), name, size, bold)

def create_document():
    doc = docx.Document()
    for nm, sz, sb, sa, ctr in [
        ('Heading 1', 15, 10, 6, True),
        ('Heading 2', 12, 8, 3, False),
        ('Heading 3', 10.5, 5, 2, False),
    ]:
        st = doc.styles[nm]
        st.font.name = '黑体'
        st._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = BLACK
        st.paragraph_format.space_before = Pt(sb)
        st.paragraph_format.space_after = Pt(sa)
        st.paragraph_format.keep_with_next = True
        if ctr:
            st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return doc

def h1(doc, text, pb=False):
    p = doc.add_paragraph(style='Heading 1')
    p.paragraph_format.page_break_before = pb
    add_runs(p, text, '黑体', 15, True)
    return p

def h2(doc, text):
    p = doc.add_paragraph(style='Heading 2')
    add_runs(p, text, '黑体', 12, True)
    return p

def h3(doc, text):
    p = doc.add_paragraph(style='Heading 3')
    add_runs(p, text, '黑体', 10.5, True)
    return p

def body(doc, text, indent=True):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.28
    p.paragraph_format.space_after = Pt(2.5)
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.74)
    add_runs(p, text, '宋体', 10.5)
    return p

# ---------------- 标准全框黑白表与插图 ----------------
def add_grid_table(doc, headers, rows, widths=None, caption=None):
    if caption:
        pt = doc.add_paragraph()
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pt.paragraph_format.space_before = Pt(4)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        add_runs(pt, caption, '宋体', 9.5)
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="6" w:color="000000"/>'
        '<w:left w:val="single" w:sz="6" w:color="000000"/>'
        '<w:right w:val="single" w:sz="6" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:color="000000"/>'
        '</w:tblBorders>'
    ))
    tbl.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    tbl.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        c = tbl.rows[0].cells[j]
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        add_runs(p, h, '宋体', 9.5)
    for i, row in enumerate(rows):
        tbl.rows[i + 1]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for j, v in enumerate(row):
            c = tbl.rows[i + 1].cells[j]
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2.5)
            p.paragraph_format.space_after = Pt(2.5)
            add_runs(p, str(v), '宋体', 9.5)
    if widths:
        for r in tbl.rows:
            for j, w in enumerate(widths):
                r.cells[j].width = Cm(w)
    return tbl

def add_fig(doc, img_path, caption=None, width_cm=13.2):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(2)
    if caption:
        p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(img_path, width=Cm(width_cm))
    if caption:
        pc = doc.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.space_after = Pt(4)
        add_runs(pc, caption, '宋体', 9.5)

# ---------------- 封面、可选目录与正文分节 ----------------
def add_cover_and_body_section(
    doc,
    title_lines=('混凝土结构设计原理', '课程设计'),
    info_rows=None,
    date_text='二〇二六年十二月',
    header_text='课程设计计算书',
    include_toc=False,
    logo_path='AUTO',
):
    sec0 = doc.sections[0]
    sec0.top_margin = sec0.bottom_margin = Cm(2.4)
    sec0.left_margin = sec0.right_margin = Cm(2.5)
    doc.add_paragraph().paragraph_format.space_before = Pt(18)
    for line in title_lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(8)
        set_font(p.add_run(line), '宋体', 26)

    resolved_logo = find_default_logo() if logo_path == 'AUTO' else logo_path
    if resolved_logo and os.path.exists(resolved_logo):
        pl = doc.add_paragraph()
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pl.paragraph_format.space_before = Pt(14)
        pl.paragraph_format.space_after = Pt(26)
        pl.add_run().add_picture(resolved_logo, width=Cm(5.2))
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(52)

    info_rows = info_rows or [
        ('学　　期：', ''),
        ('专　　业：', '土木工程'),
        ('年　　级：', ''),
        ('姓　　名：', ''),
        ('学　　号：', ''),
        ('授课教师：', ''),
        ('成绩评定：', ''),
    ]
    ctbl = doc.add_table(rows=len(info_rows), cols=2)
    ctbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ctbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    ))
    for i, (lbl, val) in enumerate(info_rows):
        c0, c1 = ctbl.rows[i].cells
        c0.width, c1.width = Cm(2.8), Cm(6.8)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p0.paragraph_format.space_before = Pt(6)
        p0.paragraph_format.space_after = Pt(4)
        set_font(p0.add_run(lbl), '宋体', 13)
        c1._tc.get_or_add_tcPr().append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:color="000000"/></w:tcBorders>'
        ))
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_before = Pt(6)
        p1.paragraph_format.space_after = Pt(4)
        set_font(p1.add_run(val), '宋体', 13, bold=bool(val))

    pdt = doc.add_paragraph()
    pdt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pdt.paragraph_format.space_before = Pt(38)
    set_font(pdt.add_run(date_text), '宋体', 13)

    if include_toc:
        doc.add_page_break()
        pt = doc.add_paragraph()
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pt.paragraph_format.space_after = Pt(12)
        set_font(pt.add_run('目  录'), '黑体', 16, True)
        p_toc = doc.add_paragraph()
        r = p_toc.add_run()
        set_font(r, '宋体', 11)
        r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
        r._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText>'))
        r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
        r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

    sec1 = doc.add_section(docx.enum.section.WD_SECTION.NEW_PAGE)
    sec1.top_margin = sec1.bottom_margin = Cm(2.4)
    sec1.left_margin = sec1.right_margin = Cm(2.5)
    sec1.header.is_linked_to_previous = False
    sec1.footer.is_linked_to_previous = False
    sec1._sectPr.append(parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>'))

    hp = sec1.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hp._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="2" w:color="000000"/></w:pBdr>'
    ))
    set_font(hp.add_run(header_text), '宋体', 9.5)

    fp = sec1.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(fp.add_run('第 '), '宋体', 9.5)
    rp = fp.add_run()
    set_font(rp, '宋体', 9.5)
    rp._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
    rp._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>'))
    rp._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
    rp._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))
    set_font(fp.add_run(' 页'), '宋体', 9.5)
    return sec1
