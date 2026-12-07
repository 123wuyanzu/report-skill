# -*- coding: utf-8 -*-
"""报告排版工具箱：样式驱动的 Word 生成

解决四个老问题：
  1. 标题层级分不开      → heading() 统一走 Word 内置样式，目录能自动抓取
  2. 图表没有编号/引用    → figure() 用 SEQ 域编号，ref() 生成 REF 交叉引用
  3. 表格土                → triple_table() 三线表，表题在上、表体居中
  4. 代码与正文割裂        → code_block() 带底纹与边框，配合正文"讲—引—贴"三段式
"""
import os
import subprocess

from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

EAST = '宋体'
HEI = '黑体'
WEST = 'Times New Roman'
MONO = 'Consolas'
BODY_PT = 12
LINE_PT = 22

P_ORDER = [
    'w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr',
    'w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd',
    'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct',
    'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd',
    'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing', 'w:mirrorIndents',
    'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment',
    'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr',
    'w:sectPr', 'w:pPrChange',
]

_bm_id = [100]


def _insert_ordered(pPr, el):
    key = 'w:' + el.tag.split('}')[1]
    idx = P_ORDER.index(key)
    for child in list(pPr):
        ckey = 'w:' + child.tag.split('}')[1]
        if ckey in P_ORDER and P_ORDER.index(ckey) > idx:
            child.addprevious(el)
            return
    pPr.append(el)


def style_run(run, size=BODY_PT, bold=False, east=EAST, west=WEST, color=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = west
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.insert(0, rfonts)
    rfonts.set(qn('w:eastAsia'), east)
    rfonts.set(qn('w:ascii'), west)
    rfonts.set(qn('w:hAnsi'), west)
    if color is not None:
        run.font.color.rgb = color


# ---------------- 文本 ----------------
def heading(doc, text, level=1):
    """用 Word 内置 Heading 样式，目录与导航窗格都能识别"""
    p = doc.add_paragraph(style='Heading %d' % level)
    r = p.add_run(text)
    size = {1: 16, 2: 14, 3: 12}.get(level, 12)
    east = HEI if level <= 2 else EAST
    style_run(r, size=size, bold=True, east=east, color=RGBColor(0, 0, 0))
    pf = p.paragraph_format
    pf.space_before = Pt({1: 14, 2: 10, 3: 8}.get(level, 8))
    pf.space_after = Pt({1: 6, 2: 4, 3: 3}.get(level, 3))
    pf.line_spacing = Pt(24 if level == 1 else 20)
    pf.keep_with_next = True
    return p


def body(doc, text, indent=2.0, bold=False, align='justify', size=BODY_PT):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = {'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
                    'center': WD_ALIGN_PARAGRAPH.CENTER,
                    'left': WD_ALIGN_PARAGRAPH.LEFT}[align]
    pf.line_spacing = Pt(LINE_PT)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(size * indent) if indent else Pt(0)
    style_run(p.add_run(text), size=size, bold=bold)
    return p


def rich(doc, parts, indent=2.0, size=BODY_PT, align='justify'):
    """一段话里穿插交叉引用。parts 元素为 str 或 ('ref', 'fig'/'tab', 书签名)

    例：rich(doc, ['如图', ('ref', 'fig', 'fig_time'), '所示，1024 位时耗时降为 1/2.81。'])
    """
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = {'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
                    'center': WD_ALIGN_PARAGRAPH.CENTER,
                    'left': WD_ALIGN_PARAGRAPH.LEFT}[align]
    pf.line_spacing = Pt(LINE_PT)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(size * indent) if indent else Pt(0)
    for seg in parts:
        if isinstance(seg, str):
            style_run(p.add_run(seg), size=size)
        else:
            _, kind, bm = seg
            ref(p, kind, bm, size=size)
    return p


def bullets(doc, items, size=BODY_PT):
    """无序列表用 Word 的 List Bullet 样式，别手打符号"""
    out = []
    for it in items:
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.line_spacing = Pt(LINE_PT)
        p.paragraph_format.space_after = Pt(2)
        style_run(p.add_run(it), size=size)
        out.append(p)
    return out


# ---------------- 域与书签 ----------------
def add_field(paragraph, instr, placeholder='1', size=10.5, color=None):
    r = paragraph.add_run()
    fc = OxmlElement('w:fldChar')
    fc.set(qn('w:fldCharType'), 'begin')
    r._r.append(fc)

    r = paragraph.add_run()
    it = OxmlElement('w:instrText')
    it.set(qn('xml:space'), 'preserve')
    it.text = instr
    r._r.append(it)

    r = paragraph.add_run()
    fc = OxmlElement('w:fldChar')
    fc.set(qn('w:fldCharType'), 'separate')
    r._r.append(fc)

    r = paragraph.add_run(placeholder)
    style_run(r, size=size, color=color)

    r = paragraph.add_run()
    fc = OxmlElement('w:fldChar')
    fc.set(qn('w:fldCharType'), 'end')
    r._r.append(fc)


def _bm_start(paragraph, name):
    _bm_id[0] += 1
    el = OxmlElement('w:bookmarkStart')
    el.set(qn('w:id'), str(_bm_id[0]))
    el.set(qn('w:name'), name)
    paragraph._p.append(el)


def _bm_end(paragraph):
    el = OxmlElement('w:bookmarkEnd')
    el.set(qn('w:id'), str(_bm_id[0]))
    paragraph._p.append(el)


# ---------------- 图 ----------------
def figure(doc, image_path, caption_text, bm, width_cm=13.0):
    """插图 + 图注。图注用 SEQ 域编号，编号处加书签供正文引用"""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.line_spacing = 1.0
    pf.space_before = Pt(8)
    pf.space_after = Pt(2)
    pf.first_line_indent = Pt(0)
    p.add_run().add_picture(image_path, width=Cm(width_cm))

    cap = doc.add_paragraph()
    cf = cap.paragraph_format
    cf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cf.line_spacing = 1.0
    cf.space_before = Pt(0)
    cf.space_after = Pt(8)
    cf.first_line_indent = Pt(0)

    style_run(cap.add_run('图 '), size=10.5)
    _bm_start(cap, bm)
    add_field(cap, ' SEQ 图 \\* ARABIC ', placeholder='1', size=10.5)
    _bm_end(cap)
    style_run(cap.add_run('　' + caption_text), size=10.5)
    return p, cap


def table_caption(doc, caption_text, bm):
    """表题（中文惯例在表上方）"""
    cap = doc.add_paragraph()
    cf = cap.paragraph_format
    cf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cf.line_spacing = 1.0
    cf.space_before = Pt(8)
    cf.space_after = Pt(3)
    cf.first_line_indent = Pt(0)
    cf.keep_with_next = True

    style_run(cap.add_run('表 '), size=10.5)
    _bm_start(cap, bm)
    add_field(cap, ' SEQ 表 \\* ARABIC ', placeholder='1', size=10.5)
    _bm_end(cap)
    style_run(cap.add_run('　' + caption_text), size=10.5)
    return cap


def ref(paragraph, kind, bm, size=BODY_PT):
    """正文交叉引用：kind='fig' 输出「图 N」，'tab' 输出「表 N」"""
    style_run(paragraph.add_run('图 ' if kind == 'fig' else '表 '), size=size)
    add_field(paragraph, ' REF %s \\h ' % bm, placeholder='1', size=size)


# ---------------- 表 ----------------
def triple_table(doc, header, rows, widths=None, font_pt=10.5):
    """三线表：顶线 1.5pt、表头下线 0.75pt、底线 1.5pt，无竖线"""
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(header))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    tblPr = tbl._tbl.tblPr
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tblPr.append(layout)

    borders = OxmlElement('w:tblBorders')
    for edge, sz, color in (('top', 12, '000000'), ('bottom', 12, '000000'),
                            ('insideH', 4, 'BFBFBF')):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:val'), 'single')
        e.set(qn('w:sz'), str(sz))
        e.set(qn('w:space'), '0')
        e.set(qn('w:color'), color)
        borders.append(e)
    for edge in ('left', 'right', 'insideV'):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:val'), 'none')
        borders.append(e)
    tblPr.append(borders)

    data = [header] + [list(r) for r in rows]
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.line_spacing = Pt(15)
            pf.space_before = Pt(2)
            pf.space_after = Pt(2)
            pf.first_line_indent = Pt(0)
            style_run(p.add_run(str(val)), size=font_pt, bold=(i == 0))
            if i == 0:
                tcPr = cell._tc.get_or_add_tcPr()
                shd = OxmlElement('w:shd')
                shd.set(qn('w:val'), 'clear')
                shd.set(qn('w:color'), 'auto')
                shd.set(qn('w:fill'), 'EFEFEF')
                tcPr.append(shd)
    if widths:
        for j, w in enumerate(widths):
            for row in tbl.rows:
                row.cells[j].width = Cm(w)
    return tbl


# ---------------- 代码 ----------------
def code_block(doc, lines, size=9, left_cm=0.5):
    """代码块：等宽字体 + 浅灰底 + 左侧竖线，与正文形成视觉分层"""
    for ln in lines:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.line_spacing = Pt(11.5)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.left_indent = Cm(left_cm)
        pf.first_line_indent = Pt(0)

        pPr = p._p.get_or_add_pPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), 'F6F6F6')
        _insert_ordered(pPr, shd)

        pbdr = OxmlElement('w:pBdr')
        left = OxmlElement('w:left')
        left.set(qn('w:val'), 'single')
        left.set(qn('w:sz'), '12')
        left.set(qn('w:space'), '6')
        left.set(qn('w:color'), 'BFBFBF')
        pbdr.append(left)
        _insert_ordered(pPr, pbdr)

        style_run(p.add_run(ln if ln else ' '), size=size, east=EAST, west=MONO)


# ---------------- 域刷新（目录、图表编号） ----------------
_HERE = os.path.dirname(os.path.abspath(__file__))


def update_fields(docx_path):
    """用 Word 把 TOC / SEQ / REF 域算成实际数字，并保存回原文件"""
    ps1 = os.path.join(_HERE, 'update_fields.ps1')
    proc = subprocess.run(
        ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass',
         '-File', ps1, '-Path', os.path.abspath(docx_path)],
        capture_output=True, text=True)
    return proc.returncode == 0, (proc.stdout + proc.stderr).strip()[:400]
