"""由转写内容（content）生成 docx 片段，用于 PDF 来源（PDF 里的文字无法直接复制成带格式的段落）。

content 约定（\\n 分段，每行一段）：
  - 〔点:字〕   着重号（加点字），如 “孰为汝多〔点:知〕乎”
  - 〔线:句子〕 下划线（画线句）
  - 〔波:句子〕 波浪线
  - 〔粗:文字〕 加粗
  - \\t 分隔并排的选项，如 "A. 甲\\tB. 乙\\tC. 丙\\tD. 丁"，按制表位等分对齐
  - {{图1}}、{{图2}} 插入 extract 裁出的第 k 张图；单独成行时图片独占一段
  - 以 | 开头的连续行组成表格：| 篇目 | 难题 |；格子里只写 ^ 表示与上面一格合并，只写 < 表示与左边一格合并
  - 以 >> 开头的行：首行缩进两字（文章正文段落）；居中的标题行以 ^^ 开头
  - 以 ## 开头的行：加粗小标题，与下一段同页（整卷用）
  - 单独一行 [[分页]]：下一段从新页开始（整卷用，如答案另起一页）
"""
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from docxfrag import _PPR_ORDER, _ordered_child, append_body, body_of, make_para

FIG_RE = re.compile(r"\{\{图(\d+)\}\}")
MARK_RE = re.compile(r"〔(点|线|波|粗):([^〕]*)〕")
SIZE = 10.5


def base_document():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.9)
    sec.top_margin, sec.bottom_margin = Cm(1.6), Cm(2.5)
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(SIZE)
    style.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    for el in list(body_of(doc).iterchildren()):
        if el.tag != qn("w:sectPr"):
            body_of(doc).remove(el)
    return doc


def _run(text, mark=None):
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for k, v in (("ascii", "Times New Roman"), ("hAnsi", "Times New Roman"), ("eastAsia", "宋体")):
        fonts.set(qn("w:" + k), v)
    rpr.append(fonts)
    if mark == "粗":
        rpr.append(OxmlElement("w:b"))
    if mark in ("线", "波"):
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single" if mark == "线" else "wave")
        rpr.append(u)
    if mark == "点":
        em = OxmlElement("w:em")
        em.set(qn("w:val"), "dot")
        rpr.append(em)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    return r


def _text_width_twips(doc):
    sec = doc.sections[0]
    return int((sec.page_width - sec.left_margin - sec.right_margin) / 635)


def _picture_run(doc, path, width_pt):
    inline = doc.part.new_pic_inline(path, Pt(width_pt), None)
    r = OxmlElement("w:r")
    drawing = OxmlElement("w:drawing")
    drawing.append(inline)
    r.append(drawing)
    return r


BLANK_RE = re.compile(r"(＿{2,})")


def _plain_runs(p, text):
    """普通文字；连续的＿（答题横线）换成带下划线的不换行空格，整条横线不会被折到两行。"""
    for k, seg in enumerate(BLANK_RE.split(text)):
        if not seg:
            continue
        if k % 2:
            # 前面加零宽空格，允许在横线前换行（否则横线会把前一个字一起带到下一行）；
            # 不换行空格按 Times New Roman 排，宽 1/4 字，4 个约等于一个＿
            zw = _run("​")
            sz = OxmlElement("w:sz")   # WPS 会给零宽空格留出空隙，字号压到 1 磅
            sz.set(qn("w:val"), "2")
            zw.find(qn("w:rPr")).append(sz)
            p.append(zw)
            p.append(_run(" " * (4 * len(seg)), "线"))
        else:
            p.append(_run(seg))


def _tab_run():
    r = OxmlElement("w:r")
    r.append(OxmlElement("w:tab"))
    return r


def _set_tabs(p, positions):
    ppr = p.find(qn("w:pPr"))
    tabs = _ordered_child(ppr, "tabs", _PPR_ORDER)
    for pos in positions:
        t = OxmlElement("w:tab")
        t.set(qn("w:val"), "left")
        t.set(qn("w:pos"), str(pos))
        tabs.append(t)


def _fill(doc, p, text, figures):
    segs = text.split("\t")
    for i, seg in enumerate(segs):
        for j, piece in enumerate(FIG_RE.split(seg)):
            if j % 2 == 1:
                k = int(piece) - 1
                if not 0 <= k < len(figures):
                    raise ValueError(f"引用了不存在的图{piece}")
                p.append(_picture_run(doc, figures[k]["path"], min(figures[k]["w"], 16 * 28.35)))
                continue
            pos = 0
            for m in MARK_RE.finditer(piece):
                if m.start() > pos:
                    _plain_runs(p, piece[pos:m.start()])
                p.append(_run(m.group(2), m.group(1)))
                pos = m.end()
            if pos < len(piece):
                _plain_runs(p, piece[pos:])
        if i < len(segs) - 1:
            p.append(_tab_run())
    n = len(segs) - 1
    if n:
        width = _text_width_twips(doc)
        _set_tabs(p, [width * k // (n + 1) for k in range(1, n + 1)])


def _table(doc, rows, figures):
    cells = [[c.strip() for c in r.strip().strip("|").split("|")] for r in rows]
    cells = [r for r in cells if not all(re.fullmatch(r":?-{2,}:?", c) for c in r)]
    ncol = max(len(r) for r in cells)
    t = doc.add_table(rows=len(cells), cols=ncol)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, r in enumerate(cells):
        t.rows[i]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for j, c in enumerate(r):
            p = t.cell(i, j).paragraphs[0]._p
            if c not in ("^", "<"):
                _fill(doc, p, c, figures)
            if i < len(cells) - 1:   # 表格不跨页：除末行外都与下一段同页
                _ordered_child(p.get_or_add_pPr(), "keepNext", _PPR_ORDER)
    # 合并单元格：格子里只写 ^ 表示并入上面一格，只写 < 表示并入左边一格
    get = lambda i, j: cells[i][j] if j < len(cells[i]) else ""
    for i in range(len(cells)):
        for j in range(ncol):
            if get(i, j) in ("^", "<"):
                continue
            i2 = i
            while i2 + 1 < len(cells) and get(i2 + 1, j) == "^":
                i2 += 1
            j2 = j
            while j2 + 1 < ncol and get(i, j2 + 1) == "<":
                j2 += 1
            if (i2, j2) != (i, j):
                t.cell(i, j).merge(t.cell(i2, j2))


def build_fragment(content, figures, out_path):
    """figures：[{"path": 绝对路径, "w": 宽pt, "h": 高pt}]"""
    doc = base_document()
    lines = content.replace("\r", "").split("\n")
    i, prev, page_break = 0, None, False
    while i < len(lines):
        line = lines[i]
        if not line.strip():
            i += 1
            continue
        if line.strip() == "[[分页]]":
            page_break = True
            i += 1
            continue
        heading = line.startswith("##")
        if heading:
            line = "〔粗:" + line[2:].strip() + "〕"
        if line.lstrip().startswith("|"):
            rows = []
            while i < len(lines) and lines[i].lstrip().startswith("|"):
                rows.append(lines[i])
                i += 1
            if prev is not None:   # 表格和它上面的题干同页
                _ordered_child(prev.find(qn("w:pPr")), "keepNext", _PPR_ORDER)
            _table(doc, rows, figures)
            prev = None
            continue
        indent = line.startswith(">>")
        center = line.startswith("^^")
        if indent or center:
            line = line[2:]
        figure_only = FIG_RE.fullmatch(line.strip()) is not None
        p = make_para([], line=240 if figure_only else 360, align="center" if center or figure_only else None,
                      page_break_before=page_break, keep_next=heading, before=120 if heading else 0)
        page_break = False
        nxt = next((l for l in lines[i + 1:] if l.strip()), "")
        # 篇名和正文、题干和它的小题/选项同页
        if (center and nxt.startswith(">>")) or re.match(r"(（1）|A[．.]|⑴|①)", nxt) or re.search(r"（[\s　]*）$", line):
            _ordered_child(p.find(qn("w:pPr")), "keepNext", _PPR_ORDER)
        if indent:
            ind = _ordered_child(p.find(qn("w:pPr")), "ind", _PPR_ORDER)
            ind.set(qn("w:firstLineChars"), "200")
            ind.set(qn("w:firstLine"), "420")
        _fill(doc, p, line, figures)
        if figure_only and prev is not None:
            _ordered_child(prev.find(qn("w:pPr")), "keepNext", _PPR_ORDER)
        append_body(doc, p)
        prev = p
        i += 1
    doc.save(out_path)


def check_content(content, n_figures):
    problems = []
    used = {int(k) for k in FIG_RE.findall(content)}
    if any(k < 1 or k > n_figures for k in used):
        problems.append(f"引用了不存在的图（只有 {n_figures} 张）")
    if content.count("〔") != content.count("〕"):
        problems.append("〔〕 不成对")
    return problems
