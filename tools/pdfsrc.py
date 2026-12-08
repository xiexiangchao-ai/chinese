"""PDF 来源的语文卷：把文字层拼回段落，按与 docx 相同的办法切组、取答案。

学科网的 PDF 卷是精品解析 docx 导出的：题目 PDF 相当于原卷版，答案 PDF 相当于解析版（题目 + 【答案】【解析】），
所以两份都拼成段落（PItem）后交给 segment.segment_items 对齐、切组。
PDF 文字丢失了着重号、下划线、波浪线，也拆散了表格，所以每组只生成“初稿”（draft），
由 Claude 对照裁出的 PNG 核对、补标记，写进 classify.json 的 content，入库时用 textdoc.py 生成 docx 片段。
只支持文字版 PDF；扫描版（没有文字层）会报错。
"""
import os
import re

import pymupdf

from common import CONFIG, bank_rel
from segment import PItem, segment_items

ZOOM = 2.0
MARK_RE = re.compile(r"^\s*(【|[①-⑳]|[（(]\d+[)）]|[A-H]\s*[.．、]|\d{1,2}\s*[.．、]|[一二三四五六七八九十]+\s*[、.．]|"
                     r"[（(][一二三四五六七八九十]+[)）]|第[一二三四五六七八九十]+部分|注释|示例|材料[一二三四五六七八九十]|"
                     r"任务[一二三四五六七八九十])")


def _is_watermark(text):
    return any(re.search(p, text) for p in CONFIG.get("pdf_watermarks", []))


def _big_enough(r):
    return max(r.width, r.height) >= 40 and min(r.width, r.height) >= 12


def _page_marks(page):
    """页面上的下划线（水平直线段）和波浪线（曲线）。"""
    segs, curves = [], []
    for dr in page.get_drawings():
        for it in dr["items"]:
            if it[0] == "l":
                p1, p2 = it[1], it[2]
                if abs(p1.y - p2.y) < 0.8 and abs(p2.x - p1.x) > 3:
                    segs.append((min(p1.x, p2.x), max(p1.x, p2.x), p1.y))
            elif it[0] == "c":
                curves.append(pymupdf.Rect(dr["rect"]))
    return segs, curves


def _marked_text(chars, segs, curves):
    """逐字判断是否画了下划线、波浪线，连续的字合成 〔线:…〕〔波:…〕。"""
    out, cur, buf = "", None, ""
    for ch in chars:
        x0, _, x1, _ = ch["bbox"]
        cx, base = (x0 + x1) / 2, ch["origin"][1]
        c = ch["c"]
        mark = None
        if c.strip() and c != "_":
            if any(r.x0 <= cx <= r.x1 and base - 2 <= r.y0 <= base + 6 for r in curves):
                mark = "波"
            elif any(a <= cx <= b and base - 1 <= y <= base + 5 for a, b, y in segs):
                mark = "线"
        if mark != cur:
            out += f"〔{cur}:{buf}〕" if cur else buf
            cur, buf = mark, ""
        buf += c
    out += f"〔{cur}:{buf}〕" if cur else buf
    return out


def read_rows(doc):
    """文字行合成视觉行：[(页号, Rect, 文字)]，同一行里相隔较远的片段之间放 \t。
    画了下划线、波浪线的字直接写成 〔线:…〕〔波:…〕。"""
    rows = []
    for pno, page in enumerate(doc):
        segs, curves = _page_marks(page)
        lines = []
        for b in page.get_text("rawdict")["blocks"]:
            if b.get("type") != 0:
                continue
            for ln in b["lines"]:
                spans = [sp for sp in ln["spans"] if "".join(c["c"] for c in sp["chars"]).strip() and sp["size"] >= 4]
                if not spans:
                    continue
                chars = [c for sp in spans for c in sp["chars"]]
                plain = "".join(c["c"] for c in chars)
                if _is_watermark(plain):
                    continue
                y0 = min(sp["origin"][1] - 0.85 * sp["size"] for sp in spans)
                y1 = max(sp["origin"][1] + 0.2 * sp["size"] for sp in spans)
                x0 = min(c["bbox"][0] for c in chars)
                x1 = max(c["bbox"][2] for c in chars)
                lines.append((pymupdf.Rect(x0, y0, x1, y1), _marked_text(chars, segs, curves)))
        lines.sort(key=lambda x: (x[0].y0, x[0].x0))
        cur = []
        for r, t in lines:
            if cur and r.y0 < max(c[0].y1 for c in cur) - 2:
                cur.append((r, t))
            else:
                if cur:
                    rows.append(_merge(pno, cur))
                cur = [(r, t)]
        if cur:
            rows.append(_merge(pno, cur))
    return rows


def _merge(pno, parts):
    parts = sorted(parts, key=lambda x: x[0].x0)
    rect = pymupdf.Rect(parts[0][0])
    text = parts[0][1]
    for (pr, _), (r, t) in zip(parts, parts[1:]):
        gap = r.x0 - pr.x1
        text += ("\t" if gap > 24 else " " if gap > 3 else "") + t
        rect |= r
    return pno, rect, text


def items_from_pdf(path):
    """返回 (PItem 列表, 文档)。"""
    doc = pymupdf.open(path)
    rows = read_rows(doc)
    if sum(len(t) for _, _, t in rows) < 50 * len(doc):
        raise RuntimeError(f"PDF 几乎没有文字层，可能是扫描件：{path}")
    xs0 = sorted(r.x0 for _, r, _ in rows)
    xs1 = sorted(r.x1 for _, r, _ in rows)
    left, right = xs0[len(xs0) // 10], xs1[len(xs1) * 9 // 10]

    entries = [(p, r.y0, "row", (r, t)) for p, r, t in rows]
    for pno, page in enumerate(doc):
        for info in page.get_image_info():
            r = pymupdf.Rect(info["bbox"])
            if _big_enough(r):
                entries.append((pno, r.y0, "img", r))
    entries.sort(key=lambda e: (e[0], e[1]))

    items, prev = [], None   # prev：上一视觉行 (Rect, 文字)
    for pno, _, kind, data in entries:
        if kind == "img":
            items.append(PItem("", [(pno, data)], image=True))
            prev = None
            continue
        r, t = data
        new = (prev is None or not items or items[-1].image
               or r.x0 > left + 8                       # 首行缩进
               or prev[0].x1 < right - 20               # 上一行没写满
               or "\t" in t or "\t" in prev[1]          # 表格、选项并排
               or MARK_RE.match(t))
        if new:
            items.append(PItem(t, [(pno, r)]))
        else:
            items[-1].text += t
            items[-1].pieces.append((pno, r))
        prev = (r, t)
    return items, doc, (left, right)


def _crop(doc, items, out_png, bounds, zoom=ZOOM):
    """把一组 PItem 所在区域按页裁下来竖向拼接。"""
    from render import _stack
    left, right = bounds
    by_page = {}
    for it in items:
        for p, r in it.pieces:
            by_page.setdefault(p, []).append(r)
    pixes = []
    for p in sorted(by_page):
        rs = by_page[p]
        clip = pymupdf.Rect(left - 8, min(r.y0 for r in rs) - 4, right + 8, max(r.y1 for r in rs) + 4)
        pixes.append(doc[p].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip))
    _stack(pixes, out_png)


def _draft(items, figs):
    out = []
    for it in items:
        if it.image:
            figs.append(it)
            out.append("{{图%d}}" % len(figs))
        else:
            out.append(it.text.strip())
    return "\n".join(out)


def extract_pdf(info, src, stage):
    if not src.get("paper") or not src.get("answer"):
        raise RuntimeError("PDF 卷需要题目 PDF 和答案 PDF 两份")
    q_items, q_doc, bounds = items_from_pdf(src["paper"])
    a_items, _, _ = items_from_pdf(src["answer"])
    if any(it.text.lstrip().startswith("【答案】") for it in a_items):
        groups, warnings, diffs = segment_items(q_items, a_items)
    else:
        # 答案 PDF 不是“题目 + 【答案】”格式（如在空格里直接填答案的版本）：按标题分组，答案由 Claude 手工对应
        from segment import _segment_by_headings
        groups, warnings, diffs = _segment_by_headings(q_items)
    recs = []
    for g in groups:
        if not g.questions:
            continue
        key = f"G{g.nos[0]:02d}"
        figs = []
        rec = {"key": str(g.nos[0]), "nos": g.nos, "section": g.section, "score": g.score, "suggest": g.suggest(),
               "material_text": g.material_text, "source": "pdf",
               "material_draft": _draft(g.material, figs), "questions": []}
        for q in g.questions:
            rec["questions"].append({"no": q.no, "text": q.text, "answer": q.answer, "draft": _draft(q.elements, figs)})
            if "[图]" in q.answer:
                warnings.append(f"第 {q.no} 题答案里有图，需要手工处理")
            if not q.answer and rec["suggest"] != "作文":
                warnings.append(f"第 {q.no} 题没有答案")
        png = os.path.join(stage, key + ".png")
        _crop(q_doc, g.material + [e for q in g.questions for e in q.elements], png, bounds)
        rec["image"] = bank_rel(png)
        rec["figures"] = []
        for k, it in enumerate(figs, 1):
            p, r = it.pieces[0]
            path = os.path.join(stage, f"{key}-图{k}.png")
            q_doc[p].get_pixmap(matrix=pymupdf.Matrix(3, 3), clip=r + (-1, -1, 1, 1)).save(path)
            rec["figures"].append({"path": bank_rel(path), "w": round(r.width, 1), "h": round(r.height, 1)})
        recs.append(rec)
    return recs, warnings, diffs


DOTS_RE = re.compile(r"(?<![A-Za-z0-9．])(．+)")


def auto_markup(text, material=False):
    """PDF 初稿的自动整理：
    - 着重号：PDF 文字层里加点字后面跟着同样个数的“．”，换成 〔点:字〕
    - 材料里的文章：较长的段落首行缩进（>>），篇名、作者等短行居中（^^）"""
    def dots(m):
        return m.group(0)
    out = []
    for line in text.split("\n"):
        s = line
        pos, buf = 0, ""
        for m in DOTS_RE.finditer(s):
            k = len(m.group(1))
            start = m.start()
            chars = s[pos:start]
            if len(chars) >= k:
                buf += chars[:-k] + f"〔点:{chars[-k:]}〕"
            else:
                buf += chars + m.group(1)
            pos = m.end()
        s = buf + s[pos:]
        s = re.sub(r"（\t+）|（\s*）", "（　　　　）", s)
        s = re.sub(r"〔(.):〕", "", s)
        for _ in range(3):
            s = re.sub(r"〔(.):([^〕]*)〕(\s*)〔\1:", r"〔\1:\2\3", s)       # 相邻的同类标记合并
        s = re.sub(r"^(\d{1,2}[.．])(?=[^\s.．])", r"\1 ", s)               # 题号后空一格
        s = re.sub(r"(^|\t)([A-H][.．])(?=[^\s])", r"\1\2 ", s)          # 选项字母后空一格
        if material and s and not s.startswith(("|", "{{", "【", "^^", ">>")):
            plain = re.sub(r"〔.:|〕", "", s)
            if re.match(r"^([A-H][.．]|[（(]\d+[)）]|\d{1,2}[.．])", plain):
                pass                                                  # 选项、小问、题号：不缩进
            elif re.match(r"^[①-⑳㉑-㉟]", plain) or len(plain) >= 30 and not re.match(r"^(阅读|注释|【注|\[注|（注|注：)", plain):
                s = ">>" + s
            elif len(plain) <= 16 and not re.search(r"[\t“”：:]", plain) and not re.search(r"[，。；：？！,.;:]$", plain) and not re.match(r"^(阅读|材料|【|[A-H][.．])", plain):
                s = "^^" + s
        out.append(s)
    # 连续两行以上用制表符分栏（不是选项）的，转成表格
    res, i = [], 0
    is_row = lambda x: "\t" in x and not re.match(r"^\s*[A-H][.．]", x) and not x.startswith(("^^", ">>"))
    while i < len(out):
        j = i
        while j < len(out) and is_row(out[j]):
            j += 1
        if j - i >= 2:
            res += ["| " + " | ".join(c.strip() for c in x.split("\t")) + " |" for x in out[i:j]]
            i = j
        else:
            res.append(out[i])
            i += 1
    return "\n".join(res)
