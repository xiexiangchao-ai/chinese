"""把一套语文卷（精品解析：原卷版 + 解析版）切成材料组和小题，并取出每题答案。

做法：
- 题目内容取自原卷版：原卷版没有【答案】【解析】夹在中间，切出来最干净。
- 答案取自解析版：每个【答案】段落（到【解析】之前）对应“上一个【答案】之后出现的那几道题”。
- 两个文件按段落文字对齐（difflib），原卷版的每个元素都能找到它在解析版里的位置；
  它落在第 k 个【答案】之后，就属于第 k 组。所以组的边界由【答案】的位置决定，
  两篇文章之间没有（一）（二）小标题时也能分开（如华育卷的现代文阅读）。
- 一组里第一道题之前的内容（去掉大题标题）就是这组的材料（文章、语段、情境）。
"""
import difflib
import re
from dataclasses import dataclass, field

from docx.oxml.ns import qn

from docxfrag import body_children, el_text, is_empty

H1_RE = re.compile(r"^\s*([一二三四五六七八九十]+\s*[、.．]|第[一二三四五六七八九十]+部分|"
                   r"(古诗文|现代文|文言文|诗歌|综合|积累|基础|作文|写作|名著|整本书)[^，。]{0,8}[（(]\s*\d+\s*分[)）]\s*$)")
READ_RE = re.compile(r"^\s*阅读.{0,30}完成.{0,8}[题问]")
H2_RE = re.compile(r"^\s*[（(][一二三四五六七八九十]+[)）]")
QSTART_RE = re.compile(r"^\s*(\d{1,2})\s*(?:[.．、]|\[图\])")
TINY_EMU = 260000  # 宽高都小于约 0.72cm 的嵌入图：原卷里用来代替个别汉字、标点的“字图”（防复制）
NOTICE_RE = re.compile(r"本卷|本试卷|试卷共|答题纸|答题卷|考生|本场考试|本考试|务必|满分")
ANSWER_TAG = "【答案】"
ANALYSIS_RE = re.compile(r"^【?(解析|分析|详解|导语|点睛|\d+题详解|小问\d+详解)】")
SCORE_RE = re.compile(r"[（(]\s*(\d+)\s*(?:\+\s*\d+\s*)?分\s*[)）]")
ESSAY_RE = re.compile(r"作文|写作|字左右|不少于\s*\d+\s*字的文章|为题")
CLASSICAL_CHARS = set("曰之乎也其焉矣哉者而以于")


@dataclass(eq=False)
class PItem:
    """PDF 来源的一个段落（或一张图）：由若干文字行拼成，记下所在页和位置，用来裁图。"""
    text: str
    pieces: list = field(default_factory=list)   # [(页号, Rect)]
    image: bool = False                          # 插图


def text_of(el):
    if isinstance(el, PItem):
        return "[图]" if el.image else re.sub(r"〔.:|〕", "", el.text).strip()
    return el_text(el, eq="[公式]", img="[图]").strip()


def norm(el):
    """对齐用：去掉所有空白。"""
    if isinstance(el, PItem):
        return "[图]" if el.image else re.sub(r"\s+|〔.:|〕", "", el.text)
    return re.sub(r"\s+", "", el_text(el, eq="", img="[图]"))


def is_para(el):
    if isinstance(el, PItem):
        return not el.image
    return el.tag == qn("w:p")


def is_blank(el):
    if isinstance(el, PItem):
        return not el.image and not el.text.strip()
    return is_empty(el)


_WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"


def tiny_images(el):
    """元素里“字图”的个数（很小的嵌入图片）。"""
    if isinstance(el, PItem):
        return 0
    n = 0
    for ext in el.iter(_WP + "extent"):
        if int(ext.get("cx", 0)) < TINY_EMU and int(ext.get("cy", 0)) < TINY_EMU:
            n += 1
    return n


def heading_level(el):
    """1：大题标题（一、积累与运用）；2：小标题（（一）（3分））；0：不是标题。"""
    if not is_para(el):
        return 0
    t = text_of(el)
    if H1_RE.match(t) and len(t) <= 40:
        return 1
    if H2_RE.match(t) and len(t) <= 40:
        return 2
    return 0


# ---------------------------------------------------------------- 解析版：答案

@dataclass
class AnswerSpan:
    pos: int              # 【答案】段落在解析版正文里的序号
    nos: list             # 这个【答案】回答的题号
    lines: list = field(default_factory=list)


def scan_answers(children):
    """扫描解析版正文，返回 (AnswerSpan 列表, 警告)。"""
    spans, pending, warnings = [], [], []
    expected, state, seen_heading = 1, "Q", False
    for j, el in enumerate(children):
        t = text_of(el) if is_para(el) else ""
        if t.startswith(ANSWER_TAG):
            span = AnswerSpan(j, pending)
            rest = t[len(ANSWER_TAG):].strip()
            if rest:
                span.lines.append(rest)
            spans.append(span)
            pending, state = [], "A"
            continue
        if ANALYSIS_RE.match(t) or t.startswith("点睛】"):
            state = "X"
            continue
        if heading_level(el):
            seen_heading = True
        m = QSTART_RE.match(t)
        if m and int(m.group(1)) == expected and not (expected == 1 and NOTICE_RE.search(t)):
            pending.append(expected)
            expected += 1
            state = "Q"
            continue
        if heading_level(el) == 1 and state == "X" and SCORE_RE.search(t):
            state = "Q"
            continue
        if state == "A":
            is_tbl = not isinstance(el, PItem) and el.tag == qn("w:tbl")
            if is_tbl:
                warnings.append(f"第 {spans[-1].nos} 题的答案里有表格，按文字取出，请核对")
            if t or is_tbl:
                spans[-1].lines.append(text_of(el))
    if pending:
        warnings.append(f"第 {pending} 题后面没有【答案】")
    return spans, warnings


def clean_answer(s):
    s = re.sub(r"([①-⑳])\s*[.．]\s*", r"\1", s)
    lines = [re.sub(r"[ \t　]+", " ", x).strip() for x in s.split("\n")]
    return "\n".join(x for x in lines if x)


def split_answer(span):
    """把一个【答案】的文字按题号拆给各题。返回 ({题号: 答案}, 警告)。"""
    text = "\n".join(span.lines)
    nos = span.nos
    if not nos:
        return {}, ["有一个【答案】前面找不到对应的题"]
    if len(nos) == 1:
        body = re.sub(rf"^\s*{nos[0]}\s*(?:[.．、]|\[图\])?\s+", "", text) if re.match(rf"^\s*{nos[0]}\s*(?:[.．、\s]|\[图\])", text) else text
        return {nos[0]: clean_answer(body)}, []
    starts, pos, missing = {}, 0, []
    for n in nos:
        m = re.compile(rf"(?:^|(?<=\s)){n}(?:\s*[.．、]|\[图\]|\s+)").search(text, pos)
        if m:
            starts[n] = (m.start(), m.end())
            pos = m.end()
        else:
            missing.append(n)
    if missing and not (missing == [nos[0]] and len(starts) == len(nos) - 1):
        return {nos[0]: clean_answer(text)}, [f"第 {nos} 题的答案没能按题号拆开（缺 {missing}），整段先放在第 {nos[0]} 题，请手工拆分"]
    out = {}
    found = [n for n in nos if n in starts]
    if nos[0] not in starts:  # 第一题的题号省略了
        out[nos[0]] = clean_answer(text[:starts[found[0]][0]])
    for i, n in enumerate(found):
        end = starts[found[i + 1]][0] if i + 1 < len(found) else len(text)
        out[n] = clean_answer(text[starts[n][1]:end])
    return out, []


# ---------------------------------------------------------------- 原卷版：切组

@dataclass
class Question:
    no: int
    elements: list = field(default_factory=list)
    answer: str = ""

    @property
    def text(self):
        return "\n".join(t for t in (text_of(e) for e in self.elements) if t)


@dataclass
class Group:
    index: int
    heading1: str = ""
    heading2: str = ""
    material: list = field(default_factory=list)
    questions: list = field(default_factory=list)
    score: int = None

    @property
    def nos(self):
        return [q.no for q in self.questions]

    @property
    def material_text(self):
        return "\n".join(t for t in (text_of(e) for e in self.material) if t)

    @property
    def section(self):
        return " ".join(h for h in (self.heading1, self.heading2) if h)

    def is_essay(self):
        if re.search(r"作\s*文|写\s*作", self.section):
            return True
        return bool(self.questions) and self.questions[0].answer.startswith("例文")

    def suggest(self):
        """建议类别：古文 / 现代文 / 其他 / 作文。只是建议，由 Claude 确认。"""
        if self.is_essay():
            return "作文"
        h = self.section
        mt = self.material_text
        cjk = re.findall(r"[一-鿿]", mt)
        classical = sum(c in CLASSICAL_CHARS for c in cjk) / max(len(cjk), 1)
        if "现代文" in h:
            return "现代文"
        if re.search(r"基础|积累|运用|默写|名著|整本书", h) and "文言" not in h:
            return "其他"
        if len(cjk) >= 60 and classical >= 0.06 and ("【甲】" in mt or "文言" in h or "古诗文" in h or "阅读" in h):
            return "古文"
        if "文言" in h and len(cjk) >= 60:
            return "古文"
        if len(cjk) >= 100 and "阅读" in h or len(cjk) >= 300:
            return "现代文"
        return "其他"


def _trim(elements):
    while elements and is_blank(elements[0]):
        elements = elements[1:]
    while elements and is_blank(elements[-1]):
        elements = elements[:-1]
    return elements


def align(orig, ana):
    """原卷版元素 → 解析版元素序号（找不到为 None）。返回 (映射, 改动过的段落 [(原卷文字, 解析版文字)])。"""
    a = [norm(e) for e in orig]
    b = [norm(e) for e in ana]
    mapping = [None] * len(orig)
    diffs = []
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                mapping[i1 + k] = j1 + k
        elif tag == "replace":
            # 解析版顺手订正了原卷的错字：逐段配对，足够相似就算同一段
            used = j1
            for i in range(i1, i2):
                if not a[i]:
                    continue
                for j in range(used, j2):
                    if b[j] and difflib.SequenceMatcher(None, a[i], b[j], autojunk=False).ratio() >= 0.75:
                        mapping[i] = j
                        used = j + 1
                        if a[i] != b[j]:
                            diffs.append((text_of(orig[i]), text_of(ana[j])))
                        break
    return mapping, diffs


def pick(o, a):
    """原卷和解析版的同一段：用“字图”少的那一份；一样多时用解析版（解析版订正过错字）。"""
    if a is None or isinstance(o, PItem) or norm(o) == norm(a):
        return o
    return a if tiny_images(a) <= tiny_images(o) else o


def segment(orig_doc, ana_doc=None):
    """返回 (groups, warnings, diffs)。ana_doc 为空时（答案在单独的文件里）按大题、小标题分组，答案留空。"""
    orig = body_children(orig_doc)
    if ana_doc is None:
        return _segment_by_headings(orig)
    return segment_items(orig, body_children(ana_doc))


def segment_items(orig, ana):
    """orig：原卷（题目）的元素列表；ana：解析版（题目 + 答案）的元素列表。元素可以是 docx 元素或 PItem。"""
    spans, warnings = scan_answers(ana)
    mapping, diffs = align(orig, ana)
    marks = [s.pos for s in spans]

    # 每个原卷元素属于第几组（之前有几个【答案】）
    gid, last = [], 0
    for i, j in enumerate(mapping):
        if j is not None:
            k = sum(1 for p in marks if p < j)
            if k < last:
                warnings.append(f"原卷第 {i} 段对齐到了前面的组（{k} < {last}），按 {last} 处理：{text_of(orig[i])[:30]}")
                k = last
            last = k
        gid.append(last)

    groups = [Group(k) for k in range(len(spans) + 1)]
    h1 = h2 = ""
    expected = 1
    current = {}  # 组号 → 当前题
    started = False
    for i, el0 in enumerate(orig):
        g = groups[gid[i]]
        lvl = heading_level(el0)
        t = text_of(el0) if is_para(el0) else ""
        el = pick(el0, ana[mapping[i]] if mapping[i] is not None else None)
        if lvl == 1:
            h1, h2 = t, ""
            started = True
            continue
        if lvl == 2:
            h2 = t
            started = True
            continue
        m = QSTART_RE.match(t)
        if m and int(m.group(1)) == expected and not (expected == 1 and NOTICE_RE.search(t)):
            q = Question(expected)
            q.elements.append(el)
            if not g.questions:
                g.heading1, g.heading2 = h1, h2
                sc = SCORE_RE.search(h2 or "") or (SCORE_RE.search(h1) if not h2 else None)
                g.score = int(sc.group(1)) if sc else None
            g.questions.append(q)
            current[g.index] = q
            expected += 1
            started = True
            continue
        if g.index in current:
            current[g.index].elements.append(el)
        elif started or g.index > 0:
            g.material.append(el)
        # 第一个标题或第一题之前是卷头（标题、考生注意），丢弃

    # 答案
    for k, span in enumerate(spans):
        ans, w = split_answer(span)
        warnings += w
        g = groups[k]
        if g.nos != span.nos:
            warnings.append(f"第 {k + 1} 组：原卷切出的题号 {g.nos} 与解析版【答案】对应的题号 {span.nos} 不一致")
        for q in g.questions:
            q.answer = ans.get(q.no, "")
    groups = [g for g in groups if g.questions or _trim(g.material)]
    for g in groups:
        g.material = _trim(g.material)
        for q in g.questions:
            q.elements = _trim(q.elements)
        if not g.questions:
            warnings.append(f"有一段材料后面没有题：{g.material_text[:30]}")
    nos = [q.no for g in groups for q in g.questions]
    if nos != list(range(1, len(nos) + 1)):
        warnings.append(f"题号不连续：{nos}")
    return groups, warnings, diffs


def _segment_by_headings(orig):
    """没有解析版时：每遇到大题标题或小标题就开始新的一组。"""
    groups, warnings = [Group(0)], []
    h1 = h2 = ""
    expected, started = 1, False
    for el in orig:
        lvl = heading_level(el)
        t = text_of(el) if is_para(el) else ""
        if lvl:
            if lvl == 1:
                h1, h2 = t, ""
            else:
                h2 = t
            started = True
            if groups[-1].questions:
                groups.append(Group(len(groups)))
            elif lvl == 2 and not SCORE_RE.search(t):
                # 不带分值的小标题（如“（一）学弈”）是文章标题，留在材料里；几篇文章共用后面的题时合成一组
                groups[-1].material.append(el)
            continue
        if READ_RE.match(t) and groups[-1].questions:
            # “阅读下文，完成小题”：同一大题下的另一篇文章，另起一组
            groups.append(Group(len(groups)))
            groups[-1].material.append(el)
            continue
        g = groups[-1]
        m = QSTART_RE.match(t)
        if m and int(m.group(1)) == expected and not (expected == 1 and NOTICE_RE.search(t)):
            if not g.questions:
                g.heading1, g.heading2 = h1, h2
                sc = SCORE_RE.search(h2 or "") or (SCORE_RE.search(h1) if not h2 else None)
                g.score = int(sc.group(1)) if sc else None
            g.questions.append(Question(expected, [el]))
            expected += 1
            started = True
        elif g.questions:
            g.questions[-1].elements.append(el)
        elif started:
            g.material.append(el)
    groups = [g for g in groups if g.questions or _trim(g.material)]
    for g in groups:
        g.material = _trim(g.material)
        for q in g.questions:
            q.elements = _trim(q.elements)
        if not g.questions:
            warnings.append(f"有一段材料后面没有题：{g.material_text[:30]}")
    nos = [q.no for g in groups for q in g.questions]
    if nos != list(range(1, len(nos) + 1)):
        warnings.append(f"题号不连续：{nos}")
    warnings.append("没有解析版，答案需要从单独的答案文件手工对应")
    return groups, warnings, []
