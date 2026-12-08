"""整卷查重：判断两份试卷是不是同一份（精品解析版、学校原版、PDF 等不同来源都能识别）。

只取汉字，按每 10 个字切片做指纹；两份卷子共有的切片占较少那份的比例 ≥ PAPER_DUP 就算同一份。
"""
import re

PAPER_DUP = 0.6
SHINGLE = 10


def cjk(text):
    return "".join(re.findall(r"[一-鿿]", text or ""))


def fingerprint(text):
    s = cjk(text)
    return {s[i:i + SHINGLE] for i in range(0, max(len(s) - SHINGLE, 0))}


def overlap(fa, fb):
    if not fa or not fb:
        return 0.0
    return len(fa & fb) / min(len(fa), len(fb))


def doc_text(path):
    if path.lower().endswith(".pdf"):
        import pymupdf
        with pymupdf.open(path) as d:
            return "".join(p.get_text() for p in d)
    from docx import Document
    from docxfrag import body_children, el_text
    return "\n".join(el_text(e) for e in body_children(Document(path)))
