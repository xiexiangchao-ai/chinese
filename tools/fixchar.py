"""把 docx 片段里的“字图”（原卷防复制用小图片代替的个别字）换回文字。

用法：python fixchar.py <片段.docx> <字...>
  按出现顺序，第 k 个字图换成第 k 个字；写 - 表示这个字图保留（如原卷故意放的方框）。
例：python fixchar.py G05.docx 【
"""
import sys

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from segment import TINY_EMU, _WP


def tiny_runs(doc):
    out = []
    for r in doc.element.body.iter(qn("w:r")):
        d = r.find(qn("w:drawing"))
        if d is None:
            continue
        ext = d.find(".//" + _WP + "extent")
        if ext is not None and int(ext.get("cx", 0)) < TINY_EMU and int(ext.get("cy", 0)) < TINY_EMU:
            out.append(r)
    return out


def fix(path, chars):
    doc = Document(path)
    runs = tiny_runs(doc)
    if len(chars) > len(runs):
        raise SystemExit(f"{path} 只有 {len(runs)} 个字图，给了 {len(chars)} 个字")
    for r, ch in zip(runs, chars):
        if ch == "-":
            continue
        for child in list(r):
            if child.tag != qn("w:rPr"):
                r.remove(child)
        t = OxmlElement("w:t")
        t.text = ch
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        r.append(t)
    doc.save(path)
    from docxfrag import prune_rels
    doc = Document(path)
    prune_rels(doc)
    doc.save(path)
    return len(runs)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    n = fix(sys.argv[1], sys.argv[2:])
    print(f"{sys.argv[1]}：{n} 个字图，已替换 {sum(c != '-' for c in sys.argv[2:])} 个")
