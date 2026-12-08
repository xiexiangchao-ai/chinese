"""暂存区 → 题库 + 索引表。读 pending.json（extract 生成）和 classify.json（Claude 确认后写）。

classify.json 格式（键都是字符串）：
{
  "groups": {                       # 键 = 组里第一题的题号（table.txt 里的“第N组”）
    "4":  {"类别": "古文", "篇目": "《两小儿辩日》；《项橐》", "课内外": "课内+课外"},
    "10": {"类别": "现代文", "篇目": "《桥》；《穷人》", "课内外": "课内"},
    "1":  {"类别": "其他"},
    "31": {"类别": "其他", "整组": true, "标签": ["名著"]},   # 其他类一般逐题入库；整组为真时整组算一行
    "21": {"类别": "作文"}            # 作文、不要：不入库
  },
  "questions": {
    "1": {"标签": ["拼音写汉字"]},
    "2": {"标签": ["词义理解", "成语运用"], "材料": false},  # 材料为假：这题不需要组里的材料
    "5": {"答案": "……"}                                     # 覆盖自动取出的答案
  },
  "content": {"G04-M": "……", "5": "……"},   # 只用于 PDF 来源：材料、各题的转写（不写就用 draft）
  "原大题": {"16": "二、文言文阅读"}           # 可选：改某组的原大题
}

类别：古文（只算文言文阅读）、现代文、其他（基础、默写、古诗鉴赏、名著、综合运用等），作文和不要的组不入库。
用法：python ingest.py <暂存目录...> [--keep]
"""
import argparse
import json
import os
import shutil

from common import BANK_DIR, BLOCKS_DIR, CATEGORIES, bank_abs, bank_rel, load_tags, utf8_stdout
from index import append_rows, check_writable, processed_papers, today

SKIP = ("作文", "不要")


def load(stage):
    with open(os.path.join(stage, "pending.json"), encoding="utf-8") as f:
        pending = json.load(f)
    cpath = os.path.join(stage, "classify.json")
    if not os.path.exists(cpath):
        raise SystemExit(f"缺少 {cpath}")
    with open(cpath, encoding="utf-8") as f:
        classify = json.load(f)
    return pending, classify


def validate(pending, classify, tags):
    errs = []
    cg, cq = classify.get("groups", {}), classify.get("questions", {})
    for g in pending["groups"]:
        c = cg.get(g["key"])
        if not c:
            errs.append(f"第{g['key']}组没有分类")
            continue
        cat = c.get("类别")
        if cat in SKIP:
            continue
        if cat not in CATEGORIES:
            errs.append(f"第{g['key']}组类别「{cat}」不对（只能是 古文/现代文/其他/作文/不要）")
            continue
        if cat in ("古文", "现代文") and not c.get("篇目"):
            errs.append(f"第{g['key']}组（{cat}）缺篇目")
        if cat == "其他" and c.get("整组"):
            for t in c.get("标签", []):
                if t not in tags:
                    errs.append(f"第{g['key']}组的标签「{t}」不在 tags.json 里")
            if not c.get("标签"):
                errs.append(f"第{g['key']}组（其他，整组）缺标签")
        elif cat == "其他":
            for q in g["questions"]:
                ts = cq.get(str(q["no"]), {}).get("标签", [])
                if not ts:
                    errs.append(f"第{q['no']}题（其他）缺标签")
                errs += [f"第{q['no']}题的标签「{t}」不在 tags.json 里" for t in ts if t not in tags]
        for q in g["questions"]:
            if not (cq.get(str(q["no"]), {}).get("答案") or q.get("answer")):
                errs.append(f"第{q['no']}题没有答案")
        if g.get("source") == "pdf":
            from textdoc import check_content
            for k, v in classify.get("content", {}).items():
                errs += [f"content[{k}]：{p}" for p in check_content(v, len(g.get("figures", [])))]
    return errs


def pdf_text(g, classify, part):
    """PDF 来源某部分（"M" 材料或题号）的最终文字：content 覆盖 > draft 经自动整理后再按 edits 替换。"""
    from pdfsrc import auto_markup
    key = f"G{int(g['key']):02d}-M" if part == "M" else str(part)
    if key in classify.get("content", {}):
        return classify["content"][key]
    draft = g.get("material_draft", "") if part == "M" else next(q for q in g["questions"] if q["no"] == part).get("draft", "")
    text = auto_markup(draft, material=part == "M")
    for old, new in classify.get("edits", {}).get(key, []):
        if old not in text:
            raise SystemExit(f"edits[{key}]：找不到要替换的文字「{old}」")
        text = text.replace(old, new, 1)
    return text


def answer_of(q, classify):
    return (classify.get("questions", {}).get(str(q["no"]), {}).get("答案") or q.get("answer") or "").strip()


def _copy(rel_src, dst_name):
    src = bank_abs(rel_src)
    dst = os.path.join(BLOCKS_DIR, dst_name + os.path.splitext(src)[1])
    shutil.copyfile(src, dst)
    return bank_rel(dst)


class PdfBuilder:
    """PDF 来源：按 content（或 draft）生成 docx 片段，最后统一用 WPS 渲染 PNG。"""

    def __init__(self, g, classify):
        self.g, self.classify = g, classify
        self.figs = [{"path": bank_abs(f["path"]), "w": f["w"], "h": f["h"]} for f in g.get("figures", [])]
        self.made = []   # [(docx 路径, png 路径)]

    def text(self, part):
        return pdf_text(self.g, self.classify, part)

    def make(self, parts, name):
        from textdoc import build_fragment
        text = "\n".join(t for t in (self.text(p) for p in parts) if t.strip())
        out = os.path.join(BLOCKS_DIR, name + ".docx")
        build_fragment(text, self.figs, out)
        png = os.path.join(BLOCKS_DIR, name + ".png")
        self.made.append((out, png))
        return bank_rel(out), bank_rel(png)


def render_pngs(pairs):
    """把若干 docx 片段合成一个文档渲染一次，再按标记裁成各自的 PNG。"""
    if not pairs:
        return
    from docx import Document
    from docxfrag import Copier, append_body, fix_drawing_ids, make_para, make_run, new_doc_from
    from render import WPS, crop_by_markers, marker
    tmp = os.path.join(BLOCKS_DIR, "_render.docx")
    rdoc = new_doc_from(pairs[0][0])
    for i, (d, _) in enumerate(pairs):
        append_body(rdoc, make_para([make_run(marker(i), size=5, color="FFFFFF")], line=240, page_break_before=i > 0))
        src = Document(d)
        Copier(src, rdoc).copy([el for el in src.element.body.iterchildren() if not el.tag.endswith("sectPr")])
    fix_drawing_ids(rdoc)
    rdoc.save(tmp)
    pdf = tmp[:-5] + ".pdf"
    with WPS() as w:
        w.to_pdf(tmp, pdf)
    crop_by_markers(pdf, [marker(i) for i in range(len(pairs))], [p for _, p in pairs])
    os.remove(tmp)
    os.remove(pdf)


def ingest(stage, keep=False):
    pending, classify = load(stage)
    tags = load_tags()
    errs = validate(pending, classify, tags)
    if errs:
        print("！ 不能入库：\n   " + "\n   ".join(errs))
        return False
    info = pending["paper"]
    pid = info["试卷编号"]
    if pid in processed_papers():
        print(f"！ {pid} 已经入库过（要重来先删掉索引表里的行和「已处理试卷」记录）")
        return False
    check_writable()
    os.makedirs(BLOCKS_DIR, exist_ok=True)
    cg, cq = classify.get("groups", {}), classify.get("questions", {})
    base = {"学校": info["学校"], "学年": info["学年"], "考试类型": info["考试类型"], "年级": info["年级"],
            "学期": info["学期"], "来源试卷": info["文件夹"], "入库日期": today()}
    rows, skipped, to_render = [], [], []
    for g in pending["groups"]:
        c = cg[g["key"]]
        cat = c["类别"]
        nos = g["nos"]
        label = f"{nos[0]}~{nos[-1]}" if len(nos) > 1 else str(nos[0])
        if cat in SKIP:
            skipped.append(f"{cat}{label}")
            continue
        section = classify.get("原大题", {}).get(g["key"], g["section"])
        pdf = PdfBuilder(g, classify) if g.get("source") == "pdf" else None
        has_mat = bool(g.get("material_text"))
        row0 = dict(base, 类别=cat, 原大题=section, 分值=g.get("score"))
        if cat in ("古文", "现代文") or c.get("整组"):
            gid = f"{pid}-{nos[0]:02d}" + (f"~{nos[-1]:02d}" if len(nos) > 1 else "")
            if pdf:
                frag, png = pdf.make((["M"] if has_mat else []) + nos, gid)
            else:
                frag, png = _copy(g["fragment"], gid), _copy(g["image"], gid)
            ans = "\n".join(f"{q['no']}．{answer_of(q, classify)}" for q in g["questions"]) if len(nos) > 1 \
                else answer_of(g["questions"][0], classify)
            rows.append(dict(row0, 编号=gid, 原题号=label, 篇目=c.get("篇目"), 课内外=c.get("课内外"),
                             题型标签="；".join(c.get("标签", [])) or None, 答案=ans,
                             题干摘要=(g.get("material_text") or g["questions"][0]["text"])[:120],
                             片段文件=frag, 预览图=png))
        else:
            mid = None
            if has_mat and any(cq.get(str(n), {}).get("材料", True) for n in nos):
                mid = f"{pid}-M{nos[0]:02d}"
                if pdf:
                    pdf.make(["M"], mid)
                else:
                    _copy(g["material_fragment"], mid)
                    _copy(g["material_image"], mid)
            for q in g["questions"]:
                qid = f"{pid}-{q['no']:02d}"
                if pdf:
                    frag, png = pdf.make([q["no"]], qid)
                else:
                    frag, png = _copy(q["fragment"], qid), _copy(q["image"], qid)
                use_mat = mid if cq.get(str(q["no"]), {}).get("材料", True) else None
                rows.append(dict(row0, 编号=qid, 原题号=str(q["no"]), 题型标签="；".join(cq[str(q["no"])]["标签"]),
                                 答案=answer_of(q, classify), 材料编号=use_mat, 题干摘要=q["text"][:120],
                                 片段文件=frag, 预览图=png))
        if pdf:
            to_render += pdf.made
    render_pngs(to_render)
    paper = {"试卷编号": pid, "来源类型": pending["kind"], "文件名": "；".join(v for v in pending["sources"].values() if v),
             "SHA1": "；".join(pending["sha1"].values()), "组数": len(pending["groups"]), "入库行数": len(rows),
             "未入库": "、".join(skipped), "处理日期": today()}
    append_rows(rows, paper)
    meta = os.path.join(BLOCKS_DIR, "_meta")
    os.makedirs(meta, exist_ok=True)
    with open(os.path.join(meta, pid + ".json"), "w", encoding="utf-8") as f:
        json.dump({"pending": pending, "classify": classify}, f, ensure_ascii=False, indent=1)
    n = {k: sum(1 for r in rows if r["类别"] == k) for k in CATEGORIES}
    print(f"✓ {pid}：入库 {len(rows)} 行（古文 {n['古文']}、现代文 {n['现代文']}、其他 {n['其他']}），未入库：{'、'.join(skipped) or '无'}")
    if not keep:
        shutil.rmtree(stage)
    return True


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser()
    ap.add_argument("stages", nargs="+")
    ap.add_argument("--keep", action="store_true", help="入库后保留暂存目录")
    args = ap.parse_args()
    for s in args.stages:
        ingest(os.path.abspath(s), args.keep)


if __name__ == "__main__":
    main()
