"""试卷 → 暂存区：每套卷切成材料组和小题，生成 docx 片段、PNG 预览图和 pending.json，等待 Claude 确认分类、打标签。

一套卷是一个文件夹。文件夹里的来源按优先级选：
  jx   精品解析：原卷版 + 解析版 docx（题目取原卷版，答案取解析版）
  pdf  PDF：答案 PDF（题目 + 【答案】【解析】），见 pdfsrc.py，需要 Claude 转写
  raw  学校原版 docx + 单独的答案 docx（答案由 Claude 手工对应）
不同文件夹是同一套卷时（汉字指纹重合），只处理优先级最高的一份。

用法：python extract.py <期末目录或试卷文件夹...> [--force]
输出：题库/staging/<试卷编号>/  pending.json、table.txt、G??.docx（整组）、G??-M.docx（材料）、Q??.docx（小题）及 PNG
"""
import argparse
import hashlib
import json
import os
import re
import shutil

from docx import Document

from common import CONFIG, STAGING_DIR, TERM_NAME, bank_rel, utf8_stdout
from docxfrag import Copier, append_body, fix_drawing_ids, make_para, make_run, new_doc_from, numbering_to_text
from index import processed_papers
from paperdup import PAPER_DUP, doc_text, fingerprint, overlap
from render import WPS, crop_by_markers, marker
from segment import segment, text_of, tiny_images

KIND_ORDER = {"jx": 0, "pdf": 1, "raw": 2}


# ---------------------------------------------------------------- 试卷信息

def grade_term(term_name=TERM_NAME):
    m = re.match(r"([一二三四五六七八九]年级)第([一二])学期", term_name)
    if not m:
        return term_name
    return m.group(1)[0] + ("上" if m.group(2) == "一" else "下")


def paper_info(folder):
    name = os.path.basename(os.path.normpath(folder))
    s = re.sub(r"^语文卷[｜|]", "", name)
    s = re.sub(r"^(上海市|上海)", "", s)
    m = re.search(r"(?:20)?(\d{2})\s*[-—–]\s*(?:20)?(\d{2})\s*学年", s)
    year = (m.group(1) + m.group(2)) if m else ""
    school = s[:m.start()] if m else s
    school = re.sub(r"[（(]五四(学)?制[)）]", "", school).strip()
    short = CONFIG.get("school_short", {}).get(school, school)
    exam = next((e for e in ("期末", "期中", "月考") if e in name), "期末")
    gt = grade_term()
    return {"试卷编号": f"{gt}-{year}{exam}-{short}", "学校": short, "学年": f"{year[:2]}-{year[2:]}" if year else "",
            "考试类型": exam, "年级": TERM_NAME[:3], "学期": gt[-1], "文件夹": name}


def sources(folder):
    """返回 (类型, {角色: 路径})，没有可用文件时返回 (None, {})。"""
    fs = [f for f in os.listdir(folder) if not f.startswith("~$")]
    full = lambda f: os.path.join(folder, f)
    docx = [f for f in fs if f.lower().endswith(".docx")]
    pdf = [f for f in fs if f.lower().endswith(".pdf")]
    o = [f for f in docx if "原卷版" in f]
    a = [f for f in docx if "解析版" in f]
    if o and a:
        return "jx", {"paper": full(o[0]), "answer": full(a[0])}
    if pdf:
        ans = [f for f in pdf if "答案" in f]
        q = [f for f in pdf if "答案" not in f]
        return "pdf", {"answer": full(ans[0]) if ans else None, "paper": full(q[0]) if q else None}
    if docx:
        ans = [f for f in docx if re.search(r"答案", f) and not re.search(r"含答案", f)]
        q = [f for f in docx if f not in ans]
        return "raw", {"paper": full(q[0]) if q else full(docx[0]), "answer": full(ans[0]) if ans else None}
    return None, {}


def sha1_of(path):
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def collect(paths):
    """展开成试卷文件夹列表：文件夹里直接有 docx/pdf 的就是一套卷，否则看它的子文件夹。"""
    out = []
    for p in paths:
        p = os.path.abspath(p)
        if any(f.lower().endswith((".docx", ".pdf")) for f in os.listdir(p)):
            out.append(p)
        else:
            out += [os.path.join(p, d) for d in sorted(os.listdir(p)) if os.path.isdir(os.path.join(p, d))]
    return out


# ---------------------------------------------------------------- 片段

def _doc_of(el, docs):
    root = el.getroottree().getroot()
    for d in docs:
        if root is d.element or root == d.element:
            return d
    raise RuntimeError("找不到元素所属的文档")


def save_fragment(template, docs, elements, out_path):
    frag = new_doc_from(template)
    copiers = {id(d): Copier(d, frag) for d in docs}
    for el in elements:
        append_body(frag, copiers[id(_doc_of(el, docs))].clone(el))
    fix_drawing_ids(frag)
    frag.save(out_path)


def build_render_doc(template, docs, pieces, out_path):
    """pieces：[元素列表]；每段前加分页和标记，合成一个文档，只调用一次 WPS。"""
    rdoc = new_doc_from(template)
    copiers = {id(d): Copier(d, rdoc) for d in docs}
    for i, els in enumerate(pieces):
        append_body(rdoc, make_para([make_run(marker(i), size=5, color="FFFFFF")], line=240, page_break_before=i > 0))
        for el in els:
            append_body(rdoc, copiers[id(_doc_of(el, docs))].clone(el))
    fix_drawing_ids(rdoc)
    rdoc.save(out_path)


# ---------------------------------------------------------------- docx

def extract_docx(info, kind, src, stage, wps):
    paper = Document(src["paper"])
    ana = Document(src["answer"]) if kind == "jx" else None
    for d in (paper, ana):
        if d is not None:
            numbering_to_text(d)
    groups, warnings, diffs = segment(paper, ana)
    docs = [d for d in (paper, ana) if d is not None]

    recs, pieces, outs = [], [], []

    def add(els, name):
        path = os.path.join(stage, name + ".docx")
        save_fragment(src["paper"], docs, els, path)
        pieces.append(els)
        outs.append(os.path.join(stage, name + ".png"))
        tiny = sum(tiny_images(e) for e in els)
        if tiny:
            warnings.append(f"{name} 里还有 {tiny} 个字图（被换成小图片的字），请看图核对")
        return bank_rel(path), bank_rel(outs[-1])

    for g in groups:
        if not g.questions:
            continue
        first = g.nos[0]
        key = f"G{first:02d}"
        rec = {"key": str(first), "nos": g.nos, "section": g.section, "score": g.score, "suggest": g.suggest(),
               "material_text": g.material_text, "questions": []}
        all_els = g.material + [e for q in g.questions for e in q.elements]
        rec["fragment"], rec["image"] = add(all_els, key)
        if g.material:
            rec["material_fragment"], rec["material_image"] = add(g.material, key + "-M")
        for q in g.questions:
            qr = {"no": q.no, "text": q.text, "answer": q.answer}
            if len(g.questions) > 1 or g.material:
                qr["fragment"], qr["image"] = add(q.elements, f"Q{q.no:02d}")
            else:
                qr["fragment"], qr["image"] = rec["fragment"], rec["image"]
            if "[图]" in q.answer:
                warnings.append(f"第 {q.no} 题答案里有字图（[图]），需要手工补字")
            if not q.answer and kind == "jx" and rec["suggest"] != "作文":
                warnings.append(f"第 {q.no} 题没有答案")
            rec["questions"].append(qr)
        recs.append(rec)

    render_docx = os.path.join(stage, "_render.docx")
    render_pdf = os.path.join(stage, "_render.pdf")
    build_render_doc(src["paper"], docs, pieces, render_docx)
    wps.to_pdf(render_docx, render_pdf)
    crop_by_markers(render_pdf, [marker(i) for i in range(len(pieces))], outs, zoom=CONFIG.get("render_zoom", 2.0))
    return recs, warnings, diffs


# ---------------------------------------------------------------- 输出

def table(info, kind, recs, warnings, diffs):
    lines = [f"== {info['试卷编号']}（{kind}）{info['文件夹']}"]
    lines += [f"   ! {w}" for w in warnings]
    for o, a in diffs:
        lines.append(f"   ~ 原卷：{o[:60]}\n     解析：{a[:60]}")
    for r in recs:
        lines.append(f"  [{r['suggest']}] 第{r['key']}组 {r['section'][:30]}（{r['score']}分） 材料：{r['material_text'][:40]!r}")
        for q in r["questions"]:
            t = re.sub(r"^\s*\d+\s*[.．、]\s*", "", q["text"]).replace("\n", " ")
            lines.append(f"      {q['no']:>2}. {t[:50]}  →  {q['answer'][:40]!r}")
    return "\n".join(lines)


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser()
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--force", action="store_true", help="已处理或已在暂存区的也重新切")
    args = ap.parse_args()

    done = processed_papers()
    items = []
    for folder in collect(args.paths):
        kind, src = sources(folder)
        if not kind:
            print(f"跳过（没有 docx/pdf）：{folder}")
            continue
        info = paper_info(folder)
        main_file = src.get("paper") or src.get("answer")
        items.append((KIND_ORDER[kind], folder, kind, src, info, fingerprint(doc_text(main_file))))

    # 同一套卷只处理一份：精品解析 > PDF > 原版
    kept = []
    for _, folder, kind, src, info, fp in sorted(items, key=lambda x: x[0]):
        dup = next((k for k in kept if overlap(fp, k[5]) >= PAPER_DUP), None)
        if dup:
            print(f"跳过重复卷：{info['文件夹']}（与 {dup[4]['文件夹']} 是同一套，{int(overlap(fp, dup[5]) * 100)}%）")
            continue
        kept.append((None, folder, kind, src, info, fp))

    with WPS() as wps:
        for _, folder, kind, src, info, fp in kept:
            pid = info["试卷编号"]
            stage = os.path.join(STAGING_DIR, pid)
            if pid in done and not args.force:
                print(f"已入库，跳过：{pid}")
                continue
            if os.path.exists(os.path.join(stage, "pending.json")) and not args.force:
                print(f"暂存区已有，跳过：{pid}（重新切用 --force）")
                continue
            if os.path.isdir(stage):
                for f in os.listdir(stage):
                    if f != "classify.json":
                        p = os.path.join(stage, f)
                        shutil.rmtree(p) if os.path.isdir(p) else os.remove(p)
            os.makedirs(stage, exist_ok=True)
            if kind == "pdf":
                try:
                    from pdfsrc import extract_pdf
                except ImportError:
                    print(f"PDF 支持未完成，跳过：{pid}")
                    shutil.rmtree(stage)
                    continue
                recs, warnings, diffs = extract_pdf(info, src, stage)
            else:
                recs, warnings, diffs = extract_docx(info, kind, src, stage, wps)
            pending = {"paper": info, "kind": kind, "sources": {k: v and os.path.basename(v) for k, v in src.items()},
                       "sha1": {k: sha1_of(v) for k, v in src.items() if v}, "groups": recs, "warnings": warnings,
                       "diffs": diffs}
            with open(os.path.join(stage, "pending.json"), "w", encoding="utf-8") as f:
                json.dump(pending, f, ensure_ascii=False, indent=1)
            t = table(info, kind, recs, warnings, diffs)
            with open(os.path.join(stage, "table.txt"), "w", encoding="utf-8") as f:
                f.write(t + "\n")
            print(t)


if __name__ == "__main__":
    main()
