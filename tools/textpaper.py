"""由一份手工编排的整卷文字稿（textdoc 标记）生成 docx，并用 WPS 渲染成 PDF 和逐页 PNG 供检查。

用于需要改写题干、合并去重的专项卷（如文言文专项）：题目和答案都写在 .txt 里，
改了 .txt 重新运行即可。文字稿里用 ⇥ 代替制表符（并排的选项、两栏小题）。

    python textpaper.py 题库/output/文言文专项.txt        # 生成同名 .docx / .pdf，PNG 放 _png/
"""
import argparse
import os

from common import utf8_stdout
from render import WPS, pdf_pages_to_png
from textdoc import build_fragment, check_content


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser()
    ap.add_argument("spec")
    ap.add_argument("--no-render", action="store_true")
    a = ap.parse_args()
    spec = os.path.abspath(a.spec)
    base = os.path.splitext(spec)[0]
    if os.path.exists(os.path.join(os.path.dirname(base), "~$" + os.path.basename(base) + ".docx")):
        raise SystemExit("docx 正在 WPS/Word 中打开，请先关闭")
    content = open(spec, encoding="utf-8").read().replace("⇥", "\t")
    problems = check_content(content, 0)
    if problems:
        raise SystemExit("；".join(problems))
    build_fragment(content, [], base + ".docx")
    print("已生成", base + ".docx")
    if a.no_render:
        return
    with WPS() as w:
        w.to_pdf(base + ".docx", base + ".pdf")
    png_dir = os.path.join(os.path.dirname(base), "_png")
    os.makedirs(png_dir, exist_ok=True)
    pdf_pages_to_png(base + ".pdf", png_dir, prefix=os.path.basename(base))
    print("已渲染", base + ".pdf", "→", png_dir)


if __name__ == "__main__":
    main()
