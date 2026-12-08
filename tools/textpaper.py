"""由一份手工编排的整卷文字稿（textdoc 标记）生成 docx，并用 WPS 渲染成 PDF 和逐页 PNG 供检查。

用于需要改写题干、合并去重的专项卷（如文言文专项）：题目和答案都写在 .txt 里，
改了 .txt 重新运行即可。文字稿里用 ⇥ 代替制表符（并排的选项、两栏小题）。
插图写成 {{图:相对文字稿的路径|宽度厘米}}，如 {{图:img/人物关系图.png|14.6}}。

    python textpaper.py 题库/output/文言文专项.txt        # 生成同名 .docx / .pdf，PNG 放 _png/
"""
import argparse
import os
import re

from PIL import Image

from common import utf8_stdout
from render import WPS, pdf_pages_to_png
from textdoc import build_fragment, check_content

IMG_RE = re.compile(r"\{\{图:([^|}]+)\|([\d.]+)\}\}")


def resolve_images(content, base_dir):
    """把 {{图:路径|宽cm}} 换成 textdoc 的 {{图k}}，返回 (新内容, figures)。"""
    figures = []

    def sub(m):
        path = os.path.join(base_dir, m.group(1))
        if not os.path.exists(path):
            raise SystemExit(f"找不到图片：{path}")
        with Image.open(path) as im:
            w_px, h_px = im.size
        w = float(m.group(2)) * 28.35
        figures.append({"path": path, "w": w, "h": w * h_px / w_px})
        return "{{图%d}}" % len(figures)

    return IMG_RE.sub(sub, content), figures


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
    content, figures = resolve_images(content, os.path.dirname(spec))
    problems = check_content(content, len(figures))
    if problems:
        raise SystemExit("；".join(problems))
    build_fragment(content, figures, base + ".docx")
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
