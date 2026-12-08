"""公共配置与路径。"""
import json
import os
import sys

TOOLS_DIR = os.path.dirname(os.path.abspath(__file__))

with open(os.path.join(TOOLS_DIR, "config.json"), encoding="utf-8") as f:
    CONFIG = json.load(f)

ROOT_DIR = os.path.dirname(TOOLS_DIR)  # 各学期目录（六年级第一学期……）的上级


def _resolve_term_dir():
    """当前用哪个学期目录的题库，按以下顺序确定：
    1. 命令行 --bank <学期目录>（在这里从 sys.argv 里取走，各脚本不用再处理）
    2. 环境变量 CN_BANK
    3. 命令行里的路径位于某个学期目录下，例如 extract.py ../六年级第一学期/期末
    4. config.json 的 default_bank
    """
    argv = sys.argv
    for i, a in enumerate(argv[1:], 1):
        if a == "--bank" and i + 1 < len(argv):
            name = argv[i + 1]
            del argv[i:i + 2]
            return os.path.join(ROOT_DIR, name)
        if a.startswith("--bank="):
            del argv[i]
            return os.path.join(ROOT_DIR, a.split("=", 1)[1])
    if os.environ.get("CN_BANK"):
        return os.path.join(ROOT_DIR, os.environ["CN_BANK"])
    for a in argv[1:]:
        if a.startswith("-"):
            continue
        try:
            top = os.path.relpath(os.path.abspath(a), ROOT_DIR).replace("\\", "/").split("/")[0]
        except ValueError:
            continue
        if top not in ("..", ".", "tools") and os.path.isdir(os.path.join(ROOT_DIR, top)):
            return os.path.join(ROOT_DIR, top)
    return os.path.join(ROOT_DIR, CONFIG["default_bank"])


TERM_DIR = _resolve_term_dir()
TERM_NAME = os.path.basename(os.path.normpath(TERM_DIR))
if not os.path.isdir(TERM_DIR):
    sys.stderr.reconfigure(encoding="utf-8")
    raise SystemExit(f"学期目录不存在：{TERM_DIR}（--bank 写学期目录名，例如 --bank 六年级第一学期）")
BANK_DIR = os.path.join(TERM_DIR, CONFIG.get("bank_name", "题库"))
INDEX_PATH = os.path.join(BANK_DIR, CONFIG["index_file"])
BLOCKS_DIR = os.path.join(BANK_DIR, "blocks")
STAGING_DIR = os.path.join(BANK_DIR, "staging")
OUTPUT_DIR = os.path.join(BANK_DIR, "output")
TAGS_PATH = os.path.join(TOOLS_DIR, "tags.json")

CATEGORIES = ("古文", "现代文", "其他")


def utf8_stdout():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass


def load_tags():
    """题型标签词表（只用于“其他”类）：{"标签": "说明"}。"""
    with open(TAGS_PATH, encoding="utf-8") as f:
        return json.load(f)["tags"]


def bank_rel(path):
    return os.path.relpath(path, BANK_DIR).replace("\\", "/")


def bank_abs(rel):
    return os.path.normpath(os.path.join(BANK_DIR, rel))
