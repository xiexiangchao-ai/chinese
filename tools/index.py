"""索引表 题库索引.xlsx 的读写。题库的权威数据都在这张表里。

工作表：
  题库        一行是一个材料组（古文、现代文：文章连同全部小题）或一道小题（其他）。
              用户可以在 Excel 里直接改类别、标签、篇目、答案；读取时按表头名取列，调整列顺序、删行都不影响。
  已处理试卷  extract 据此跳过已处理过的试卷。
"""
import datetime
import os

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from common import INDEX_PATH

QUESTION_SHEET = "题库"
PAPER_SHEET = "已处理试卷"

Q_COLUMNS = ["编号", "类别", "题型标签", "篇目", "课内外", "学校", "原题号", "答案", "材料编号", "原大题", "分值",
             "题干摘要", "学年", "考试类型", "年级", "学期", "来源试卷", "片段文件", "预览图", "入库日期"]
PAPER_COLUMNS = ["试卷编号", "来源类型", "文件名", "SHA1", "组数", "入库行数", "未入库", "处理日期"]

WIDTHS = {"编号": 30, "题型标签": 22, "篇目": 26, "学校": 12, "答案": 50, "材料编号": 26, "原大题": 26,
          "题干摘要": 50, "来源试卷": 40, "片段文件": 40, "预览图": 40, "试卷编号": 26, "文件名": 50, "SHA1": 42,
          "未入库": 30}
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")


class IndexLocked(Exception):
    pass


def check_writable(path=INDEX_PATH):
    """文件被 Excel / WPS 打开时会被锁住，提前报错而不是写到一半失败。"""
    lock = os.path.join(os.path.dirname(path), "~$" + os.path.basename(path))
    if os.path.exists(lock):
        raise IndexLocked(f"索引表正被打开（发现 {lock}），请先在 Excel/WPS 里关闭 {path}")
    if os.path.exists(path):
        try:
            with open(path, "r+b"):
                pass
        except PermissionError:
            raise IndexLocked(f"索引表被占用，请先关闭 {path}")


def _style_header(ws, cols):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=1, column=i, value=c)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = WIDTHS.get(c, 9)
    ws.freeze_panes = "B2"


def _headers(ws):
    return [c.value for c in ws[1]]


def _col(ws):
    return {h: i + 1 for i, h in enumerate(_headers(ws)) if h}


def _ensure_column(ws, name):
    headers = _headers(ws)
    if name in headers:
        return headers.index(name) + 1
    c = len(headers) + 1
    cell = ws.cell(row=1, column=c, value=name)
    cell.font = Font(bold=True)
    cell.fill = HEADER_FILL
    ws.column_dimensions[get_column_letter(c)].width = WIDTHS.get(name, 9)
    return c


def _open(path=INDEX_PATH):
    if os.path.exists(path):
        return openpyxl.load_workbook(path)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    _style_header(wb.create_sheet(QUESTION_SHEET), Q_COLUMNS)
    _style_header(wb.create_sheet(PAPER_SHEET), PAPER_COLUMNS)
    return wb


def _save(wb, path):
    ws = wb[QUESTION_SHEET]
    ws.auto_filter.ref = ws.dimensions
    col = _col(ws)
    for name in ("答案", "题干摘要"):
        if name in col:
            for r in range(2, ws.max_row + 1):
                ws.cell(row=r, column=col[name]).alignment = Alignment(wrap_text=True, vertical="top")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)


def read_sheet(sheet=QUESTION_SHEET, path=INDEX_PATH):
    if not os.path.exists(path):
        return []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = []
    if sheet in wb.sheetnames:
        rows = wb[sheet].iter_rows(values_only=True)
        headers = list(next(rows, []))
        for r in rows:
            if r and not all(v in (None, "") for v in r):
                out.append({h: v for h, v in zip(headers, r) if h})
    wb.close()
    return out


def read_rows(path=INDEX_PATH):
    return [r for r in read_sheet(QUESTION_SHEET, path) if r.get("编号")]


def processed_papers(path=INDEX_PATH):
    return {str(r.get("试卷编号")): r for r in read_sheet(PAPER_SHEET, path)}


def append_rows(rows, paper=None, path=INDEX_PATH):
    """追加一份试卷的全部行和一条「已处理试卷」记录。"""
    check_writable(path)
    wb = _open(path)
    ws = wb[QUESTION_SHEET]
    for row in rows:
        for k in row:
            _ensure_column(ws, k)
        col = _col(ws)
        r = ws.max_row + 1
        for h, v in row.items():
            if v not in (None, ""):
                ws.cell(row=r, column=col[h], value=v)
    if paper:
        pws = wb[PAPER_SHEET]
        pcol = _col(pws)
        r = pws.max_row + 1
        for h, v in paper.items():
            if h in pcol:
                pws.cell(row=r, column=pcol[h], value=v)
    _save(wb, path)


def update_rows(changes, path=INDEX_PATH):
    """原地修改：changes = {编号: {列名: 新值}}。返回找不到的编号。"""
    check_writable(path)
    wb = _open(path)
    ws = wb[QUESTION_SHEET]
    for k in {k for c in changes.values() for k in c}:
        _ensure_column(ws, k)
    col = _col(ws)
    found = set()
    for r in range(2, ws.max_row + 1):
        key = str(ws.cell(row=r, column=col["编号"]).value or "")
        if key in changes:
            found.add(key)
            for k, v in changes[key].items():
                ws.cell(row=r, column=col[k]).value = v
    _save(wb, path)
    return sorted(set(changes) - found)


def remove_paper(paper_id, path=INDEX_PATH):
    """撤销一份试卷的入库：删除它的所有行和「已处理试卷」记录，返回被删除的编号。"""
    check_writable(path)
    wb = _open(path)
    removed = []
    for sheet, key in ((QUESTION_SHEET, "编号"), (PAPER_SHEET, "试卷编号")):
        ws = wb[sheet]
        k = _col(ws)[key]
        for r in range(ws.max_row, 1, -1):
            v = str(ws.cell(row=r, column=k).value or "")
            if v == paper_id or v.startswith(paper_id + "-"):
                if sheet == QUESTION_SHEET:
                    removed.append(v)
                ws.delete_rows(r)
    _save(wb, path)
    return removed


def today():
    return datetime.date.today().isoformat()
