"""超级表、给区域起名、页面预览图。"""

import os
import re
import struct
import tempfile
import zlib
from collections import Counter
from typing import Annotated

from pydantic import Field

from .engine import norm
from .grid import TOTAL, addr, box, extent, few, formula_grid, grid, runs, span
from .registry import Path_, Sheet, tool
from .values import TableError, a1, col_name, parse_range

NAME = re.compile(r"[^\W\d][\w.\\]*|\\[\w.\\]*")


def check_label(wb, name, used=()):
    """名称和超级表名用同一套规矩。"""
    if not NAME.fullmatch(name) or len(name) > 200 or re.fullmatch(r"[A-Za-z]{1,3}\d+|[RrCc]|[Rr]\d*[Cc]\d*", name):
        raise TableError(f"名字不合规：{name}（以文字或下划线开头，不能有空格和标点，不能像 A1 这样的格子名）")
    taken = {str(n.Name).split("!")[-1].lower() for n in wb.Names} | {lo.Name.lower() for w in wb.Worksheets for lo in w.ListObjects}
    if name.lower() in taken - {u.lower() for u in used}:
        raise TableError(f"已经有叫「{name}」的名称或超级表")


# ---------- 超级表 ----------

@tool("write")
def make_table(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="连标题行，不含合计行，如 A3:H50")],
               name: Annotated[str, Field(description="超级表的名字，如 支出表；公式里可以写 支出表[金额]")],
               style: Annotated[str, Field(description="外观，如 TableStyleMedium2、TableStyleLight9；写空字符串保留原来的样子")] = "TableStyleMedium2") -> dict:
    """把一块数据变成超级表（隔行变色、自带筛选、加行自动扩展）。内容和公式不变。"""
    b, ws = ctx.sheet(path, sheet, True)
    last_r, last_c = extent(ws)
    r1, c1, r2, c2 = parse_range(range, last_r, last_c)
    r2, c2 = min(r2, last_r), min(c2, last_c)
    if r2 <= r1:
        raise TableError("区域要包含标题行和至少一行数据")
    check_label(b.wb, name)
    area = box(ws, r1, c1, r2, c2)
    if m := span(ws, r1, c1, r2, c2, "merge", 5):
        raise TableError(f"区域里有合并单元格（{'、'.join(map(addr, m))}），超级表不支持，请先整理。")
    vals = grid(area)
    head = vals[0]
    if bad := [col_name(c1 + i) for i, h in enumerate(head) if not isinstance(h, str) or not h.strip()]:
        raise TableError(f"{'、'.join(bad)} 列的标题是空的或是数字，WPS 会擅自改掉，请先写成文字标题。")
    if dup := [h for h, n in Counter(h.strip().lower() for h in head).items() if n > 1]:
        raise TableError(f"标题重复：{'、'.join(dup)}，请先改成不一样的名字。")
    if t := [r1 + i for i, row in enumerate(vals) if i and any(isinstance(v, str) and TOTAL.search(v) for v in row)]:
        raise TableError(f"第 {'、'.join(runs(t))} 行像是合计行，不能算进超级表。请把 range 缩到不含合计行。")
    for lo in ws.ListObjects:
        x = lo.Range
        if x.Row <= r2 and x.Row + x.Rows.Count > r1 and x.Column <= c2 and x.Column + x.Columns.Count > c1:
            raise TableError(f"这里已经有超级表「{lo.Name}」")
    if ws.AutoFilterMode:
        raise TableError("这张表设了筛选，请先用 filter_range 取消（conditions 写 []），超级表自带筛选。")
    before = formula_grid(ws)
    ctx.begin(b)
    lo = ws.ListObjects.Add(1, area, None, 1)
    try:
        lo.Name = name
        lo.TableStyle = style
        ctx.calc()
        if lo.Range.Address != area.Address or formula_grid(ws) != before:
            raise TableError("变成超级表后内容或位置变了，已撤回。")
    except BaseException:
        lo.Unlist()
        raise
    return {"table": name, "range": addr((r1, c1, r2, c2)), "columns": head, "check": "内容和公式都没变", "unsaved": True}


@tool("write")
def remove_table(ctx, path: Path_, sheet: Sheet, table: Annotated[str, Field(description="超级表名，inspect_sheet 会列出来")]) -> dict:
    """把超级表变回普通区域，内容不动；公式里的 支出表[金额] 会换成普通的格子范围。"""
    b, ws = ctx.sheet(path, sheet, True)
    found = [lo for lo in ws.ListObjects if lo.Name == table]
    if not found:
        raise TableError(f"没有叫「{table}」的超级表。这张表里有：{'、'.join(lo.Name for lo in ws.ListObjects) or '没有超级表'}")
    area = found[0].Range.Address.replace("$", "")
    before = grid(ws.UsedRange)
    ctx.begin(b)
    found[0].Unlist()
    ctx.calc()
    if grid(ws.UsedRange) != before:
        raise TableError("去掉超级表后结果变了，请 close_book(discard=true) 放弃这次改动。")
    return {"removed": table, "range": area, "unsaved": True}


def tables(ws) -> list[dict]:
    return [{"name": lo.Name, "range": lo.Range.Address.replace("$", "")} for lo in ws.ListObjects]


# ---------- 名称 ----------

def names(wb) -> dict[str, str]:
    return {n.Name: str(n.RefersTo).lstrip("=") for n in wb.Names if n.Visible}


def users(wb, name) -> list[str]:
    """哪些公式用到了这个名字"""
    pat = re.compile(rf"(?<![\w.\\!]){re.escape(name)}(?![\w.\\(!\[])", re.I)
    out = []
    for w in wb.Worksheets:
        wn = w.Name
        _, fs = formula_grid(w)
        out += [f"{wn}!{a1(r, c)}" for r, row in enumerate(fs, 1) for c, f in enumerate(row, 1) if f and pat.search(re.sub(r'"[^"]*"|\'[^\']*\'!', "", f))]
    return out


@tool("write")
def name_range(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="如 B4:B50")],
               name: Annotated[str, Field(description="名字，如 支出金额；公式里可以写 =SUM(支出金额)")],
               replace: Annotated[bool, Field(description="名字已存在时改成指向这里")] = False) -> dict:
    """给一块区域起名，公式里用名字代替格子范围。已有的名字在 open_book 里能看到。"""
    b, ws = ctx.sheet(path, sheet)
    ctx.writable(b)
    r1, c1, r2, c2 = parse_range(range, *extent(ws))
    old = {k.lower(): v for k, v in names(b.wb).items()}.get(name.lower())
    if old and not replace:
        raise TableError(f"「{name}」已经指向 {old}。要改成新区域请用 replace=true。")
    check_label(b.wb, name, [name] if old else [])
    ref = "='" + sheet.replace("'", "''") + "'!" + box(ws, r1, c1, r2, c2).Address
    ctx.begin(b)
    if old:
        b.wb.Names(name).RefersTo = ref
    else:
        b.wb.Names.Add(name, ref)
    ctx.calc()
    got = str(b.wb.Names(name).RefersToRange.Address)
    if got != box(ws, r1, c1, r2, c2).Address:
        raise TableError("名称没有设对，请 close_book(discard=true) 放弃这次改动。")
    return {"name": name, "refers_to": f"{sheet}!{addr((r1, c1, r2, c2))}"} | ({"was": old, "used_by": few(users(b.wb, name))} if old else {}) | {"unsaved": True}


@tool("write")
def delete_name(ctx, path: Path_, name: str, force: Annotated[bool, Field(description="还有公式在用时也删")] = False) -> dict:
    """删除名称，格子内容不动。还有公式在用时先拒绝，删了它们会变成 #NAME?。"""
    b = ctx.book(path)
    ctx.writable(b)
    have = names(b.wb)
    if name not in have:
        raise TableError(f"没有叫「{name}」的名称。现有：{'、'.join(have) or '一个都没有'}")
    used = users(b.wb, name)
    if used and not force:
        raise TableError(f"还有公式在用「{name}」：{'、'.join(few(used, 10))}。确定要删请用 force=true。")
    ctx.begin(b)
    b.wb.Names(name).Delete()
    ctx.calc()
    return {"deleted": name, "was": have[name], "broken_formulas": few(used), "unsaved": True}


# ---------- 预览 ----------

def png(width, height, stride, bgr) -> bytes:
    """把 BGR 点阵存成 PNG。"""
    rows = bytearray()
    for y in _rows(height):
        line = bytearray(bgr[y * stride:y * stride + width * 3])
        line[0::3], line[2::3] = line[2::3], line[0::3]
        rows += b"\0" + line

    def chunk(kind, body):
        return struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body))
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(bytes(rows), 6)) + chunk(b"IEND", b"")


_rows = range


@tool("read", 180)
def preview_page(ctx, path: Path_, sheet: Sheet, page: Annotated[int, Field(description="第几页", ge=1)] = 1,
                 image_path: Annotated[str | None, Field(description="同时存成 PNG；写完整路径")] = None) -> dict:
    """看一页打印出来的样子（直接返回图片），包括还没保存的改动。改完版式、图表、标色后用它检查。"""
    import pypdfium2
    dst = norm(image_path) if image_path else None
    if dst and (not dst.lower().endswith(".png") or os.path.exists(dst) or not os.path.isdir(os.path.dirname(dst))):
        raise TableError(f"图片请换一个还不存在的 .png 文件名，文件夹要已存在：{dst}")
    _, ws = ctx.sheet(path, sheet)
    if ws.Visible != -1:
        raise TableError(f"「{sheet}」是隐藏的工作表，打印不出来")
    if not any(v is not None for row in grid(ws.UsedRange) for v in row) and not ws.ChartObjects().Count:
        raise TableError(f"「{sheet}」是空的，没有可预览的内容")
    with tempfile.TemporaryDirectory(prefix="wps预览_", ignore_cleanup_errors=True) as d:
        pdf = os.path.join(d, "p.pdf")
        ws.ExportAsFixedFormat(0, pdf)
        doc = pypdfium2.PdfDocument(pdf)
        try:
            total = len(doc)
            if page > total:
                raise TableError(f"只有 {total} 页")
            size = doc[page - 1].get_size()
            bmp = doc[page - 1].render(scale=min(1400 / max(size), 2), rev_byteorder=False)
            data = png(bmp.width, bmp.height, bmp.stride, bytes(bmp.buffer)) if bmp.n_channels == 3 else None
        finally:
            doc.close()
    if not data:
        raise TableError("预览图没有生成成功")
    if dst:
        with open(dst, "xb") as fh:
            fh.write(data)
    return {"sheet": sheet, "page": page, "pages": total, "png": data} | ({"image": dst} if dst else {})
