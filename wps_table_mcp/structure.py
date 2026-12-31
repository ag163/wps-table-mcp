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
from .grid import TOTAL, addr, box, errors, extent, few, formula_grid, grid, new_errors, runs, span
from .registry import Path_, Sheet, tool
from .values import TableError, a1, col_name, from_wps, parse_range

NAME = re.compile(r"[^\W\d][\w.\\]*|\\[\w.\\]*")


def check_label(wb, name, used=(), only=None):
    """名称和超级表名用同一套规矩。only 是「只在这张表里有效」的表名，它可以和全文件的名称同名。"""
    if not NAME.fullmatch(name) or len(name) > 200 or re.fullmatch(r"[A-Za-z]{1,3}\d+|[RrCc]|[Rr]\d*[Cc]\d*", name):
        raise TableError(f"名字不合规：{name}（以文字或下划线开头，不能有空格和标点，不能像 A1 这样的格子名）")
    taken = {str(n.Name).split("!")[-1].lower() for n in wb.Names if scope_of(n.Name) == only} | {lo.Name.lower() for w in wb.Worksheets for lo in w.ListObjects}
    if name.lower() in taken - {u.lower() for u in used}:
        raise TableError(f"已经有叫「{name}」的名称或超级表")


def scope_of(name):
    """'支 出'!金额 → 支 出；全文件有效的名称返回 None"""
    head, _, _ = str(name).rpartition("!")
    return head.strip("'").replace("''", "'") or None


# ---------- 超级表 ----------

def find_table(ws, table):
    found = [lo for lo in ws.ListObjects if lo.Name == table]
    if not found:
        raise TableError(f"没有叫「{table}」的超级表。这张表里有：{'、'.join(lo.Name for lo in ws.ListObjects) or '没有超级表'}")
    return found[0]


def table_area(ws, range_, but=None):
    """超级表能不能用这块区域；能就返回 (行1, 列1, 行2, 列2, 标题)。"""
    last_r, last_c = extent(ws)
    r1, c1, r2, c2 = parse_range(range_, last_r, last_c)
    r2, c2 = min(r2, last_r), min(c2, last_c)
    if r2 <= r1:
        raise TableError("区域要包含标题行和至少一行数据")
    if m := span(ws, r1, c1, r2, c2, "merge", 5):
        raise TableError(f"区域里有合并单元格（{'、'.join(map(addr, m))}），超级表不支持，请先整理。")
    vals = grid(box(ws, r1, c1, r2, c2))
    head = vals[0]
    if bad := [col_name(c1 + i) for i, h in enumerate(head) if not isinstance(h, str) or not h.strip()]:
        raise TableError(f"{'、'.join(bad)} 列的标题是空的或是数字，WPS 会擅自改掉，请先写成文字标题。")
    if dup := [h for h, n in Counter(h.strip().lower() for h in head).items() if n > 1]:
        raise TableError(f"标题重复：{'、'.join(dup)}，请先改成不一样的名字。")
    if t := [r1 + i for i, row in enumerate(vals) if i and any(isinstance(v, str) and TOTAL.search(v) for v in row)]:
        raise TableError(f"第 {'、'.join(runs(t))} 行像是合计行，不能算进超级表。请把 range 缩到不含合计行。")
    for lo in ws.ListObjects:
        x = lo.Range
        if lo.Name != but and x.Row <= r2 and x.Row + x.Rows.Count > r1 and x.Column <= c2 and x.Column + x.Columns.Count > c1:
            raise TableError(f"这里已经有超级表「{lo.Name}」")
    return r1, c1, r2, c2, head


@tool("write")
def make_table(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="连标题行，不含合计行，如 A3:H50")],
               name: Annotated[str, Field(description="超级表的名字，如 支出表；公式里可以写 支出表[金额]")],
               style: Annotated[str, Field(description="外观，如 TableStyleMedium2、TableStyleLight9；写空字符串保留原来的样子")] = "TableStyleMedium2") -> dict:
    """把一块数据变成超级表（隔行变色、自带筛选、加行自动扩展）。内容和公式不变。"""
    b, ws = ctx.sheet(path, sheet, True)
    check_label(b.wb, name)
    r1, c1, r2, c2, head = table_area(ws, range)
    area = box(ws, r1, c1, r2, c2)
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


def leaving(wb, lo, x, r2, c1, c2):
    """改范围后，被移出去的行里的本行公式、用到被移出去的列的公式。"""
    out = []
    top, le, bo, ri = x.Row, x.Column, x.Row + x.Rows.Count - 1, x.Column + x.Columns.Count - 1
    heads = grid(lo.HeaderRowRange)[0]
    lost = [str(h) for i, h in enumerate(heads) if not c1 <= le + i <= c2]
    for w in wb.Worksheets:
        inside, wn = w.Name == lo.Parent.Name, w.Name
        _, fs = formula_grid(w)
        for r, row in enumerate(fs, 1):
            for c, f in enumerate(row, 1):
                if not f or "[" not in f:
                    continue
                mine = inside and top < r <= bo and le <= c <= ri
                if not mine and not re.search(rf"(?<![\w.]){re.escape(lo.Name)}\[", f, re.I):
                    continue
                goes = mine and not (r <= r2 and c1 <= c <= c2) and re.search(r"\[@|#This Row", f, re.I)
                if goes or any(re.search(rf"\[@?{re.escape(h)}\]", f, re.I) for h in lost):
                    out.append(f"{wn}!{a1(r, c)} {f}")
    return out


def style_of(lo):
    s = lo.TableStyle
    return str(getattr(s, "Name", s) or "")


@tool("write")
def change_table(ctx, path: Path_, sheet: Sheet, table: Annotated[str, Field(description="超级表名，inspect_sheet 会列出来")],
                 range: Annotated[str | None, Field(description="改成管哪块区域，连标题行，不含合计行；标题要还在原来那一行")] = None,
                 new_name: Annotated[str | None, Field(description="改名，公式里的表名会跟着变")] = None,
                 style: Annotated[str | None, Field(description='外观，如 TableStyleMedium2；写 "" 去掉外观')] = None,
                 banded_rows: Annotated[bool | None, Field(description="隔行变色")] = None, banded_columns: Annotated[bool | None, Field(description="隔列变色")] = None,
                 bold_first_column: bool | None = None, bold_last_column: bool | None = None) -> dict:
    """修改已有的超级表：范围、名字、外观。格子里的内容和公式不变，范围外的内容也留着。"""
    b, ws = ctx.sheet(path, sheet, True)
    lo = find_table(ws, table)
    flags = {"ShowTableStyleRowStripes": banded_rows, "ShowTableStyleColumnStripes": banded_columns, "ShowTableStyleFirstColumn": bold_first_column, "ShowTableStyleLastColumn": bold_last_column}
    if range is None and new_name is None and style is None and all(v is None for v in flags.values()):
        raise TableError("没有写要改什么")
    if new_name:
        check_label(b.wb, new_name, [table])
    if range:
        r1, c1, r2, c2, head = table_area(ws, range, table)
        x = lo.Range
        if r1 != x.Row or c1 > x.Column + x.Columns.Count - 1 or c2 < x.Column:
            raise TableError(f"超级表现在是 {x.Address.replace('$', '')}，新范围的标题要还在第 {x.Row} 行，而且要和原来的有重叠。")
        if lo.ShowTotals:
            raise TableError("这个超级表开着自带的汇总行，请先在 WPS 里关掉汇总行再改范围")
        if lo.ShowAutoFilter and lo.AutoFilter.FilterMode:
            raise TableError("超级表正在筛选，请先用 filter_range 取消（conditions 写 []）")
        left = leaving(b.wb, lo, x, r2, c1, c2)
        if left:
            raise TableError(f"这样改会让公式出错，没有动：{'、'.join(few(left, 10))}。请先把这些公式改成普通的格子写法（如 =C6/D6），或 remove_table 后重新建。")
    ctx.begin(b)
    restored = []
    if range:
        before = {w.Name: formula_grid(w) for w in b.wb.Worksheets}
        texts = {w.Name: grid(box(w, 1, 1, *extent(w)), "Formula") for w in b.wb.Worksheets}
        lo.Resize(box(ws, r1, c1, r2, c2))
        for w in b.wb.Worksheets:  # WPS 会顺手把旁边正好等于旧范围的合计公式也改掉，这里改回来
            wn = w.Name
            now = grid(box(w, 1, 1, len(texts[wn]), len(texts[wn][0])), "Formula")
            for i, (x, y) in enumerate(zip(texts[wn], now), 1):
                for j, (old, new) in enumerate(zip(x, y), 1):
                    if old != new:
                        v = before[wn][0][i - 1][j - 1]
                        w.Range(a1(i, j)).Formula = old if before[wn][1][i - 1][j - 1] else "'" + v if isinstance(v, str) else v
                        restored.append(f"{wn}!{a1(i, j)} {old}")
        ctx.calc()
        same = all(formula_grid(w)[1] == before[w.Name][1] for w in b.wb.Worksheets)
        moved = [f"{w.Name}!{a1(i, j)}" for w in b.wb.Worksheets for i, (x, y, f) in enumerate(zip(before[w.Name][0], formula_grid(w)[0], before[w.Name][1]), 1)
                 for j, (p, q, g) in enumerate(zip(x, y, f), 1) if p != q and not g]
        if not same or moved or lo.Range.Address != box(ws, r1, c1, r2, c2).Address:
            raise TableError("改范围后内容或公式变了，请 close_book(discard=true) 放弃这次改动。")
    if style is not None:
        lo.TableStyle = style
        if style and style_of(lo) != style:
            raise TableError(f"没有「{style}」这个外观，如 TableStyleMedium2、TableStyleLight9")
    for k, v in flags.items():
        if v is not None:
            setattr(lo, k, v)
    if new_name:
        lo.Name = new_name
        ctx.calc()
    out = {"table": lo.Name, "range": lo.Range.Address.replace("$", ""), "style": style_of(lo) or "没有"}
    if range and (used := users(b.wb, table if not new_name else new_name, "[")):
        out["used_by"] = {"note": "这些公式用了这个超级表，范围变了结果也会变", "cells": few(used, 10)}
    if restored:
        out["kept_formulas"] = {"note": "WPS 想顺手改掉这些普通公式的范围，已经保持原样；要不要包进新行请自己决定", "cells": few(restored, 10)}
    return out | {"unsaved": True}


@tool("write")
def remove_table(ctx, path: Path_, sheet: Sheet, table: Annotated[str, Field(description="超级表名，inspect_sheet 会列出来")],
                 delete_data: Annotated[bool, Field(description="true 连里面的内容和格式一起清空；用户明确要求时才用")] = False) -> dict:
    """把超级表变回普通区域，内容不动；公式里的 支出表[金额] 会换成普通的格子范围。"""
    b, ws = ctx.sheet(path, sheet, True)
    lo = find_table(ws, table)
    area = lo.Range.Address
    before = grid(ws.UsedRange)
    ctx.begin(b)
    lo.Unlist()
    ctx.calc()
    if grid(ws.UsedRange) != before:
        raise TableError("去掉超级表后结果变了，请 close_book(discard=true) 放弃这次改动。")
    out = {"removed": table, "range": area.replace("$", "")}
    if delete_data:
        gone, bad = [[from_wps(v) for v in row] for row in grid(ws.Range(area))], errors(b.wb)
        ws.Range(area).Clear()
        ctx.calc()
        out |= {"deleted_rows": len(gone), "deleted_content": few(gone, 20), "note": "格子清空了，下面的行没有往上挪"}
        if e := new_errors(bad, errors(b.wb)):
            out["new_errors"] = e
    return out | {"unsaved": True}


def tables(ws) -> list[dict]:
    return [{"name": lo.Name, "range": lo.Range.Address.replace("$", ""), "style": style_of(lo)} for lo in ws.ListObjects]


# ---------- 名称 ----------

def names(wb) -> dict[str, str]:
    return {n.Name: str(n.RefersTo).lstrip("=") for n in wb.Names if n.Visible}


def users(wb, name, tail="") -> list[str]:
    """哪些公式用到了这个名字。名称可以写成 支出!金额（只在那张表里有效）；tail="[" 时找超级表名。"""
    own, short = scope_of(name), name.rpartition("!")[2]
    pat = re.compile(rf"(?<![\w.\\]){re.escape(short)}" + (r"\[" if tail else r"(?![\w.\\(!\[])"), re.I)
    prefix = re.compile(r"(?:'((?:[^']|'')+)'|([^\s!'\"(),+\-*/&=<>^:;{}]+))!$")
    local = {scope_of(n.Name) for n in wb.Names if scope_of(n.Name) and str(n.Name).rpartition("!")[2].lower() == short.lower()}
    out = []
    for w in wb.Worksheets:
        wn = w.Name
        _, fs = formula_grid(w)
        for r, row in enumerate(fs, 1):
            for c, f in enumerate(row, 1):
                if not f:
                    continue
                g = re.sub(r'"[^"]*"', lambda m: " " * len(m[0]), f)
                for m in pat.finditer(g):
                    p = prefix.search(g[:m.start()])
                    at = (p[1] or p[2]).replace("''", "'") if p else None
                    if (at or wn) == own if own else at is None and wn not in local or at is not None and at not in local:
                        out.append(f"{wn}!{a1(r, c)}")
                        break
    return out


def find_name(wb, name):
    """按名字找名称；支出!金额、'支 出'!金额 都认。"""
    own, short = scope_of(name), name.rpartition("!")[2].lower()
    return next((n for n in wb.Names if scope_of(n.Name) == own and str(n.Name).rpartition("!")[2].lower() == short), None)


def add_name(wb, name, ref):
    """新建全文件的名称。当前表有同名的本表名称时，WPS 会去改那个而不是新建，所以先用临时名建好再改名。"""
    temp = next(t for t in (f"临时名_{i}" for i in _rows(1000)) if not find_name(wb, t))
    wb.Names.Add(temp, ref)
    find_name(wb, temp).Name = name


@tool("write")
def name_range(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="如 B4:B50")],
               name: Annotated[str, Field(description="名字，如 支出金额；公式里可以写 =SUM(支出金额)")],
               replace: Annotated[bool, Field(description="名字已存在时改成指向这里")] = False,
               only_this_sheet: Annotated[bool, Field(description="true 时名字只在这张工作表里有效，不同的表可以各有一个同名的；别的表要写 表名!名字")] = False) -> dict:
    """给一块区域起名，公式里用名字代替格子范围。已有的名字在 open_book 里能看到。"""
    b, ws = ctx.sheet(path, sheet)
    ctx.writable(b)
    r1, c1, r2, c2 = parse_range(range, *extent(ws))
    full = "'" + sheet.replace("'", "''") + "'!" + name if only_this_sheet else name
    have = find_name(b.wb, full)
    old = str(have.RefersTo).lstrip("=") if have else None
    if old and not replace:
        raise TableError(f"「{name}」已经指向 {old}。要改成新区域请用 replace=true。")
    check_label(b.wb, name, [name] if old else [], sheet if only_this_sheet else None)
    ref = "='" + sheet.replace("'", "''") + "'!" + box(ws, r1, c1, r2, c2).Address
    ctx.begin(b)
    if old:
        have.RefersTo = ref
    else:
        if only_this_sheet:
            ws.Names.Add(name, ref)
        else:
            add_name(b.wb, name, ref)
    ctx.calc()
    have = find_name(b.wb, full)
    got = str(have.RefersToRange.Address) if have else None
    if got != box(ws, r1, c1, r2, c2).Address:
        raise TableError("名称没有设对，请 close_book(discard=true) 放弃这次改动。")
    return {"name": have.Name, "refers_to": f"{sheet}!{addr((r1, c1, r2, c2))}"} | ({"was": old, "used_by": few(users(b.wb, full))} if old else {}) | {"unsaved": True}


@tool("write")
def delete_name(ctx, path: Path_, name: Annotated[str, Field(description="照 open_book 里列出的写；只在某张表有效的写成 表名!名字")], force: Annotated[bool, Field(description="还有公式在用时也删")] = False) -> dict:
    """删除名称，格子内容不动。还有公式在用时先拒绝，删了它们会变成 #NAME?。"""
    b = ctx.book(path)
    ctx.writable(b)
    n = find_name(b.wb, name)
    if not n or not n.Visible:
        raise TableError(f"没有叫「{name}」的名称。现有：{'、'.join(names(b.wb)) or '一个都没有'}")
    was = str(n.RefersTo).lstrip("=")
    used = users(b.wb, name)
    if used and not force:
        raise TableError(f"还有公式在用「{name}」：{'、'.join(few(used, 10))}。确定要删请用 force=true。")
    ctx.begin(b)
    n.Delete()
    ctx.calc()
    return {"deleted": name, "was": was, "broken_formulas": few(used), "unsaved": True}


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
