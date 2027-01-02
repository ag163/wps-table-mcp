"""打开、查看、写入、增删行列、排序、工作表、格式、保存。"""

import os
import re
import shutil
import tempfile
from collections import Counter
from datetime import datetime
from typing import Annotated, Any, Literal

from pydantic import Field

from .engine import norm
from .grid import (TOTAL, addr, box, check_name, column_of, errors, extent, few, formula_grid, grid, hidden_rows,
                   crosses, follows_other, keep_others, moved, new_errors, no_pivot, pieces, refs, rewrite, runs, set_formula, set_like, span, spills, stretch, titles, uses_sheet)
from .registry import Path_, Rng, Row, Sheet, tool
from .values import (ERRORS, TableError, a1, col_index, col_name, from_wps, is_id_column, parse_date, parse_number, parse_range, plain, to_cell)
from .layout import parts
from .structure import names, tables
from .view import dropdowns
from .visual import objects, pivots, source_text

_range = range  # 工具参数里也叫 range，留一个原来的
ABOVE = re.compile(r"(?<![!\w\]])R(?:\[-?\d+\]|\d+)?C(?:\[-?\d+\]|\d+)?:R\[-\d+\]C")  # 汇总上面各行的公式


OWN_ROW = re.compile(r"(?<![\w!\]])RC|!RC|\[@|#This Row|ROW\(\)", re.I)


def is_date_format(nf) -> bool:
    return isinstance(nf, str) and bool(re.search(r"[yd年月日]|h:|:s", re.sub(r'"[^"]*"|\[[^\]]*\]', "", nf), re.I))


# ---------- 打开与查看 ----------

def links(wb) -> list[str]:
    """引用到的别的文件。刚另存过的文件，WPS 会多报一个叫 #REF! 的，其实没有。"""
    return [x for x in wb.LinkSources(1) or () if x != "#REF!"]


def overview(b) -> dict:
    out = {"path": b.path, "read_only": b.read_only, "sheets": []}
    normal = {w.Name for w in b.wb.Worksheets}
    for ws in b.wb.Sheets:
        if ws.Name not in normal:
            out["sheets"].append({"name": ws.Name, "note": "图表页或老式宏表，不是工作表，看不了也改不了"})
            continue
        r, c = extent(ws)
        s = {"name": ws.Name, "size": f"{r}行×{c}列"}
        if ws.Visible != -1:
            s["hidden"] = True
        if ws.ProtectContents:
            s["protected"] = True
        out["sheets"].append(s)
    if found := links(b.wb):
        out["external_links"] = found
    if n := names(b.wb):
        out["names"] = n
    if b.macros:
        out["macros"] = "带宏，本服务不会运行它"
    if e := errors(b.wb):
        out["formula_errors"] = {k: few(v) for k, v in e.items()}
    return out


@tool()
def open_book(ctx, path: Path_, read_only: Annotated[bool, Field(description="只看不改时用；用户自己正开着这个文件时也要用")] = False) -> dict:
    """打开表格，列出有哪些工作表、外部链接、公式错误。处理任何表格都先调用它。"""
    return overview(ctx.book(path, read_only))


@tool("save")
def create_book(ctx, path: Path_, sheet: Annotated[str, Field(description="第一张工作表的名字")]) -> dict:
    """新建一个空白表格文件。文件已存在时会拒绝。"""
    return overview(ctx.create(path, sheet))


@tool()
def inspect_sheet(ctx, path: Path_, sheet: Sheet,
                  header_row: Annotated[int | None, Field(description="标题在第几行；不写就自动猜")] = None) -> dict:
    """体检一张工作表：有几块表、标题在哪几行、每列是什么内容、隐藏行列、合并单元格、公式错误、数字存成文本、合计漏行。改表之前先看一遍。"""
    b, ws = ctx.sheet(path, sheet)
    last_r, last_c = extent(ws)
    vals, fs = formula_grid(ws)
    shown = grid(box(ws, 1, 1, last_r, last_c), "Value")
    found = parts(vals, fs, ws, header_row and header_row - 1)

    def columns(p):
        cols, heads = {}, titles(ws, p.head + 1, p.left + 1, p.right + 1)
        for c, head in enumerate(heads, p.left):
            kinds, odd, texts = Counter(), [], []
            for r in range(p.head + 1, p.bottom + 1):
                v = vals[r][c]
                if v is None or v == "":
                    continue
                if fs[r][c]:
                    kinds["公式"] += 1
                elif isinstance(v, str):
                    kinds["文本"] += 1
                    texts.append(v)
                    if parse_number(v):
                        odd.append(a1(r + 1, c + 1))
                else:
                    kinds["日期" if isinstance(shown[r][c], datetime) else "数字"] += 1
            head = p.names.get(c) if head in (None, "") else from_wps(head, shown[p.head][c])
            if kinds or head or c in p.groups:
                cols[col_name(c + 1)] = {"title": head} | ({"group": p.groups[c]} if c in p.groups else {}) | dict(kinds)
                if odd and not is_id_column([head], texts):
                    cols[col_name(c + 1)]["数字存成文本"] = few(odd, 5)
        return ({"header_rows": f"{p.first + 1}-{p.head + 1}"} if p.first < p.head else {}) | {"columns": cols}

    main, *others = found
    out = {"sheet": sheet, "used": f"A1:{a1(last_r, last_c)}", "header_row": main.head + 1}
    if others:
        out["range"] = addr((main.first + 1, main.left + 1, main.bottom + 1, main.right + 1))
    out |= columns(main)
    if others:
        out["other_tables"] = [({"title": p.title} if p.title else {}) | {"range": addr((p.first + 1, p.left + 1, p.bottom + 1, p.right + 1)), "header_row": p.head + 1} | columns(p)
                               for p in others[:10]]
        if len(others) > 10:
            out["other_tables_more"] = f"还有 {len(others) - 10} 块：" + "、".join(few([addr((p.head + 1, p.left + 1, p.bottom + 1, p.right + 1)) for p in others[10:]], 20))
        out["note"] = "这张工作表里不止一块表，每块的范围和标题行分开看；排序、筛选、汇总时 range 只写要处理的那一块"
    if h := hidden_rows(ws, 1, last_r):
        out["hidden_rows"] = runs(h)
    if h := span(ws, 1, 1, 1, last_c, "col"):
        out["hidden_columns"] = [f"{col_name(t[1])}:{col_name(t[3])}" for t in h]
    if m := span(ws, 1, 1, last_r, last_c, "merge", 100):
        out["merged"] = few(map(addr, m), 40)
    if ws.AutoFilterMode:
        out["filter"] = ws.AutoFilter.Range.Address.replace("$", "") + ("（正在筛选）" if ws.FilterMode else "")
    if ws.ProtectContents:
        out["protected"] = True if box(ws, 1, 1, last_r, last_c).FormulaHidden is False else "保护时把公式藏起来了，有的格子其实是公式，这里只看得到结果"
    drops, limits = dropdowns(ws)
    if drops:
        out["dropdowns"] = drops
    if limits:
        out["input_limits"] = few([f"{v} {k}" for k, v in limits.items()])
    out |= objects(ws)
    if t := tables(ws):
        out["tables"] = t
    if e := errors(b.wb).get(sheet):
        out["formula_errors"] = few(e)
    if t := [a1(r + 1, c + 1) for r, row in enumerate(vals) for c, v in enumerate(row) if isinstance(v, str) and TOTAL.search(v)]:
        out["total_labels"] = few(t)
    missed = []
    for r, row in enumerate(fs):
        for c, f in enumerate(row):
            if not f or not re.match(r"=SUM\(", f, re.I):
                continue
            for name, _, c1, r2, c2, rng in refs(f, sheet):
                gap = [a1(k + 1, c + 1) for k in range(r2, r) if type(vals[k][c]) is float and not fs[k][c]]
                if rng and name == sheet and c1 == c2 == c + 1 and r2 < r and gap:
                    missed.append(f"{a1(r + 1, c + 1)} {f} 没算到 {'、'.join(gap[:5])}")
    if missed:
        out["totals_missing_rows"] = few(missed)
    return out


@tool()
def read_range(ctx, path: Path_, sheet: Sheet, range: Rng,
               formulas: Annotated[bool, Field(description="true 时公式格显示公式本身，否则显示算出来的值")] = False,
               max_cells: Annotated[int, Field(description="最多返回多少格", ge=1, le=20000)] = 4000) -> dict:
    """读一块区域。日期返回成 2026-12-29，隐藏行会标出来，没读完会写明从哪接着读。"""
    _, ws = ctx.sheet(path, sheet)
    last_r, last_c = extent(ws)
    r1, c1, r2, c2 = parse_range(range, last_r, last_c)
    end_r, c2 = min(r2, max(last_r, r1)), min(c2, max(last_c, c1))
    width = c2 - c1 + 1
    stop = min(end_r, r1 + max(max_cells // width, 1) - 1)
    rng = box(ws, r1, c1, stop, c2)
    vals, shown = grid(rng), grid(rng, "Value")
    fs = grid(rng, "Formula") if formulas else None
    rows = {}
    for i, row in enumerate(vals):
        line = [from_wps(v, shown[i][j]) for j, v in enumerate(row)]
        if fs:
            line = [f if isinstance(f, str) and f.startswith("=") and f != row[j] else line[j] for j, f in enumerate(fs[i])]
        while line and line[-1] is None:
            line.pop()
        if line:
            rows[r1 + i] = line
    out = {"range": f"{a1(r1, c1)}:{a1(stop, c2)}", "first_column": col_name(c1), "rows": rows}
    if h := hidden_rows(ws, r1, stop):
        out["hidden_rows"] = runs(h)
    if m := span(ws, r1, c1, stop, c2, "merge", 40):
        out["merged"] = few(map(addr, m), 40)
    if stop < end_r:
        out["truncated"] = f"还没读完，共到第 {end_r} 行，接着读 {a1(stop + 1, c1)}:{a1(end_r, c2)}"
    return out


# ---------- 写入 ----------

def blocks(cells) -> list[list[int]]:
    """把零散的格子拼成大块 [行1, 列1, 行2, 列2]，一块写一次。"""
    lines = {}
    for r, c in sorted(cells):
        segs = lines.setdefault(r, [])
        if segs and segs[-1][1] == c - 1:
            segs[-1][1] = c
        else:
            segs.append([c, c])
    out, live = [], {}
    for r, segs in lines.items():
        nxt = {}
        for a, z in segs:
            k = live.get((a, z))
            if k is not None and out[k][2] == r - 1 and r - out[k][0] < 5000:
                out[k][2] = r
            else:
                k = len(out)
                out.append([r, a, r, z])
            nxt[a, z] = k
        live = nxt
    return out


def by_piece(ws, parts):
    """正在筛选时，把跨着隐藏行的块再切开。"""
    if not parts:
        return parts
    cut = pieces(ws, min(p[0] for p in parts), max(p[2] for p in parts))
    if len(cut) == 1:
        return parts
    return [(max(t, x), le, min(bo, y), ri) for t, le, bo, ri in parts for x, y in cut if x <= bo and t <= y]


def same_format(ws, t, bo, c):
    """一列里数字格式相同的各段 (行1, 行2, 格式)"""
    stack = [(t, bo)]
    while stack:
        a, z = stack.pop()
        nf = box(ws, a, c, z, c).NumberFormat
        if nf or a == z:
            yield a, z, nf
        else:
            mid = (a + z) // 2
            stack += [(mid + 1, z), (a, mid)]


def left_out(b, ws, items, r1) -> list[str]:
    """接在数据下面直接写新行时，哪些公式、超级表只到上一行为止，没把新行算进去。"""
    nums = {c for (r, c), x in items.items() if r == r1 and x.kind in ("num", "formula")}
    if not nums or r1 < 3 or sum(w.UsedRange.CountLarge for w in b.wb.Worksheets) > 300000:  # 太大的表查一遍要很久
        return []
    sheet, out = ws.Name, []
    for w in b.wb.Worksheets:
        wn = w.Name
        for r, row in enumerate(formula_grid(w)[1], 1):
            for c, f in enumerate(row, 1):
                if f and any(n == sheet and rng and z == r1 - 1 and a < z and any(x <= k <= y for k in nums) and not (wn == sheet and a <= r <= z)
                             for n, a, x, z, y, rng in refs(f, wn)):
                    out.append(f"{wn}!{a1(r, c)} {f}")
    for lo in ws.ListObjects:
        t = lo.Range
        if t.Row + t.Rows.Count == r1 and any(t.Column <= k < t.Column + t.Columns.Count for k in nums):
            out.append(f"超级表 {lo.Name}（{t.Address.replace('$', '')}）")
    return out


def put(ctx, b, ws, items: dict, overwrite_formulas: bool, notes: list[str], tell=True) -> dict:
    """items: {(行,列): Cell}。先全部检查，再写，写完读回来核对。"""
    if not items:
        raise TableError("没有要写的内容")
    r1, r2 = min(r for r, _ in items), max(r for r, _ in items)
    c1, c2 = min(c for _, c in items), max(c for _, c in items)
    if r2 > ws.Rows.Count or c2 > ws.Columns.Count:
        raise TableError("超出这个文件能放的行数或列数")
    area = box(ws, r1, c1, r2, c2)
    old, fs = grid(area), grid(area, "Formula")
    hit = [a1(r, c) for r, c in items if isinstance(f := fs[r - r1][c - c1], str) and f.startswith("=") and f != old[r - r1][c - c1]]
    if hit and not overwrite_formulas:
        raise TableError(f"这些格子里是公式，没有写：{'、'.join(few(hit))}。确实要盖掉公式时用 overwrite_formulas=true。")
    # WPS 不拦，写进去就把统计结果改假了，一刷新又没了
    no_pivot(ws, lambda t, le, bo, ri: "、".join(few((a1(r, c) for r, c in items if t <= r <= bo and le <= c <= ri), 10)),
             "里面的数是统计出来的，不能直接写。要改数请改原数据再 refresh_pivots，要改布局用 change_pivot。")
    if area.MergeCells is not False:
        for t, le, bo, ri in span(ws, r1, c1, r2, c2, "merge", 10**9):
            bad = [a1(r, c) for r, c in items if t <= r <= bo and le <= c <= ri and (r, c) != (t, le)]
            if bad:
                raise TableError(f"{'、'.join(bad)} 在合并单元格 {addr((t, le, bo, ri))} 里，内容要写到左上角 {a1(t, le)}。")
    for p, (t, le, bo, ri) in spills(ws, r1, c1, r2, c2):
        if bad := [a1(r, c) for r, c in items if t <= r <= bo and le <= c <= ri and a1(r, c) != p]:
            raise TableError(f"{'、'.join(few(bad, 10))} 里的内容是 {p} 的公式自动铺出来的，写进去会让它变成 #SPILL!，没有写。要改请改 {p} 的公式。")
    was = grid(area, "Value")
    replaced = [f"{a1(r, c)} 原来是 {from_wps(old[r - r1][c - c1], was[r - r1][c - c1])}" for r, c in items if old[r - r1][c - c1] not in (None, "")]
    if h := set(hidden_rows(ws, r1, r2)) & {r for r, _ in items}:
        notes.append(f"写到了隐藏行：{'、'.join(runs(sorted(h)))}")

    ctx.begin(b)
    # 按「同几列、连续几行」拼成大块一起写
    parts = by_piece(ws, blocks(items))
    for t, le, bo, ri in parts:
        for c in range(le, ri + 1):
            kinds = {items[r, c].kind for r in range(t, bo + 1)}
            if kinds == {"text"}:
                continue
            for top, end, nf in same_format(ws, t, bo, c):  # 文本格式的格子写数字会变成文本，先改回常规
                if nf != "@":
                    continue
                rows = [r for r in range(top, end + 1) if items[r, c].kind != "text"]
                for cell in [box(ws, top, c, end, c)] if len(rows) == end - top + 1 else [ws.Range(a1(r, c)) for r in rows]:
                    cell.NumberFormat = "General"
        data = tuple(tuple(items[r, c].native() for c in range(le, ri + 1)) for r in range(t, bo + 1))
        # 用 Formula 写而不用 Value2：后者会让 WPS 自作主张把同一张表里的超级表撑大，还会弄丢公式
        set_formula(box(ws, t, le, bo, ri), data if len(data) > 1 or len(data[0]) > 1 else data[0][0])
        for c in range(le, ri + 1):
            dates = [r for r in range(t, bo + 1) if items[r, c].kind == "date"]
            nf = box(ws, t, c, bo, c).NumberFormat if dates else None
            if dates and nf and len(dates) == bo - t + 1 and not is_date_format(nf):
                box(ws, t, c, bo, c).NumberFormat = "yyyy-mm-dd" if all(items[r, c].value % 1 == 0 for r in dates) else "yyyy-mm-dd hh:mm"
            elif dates and not is_date_format(nf):
                for r in dates:
                    if not is_date_format(ws.Range(a1(r, c)).NumberFormat):
                        ws.Range(a1(r, c)).NumberFormat = "yyyy-mm-dd" if items[r, c].value == int(items[r, c].value) else "yyyy-mm-dd hh:mm"
    ctx.calc()

    now, nfs = grid(area), grid(area, "Formula")
    bad, results = [], {}
    for (r, c), cell in items.items():
        v, f = now[r - r1][c - c1], nfs[r - r1][c - c1]
        if cell.kind == "formula":
            results[a1(r, c)] = from_wps(v)
            ok = isinstance(f, str) and f.startswith("=") and f != v
        elif cell.kind == "text":
            ok = (v or "") == cell.value.replace("\r\n", "\n")
        else:
            ok = v == cell.value
        if not ok:
            bad.append(a1(r, c))
    for (r, c), cell in list(items.items())[:500]:  # 像数字、日期的文字提醒一声；上一格也是这样的文字就不用提醒
        if cell.kind == "text" and (parse_number(cell.value) or parse_date(cell.value)):
            up = ws.Range(a1(r - 1, c)).Value2 if r > 1 else None
            if not (isinstance(up, str) and (parse_number(up) or parse_date(up) or is_id_column([up], [up]))):
                notes.append(f"{a1(r, c)} 的 {cell.value!r} 按文字写入，不参与计算；要当数字请去掉引号，要当日期请用 {{\"date\": \"...\"}}")
    if len(items) <= 500 and (wrong := [a1(r, c) for r, c in items if ws.Range(a1(r, c)).Validation.Value is False]):
        notes.append(f"{'、'.join(few(wrong))} 填的内容不符合这一格的下拉选项或填写限制，请核对")
    out = {"written": len(items), "range": addr((r1, c1, r2, c2))}
    if bad:
        out["mismatch"] = f"这些格子写完读回来不一样，请检查：{'、'.join(few(bad))}"
    if results:
        out["formula_results"] = dict(list(results.items())[:20])
        if e := [k for k, v in results.items() if isinstance(v, str) and v in ERRORS.values()]:
            out["formula_errors"] = few(e)
    if tell and all(v in (None, "") for v in old[0]) and (miss := left_out(b, ws, items, r1)):
        out["not_including_new"] = {"note": "这些只到上一行为止，没把新写的行算进去。要算进去请改它们的范围；下次在末尾加行请用 insert_rows", "cells": few(miss)}
    if replaced:
        out["replaced"] = few(replaced)
    if notes:
        out["notes"] = few(notes)
    out["unsaved"] = True
    return out


VALUE = "数字直接写；文字加引号；编号、证件号、班级 3-1 按文字写；公式 {\"formula\":\"=B2*C2\"}；日期 {\"date\":\"2026-12-29\"}；null 表示不动这一格"


@tool("write")
def write_range(ctx, path: Path_, sheet: Sheet, start: Annotated[str, Field(description="左上角单元格，如 A2")],
                rows: Annotated[list[Row], Field(description=f"一行一个列表。{VALUE}")],
                overwrite_formulas: bool = False) -> dict:
    """从某一格开始写一片连续内容，原来的格式不变。"""
    b, ws = ctx.sheet(path, sheet, True)
    r0, c0, *_ = parse_range(start, 1, 1)
    notes = []
    items = {(r0 + i, c0 + j): cell for i, row in enumerate(rows) for j, v in enumerate(row)
             if (cell := to_cell(v, a1(r0 + i, c0 + j), notes))}
    return put(ctx, b, ws, items, overwrite_formulas, notes)


@tool("write")
def fill_cells(ctx, path: Path_, sheet: Sheet,
               cells: Annotated[dict[str, Any], Field(description=f'要填的格子，如 {{"C5":1200,"D5":"李老师"}}。{VALUE}')],
               overwrite_formulas: bool = False) -> dict:
    """填模板里零散的格子（含合并单元格的左上角），原来的格式不变。"""
    b, ws = ctx.sheet(path, sheet, True)
    notes, items = [], {}
    for k, v in cells.items():
        r, c, r2, c2 = parse_range(k, 1, 1)
        if (r, c) != (r2, c2):
            raise TableError(f"{k} 不是单个格子")
        if cell := to_cell(v, a1(r, c), notes):
            items[r, c] = cell
    return put(ctx, b, ws, items, overwrite_formulas, notes)


@tool("write")
def fix_text_numbers(ctx, path: Path_, sheet: Sheet, range: Rng) -> dict:
    """把存成文本的数字转成真正的数字，让求和能算进去。学号、证件号这类编号不会动，认不出的列出来。"""
    b, ws = ctx.sheet(path, sheet, True)
    r1, c1, r2, c2 = parse_range(range, *extent(ws))
    rng = box(ws, r1, c1, r2, c2)
    vals, fs = grid(rng), grid(rng, "Formula")
    column, last = {}, extent(ws)[0]
    for c in _range(c1, c2 + 1):  # 看整列：同列有 01，或标题是手机号，就都是编号，不能转
        texts = [row[0] if isinstance(row[0], str) else "" for row in grid(box(ws, 1, c, last, c))]
        column[c] = is_id_column(texts[max(r1 - 4, 0):r1], texts)
    todo, left = {}, []
    for i, row in enumerate(vals):
        for j, v in enumerate(row):
            if not isinstance(v, str) or not v.strip() or (fs[i][j] != v and str(fs[i][j]).startswith("=")):
                continue
            n = parse_number(v)
            if n and not column[c1 + j]:
                todo[r1 + i, c1 + j] = n
            else:
                left.append(f"{a1(r1 + i, c1 + j)} {v}")
    if todo:
        no_pivot(ws, lambda t, le, bo, ri: any(t <= r <= bo and le <= c <= ri for r, c in todo), "不能直接改里面的数。")
        ctx.begin(b)
    starts = {x for x, _ in pieces(ws, r1, r2)}
    # 同一列里挨着的、同是（或同不是）百分比的，合成一段一起写
    parts = []
    for (r, c), (n, pct) in sorted(todo.items(), key=lambda x: (x[0][1], x[0][0])):
        p = parts[-1] if parts else None
        if p and p[1] == c and p[0] + len(p[3]) == r and p[2] == pct and len(p[3]) < 5000 and r not in starts:
            p[3].append(float(n))
        else:
            parts.append((r, c, pct, [float(n)]))
    for r, c, pct, nums in parts:
        part = box(ws, r, c, r + len(nums) - 1, c)
        for top, end, nf in same_format(ws, r, r + len(nums) - 1, c):
            if pct and "%" not in nf:
                box(ws, top, c, end, c).NumberFormat = "0.00%"
            elif nf == "@":
                box(ws, top, c, end, c).NumberFormat = "General"
        part.Formula = tuple((x,) for x in nums) if len(nums) > 1 else nums[0]
    ctx.calc()
    now = grid(rng)
    bad = [a1(r, c) for (r, c), (n, _) in todo.items() if now[r - r1][c - c1] != float(n)]
    out = {"converted": len(todo), "sum_of_converted": plain(sum((n for n, _ in todo.values()), start=0) or 0), "left_as_text": few(left)}
    return out | ({"mismatch": few(bad)} if bad else {}) | ({"unsaved": True} if todo else {})


# ---------- 增删行列 ----------

def line_text(axis, a, n=1):
    if axis == "row":
        return f"第 {a} 行" if n == 1 else f"第 {a}-{a + n - 1} 行"
    return f"{col_name(a)} 列" if n == 1 else f"{col_name(a)}-{col_name(a + n - 1)} 列"


def whole(ws, axis, a, n):
    return ws.Range(f"{a}:{a + n - 1}" if axis == "row" else f"{col_name(a)}:{col_name(a + n - 1)}")


def cell_at(axis, i, k):
    return (i, k) if axis == "row" else (k, i)


def shift(ws, axis, first, last, act):
    """插入或删除整行（列）。碰到透视表、数组公式、表满了时，WPS 会什么都不做却说成功了，所以盯着后面一格看它挪没挪。"""
    from pywintypes import com_error
    size, most = (extent(ws)[0], ws.Rows.Count) if axis == "row" else (extent(ws)[1], ws.Columns.Count)
    far = min(max(size, last) + 1, most)
    mark = ws.Range(a1(*cell_at(axis, far, 1)))
    err = None
    try:
        act(whole(ws, axis, first, last - first + 1))
        at = mark.Row if axis == "row" else mark.Column
    except com_error as e:
        at, err = far, e
    if at not in (far, far + last - first + 1, far - (last - first + 1)):
        raise TableError(f"WPS 只动了{line_text(axis, first, last - first + 1)}里的一部分。")
    if at == far:
        no_pivot(ws, lambda t, le, bo, ri: (t <= last and first <= bo) if axis == "row" else (le <= last and first <= ri),
                 "WPS 不让从它中间插入或删除，表没有动。请先 delete_pivot，再用 create_pivot 建到单独的工作表。")
        if size >= most:
            raise TableError("这张表最后一行（列）有内容，已经满了，插不进去，表没有动。")
        raise TableError(f"WPS 没有动{line_text(axis, first, last - first + 1)}，多半是这里有成片的数组公式，不能从中间插入或删除。") from err


def lines_of(g, axis, i):
    if axis == "row":
        return g[i - 1] if 1 <= i <= len(g) else []
    return [row[i - 1] if i <= len(row) else None for row in g] if i >= 1 else []



def match_borders(ws, axis, at, count, src, size):
    """旁边是合并过的合计行时，WPS 插入的新行会少掉格子之间的竖线，照着样板行补上。"""
    size = min(size, 1000)
    row = axis == "row"

    def look(rng):
        return [(x.LineStyle, x.Weight) for x in map(rng.Borders, (7, 10, 11) if row else (8, 9, 12))]
    if size > 1 and (whole_ := look(box(ws, *cell_at(axis, src, 1), *cell_at(axis, src, size)))) == look(box(ws, *cell_at(axis, at, 1), *cell_at(axis, at + count - 1, size))) \
            and all(x[0] is not None for x in whole_):
        return  # 整行一个样，不用逐格比
    for k in _range(1, min(size, 1000) + 1):
        old, new = ws.Range(a1(*cell_at(axis, src, k))), box(ws, *cell_at(axis, at, k), *cell_at(axis, at + count - 1, k))
        if old.MergeCells or new.MergeCells is not False:
            continue
        for side in ((7, 10) if axis == "row" else (8, 9)):
            x, y = old.Borders(side), new.Borders(side)
            if x.LineStyle != y.LineStyle or (x.LineStyle != -4142 and x.Weight != y.Weight):
                y.LineStyle = x.LineStyle
                if x.LineStyle != -4142:
                    y.Weight, y.Color = x.Weight, x.Color


def starts_here(wb, sheet, row) -> bool:
    """合计之类的区域都从这一行才开始算，没有一个算到上一行：上一行是标题（标题里可能有年份这种数字），不是明细。"""
    found = False
    for w in wb.Worksheets:
        wn = w.Name
        for line in formula_grid(w)[1]:
            for f in line:
                for n, a, x, z, y, rng in refs(f, wn) if f else ():
                    if n == sheet and rng and (a < z or x == y):
                        if a < row <= z + 1:
                            return False
                        found = found or a == row
    return found


def insert(ctx, path, sheet, axis, before, count, like, rows=None):
    from pywintypes import com_error
    b, ws = ctx.sheet(path, sheet, True)
    vals, fr = formula_grid(ws, "FormulaR1C1")
    up, down = lines_of(fr, axis, before - 1), lines_of(fr, axis, before)
    vup, vdown = lines_of(vals, axis, before - 1), lines_of(vals, axis, before)

    def busy(v, f):
        return sum(bool(y) or type(x) is float for x, y in zip(v, f))
    if like == "auto":
        like = "below" if before == 1 or (axis == "row" and not busy(vup, up) and busy(vdown, down)) else "above"
        # 前一行没有数字，多半是标题行；但要是有合计正好算到前一行为止，它就是金额空着的最后一行明细
        if like == "below" and before > 1 and (any(isinstance(v, str) and TOTAL.search(v) for v in vdown) or any(
                f and stretch(f, w.Name, sheet, axis, before, count, True, r if w.Name == sheet else None) != f
                for w in b.wb.Worksheets for r, row in enumerate(formula_grid(w)[1], 1) for f in row)):
            like = "above"
        # 插在「小计」后面、下一段第一行明细前面：照小计行的样子不对，照下面那行
        total = lambda line: any(isinstance(v, str) and TOTAL.search(v) for v in line)  # noqa: E731
        if like == "above" and axis == "row" and total(vup) and busy(vdown, down) and not total(vdown):
            like = "below"
        if like == "above" and axis == "row" and starts_here(b.wb, sheet, before):
            like = "below"
    if before == 1 and like == "above":
        raise TableError("最前面没有可以照着的行（列），请用 like=below")
    tmpl, other = (up, lines_of(fr, axis, before - 2)) if like == "above" else (down, lines_of(fr, axis, before + 1))
    across = down if like == "above" else up
    fill, skipped, mirror = {}, [], []
    for k, f in enumerate(tmpl, 1):
        if not f:
            continue
        same = any(k <= len(x) and x[k - 1] == f for x in (other, across))
        # 每行去别的表取对应那一行的，插在中间时新行没有对应的行，照抄会把下一行的数取两遍
        if k <= len(down) and down[k - 1] == f and follows_other(f, sheet, axis):
            mirror.append(k)
            continue
        # 每行一个的公式总会用到本行的格子；=SUM(支出表[金额])、=SUM(钱) 这种只写一处的汇总不往新行填
        if same or (axis == "row" and not ABOVE.search(f) and OWN_ROW.search(re.sub(r'"[^"]*"', "", f))):
            fill[k] = f
        else:
            skipped.append(a1(*cell_at(axis, before - 1 if like == "above" else before, k)))
    notes, items = [], {}
    if rows:
        if len(rows) > count:
            raise TableError(f"给了 {len(rows)} 行内容，但只插入 {count} 行")
        items = {(before + i, j): c for i, row in enumerate(rows) for j, v in enumerate(row, 1)
                 if (c := to_cell(v, a1(before + i, j), notes))}
        for (r, c), cell in items.items():  # 自己写了公式的列，用自己的
            if cell.kind == "formula" and r == before:
                fill.pop(c, None)
        if clash := {col_name(c) for _, c in items if c in fill}:
            raise TableError(f"{'、'.join(sorted(clash))} 列会自动填公式，这几列请传 null")
    before_err = errors(b.wb)
    near = before - 1 if like == "above" else before
    limit = len(tmpl)
    merges = [m for m in (span(ws, near, 1, near, limit, "merge") if axis == "row" else []) if m[0] == m[2]]

    ctx.begin(b)
    u, most = ws.UsedRange, ws.Rows.Count if axis == "row" else ws.Columns.Count
    if (u.Row + u.Rows.Count if axis == "row" else u.Column + u.Columns.Count) - 1 > most - count:
        tail = whole(ws, axis, most - count + 1, count)  # 颜色、边框一直刷到了表底，WPS 就不让插；最后几行没内容的话，把它们的格式清掉腾地方
        if not ctx.app.WorksheetFunction.CountA(tail):
            tail.Clear()
    shift(ws, axis, before, before + count - 1, lambda x: x.Insert(-4121 if axis == "row" else -4161, 0 if like == "above" else 1))
    near = before - 1 if like == "above" else before + count
    src = whole(ws, axis, near, 1)
    new = whole(ws, axis, before, count)
    if axis == "row":
        new.RowHeight = src.RowHeight
        for i in range(count):
            for _, le, _, ri in merges:
                box(ws, before + i, le, before + i, ri).Merge()
    else:
        new.ColumnWidth = src.ColumnWidth
    if new.EntireRow.Hidden is not False and axis == "row":
        new.EntireRow.Hidden = False
    match_borders(ws, axis, before, count, near, len(tmpl))
    if any("[" in f and re.search(r"\[@|#This Row", f, re.I) for f in fill.values()):  # 本行写法只在超级表里认，要先把新行包进去
        grow = [lo for lo in ws.ListObjects if like == "above" and lo.Range.Row + lo.Range.Rows.Count == before and not lo.ShowTotals]
        for lo in grow:
            lo.Resize(box(ws, lo.Range.Row, lo.Range.Column, before + count - 1, lo.Range.Column + lo.Range.Columns.Count - 1))
    else:
        grow = []
    changed = []
    for k, f in fill.items():
        f = moved(f, sheet, sheet, axis, before, count, like == "above")  # =B5/SUM(B$3:B$16) 这种写死的区域，也要把新行包进去；老行里的在下面统一扩
        t, z = cell_at(axis, before, k), cell_at(axis, before + count - 1, k)
        rng, model = box(ws, *t, *z), ws.Range(a1(*cell_at(axis, near, k)))
        if getattr(model, "HasSpill", False) and (model.SpillingToRange.Rows if axis == "row" else model.SpillingToRange.Columns).Count > 1:
            skipped.append(a1(*cell_at(axis, near, k)))  # 一个公式自动铺满好几行的，再抄一份会互相顶住
            continue
        if rng.NumberFormat == "@":
            rng.NumberFormat = "General"
        set_like(rng, f, model, "FormulaR1C1")
        changed.append(f"{addr((*t, *z))} 填入公式 {ws.Range(a1(*t)).Formula}")
    # 插入位置后面那一行，如果原来和前一行是同一个套路（如滚动余额），让它接上新行
    fixed = [f"超级表 {lo.Name} 包进了新行" for lo in grow]
    for k, f in enumerate(down, 1):
        if f and k <= len(up) and up[k - 1] == f:
            cell = ws.Range(a1(*cell_at(axis, before + count, k)))
            f = keep_others(moved(f, sheet, sheet, axis, before, count), sheet, axis, -count)
            if cell.FormulaR1C1 != f and not cell.HasArray:
                set_like(cell, f, cell, "FormulaR1C1")
                fixed.append(f"{a1(*cell_at(axis, before + count, k))} 接上新行：{cell.Formula}")
    # 停在插入位置旁边的合计区域，把新行包进去
    at_end, manual, early = like == "above", [], []
    for w in b.wb.Worksheets:
        wn = w.Name
        todo = {}
        _, f2 = formula_grid(w)
        for r, row in enumerate(f2, 1):
            for c, f in enumerate(row, 1):
                if not f or (wn == sheet and before <= (r if axis == "row" else c) < before + count):
                    continue
                home = (r if axis == "row" else c) if wn == sheet else None
                g = stretch(f, wn, sheet, axis, before, count, at_end, home)
                if g == f:
                    if stretch(f, wn, sheet, axis, before, count, not at_end, home) != f:
                        (early if at_end else manual).append(f"{wn}!{a1(r, c)} {f}")
                    continue
                todo[r, c] = f, g
        locked = bool(todo) and w.ProtectContents
        for t, le, bo, ri in by_piece(w, blocks(todo)):
            part = box(w, t, le, bo, ri)
            cells = [(r, c) for r in _range(t, bo + 1) for c in _range(le, ri + 1)]
            if not locked and part.HasArray is False:
                rewrite(w, t, le, tuple(tuple(todo[r, c][1] for c in _range(le, ri + 1)) for r in _range(t, bo + 1)))
                done = cells
            else:
                done = [x for x in cells if not locked and not w.Range(a1(*x)).HasArray]
                for x in done:
                    rewrite(w, *x, ((todo[x][1],),))
            fixed += [f"{wn}!{a1(*x)}：{todo[x][0]} → {todo[x][1]}" for x in done]
            manual += [f"{wn}!{a1(*x)} {todo[x][0]}" for x in sorted(set(cells) - set(done))]
        for co in w.ChartObjects():  # 图表的数据范围也跟着扩
            for i in _range(1, co.Chart.SeriesCollection().Count + 1):
                s = co.Chart.SeriesCollection(i)
                f = s.Formula
                if (g := stretch(f, wn, sheet, axis, before, count, at_end)) != f:
                    try:
                        s.Formula = g
                    except com_error:  # 有的图表 WPS 不让改数据范围
                        manual.append(f"{wn} 的图表 {co.Name} {f}")
                        continue
                    if (say := f"{wn} 的图表 {co.Name} 包进了新行（列）") not in fixed:
                        fixed.append(say)
    if not fixed:  # 插在第一行明细前面又照着标题行时，合计从下一行才开始算
        manual += early
    for n in b.wb.Names:
        ref = str(n.RefersTo)
        if (g := stretch(ref, "", sheet, axis, before, count, at_end)) != ref:
            n.RefersTo = g
            fixed.append(f"名称 {n.Name}：{ref} → {g}")
    for lo in ws.ListObjects if axis == "row" and at_end else []:  # 超级表末尾加的行也算进表里
        a = lo.Range
        if a.Row + a.Rows.Count == before and not lo.ShowTotals:
            lo.Resize(box(ws, a.Row, a.Column, before + count - 1, a.Column + a.Columns.Count - 1))
            fixed.append(f"超级表 {lo.Name} 包进了新行")
    ctx.calc()
    out = {"inserted": line_text(axis, before, count), "format_from": "前一行（列）" if like == "above" else "后一行（列）"}
    if items:
        out["written"] = put(ctx, b, ws, items, False, notes, False)
    if changed:
        out["formulas_filled"] = few(changed)
    if skipped:
        out["formulas_not_filled"] = f"{'、'.join(few(skipped))} 的公式像是汇总，没有往新行（列）填，需要的话请自己写"
    if mirror:
        out["needs_source"] = f"{'、'.join(few(a1(*cell_at(axis, before, k)) for k in mirror))} 没有填公式：这几列是一行对一行去别的表取数的，新行在那边没有对应的行。请先把内容加到来源表，或自己写这几格"
    if fixed:
        out["formulas_adjusted"] = few(fixed, 8)
    if manual:
        out["not_including_new"] = few(manual)
    if closed := [w.Name for w in b.wb.Worksheets if w.ProtectContents and w.UsedRange.FormulaHidden is not False]:
        out["cannot_check"] = f"{'、'.join(few(closed, 10))} 保护时把公式藏起来了，里面的合计有没有把新行算进去，看不到，请用户自己核对"
    if e := new_errors(before_err, errors(b.wb)):
        out["new_errors"] = e
    out["unsaved"] = True
    return out


def delete(ctx, path, sheet, axis, first, last):
    b, ws = ctx.sheet(path, sheet, True)
    if last < first or first < 1:
        raise TableError("起止位置写反了")
    vals, fr = formula_grid(ws, "FormulaR1C1")
    size = len(vals) if axis == "row" else len(vals[0])
    if first > size:
        raise TableError(f"{line_text(axis, first)} 已经超出有内容的范围")
    last = min(last, size)
    gone = {}
    for i in range(first, last + 1):
        line = [from_wps(v) for v in lines_of(vals, axis, i)]
        if any(v not in (None, "") for v in line):
            gone[i if axis == "row" else col_name(i)] = line
    up, down = lines_of(fr, axis, first - 1), lines_of(fr, axis, last + 1)
    hid = hidden_rows(ws, first, last) if axis == "row" else []
    before_err = errors(b.wb)
    ctx.begin(b)
    if axis == "row":
        for lo in ws.ListObjects:
            t, bo = lo.Range.Row, lo.Range.Row + lo.Range.Rows.Count - 1 - bool(lo.ShowTotals)
            if t < first <= t + 1 and last >= bo:
                raise TableError(f"这会把超级表 {lo.Name} 的数据删光，WPS 至少要留一行，删不干净，所以没有动。可以先 remove_table 再删，或留一行用 clear_range 清空。")
        no_pivot(ws, lambda t, le, bo, ri: t <= last and first <= bo and not (first <= t and bo <= last),
                 "WPS 不让只删它的一部分，表没有动。请把它放到单独的工作表，或只清空旁边的格子（clear_range）。")
    for x, y in reversed(pieces(ws, first, last) if axis == "row" else [(first, last)]):
        try:
            shift(ws, axis, x, y, lambda z: z.Delete())
        except TableError as e:
            if y == last:
                raise
            raise TableError(f"{e}") from None
    fixed = []
    for k, f in enumerate(down, 1):
        if f and k <= len(up) and up[k - 1] == f:
            cell = ws.Range(a1(*cell_at(axis, first, k)))
            f = keep_others(ws.Range(a1(*cell_at(axis, first - 1, k))).FormulaR1C1, sheet, axis, last - first + 1)  # 删完后前一行的写法，行号已经是新的
            if "#REF!" not in f and cell.FormulaR1C1 != f and not cell.HasArray:
                set_like(cell, f, cell, "FormulaR1C1")
                fixed.append(f"{a1(*cell_at(axis, first, k))}：{cell.Formula}")
    ctx.calc()
    out = {"deleted": line_text(axis, first, last - first + 1), "with_content": len(gone), "deleted_content": dict(list(gone.items())[:20])}
    if hid:
        out["hidden_rows_deleted"] = runs(hid)
    if fixed:
        out["formulas_reconnected"] = few(fixed)
    if e := new_errors(before_err, errors(b.wb)):
        out["new_errors"] = e
        out["warning"] = "删掉的内容还被别的公式引用着，出现了新错误。告诉用户；不该删的话用 undo 退回。"
    out["unsaved"] = True
    return out


Like = Annotated[Literal["auto", "above", "below"], Field(description="照哪边的格式和公式：above 前一行（列），below 后一行（列），auto 自动")]


@tool("write")
def insert_rows(ctx, path: Path_, sheet: Sheet, before: Annotated[int, Field(description="插在第几行前面；要加在合计上面就写合计那一行", ge=1)],
                count: Annotated[int | None, Field(description="插几行；写了 rows 就不用写", ge=1, le=5000)] = None, like: Like = "auto",
                rows: Annotated[list[Row] | None, Field(description=f"可选，新行内容，从 A 列起。{VALUE}")] = None) -> dict:
    """插入行：带上格式、横向合并和公式，滚动余额接上，合计公式把新行算进去，并列出改了哪些公式。"""
    return insert(ctx, path, sheet, "row", before, count or len(rows or [0]), like, rows)


@tool("write")
def insert_columns(ctx, path: Path_, sheet: Sheet, before: Annotated[str, Field(description="插在哪一列前面，如 D")],
                   count: Annotated[int, Field(ge=1, le=200)] = 1, like: Like = "auto") -> dict:
    """插入列：带上格式和合计行公式，横向合计把新列算进去。"""
    return insert(ctx, path, sheet, "col", col_index(before), count, like)


@tool("write")
def delete_rows(ctx, path: Path_, sheet: Sheet, first: Annotated[int, Field(ge=1)], last: Annotated[int, Field(ge=1)]) -> dict:
    """删除整行（含首尾）。返回删掉的内容，有公式因此报错会指出来。"""
    return delete(ctx, path, sheet, "row", first, last)


@tool("write")
def delete_columns(ctx, path: Path_, sheet: Sheet, first: Annotated[str, Field(description="如 D")], last: str) -> dict:
    """删除整列（含首尾）。返回删掉的内容，有公式因此报错会指出来。"""
    return delete(ctx, path, sheet, "col", col_index(first), col_index(last))


# ---------- 排序 ----------

@tool("write")
def sort_range(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="连标题行一起写，不含合计行，如 A3:H50")],
               keys: Annotated[list[dict[str, Any]], Field(description='按先后写：[{"column":"部门"},{"column":"金额","descending":true}]，column 写列标题或列字母')],
               has_header: bool = True,
               unhide: Annotated[bool, Field(description="有隐藏行或筛选时，true 表示先全部显示再排")] = False) -> dict:
    """排序，可以按多列。有隐藏行、合并单元格、合计行、跨行公式时会停下说明原因；排完核对每一行都还在。"""
    b, ws = ctx.sheet(path, sheet, True)
    last_r, last_c = extent(ws)
    r1, c1, r2, c2 = parse_range(range, last_r, last_c)
    r2, c2 = min(r2, last_r), min(c2, last_c)
    top = r1 + 1 if has_header else r1
    if not keys or r2 <= top:
        raise TableError("至少要有一个排序列和两行数据")
    vals, fr = formula_grid(ws, "FormulaR1C1")
    header = titles(ws, r1, c1, c2) if has_header else []
    order = []
    for k in keys:
        if set(k) - {"column", "descending"} or "column" not in k:
            raise TableError(f"排序条件看不懂：{k}")
        order.append((column_of(k["column"], header, c1, c2), bool(k.get("descending"))))
    body = [row[c1 - 1:c2] for row in vals[top - 1:r2]]
    no_pivot(ws, crosses(top, c1, r2, c2), "不能这样排序。要换透视表的顺序请在 WPS 里点标题上的箭头。")
    if m := span(ws, top, c1, r2, c2, "merge", 5):
        raise TableError(f"数据里有合并单元格（{'、'.join(map(addr, m))}），排序会乱。请先处理合并单元格。")
    if t := [top + i for i, row in enumerate(body) if any(isinstance(v, str) and TOTAL.search(v) for v in row)]:
        raise TableError(f"第 {'、'.join(runs(t))} 行像是合计行，排序会把它混进数据里。请把 range 缩到不含合计行。")
    for c, side in ((c1 - 1, "左"), (c2 + 1, "右")):
        if 1 <= c <= last_c and any(vals[r - 1][c - 1] not in (None, "") for r in _range(top, r2 + 1)):
            raise TableError(f"区域{side}边的 {col_name(c)} 列还有数据，只排这几列会和它错行。请把 range 扩到整张表。")
    cross = []
    for r in _range(top, r2 + 1):
        for c in _range(c1, c2 + 1):
            f = fr[r - 1][c - 1]
            if f and re.search(r"(?<![!\w])R\[-?\d+\]C", re.sub(r'"[^"]*"', "", f)):
                cross.append(a1(r, c))
    if cross:
        raise TableError(f"{'、'.join(few(cross, 5))} 的公式引用了别的行（如滚动余额），排序后会算错，没有排。")
    hid = hidden_rows(ws, top, r2)
    if hid and not unhide:
        raise TableError(f"第 {'、'.join(runs(hid))} 行是隐藏的或被筛掉了，WPS 排序不会动它们，结果会错。问过用户后可以用 unhide=true 先全部显示。")
    notes = []
    for c, _ in order:
        kinds = {type(row[c - c1]) for row in body} - {type(None)}
        if str in kinds and float in kinds:
            notes.append(f"{col_name(c)} 列数字和文本混着，文本会单独排在一头，可先用 fix_text_numbers")
    outside = []
    for w in b.wb.Worksheets:
        wn = w.Name
        _, f2 = formula_grid(w)
        for r, row in enumerate(f2, 1):
            for c, f in enumerate(row, 1):
                if f and not (wn == sheet and top <= r <= r2 and c1 <= c <= c2) and any(
                        n == sheet and not rng and top <= a <= r2 and c1 <= z <= c2 for n, a, z, _, _, rng in refs(f, wn)):
                    outside.append(f"{wn}!{a1(r, c)} {f}")
    if outside:
        notes.append(f"这些公式指着数据区里固定的格子，排序后取到的会是别的行：{'、'.join(few(outside, 10))}")

    ctx.begin(b)
    if hid:
        if ws.FilterMode:
            ws.ShowAllData()
        ws.Range(f"{top}:{r2}").EntireRow.Hidden = False
        if left := hidden_rows(ws, top, r2):
            raise TableError(f"第 {'、'.join(runs(left))} 行没能显示出来，没有排序")
    rng = box(ws, top, c1, r2, c2)
    old = Counter(tuple(row) for row in grid(rng))
    s = ws.Sort
    s.SortFields.Clear()
    for c, desc in order:
        s.SortFields.Add(box(ws, top, c, r2, c), 0, 2 if desc else 1)
    s.SetRange(rng)
    s.Header = 2
    s.MatchCase = False
    s.Orientation = 1
    s.Apply()
    s.SortFields.Clear()
    ctx.calc()
    now = grid(rng)
    if Counter(tuple(row) for row in now) != old:
        raise TableError("排序后的数据和排序前对不上。")
    keys_now = [[from_wps(row[c - c1]) for c, _ in order] for row in now]
    out = {"sorted_rows": len(now), "check": "排序前后每一行都在，内容一致", "first": keys_now[:5], "last": keys_now[-3:]}
    if hid:
        out["unhidden_rows"] = runs(hid)
    if notes:
        out["notes"] = notes
    out["unsaved"] = True
    return out




# ---------- 工作表 ----------

@tool("write")
def add_sheet(ctx, path: Path_, name: Annotated[str, Field(description="新工作表名")]) -> dict:
    """在最后面加一张空白工作表。"""
    b = ctx.book(path)
    ctx.structure(b)
    check_name(b.wb, name)
    ctx.begin(b)
    b.wb.Worksheets.Add(None, b.wb.Sheets(b.wb.Sheets.Count)).Name = name
    return {"sheets": [w.Name for w in b.wb.Sheets], "unsaved": True}


@tool("write", 300)
def copy_sheet(ctx, path: Path_, sheet: Sheet, new_name: str,
               to_path: Annotated[str | None, Field(description="复制到另一个表格文件；不写就在本文件里复制")] = None) -> dict:
    """整张复制工作表（格式、公式都带上），放在最后面。复制到别的文件时会指出还连着原文件的公式。"""
    b, ws = ctx.sheet(path, sheet)
    d = ctx.book(to_path) if to_path else b
    ctx.structure(d)
    check_name(d.wb, new_name)
    before = set(links(d.wb))
    ctx.begin(d)
    ws.Copy(None, d.wb.Sheets(d.wb.Sheets.Count))
    new = d.wb.Sheets(d.wb.Sheets.Count)
    new.Name = new_name
    ctx.calc()
    if extent(ws) != extent(new) or (d is not b and grid(ws.UsedRange) != grid(new.UsedRange)):
        note = "复制后的内容和原表不完全一样，请核对（公式取数的位置可能变了）"
    else:
        note = "复制后的内容和原表一致"
    out = {"copied_to": d.path, "sheets": [w.Name for w in d.wb.Sheets], "check": note}
    if more := set(links(d.wb)) - before:
        _, fs = formula_grid(new)
        out["new_external_links"] = {"files": sorted(more), "cells": few(a1(r, c) for r, row in enumerate(fs, 1) for c, f in enumerate(row, 1) if f and "[" in f)}
    if from_ := [f"{p.Name} ← {str(p.SourceData).lstrip('=')}" for p in pivots(new)]:
        out["pivots"] = {"note": "复制出来的透视表，统计的还是原来那块数据，没有换成新表的；要统计新表请删掉它，再对新表 create_pivot", "source": from_}
    return out | {"unsaved": True}


@tool("write")
def rename_sheet(ctx, path: Path_, sheet: Sheet, new_name: str) -> dict:
    """给工作表改名，公式里的引用会跟着变。"""
    b, ws = ctx.sheet(path, sheet)
    ctx.structure(b)
    if new_name.lower() != sheet.lower():
        check_name(b.wb, new_name)
    before = errors(b.wb)
    ctx.begin(b)
    ws.Name = new_name
    ctx.calc()
    e = new_errors({new_name if k == sheet else k: v for k, v in before.items()}, errors(b.wb))
    return {"sheets": [w.Name for w in b.wb.Sheets], "unsaved": True} | ({"new_errors": e} if e else {})


@tool("write")
def delete_sheet(ctx, path: Path_, sheet: Sheet,
                 force: Annotated[bool, Field(description="别的表还在引用它时也删")] = False) -> dict:
    """删除整张工作表。还有别的公式引用它时会先拒绝。用户明确要求删除时才用。"""
    b, ws = ctx.sheet(path, sheet)
    ctx.structure(b)
    if b.wb.Sheets.Count == 1:
        raise TableError("只剩这一张工作表，不能删")
    used, order = [], [w.Name for w in b.wb.Worksheets]
    for w in b.wb.Worksheets:
        if w.Name != sheet:
            _, fs = formula_grid(w)
            used += [f"{w.Name}!{a1(r, c)}" for r, row in enumerate(fs, 1) for c, f in enumerate(row, 1)
                     if f and uses_sheet(f, sheet, order)]
    if used and not force:
        raise TableError(f"还有公式在引用「{sheet}」：{'、'.join(few(used, 10))}。删掉后它们会变成 #REF!，确定要删请用 force=true。")
    also = leans_on(b.wb, sheet)
    if also and not force:
        raise TableError(f"还有东西在用「{sheet}」：{'、'.join(few(also, 10))}。删掉后它们就没数据了，确定要删请用 force=true。")
    size = "{}行×{}列".format(*extent(ws))
    ctx.begin(b)
    ws.Delete()
    left = [w.Name for w in b.wb.Sheets]
    if sheet in left:
        raise TableError("没有删掉，工作簿结构可能被保护")
    return {"deleted": sheet, "size": size, "sheets": left, "broken_formulas": few(used + also), "unsaved": True}


def leans_on(wb, sheet) -> list[str]:
    """别的表里的图表、透视表、下拉，还有名称，哪些取的是这张表。"""
    from .view import dropdowns
    marks = (f"{sheet}!", "'" + sheet.replace("'", "''") + "'!")
    uses = lambda s: any(re.search(rf"(?<![^\s=(,+\-*/&<>^:]){re.escape(m)}", str(s)) for m in marks)  # noqa: E731
    out = [f"名称 {n.Name}" for n in wb.Names if n.Visible and uses(n.RefersTo) and str(n.Name).rpartition("!")[0].strip("'").replace("''", "'") != sheet]
    for w in wb.Worksheets:
        if w.Name == sheet:
            continue
        out += [f"{w.Name} 的透视表 {p.Name}" for p in pivots(w) if uses(source_text(p))]
        out += [f"{w.Name} 的图表 {co.Name}" for co in w.ChartObjects() if any(uses(co.Chart.SeriesCollection(i).Formula) for i in _range(1, co.Chart.SeriesCollection().Count + 1))]
        out += [f"{w.Name}!{where} 的下拉或填写限制" for rules in dropdowns(w) for rule, where in rules.items() if uses(rule)]
    return out


# ---------- 格式 ----------

def color(s):
    if not re.fullmatch(r"#?[0-9A-Fa-f]{6}", s):
        raise TableError(f"颜色请写成 #FFCC00：{s}")
    n = int(s.lstrip("#"), 16)
    return (n & 255) << 16 | n & 0xFF00 | n >> 16


@tool("write")
def format_range(ctx, path: Path_, sheet: Sheet, range: Rng,
                 number_format: Annotated[str | None, Field(description='如 #,##0.00、0.00%、yyyy-mm-dd')] = None,
                 bold: bool | None = None, font: str | None = None, size: float | None = None,
                 font_color: Annotated[str | None, Field(description="如 #FF0000")] = None,
                 fill: Annotated[str | None, Field(description="底色 #FFFF00；写 none 去掉底色")] = None,
                 italic: bool | None = None,
                 align: Literal["left", "center", "right"] | None = None,
                 vertical: Annotated[Literal["top", "center", "bottom"] | None, Field(description="上下对齐")] = None, wrap: bool | None = None,
                 borders: Annotated[bool | None, Field(description="true 加细边框，false 去掉")] = None,
                 border_style: Annotated[Literal["thin", "medium", "thick", "dash", "dot", "double"] | None, Field(description="边框样式：细、中粗、粗、虚线、点线、双线")] = None,
                 border_color: Annotated[str | None, Field(description="边框颜色，如 #808080")] = None,
                 merge: Annotated[bool | None, Field(description="true 合并，false 取消合并")] = None,
                 column_width: float | None = None, row_height: float | None = None,
                 autofit: Annotated[bool, Field(description="按内容自动调列宽")] = False,
                 autofit_rows: Annotated[bool, Field(description="按内容自动调行高")] = False) -> dict:
    """只改外观，不改内容。合并时如果会丢掉内容就拒绝。"""
    b, ws = ctx.sheet(path, sheet, True)
    r1, c1, r2, c2 = parse_range(range, *extent(ws))
    rng = box(ws, r1, c1, r2, c2)
    old = grid(rng, "Formula")
    if merge:
        full = [a1(r1 + i, c1 + j) for i, row in enumerate(old) for j, v in enumerate(row) if v not in (None, "")]
        if [f for f in full if f != a1(r1, c1)]:
            raise TableError(f"合并后只会留下左上角的内容，{'、'.join(few(full, 5))} 里有内容，没有合并。")
    fc = color(font_color) if font_color else None
    bg = color(fill) if fill and fill != "none" else None
    bc = color(border_color) if border_color else None
    if borders is False and (border_style or border_color):
        raise TableError("borders=false 是去掉边框，不能再写边框样式或颜色")
    if autofit and column_width or autofit_rows and row_height:
        raise TableError("自动调整和指定宽度（高度）只能写一个")
    if border_color and not borders and not border_style and rng.Borders.LineStyle in (None, -4142):
        raise TableError("这里没有边框，或边框不统一，只改颜色会多画出线来。请同时写 border_style，如 thin。")
    ctx.begin(b)
    for part in [box(ws, x, c1, y, c2) for x, y in pieces(ws, r1, r2)]:
        if number_format is not None:
            part.NumberFormat = number_format
        if bold is not None:
            part.Font.Bold = bold
        if italic is not None:
            part.Font.Italic = italic
        if font:
            part.Font.Name = font
        if size:
            part.Font.Size = size
        if fc is not None:
            part.Font.Color = fc
        if fill == "none":
            part.Interior.Pattern = -4142
        elif bg is not None:
            part.Interior.Color = bg
        if align:
            part.HorizontalAlignment = {"left": -4131, "center": -4108, "right": -4152}[align]
        if vertical:
            part.VerticalAlignment = {"top": -4160, "center": -4108, "bottom": -4107}[vertical]
        if wrap is not None:
            part.WrapText = wrap
        if borders is False:
            part.Borders.LineStyle = -4142
        elif border_style or borders:
            line, weight = {"thin": (1, 2), "medium": (1, -4138), "thick": (1, 4), "dash": (-4115, 2), "dot": (-4118, 2), "double": (-4119, None)}[border_style or "thin"]
            part.Borders.LineStyle = line
            if weight and border_style:
                part.Borders.Weight = weight
        if bc is not None:
            part.Borders.Color = bc
    if merge is not None:
        rng.Merge() if merge else rng.UnMerge()
    kept = []  # 给隐藏的行列设宽高，WPS 会把它们放出来，所以跳过
    if column_width or autofit:
        hid = {c for _, x, _, y in span(ws, r1, c1, r1, c2, "col", 10**9) for c in _range(x, y + 1)}
        kept += [f"{col_name(c)} 列" for c in sorted(hid)]
        for c in _range(c1, c2 + 1) if hid else [None]:
            part = rng if c is None else box(ws, r1, c, r2, c)
            if c in hid:
                continue
            if autofit:
                part.EntireColumn.AutoFit()
            else:
                part.ColumnWidth = column_width
    if row_height or autofit_rows:
        hid = set(hidden_rows(ws, r1, r2))
        kept += [f"第 {x} 行" for x in runs(sorted(hid))]
        shown = [tuple(map(int, (x.split("-") * 2)[:2])) for x in runs(r for r in _range(r1, r2 + 1) if r not in hid)] if hid else [(r1, r2)]
        for x, y in shown:
            part = box(ws, x, c1, y, c2)
            if autofit_rows:
                part.EntireRow.AutoFit()
            else:
                part.RowHeight = row_height
    if grid(rng, "Formula") != old:
        raise TableError("改格式后内容变了。")
    return {"formatted": addr((r1, c1, r2, c2)), "sample": rng.Cells(1, 1).Text} | ({"kept_hidden": f"{'、'.join(few(kept, 10))} 是隐藏的，没有动"} if kept else {}) | {"unsaved": True}


# ---------- 保存 ----------

@tool("save", 300)
def save_book(ctx, path: Path_,
              as_path: Annotated[str | None, Field(description="另存为的新文件完整路径（推荐，原文件不动）")] = None,
              overwrite_original: Annotated[bool, Field(description="用户明确要求直接改原文件时才用，会先自动备份")] = False) -> dict:
    """保存。默认要另存成新文件；改完不保存就等于没改。"""
    out = ctx.save(path, as_path, overwrite_original)
    if p := [w.Name for w in ctx.book(out["saved"]).wb.Worksheets if pivots(w)]:
        out["pivots"] = f"{'、'.join(p)} 有透视表，改过数据又没刷新的话，请先 refresh_pivots 再保存一次"
    if e := errors(ctx.book(out["saved"]).wb):
        out["formula_errors"] = {k: few(v) for k, v in e.items()}
    return out | {"bytes": os.path.getsize(out["saved"])}


@tool("write", 300)
def undo(ctx, path: Path_, steps: Annotated[int, Field(description="退几步", ge=1, le=20)] = 1) -> dict:
    """撤销最近的改动，退回到那一步之前，更早的改动都还在。只退后台的表；已经存进文件的，退回后要再 save_book 才会改文件。"""
    return ctx.undo(path, steps)


@tool()
def close_book(ctx, path: Path_, discard: Annotated[bool, Field(description="放弃没保存的改动")] = False) -> dict:
    """关闭表格。有没保存的改动时会拒绝，除非 discard=true。"""
    return ctx.close(path, discard)


@tool("save", 300)
def export_pdf(ctx, path: Path_, pdf_path: Annotated[str, Field(description="PDF 完整路径")],
               sheet: Annotated[str | None, Field(description="只导出这一张；不写就导出整个文件")] = None) -> dict:
    """导出 PDF，按表格自己的打印设置分页。"""
    dst = norm(pdf_path)
    if not dst.lower().endswith(".pdf") or os.path.exists(dst):
        raise TableError(f"请换一个还不存在的 .pdf 文件名：{dst}")
    if not os.path.isdir(os.path.dirname(dst)):
        raise TableError(f"文件夹不存在：{os.path.dirname(dst)}")
    target = ctx.sheet(path, sheet)[1] if sheet else ctx.book(path).wb
    # WPS 不能直接导出到 \\服务器 开头的网络路径，所以先在本地生成，再复制过去
    with tempfile.TemporaryDirectory(prefix="wps导出_", ignore_cleanup_errors=True) as d:
        tmp = os.path.join(d, "p.pdf")
        target.ExportAsFixedFormat(0, tmp)
        if not os.path.exists(tmp):
            raise TableError("WPS 没有生成 PDF")
        try:
            shutil.copyfile(tmp, dst)
        except OSError as e:
            raise TableError(f"PDF 生成了，但存不到 {dst}：{e.strerror}。请检查网络和写入权限；那里如果留下了同名文件，是不完整的。") from None
    return {"pdf": dst, "bytes": os.path.getsize(dst)}
