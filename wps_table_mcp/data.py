"""导入 CSV、分组汇总、两表核对。"""

import csv
import io
import os
import re
from collections import Counter
from decimal import Decimal
from html.parser import HTMLParser
from typing import Annotated

from pydantic import BaseModel, Field

from .engine import norm
from .grid import TOTAL, box, check_name, column_of, extent, few, grid, hidden_rows, runs, titles
from .registry import Path_, Sheet, tool
from .values import MAC, TableError, a1, col_name, dec, from_wps, is_id_column, parse_date, parse_number, parse_range, plain, serial

class HtmlTable(HTMLParser):
    """取出网页里的表格。跨列、跨行的格子只在左上角有内容，其余留空。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows, self.cell, self.skip, self.down, self.at = [], None, 0, set(), 0

    def end_cell(self):
        if self.cell is not None:
            self.rows[-1][self.at] = "".join(self.cell).replace("\xa0", " ").strip()
            self.cell = None

    def handle_starttag(self, tag, attrs):
        if tag in ("style", "script", "title"):
            self.skip += 1
        elif tag == "tr":
            self.end_cell()
            self.rows.append([])
        elif tag in ("td", "th"):
            self.end_cell()
            if not self.rows:
                self.rows.append([])
            row, y = self.rows[-1], len(self.rows) - 1
            while (y, len(row)) in self.down:
                row.append("")
            self.at = len(row)
            a = dict(attrs)
            wide, tall = (max(int(v), 1) if (v := (a.get(k) or "1").strip()).isdigit() else 1 for k in ("colspan", "rowspan"))
            row += [""] * wide
            self.down |= {(y + i, self.at + j) for i in range(1, tall) for j in range(wide)}
            self.cell = []
        elif tag == "br" and self.cell is not None:
            self.cell.append("\n")

    def handle_endtag(self, tag):
        if tag in ("style", "script", "title"):
            self.skip = max(self.skip - 1, 0)
        elif tag in ("td", "th", "tr", "table"):
            self.end_cell()

    def handle_data(self, data):
        if self.cell is not None and not self.skip:
            self.cell.append(re.sub(r"\s+", " ", data))


def separator(text: str) -> str:
    """看前 30 行用的是什么分隔：每行个数最整齐的那个。只看第一行不行，它可能是「银行流水清单」这样的标题。"""
    lines = [x for x in re.sub(r'"[^"]*"', "", text[:200000]).splitlines() if x.strip()][:30]
    best = {}
    for d in ",\t;|":
        n, times = Counter(k for x in lines if (k := x.count(d))).most_common(1)[0] if any(d in x for x in lines) else (0, 0)
        best[d] = (d in lines[0] and lines[0].count(d) == n, times, n) if n else (False, 0, 0)
    if any(v[1] for v in best.values()):
        top = max(v[1] for v in best.values())  # 大多数行都整齐的才算，再比第一行、比个数
        return max((d for d in best if best[d][1] * 2 > top), key=lambda d: (best[d][0], best[d][1], best[d][2]))
    return ","


def decode(raw: bytes) -> tuple[str, str]:
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "UTF-16"
    if b"\0" in raw[:2000]:  # 没写标记的 UTF-16：空字节都在单数位或都在双数位
        low = raw[1:2000:2].count(0) >= raw[0:2000:2].count(0)
        try:
            return raw.decode("utf-16-le" if low else "utf-16-be"), "UTF-16"
        except UnicodeDecodeError:
            pass
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc), {"utf-8-sig": "UTF-8", "gb18030": "GBK"}[enc]
        except UnicodeDecodeError:
            continue
    raise TableError("认不出这个 CSV 的编码，既不是 UTF-8 也不是 GBK")


@tool("write", 600)
def import_csv(ctx, csv_path: Annotated[str, Field(description="CSV、TXT，或财务系统导出的网页格式 .xls 的完整路径")],
               path: Annotated[str, Field(description="放进哪个表格文件；文件不存在就新建")],
               sheet: Annotated[str, Field(description="放到哪张新工作表，不能和已有的重名")],
               has_header: bool = True,
               text_columns: Annotated[list[str] | None, Field(description="强制按文字存的列标题或列字母")] = None) -> dict:
    """导入 CSV、文本、网页格式的假 .xls。自动认编码；学号、证件号、班级 3-1 保持原样；金额转成数字；导完核对行数、每一格和合计。"""
    src = norm(csv_path)
    if not os.path.isfile(src):
        raise TableError(f"找不到文件：{src}")
    with open(src, "rb") as fh:
        raw = fh.read()
    if raw.startswith((b"PK", b"\xd0\xcf\x11\xe0")):
        raise TableError("这是真正的表格文件，请用 open_book 打开。")
    text, enc = decode(raw)
    html = HtmlTable() if text.lstrip().startswith("<") and re.search(r"<table[\s>]", text, re.I) else None
    delim = separator(text)
    csv.field_size_limit(10**7)
    if html:
        html.feed(text)
        html.close()
        rows = html.rows
    else:
        rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
    blank = [i for i, r in enumerate(rows, 1) if not any(x.strip() for x in r)]
    rows = [r for r in rows if any(x.strip() for x in r)]
    if not rows:
        raise TableError("文件里没有内容")
    width = max(map(len, rows))
    ragged = [i for i, r in enumerate(rows, 1) if len(r) != len(rows[0])]
    grid_ = [[(x.replace("\r\n", "\n").replace("\r", "\n") or None) for x in r] + [None] * (width - len(r)) for r in rows]
    head, body = (grid_[0], grid_[1:]) if has_header else ([None] * width, grid_)
    forced = {column_of(t, head, 1, width) for t in text_columns or []}

    kinds, odd, cols = [], {}, []
    for c in range(1, width + 1):
        col = [r[c - 1] for r in body]
        full = [x for x in col if x]
        nums = [parse_number(x) for x in full]
        good = [n for n in nums if n and dec(float(n[0])) == n[0]]
        kind, out = "文字", col
        if not full or c in forced or is_id_column([head[c - 1]], full):
            pass
        elif len(good) * 2 >= len(full) and len({p for _, p in good}) == 1:
            kind, out, bad = "百分比" if good[0][1] else "数字", [], []
            for i, x in enumerate(col):
                n = parse_number(x) if x else None
                if n and dec(float(n[0])) == n[0]:
                    out.append(float(n[0]))
                else:
                    out.append(x)
                    if x:
                        bad.append(f"{a1(i + 1 + has_header, c)} {x}")
            if bad:
                odd[col_name(c)] = few(bad, 10)
        elif all(parse_date(x) for x in full):
            kind, out = "日期", [serial(parse_date(x)) if x else None for x in col]  # 这时目标文件还没打开，是 1904 的下面再减
        kinds.append(kind)
        cols.append(out)

    p = norm(path)
    if p.lower().endswith((".xls", ".et")) and (len(grid_) > 65536 or width > 256):
        raise TableError(f"CSV 有 {len(grid_)} 行、{width} 列，.xls 最多放 65536 行、256 列，多出来的会丢。请换成 .xlsx。")
    is_new = not os.path.exists(p)
    if is_new:
        b = ctx.create(p, sheet)
        ws = b.wb.Worksheets(1)
    else:
        b = ctx.book(p)
        ctx.writable(b)
        check_name(b.wb, sheet)
        if b.mac:
            cols = [[x - MAC if isinstance(x, float) and k == "日期" else x for x in v] for k, v in zip(kinds, cols)]
        ctx.begin(b)
        ws = b.wb.Worksheets.Add(None, b.wb.Sheets(b.wb.Sheets.Count))
        ws.Name = sheet
    if len(grid_) > ws.Rows.Count or width > ws.Columns.Count:
        raise TableError("CSV 的行数或列数超过这个文件能放的上限，.xls 最多 65536 行，请用 .xlsx")
    ctx.begin(b)
    top = 2 if has_header else 1
    end = len(body) + top - 1
    if has_header:
        h = box(ws, 1, 1, 1, width)
        h.NumberFormat = "@"
        quoted = ["'" + x if x and x.startswith("'") else x for x in head]
        h.Value2 = tuple(quoted) if width > 1 else quoted[0]
        h.Font.Bold = True
    if body:
        for c, kind in enumerate(kinds, 1):
            fmt = {"文字": "@", "百分比": "0.00%", "日期": "yyyy-mm-dd"}.get(kind)
            if kind == "日期" and any(x and x % 1 for x in cols[c - 1]):
                fmt = "yyyy-mm-dd hh:mm:ss"
            if fmt:
                box(ws, top, c, end, c).NumberFormat = fmt
        want = list(zip(*cols))
        for c, kind in enumerate(kinds):  # 夹在数字列里的文字前面加撇号按文字写；本来就以撇号开头的也要多加一个，不然会被吃掉
            cols[c] = ["'" + x if isinstance(x, str) and (kind in ("数字", "百分比") or x.startswith("'")) else x for x in cols[c]]
        data = list(zip(*cols))
        for i in range(0, len(data), 5000):
            part = tuple(data[i:i + 5000])
            box(ws, top + i, 1, top + i + len(part) - 1, width).Value2 = part if len(part) > 1 or width > 1 else part[0][0]
        back = grid(box(ws, top, 1, end, width))
        diff = [a1(top + i, j + 1) for i, r in enumerate(want) for j, x in enumerate(r) if (back[i][j] or None) != (x or None) and back[i][j] != x]
    else:
        back, diff = [], []
    if diff:
        raise TableError(f"导入后有 {len(diff)} 格和 CSV 不一样（如 {'、'.join(diff[:10])}）。")
    ws.UsedRange.EntireColumn.AutoFit()
    out = {"path": p, "sheet": sheet, "encoding": enc, "rows": len(body), "columns": {}, "check": f"{len(body)} 行 × {width} 列逐格核对一致"}
    for c, kind in enumerate(kinds, 1):
        info = {"title": head[c - 1], "type": kind}
        if kind == "数字":
            info["sum"] = plain(sum((dec(r[c - 1]) for r in back if isinstance(r[c - 1], float)), Decimal(0)))
        if col_name(c) in odd:
            info["kept_as_text"] = odd[col_name(c)]
        out["columns"][col_name(c)] = info
    if blank:
        out["blank_lines_skipped"] = few(blank)
    if ragged:
        out["uneven_lines"] = {"note": "这些行的列数和第一行不一样，内容都保留了，请核对", "lines": few(ragged)}
    if is_new:
        b.wb.Save()
        b.dirty = False
        b.steps.clear()  # 新文件，导入之前是空的，没什么可退
    else:
        out["unsaved"] = True
    return out


def table(ctx, path, sheet, range_):
    """读成 (标题, [(行号, 行)], 起始列, 结束列, 隐藏行)；合计行单独列出。"""
    _, ws = ctx.sheet(path, sheet)
    last_r, last_c = extent(ws)
    r1, c1, r2, c2 = parse_range(range_, last_r, last_c)
    r2, c2 = min(r2, last_r), min(c2, last_c)
    if r2 <= r1:
        raise TableError("区域要包含标题行和至少一行数据")
    rng = box(ws, r1, c1, r2, c2)
    vals, shown = grid(rng), grid(rng, "Value")
    rows, totals = [], []
    for i in range(1, len(vals)):
        if all(v in (None, "") for v in vals[i]):
            continue
        is_total = any(isinstance(v, str) and TOTAL.search(v) for v in vals[i])
        (totals if is_total else rows).append((r1 + i, vals[i], shown[i]))
    return titles(ws, r1, c1, c2), rows, totals, c1, c2, [h for h in hidden_rows(ws, r1 + 1, r2)]


def alike(names, others=None):
    """只差空格、全半角、大小写的名字：[(甲, 乙)]。对不上多半是因为这个，提醒一声。"""
    from .view import flat
    out, seen = [], {}
    for n in others if others is not None else []:
        seen.setdefault(flat(n), n)
    for n in names:
        k = flat(n)
        if k in seen and seen[k] != n:
            out.append(f"「{n}」和「{seen[k]}」")
        elif others is None:
            seen.setdefault(k, n)
    return out


def label(v, shown):
    x = from_wps(v, shown)
    return "" if x is None else str(x).strip()


def amounts(rows, col, c1, problems, tag=""):
    """某一列的数，非数字的记进 problems。"""
    out = []
    for r, row, _ in rows:
        v = row[col - c1]
        if type(v) is float:
            out.append(dec(v))
        else:
            out.append(Decimal(0))
            if v not in (None, ""):
                problems.append(f"{tag}{a1(r, col)} {from_wps(v)}")
    return out


@tool()
def summarize(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="连标题行，如 A3:H200")],
              group_by: Annotated[list[str], Field(description="按哪些列分组，写列标题或列字母；写 [] 就只算总数")],
              sum_columns: Annotated[list[str], Field(description="要加总的列")]) -> dict:
    """分组求和、计数，只算不改表。合计行不会重复算，存成文本的数字会单独指出来。"""
    head, rows, totals, c1, c2, hid = table(ctx, path, sheet, range)
    gs = [column_of(g, head, c1, c2) for g in group_by]
    ss = [column_of(s, head, c1, c2) for s in sum_columns]
    problems, groups = [], {}
    cols = [amounts(rows, s, c1, problems) for s in ss]
    for i, (_, row, shown) in enumerate(rows):
        g = groups.setdefault(tuple(label(row[k - c1], shown[k - c1]) for k in gs), [0] + [Decimal(0)] * len(ss))
        g[0] += 1
        for j, col in enumerate(cols):
            g[j + 1] += col[i]
    out = {"columns": group_by + ["行数"] + sum_columns, "groups": [list(k) + [v[0]] + [plain(x) for x in v[1:]] for k, v in groups.items()],
           "total": [len(rows)] + [plain(sum(c, Decimal(0))) for c in cols]}
    if totals:
        out["total_rows_excluded"] = {r: [from_wps(v, s) for v, s in zip(row, sh)] for r, row, sh in totals[:20]}
        if len(totals) > 20:
            out["total_rows_excluded_count"] = len(totals)
    if problems:
        out["not_counted"] = {"note": "这些格子不是数字，没有算进去", "cells": few(problems)}
    if a := alike(["/".join(k) for k in groups]):
        out["look_alike"] = {"note": "这些只差空格、全半角或大小写，分成了不同的组，请问用户是不是同一个", "names": few(a)}
    if h := [x for x in hid if x in {r for r, *_ in rows}]:
        out["hidden_rows_counted"] = runs(h)
    return out


class Side(BaseModel):
    path: str = Field(description="文件完整路径")
    sheet: str
    range: str = Field(description="连标题行，如 A1:F80")
    keys: list[str] = Field(description="用来对上的列，如 [\"姓名\"]，可以多列")
    amount: str | None = Field(None, description="要核对的数字列；不写就只看两边名单对不对得上")


@tool()
def reconcile(ctx, a: Side, b: Side) -> dict:
    """两张表对账：哪边多了、少了、金额差多少，只看不改。两边列名可以不同，keys 按顺序对应。"""
    if bool(a.amount) != bool(b.amount):
        raise TableError("amount 要么两边都写，要么都不写")
    if len(a.keys) != len(b.keys) or not a.keys:
        raise TableError("两边 keys 的列数要一样，而且至少一列")
    sides, problems, notes = [], [], {}
    for tag, s in (("甲表", a), ("乙表", b)):
        head, rows, totals, c1, c2, _ = table(ctx, s.path, s.sheet, s.range)
        ks = [column_of(k, head, c1, c2) for k in s.keys]
        am = amounts(rows, column_of(s.amount, head, c1, c2), c1, problems, tag + " ") if s.amount else [Decimal(0)] * len(rows)
        found = {}
        for (r, row, sh), n in zip(rows, am):
            e = found.setdefault(tuple(label(row[k - c1], sh[k - c1]) for k in ks), [Decimal(0), []])
            e[0] += n
            e[1].append(r)
        sides.append((found, sum(am, Decimal(0)), len(rows)))
        if d := [f"{'/'.join(k)}（第 {'、'.join(map(str, v[1]))} 行）" for k, v in found.items() if len(v[1]) > 1]:
            notes[f"{tag}重复（已加在一起比）"] = few(d)
        if totals:
            notes[f"{tag}合计行（没参与比对）"] = [r for r, *_ in totals[:20]]
    (fa, ta, na), (fb, tb, nb) = sides

    def show(d, only):
        return few(["/".join(k), plain(v[0]), f"第{v[1][0]}行"] for k, v in d.items() if k not in only)
    diff = [["/".join(k), plain(v[0]), plain(fb[k][0]), plain(v[0] - fb[k][0])] for k, v in fa.items() if k in fb and v[0] != fb[k][0]]
    out = {"甲表": {"rows": na, "total": plain(ta)}, "乙表": {"rows": nb, "total": plain(tb)}, "total_diff": plain(ta - tb),
           "same": sum(k in fb and v[0] == fb[k][0] for k, v in fa.items()),
           "different(名称,甲,乙,差)": few(diff, 100), "only_in_甲": show(fa, fb), "only_in_乙": show(fb, fa)}
    if a := alike(["/".join(k) for k in fa if k not in fb], ["/".join(k) for k in fb if k not in fa]):
        out["look_alike"] = {"note": "这些两边只差空格、全半角或大小写，所以没对上，请问用户是不是同一个", "names": few(a)}
    if notes:
        out["notes"] = notes
    if problems:
        out["not_counted"] = {"note": "这些格子不是数字，没有算进去", "cells": few(problems)}
    return out
