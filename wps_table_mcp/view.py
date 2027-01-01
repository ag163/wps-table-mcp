"""清空、查找、筛选、冻结表头、下拉选项、填写限制。"""

import re
import unicodedata
from datetime import datetime, timedelta
from typing import Annotated, Any, Literal

from pydantic import Field

from .grid import (TOTAL, addr, box, column_of, errors, extent, few, formula_grid, grid, hidden_rows, new_errors, runs, span,
                   crosses, no_pivot, pieces, titles)
from .registry import Path_, Rng, Sheet, tool
from . import values as unit
from .values import EPOCH, TableError, a1, dec, from_wps, parse_date, parse_number, parse_range, to_serial

_range = range  # 工具参数里也叫 range，留一个原来的


@tool("write")
def clear_range(ctx, path: Path_, sheet: Sheet, range: Rng,
                clear_formulas: Annotated[bool, Field(description="区域里有公式时也清掉")] = False,
                what: Annotated[Literal["contents", "formats", "all"], Field(description="contents 只清内容；formats 只清格式（字体、底色、边框、数字格式、合并、自动标色），内容留着；all 全清，连下拉选项、批注")] = "contents") -> dict:
    """清空内容（默认，格式和下拉留着），或只清格式，或全清。有公式时先拒绝；返回清掉了什么。"""
    b, ws = ctx.sheet(path, sheet, True)
    r1, c1, r2, c2 = parse_range(range, *extent(ws))
    rng = box(ws, r1, c1, r2, c2)
    for m in span(ws, r1, c1, r2, c2, "merge", 10**9):
        if m[0] < r1 or m[1] < c1 or m[2] > r2 or m[3] > c2:
            raise TableError(f"区域只盖住了合并单元格 {addr(m)} 的一部分，请把 range 写到包住它，或避开它。")
    vals, shown, fs = grid(rng), grid(rng, "Value"), grid(rng, "Formula")
    if what == "formats":
        merged = [addr(m) for m in span(ws, r1, c1, r2, c2, "merge", 40)]
        dates = [a1(r1 + i, c1 + j) for i, row in enumerate(shown) for j, v in enumerate(row) if isinstance(v, datetime)]
        ctx.begin(b)
        for x, y in pieces(ws, r1, r2):
            box(ws, x, c1, y, c2).ClearFormats()
        if grid(rng, "Formula") != fs:
            raise TableError("清格式后内容变了，请 close_book(discard=true) 放弃这次改动。")
        out = {"formats_cleared": addr((r1, c1, r2, c2))}
        if merged:
            out["unmerged"] = few(merged)
        if dates:
            out["note"] = f"{'、'.join(few(dates, 5))} 是日期，去掉格式后会显示成一串数字，要恢复请用 format_range 设 number_format=yyyy-mm-dd"
        return out | {"unsaved": True}
    has = [a1(r1 + i, c1 + j) for i, row in enumerate(fs) for j, f in enumerate(row)
           if isinstance(f, str) and f.startswith("=") and f != vals[i][j]]
    if has and not clear_formulas:
        raise TableError(f"这些格子里是公式，没有清空：{'、'.join(few(has))}。确实要清掉公式时用 clear_formulas=true。")
    gone = [f"{a1(r1 + i, c1 + j)} {from_wps(v, shown[i][j])}" for i, row in enumerate(vals) for j, v in enumerate(row) if v not in (None, "")]
    if not gone and not has and what == "contents":
        return {"cleared": 0, "note": "本来就是空的"}
    no_pivot(ws, crosses(r1, c1, r2, c2), "不能只清一部分。要去掉整个透视表请用 delete_pivot。")
    before = errors(b.wb)
    ctx.begin(b)
    for x, y in pieces(ws, r1, r2):
        part = box(ws, x, c1, y, c2)
        part.ClearContents() if what == "contents" else part.Clear()
    ctx.calc()
    if any(v is not None for row in grid(rng) for v in row):
        raise TableError("有些格子没有清掉，请 close_book(discard=true) 放弃这次改动。")
    out = {"cleared": len(gone), "content": few(gone, 40)} | ({"also_cleared": "格式、下拉选项、批注"} if what == "all" else {})
    if h := hidden_rows(ws, r1, r2):
        out["hidden_rows_cleared"] = runs(h)
    if e := new_errors(before, errors(b.wb)):
        out["new_errors"] = e
    return out | {"unsaved": True}


def flat(s) -> str:
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", str(s))).lower()


@tool()
def find_cells(ctx, path: Path_, text: Annotated[str, Field(description="要找的内容，默认按字面找")],
               sheet: Annotated[str | None, Field(description="只找这一张；不写就找所有工作表（含隐藏的）")] = None,
               exact: Annotated[bool, Field(description="true 整格相同才算，false 包含就算")] = False,
               in_formulas: Annotated[bool, Field(description="true 时在公式里找")] = False,
               match_case: Annotated[bool, Field(description="true 时区分大小写、全半角和空格")] = False,
               wildcard: Annotated[bool, Field(description="true 时 * 代表任意几个字，? 代表一个字；要找星号本身写 ~*")] = False) -> dict:
    """在表里找内容，返回位置和那一行的开头几格。不分大小写和全半角，忽略空格；找 1200 也能找到 1,200.00。"""
    norm_ = str if match_case else flat
    want = norm_(text)
    if not flat(text):
        raise TableError("要找的内容是空的")
    n, d = (None, None) if wildcard else (parse_number(text), parse_date(text))
    if wildcard:
        pat = re.compile("".join({"*": ".*", "?": "."}.get(x, re.escape(x[-1])) for x in re.findall(r"~[*?~]|.", want, re.S)), re.S)
        hit_ = lambda s: bool(pat.fullmatch(s) if exact else pat.search(s))  # noqa: E731
    else:
        hit_ = lambda s: s == want if exact else want in s  # noqa: E731
    b = ctx.book(path)
    hits, total = [], 0
    for ws in [ctx.sheet(path, sheet)[1]] if sheet else b.wb.Worksheets:
        vals, fs = formula_grid(ws)
        shown = grid(box(ws, 1, 1, *extent(ws)), "Value")
        hid = None
        for r, row in enumerate(vals):
            for c, v in enumerate(row):
                if in_formulas:
                    ok = bool(fs[r][c]) and hit_(norm_(fs[r][c]))
                elif v in (None, ""):
                    continue
                else:
                    ok = hit_(norm_(from_wps(v, shown[r][c]))) or (type(v) is float and bool(n and dec(v) == n[0] or d and v == to_serial(d)))
                if not ok:
                    continue
                total += 1
                if len(hits) >= 100:
                    continue
                hid = set(hidden_rows(ws, 1, len(vals))) if hid is None else hid
                hit = {"cell": f"{ws.Name}!{a1(r + 1, c + 1)}", "value": fs[r][c] if in_formulas else from_wps(v, shown[r][c]),
                       "row": [from_wps(x, shown[r][k]) for k, x in enumerate(row[:8])]}
                hits.append(hit | ({"hidden": True} if r + 1 in hid else {}))
    out = {"found": total, "hits": hits}
    if total > len(hits):
        out["truncated"] = f"只列出前 {len(hits)} 处"
    return out


OPS = {"=": lambda a, b: a == b, "!=": lambda a, b: a != b, ">": lambda a, b: a > b, ">=": lambda a, b: a >= b,
       "<": lambda a, b: a < b, "<=": lambda a, b: a <= b}


def matcher(cond, name):
    """一条筛选条件 → 判断函数(值, 显示值)。"""
    if set(cond) == {"column", "values"} and isinstance(cond["values"], list) and cond["values"]:
        want = {flat(v) for v in cond["values"]}
        nums = {n[0] for v in cond["values"] if (n := parse_number(str(v)))}
        return lambda v, s: flat("" if v is None else from_wps(v, s)) in want or (type(v) is float and dec(v) in nums)
    if set(cond) == {"column", "contains"} and str(cond["contains"]).strip():
        part = flat(cond["contains"])
        return lambda v, s: v is not None and part in flat(from_wps(v, s))
    if set(cond) == {"column", "op", "value"} and cond["op"] in OPS:
        op, x = OPS[cond["op"]], cond["value"]
        if isinstance(x, str) and (d := parse_date(x)):
            x = to_serial(d)
        elif isinstance(x, str) and (n := parse_number(x)):
            x = n[0]
        if isinstance(x, str) or isinstance(x, bool) or x is None:
            raise TableError(f"「{name}」的大小比较要给数字或日期；按文字筛选请用 values 或 contains")
        x = dec(x)
        return lambda v, s: type(v) is float and op(dec(v), x)
    raise TableError(f'筛选条件看不懂：{cond}。写法：{{"column":"部门","values":["教务处"]}}、{{"column":"摘要","contains":"纸"}}、'
                     '{"column":"金额","op":">=","value":1000}')


def show_all(ws):
    for lo in ws.ListObjects:  # 超级表的筛选要单独取消
        if lo.ShowAutoFilter and lo.AutoFilter.FilterMode:
            lo.AutoFilter.ShowAllData()
    if ws.AutoFilterMode:
        if ws.FilterMode:
            ws.ShowAllData()
        ws.AutoFilterMode = False


@tool("write")
def filter_range(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="连标题行，不含合计行，如 A3:H50")],
                 conditions: Annotated[list[dict[str, Any]], Field(description=(
                     '多条要同时满足：{"column":"部门","values":["教务处","总务处"]}、{"column":"摘要","contains":"纸"}、'
                     '{"column":"金额","op":">=","value":1000}（op 可用 = != > >= < <=）。写 [] 就取消筛选、全部显示'))]) -> dict:
    """在表上设筛选，只显示符合条件的行，别的行只是藏起来，不会删。会核对藏对了没有。只想要统计结果时用 summarize。"""
    b, ws = ctx.sheet(path, sheet, True)
    last_r, last_c = extent(ws)
    if not conditions:
        ctx.begin(b)
        show_all(ws)
        left = hidden_rows(ws, 1, last_r)
        return {"filter": "已取消"} | ({"still_hidden": runs(left), "note": "这些行是手动隐藏的，没有动"} if left else {}) | {"unsaved": True}
    r1, c1, r2, c2 = parse_range(range, last_r, last_c)
    r2, c2 = min(r2, last_r), min(c2, last_c)
    if r2 <= r1:
        raise TableError("区域要包含标题行和至少一行数据")
    if m := span(ws, r1 + 1, c1, r2, c2, "merge", 5):
        raise TableError(f"数据里有合并单元格（{'、'.join(map(addr, m))}），筛选后会显示不全，没有筛。")
    rng = box(ws, r1 + 1, c1, r2, c2)
    vals, shown = grid(rng), grid(rng, "Value")
    if t := [r1 + 1 + i for i, row in enumerate(vals) if any(isinstance(v, str) and TOTAL.search(v) for v in row)]:
        raise TableError(f"第 {'、'.join(runs(t))} 行像是合计行，筛选会把它也藏掉。请把 range 缩到不含合计行。")
    head = titles(ws, r1, c1, c2)
    keep, plan = set(_range(len(vals))), []
    for cond in conditions:
        c = column_of(cond.get("column", ""), head, c1, c2)
        if c in [p[0] for p in plan]:
            raise TableError("同一列只能写一条条件")
        test = matcher(cond, cond.get("column"))
        rows = {i for i, row in enumerate(vals) if test(row[c - c1], shown[i][c - c1])}
        keep &= rows
        plan.append((c, rows, cond))
    if not keep:
        return {"visible_rows": 0, "note": "没有符合条件的行，没有设筛选"}
    for lo in ws.ListObjects:
        t = lo.Range
        whole_ = t.Row, t.Column, t.Row + t.Rows.Count - 1 - bool(lo.ShowTotals), t.Column + t.Columns.Count - 1
        if crosses(r1, c1, r2, c2)(*whole_) and (r1, c1, r2, c2) != whole_:
            raise TableError(f"这里是超级表「{lo.Name}」，它自带筛选，range 要正好写它的范围 {addr(whole_)}。")
    replaced = ws.AutoFilter.Range.Address.replace("$", "") if ws.AutoFilterMode else None

    ctx.begin(b)
    show_all(ws)
    manual = {r - r1 - 1 for r in hidden_rows(ws, r1 + 1, r2)}
    hid_below = set(hidden_rows(ws, r2 + 1, last_r)) if r2 < last_r else set()
    area = box(ws, r1, c1, r2, c2)
    all_rows = set(_range(len(vals)))

    def visible():
        return all_rows - {r - r1 - 1 for r in hidden_rows(ws, r1 + 1, r2)} | manual

    def ticks(c, rows):
        """换成「勾选哪几项」：文字用原文，数字用表里显示的样子（每个不同的数只问一次）。"""
        out = {}
        for i in rows:
            v = vals[i][c - c1]
            if v not in out:
                out[v] = ws.Range(a1(r1 + 1 + i, c)).Text if type(v) is float else re.sub("^=", "==", str(v)) if v else "="
        if len(set(out.values())) <= 2:  # 两项以内时 WPS 把 * 和 ? 当通配符，要转义；三项以上又按原文比，不能转义
            out = {v: re.sub(r"[*?]", r"~\g<0>", t) if isinstance(v, str) else t for v, t in out.items()}
        return tuple(sorted(set(out.values())))

    left = all_rows
    for c, rows, cond in plan:
        left = left & rows
        if "op" in cond:  # 比大小先用 WPS 自己的条件，和手工设的一样；结果不对再换成勾选
            x = cond["value"]
            x = to_serial(d) if isinstance(x, str) and (d := parse_date(x)) else parse_number(str(x))[0] if isinstance(x, str) else x
            area.AutoFilter(c - c1 + 1, f"{'<>' if cond['op'] == '!=' else cond['op']}{x}")
            if visible() == left | manual:
                continue
            if len({vals[i][c - c1] for i in rows}) > 3000:
                break
        area.AutoFilter(c - c1 + 1, ticks(c, rows), 7)
    # 紧挨着下面的合计行，WPS 会自作主张算进筛选里藏掉，这里放回来
    swallowed = sorted(set(hidden_rows(ws, r2 + 1, last_r)) - hid_below) if r2 < last_r else []
    for r in swallowed:
        ws.Range(f"{r}:{r}").EntireRow.Hidden = False
    seen = all_rows - {r - r1 - 1 for r in hidden_rows(ws, r1 + 1, r2)}
    if seen != keep - manual:
        show_all(ws)
        wrong = runs(sorted(r1 + 1 + i for i in seen ^ (keep - manual)))
        raise TableError(f"WPS 筛出来的行和条件对不上（第 {'、'.join(few(wrong, 5))} 行），已取消筛选。")
    out = {"filter": addr((r1, c1, r2, c2)), "visible_rows": len(seen), "hidden_rows": len(vals) - len(seen), "rows": few(runs(sorted(r1 + 1 + i for i in seen)), 30),
           "note": "合计公式算的还是全部数据；只算筛选后的要用 SUBTOTAL(109, …)"}
    if swallowed:
        out["total_row"] = f"第 {'、'.join(runs(swallowed))} 行（合计）保持显示；以后手工改筛选时 WPS 可能又把它藏掉，取消筛选就会回来"
    if replaced:
        out["replaced_filter"] = replaced
    if manual & keep:
        out["manually_hidden"] = {"note": "这些行符合条件，但原来就手动隐藏着", "rows": runs(sorted(r1 + 1 + i for i in manual & keep))}
    return out | {"unsaved": True}


@tool("write")
def freeze_panes(ctx, path: Path_, sheet: Sheet, rows: Annotated[int, Field(description="冻结最上面几行", ge=0, le=100)] = 0,
                 columns: Annotated[int, Field(description="冻结最左边几列", ge=0, le=50)] = 0) -> dict:
    """冻结表头：往下翻时最上面几行、最左边几列不动。两个都写 0 就取消冻结。"""
    b, ws = ctx.sheet(path, sheet)
    ctx.writable(b)
    if ws.Visible != -1:
        raise TableError(f"「{sheet}」是隐藏的工作表，不能设冻结")
    was = b.wb.ActiveSheet.Name
    ctx.begin(b)
    with ctx.offscreen():
        b.wb.Activate()
        ws.Activate()
        w = b.wb.Windows(1)
        w.FreezePanes = False
        w.Split = False
        if rows or columns:
            w.ScrollRow = w.ScrollColumn = 1
            w.SplitRow, w.SplitColumn = rows, columns
            w.FreezePanes = True
        got = (w.SplitRow, w.SplitColumn, bool(w.FreezePanes))
        b.wb.Sheets(was).Activate()
    if got != (rows, columns, bool(rows or columns)):
        raise TableError("冻结没有设成功")
    return {"frozen": f"上面 {rows} 行，左边 {columns} 列" if rows or columns else "已取消", "unsaved": True}


Prompt = Annotated[str | None, Field(description="选中格子时弹出的提示，如 请填实发金额", max_length=255)]
Message = Annotated[str | None, Field(description="填错时弹出的话", max_length=225)]


def hints(v, prompt, message):
    if prompt:
        v.InputMessage, v.ShowInput = prompt, True
    if message:
        v.ErrorMessage = message


@tool("write")
def set_dropdown(ctx, path: Path_, sheet: Sheet, range: Rng,
                 options: Annotated[list[str] | None, Field(description='选项，如 ["教务处","总务处"]')] = None,
                 source: Annotated[str | None, Field(description="选项放在表里时写区域，如 名单!A2:A50（只能一行或一列）")] = None,
                 allow_other: Annotated[bool, Field(description="true 时允许手工填选项以外的内容")] = False,
                 prompt: Prompt = None, message: Message = None,
                 remove: Annotated[bool, Field(description="true 去掉下拉")] = False) -> dict:
    """给格子设下拉选项，options 和 source 二选一。已填的内容不动，不在选项里的会列出来。"""
    b, ws = ctx.sheet(path, sheet, True)
    r1, c1, r2, c2 = parse_range(range, *extent(ws))
    rng = box(ws, r1, c1, r2, c2)
    if [bool(options), bool(source), remove].count(True) != 1:
        raise TableError("options、source、remove 要写而且只能写一个")
    if options:
        items = [str(o).strip() for o in options]
        if any(not o or "," in o for o in items) or len(set(items)) != len(items):
            raise TableError("选项不能是空的、不能重复、不能带英文逗号")
        rule = ",".join(items)
        if len(rule) > 255 or rule.startswith("="):
            raise TableError("选项加起来超过 255 个字，请把它们写在一列里，用 source 指过去。")
    elif source:
        name, _, part = source.lstrip("=").rpartition("!")
        name = name.strip("'").replace("''", "'") or sheet
        src = ctx.sheet(path, name)[1]
        t, le, bo, ri = parse_range(part, *extent(src))
        if t != bo and le != ri:
            raise TableError("source 只能是一行或一列")
        cells = box(src, t, le, bo, ri)
        items = [str(from_wps(v, s)) for x, y in zip(grid(cells), grid(cells, "Value")) for v, s in zip(x, y) if v not in (None, "")]
        if not items:
            raise TableError(f"{source} 里是空的")
        quoted = name.replace("'", "''")
        rule = f"='{quoted}'!{cells.Address}"
    old = grid(rng, "Formula")
    ctx.begin(b)
    rng.Validation.Delete()
    if not remove:
        rng.Validation.Add(3, 1, 1, rule)
        rng.Validation.IgnoreBlank = True
        rng.Validation.InCellDropdown = True
        rng.Validation.ShowError = not allow_other
        hints(rng.Validation, prompt, message)
        first = ws.Range(a1(r1, c1)).Validation
        if first.Type != 3 or not first.Formula1:
            raise TableError("下拉没有设成功")
    if grid(rng, "Formula") != old:
        raise TableError("设下拉后内容变了，请 close_book(discard=true) 放弃这次改动。")
    out = {"range": addr((r1, c1, r2, c2)), "dropdown": "已去掉" if remove else few(items, 20)}
    if not remove:
        vals, shown = grid(rng), grid(rng, "Value")
        have = {flat(x) for x in items}
        if bad := [f"{a1(r1 + i, c1 + j)} {from_wps(v, shown[i][j])}" for i, row in enumerate(vals) for j, v in enumerate(row)
                   if v not in (None, "") and flat(from_wps(v, shown[i][j])) not in have]:
            out["not_in_options"] = few(bad)
    return out | {"unsaved": True}


LIMITS = {"whole": (1, "整数"), "decimal": (2, "数字"), "date": (4, "日期"), "time": (5, "时间"), "length": (6, "字数"), "formula": (7, "公式")}
LIMIT_OPS = {"between": 1, "not_between": 2, "=": 3, "!=": 4, ">": 5, "<": 6, ">=": 7, "<=": 8}


def bound(kind, v, name):
    """限制里的边界 → (写给 WPS 的文字, 数值)；写公式时数值是 None。"""
    if isinstance(v, str) and v.strip().startswith("=") and len(v.strip()) > 1:
        return v.strip(), None
    if kind == "date":
        d = parse_date(v) if isinstance(v, str) else None
        if not d:
            raise TableError(f"{name} 要写成 2026-03-01 这样的日期，或 =格子")
        n = dec(to_serial(d))
    elif kind == "time":
        m = re.fullmatch(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", v.strip()) if isinstance(v, str) else None
        if not m or int(m[1]) > 23 or int(m[2]) > 59 or int(m[3] or 0) > 59:
            raise TableError(f"{name} 要写成 08:30 这样的时间，或 =格子")
        n = dec((int(m[1]) * 3600 + int(m[2]) * 60 + int(m[3] or 0)) / 86400)
    else:
        got = parse_number(v) if isinstance(v, str) else None
        if isinstance(v, bool) or v is None or isinstance(v, str) and not got:
            raise TableError(f"{name} 要写数字，或 =格子")
        n = got[0] if got else dec(v)
        if kind != "decimal" and n != int(n) or kind == "length" and n < 0:
            raise TableError(f"{name} 要写整数" + ("，不能是负数" if kind == "length" else ""))
    return f"{n:f}", n


@tool("write")
def limit_input(ctx, path: Path_, sheet: Sheet, range: Rng,
                kind: Annotated[Literal["whole", "decimal", "date", "time", "length", "formula"] | None,
                                Field(description="whole 整数，decimal 数字，date 日期，time 时间，length 字数，formula 自己写公式判断")] = None,
                op: Annotated[Literal["between", "not_between", "=", "!=", ">", "<", ">=", "<="] | None, Field(description="kind=formula 时不写")] = None,
                value: Annotated[float | str | None, Field(description='边界，如 0、"2026-01-01"、"08:30"、"=B1"；kind=formula 时写公式，如 =B2<=C2（按区域左上角那格写）')] = None,
                value2: Annotated[float | str | None, Field(description="between、not_between 的另一头")] = None,
                strict: Annotated[Literal["stop", "warning", "info"], Field(description="stop 不让填，warning 警告后可以继续，info 只提醒")] = "stop",
                prompt: Prompt = None, message: Message = None,
                remove: Annotated[bool, Field(description="true 去掉限制")] = False) -> dict:
    """限制格子能填什么（数据有效性）：数字范围、日期范围、字数等，填错会弹窗。已填的内容不动，不合规的会列出来。选项固定的用 set_dropdown。"""
    import pywintypes
    b, ws = ctx.sheet(path, sheet, True)
    r1, c1, r2, c2 = parse_range(range, *extent(ws))
    rng = box(ws, r1, c1, r2, c2)
    old = grid(rng, "Formula")
    if remove:
        if kind or op or value is not None:
            raise TableError("remove=true 时不要再写别的条件")
        ctx.begin(b)
        rng.Validation.Delete()
        return {"range": addr((r1, c1, r2, c2)), "limit": "已去掉", "unsaved": True}
    if not kind:
        raise TableError("请写 kind，或用 remove=true 去掉限制")
    two = op in ("between", "not_between")
    if kind == "formula":
        if op or value2 is not None or not isinstance(value, str) or not value.strip().lstrip("="):
            raise TableError("kind=formula 时只写 value，如 =B2<=C2")
        f1, n1, f2, n2 = "=" + value.strip().lstrip("="), None, None, None
    else:
        if not op or value is None or two != (value2 is not None):
            raise TableError("请写 op 和 value；between、not_between 还要写 value2，别的不用")
        f1, n1 = bound(kind, value, "value")
        f2, n2 = bound(kind, value2, "value2") if two else (None, None)
        if n1 is not None and n2 is not None and n1 > n2:
            raise TableError("value 比 value2 大，写反了")
    code = LIMITS[kind][0]
    args = [code, {"stop": 1, "warning": 2, "info": 3}[strict], LIMIT_OPS[op] if op else 1, f1] + ([f2] if two else [])
    ctx.begin(b)
    with ctx.standing(b, ws, a1(r1, c1)):  # 公式里的行号按选中的格子算
        rng.Validation.Delete()
        try:
            rng.Validation.Add(*args)
        except pywintypes.com_error:
            raise TableError(f"WPS 不接受这个条件：{f1}{' ~ ' + f2 if f2 else ''}。原来的限制已经去掉，请改好再设，或 close_book(discard=true) 放弃。") from None
        v = rng.Validation
        v.IgnoreBlank, v.ShowError = True, True
        hints(v, prompt, message)
    v = ws.Range(a1(r1, c1)).Validation
    if v.Type != code or op and v.Operator != LIMIT_OPS[op]:
        raise TableError("填写限制没有设成功")
    if grid(rng, "Formula") != old:
        raise TableError("设限制后内容变了，请 close_book(discard=true) 放弃这次改动。")
    vals, shown = grid(rng), grid(rng, "Value")
    filled = [(r1 + i, c1 + j, x, shown[i][j]) for i, row in enumerate(vals) for j, x in enumerate(row) if x not in (None, "")]
    out = {"range": addr((r1, c1, r2, c2)), "limit": describe(v)}
    if kind == "formula" or n1 is None or two and n2 is None:  # 条件里有公式，只能让 WPS 一格格判断
        bad = [(r, c, x, s) for r, c, x, s in filled[:500] if ws.Range(a1(r, c)).Validation.Value is False]
        if len(filled) > 500:
            out["check"] = "已填的内容只核对了前 500 格"
    else:
        num = lambda x: dec(x) if type(x) is float else None  # noqa: E731
        size = lambda x, s: dec(len(str(from_wps(x)))) if kind == "length" else num(x)  # noqa: E731
        test = {"between": lambda x: n1 <= x <= n2, "not_between": lambda x: not n1 <= x <= n2}.get(op) or (lambda x: OPS[op](x, n1))
        bad = [(r, c, x, s) for r, c, x, s in filled if (n := size(x, s)) is None or kind == "whole" and n != int(n) or not test(n)]
    if bad:
        out["already_wrong"] = few(f"{a1(r, c)} {clock(x) if kind == 'time' else from_wps(x, s)}" for r, c, x, s in bad)
    return out | {"unsaved": True}


def clock(x):
    """时间格式的格子读出来是小数，换成 20:00:00 这样；不是一天内的时间就原样返回。"""
    if type(x) is not float or not 0 <= x < 1:
        return from_wps(x)
    n = round(x * 86400)
    return f"{n // 3600:02}:{n // 60 % 60:02}:{n % 60:02}"


def describe(v) -> str:
    """把一条填写限制说成人话。"""
    def say(x):
        x = str(x).lstrip("=")
        try:
            n = float(x)
        except ValueError:
            return x
        if v.Type == 4:
            return f"{EPOCH + timedelta(days=n + unit.shift):%Y-%m-%d}"
        return str(clock(n)) if v.Type == 5 else x
    name = {n: t for n, t in LIMITS.values()}.get(v.Type, "其他")
    if v.Type == 7:
        return f"公式 {v.Formula1}"
    op = {n: t for t, n in LIMIT_OPS.items()}.get(v.Operator, "")
    if op in ("between", "not_between"):
        return f"{name}{'' if op == 'between' else '不'}在 {say(v.Formula1)} ~ {say(v.Formula2)} 之间"
    return f"{name} {op} {say(v.Formula1)}"


def dropdowns(ws) -> tuple[dict[str, str], dict[str, str]]:
    """表里已有的（下拉，其他填写限制），给体检用。一块里规则不一样时 WPS 会报错，就对半分开再问。"""
    import pywintypes
    try:
        areas = ws.Cells.SpecialCells(-4174).Areas
    except pywintypes.com_error:  # 一个都没有时 WPS 会报错
        return {}, {}
    stack = [(a.Row, a.Column, a.Row + a.Rows.Count - 1, a.Column + a.Columns.Count - 1) for a in areas]
    out, limits, asked = {}, {}, 0
    while stack and asked < 1000:
        t, le, bo, ri = stack.pop(0)
        asked += 1
        try:
            v = box(ws, t, le, bo, ri).Validation
            if v.Type == 3:
                out.setdefault(v.Formula1, []).append(addr((t, le, bo, ri)))
            elif v.Type in {n for n, _ in LIMITS.values()}:
                limits.setdefault(describe(v), []).append(addr((t, le, bo, ri)))
        except pywintypes.com_error:
            if ri > le:
                mid = (le + ri) // 2
                stack = [(t, le, bo, mid), (t, mid + 1, bo, ri)] + stack
            elif bo > t:
                mid = (t + bo) // 2
                stack = [(t, le, mid, ri), (mid + 1, le, bo, ri)] + stack
    return tuple({k: ",".join(few(v, 10)) for k, v in x.items()} for x in (out, limits))
