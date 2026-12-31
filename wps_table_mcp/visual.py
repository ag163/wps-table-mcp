"""图表、透视表、条件格式（自动标色）。"""

import os
import re
from collections import Counter
from decimal import Decimal
from typing import Annotated, Any, Literal

from pydantic import Field

from .engine import norm
from .grid import TOTAL, addr, box, check_name, column_of, extent, few, grid, hidden_rows, runs, titles
from .registry import Path_, Rng, Sheet, tool
from .values import TableError, a1, col_name, dec, from_wps, parse_date, parse_range, plain, to_serial
from .view import flat

_range = range  # 工具参数里也叫 range，留一个原来的
KINDS = {"column": 51, "stacked": 52, "bar": 57, "line": 65, "pie": 5, "area": 1, "doughnut": -4120}
HOW = {"sum": (-4157, "合计"), "count": (-4112, "计数"), "average": (-4106, "平均"), "max": (-4136, "最大"), "min": (-4139, "最小")}
RULES = {1: "按数值", 2: "按公式", 3: "色阶", 4: "数据条", 5: "前几名", 6: "图标", 8: "重复值", 9: "按文字", 10: "空白", 12: "高于平均"}


def source(ctx, path, sheet, range_, purpose):
    """数据区 (ws, 标题, 值, 显示值, 行1, 列1, 行2, 列2)。含合计行就拒绝。"""
    b, ws = ctx.sheet(path, sheet)
    last_r, last_c = extent(ws)
    r1, c1, r2, c2 = parse_range(range_, last_r, last_c)
    r2, c2 = min(r2, last_r), min(c2, last_c)
    if r2 <= r1:
        raise TableError("区域要包含标题行和至少一行数据")
    rng = box(ws, r1 + 1, c1, r2, c2)
    vals, shown = grid(rng), grid(rng, "Value")
    if t := [r1 + 1 + i for i, row in enumerate(vals) if any(isinstance(v, str) and TOTAL.search(v) for v in row)]:
        raise TableError(f"第 {'、'.join(runs(t))} 行像是合计行，算进{purpose}会重复。请把 range 缩到不含合计行。")
    return b, ws, titles(ws, r1, c1, c2), vals, shown, r1, c1, r2, c2


def not_numbers(vals, c, c1, r1):
    return [f"{a1(r1 + 1 + i, c)} {from_wps(row[c - c1])}" for i, row in enumerate(vals) if row[c - c1] not in (None, "") and type(row[c - c1]) is not float]


# ---------- 图表 ----------

@tool("write")
def add_chart(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="数据区，连标题行，不含合计行，如 A3:H50")],
              labels: Annotated[str, Field(description="当横轴（饼图的块名）的列，写列标题或列字母")],
              values: Annotated[list[str], Field(description="要画的数字列，可以多列；饼图只能一列")],
              kind: Annotated[Literal["column", "stacked", "bar", "line", "pie", "area", "doughnut"],
                              Field(description="column 柱形，stacked 堆积柱形，bar 横条，line 折线，pie 饼图，area 面积，doughnut 圆环")] = "column",
              title: str | None = None,
              at: Annotated[str | None, Field(description="图表左上角放在哪一格；不写就放在数据右边")] = None,
              width: Annotated[float, Field(ge=100, le=2000)] = 480, height: Annotated[float, Field(ge=80, le=2000)] = 288,
              show_values: Annotated[bool, Field(description="在图上标出数字")] = True,
              image_path: Annotated[str | None, Field(description="同时存一张 PNG，可以看一眼效果；写完整路径")] = None) -> dict:
    """在表里插入图表，会核对图取的就是这几列。同一个名称有多行时不会自动加总，要先用 create_pivot 或 summarize。"""
    b, ws, head, vals, shown, r1, c1, r2, c2 = source(ctx, path, sheet, range, "图表")
    ctx.sheet(path, sheet, True)
    lc, vcs = column_of(labels, head, c1, c2), [column_of(v, head, c1, c2) for v in values]
    if not vcs or len(set(vcs)) != len(vcs):
        raise TableError("values 至少写一列，不能重复")
    round_ = kind in ("pie", "doughnut")
    if round_ and len(vcs) > 1:
        raise TableError("饼图、圆环图只能画一列数字")
    if bad := [x for c in vcs for x in not_numbers(vals, c, c1, r1)]:
        raise TableError(f"这些格子不是数字，图上会当成 0：{'、'.join(few(bad, 10))}。存成文本的数字可先用 fix_text_numbers 转换。")
    if round_ and any((row[vcs[0] - c1] or 0) < 0 for row in vals):
        raise TableError("有负数，饼图表示不了，请换成柱形图")
    image = norm(image_path) if image_path else None
    if image and (not image.lower().endswith(".png") or os.path.exists(image) or not os.path.isdir(os.path.dirname(image))):
        raise TableError(f"图片请换一个还不存在的 .png 文件名，文件夹要已存在：{image}")
    last_r, last_c = extent(ws)
    r, c = parse_range(at, 1, 1)[:2] if at else (r1, last_c + 2)
    if not at and (used := [co.BottomRightCell.Row for co in ws.ChartObjects() if co.BottomRightCell.Column >= c]):
        r = max(used) + 2  # 已有图表就往下排，不叠在一起
    spot = ws.Range(a1(r, c))

    ctx.begin(b)
    co = ws.ChartObjects().Add(spot.Left, spot.Top, width, height)
    try:
        t, k = co.TopLeftCell, co.BottomRightCell
        if any(v not in (None, "") for row in grid(box(ws, t.Row, t.Column, k.Row, k.Column)) for v in row):
            raise TableError(f"图表放在 {a1(r, c)} 会盖住表里的内容，请换个位置。")
        ch = co.Chart
        while ch.SeriesCollection().Count:
            ch.SeriesCollection(1).Delete()
        ch.ChartType = KINDS[kind]
        quoted = "='" + sheet.replace("'", "''") + "'!"
        for vc in vcs:
            s = ch.SeriesCollection().NewSeries()
            s.Name = quoted + ws.Range(a1(r1, vc)).Address if grid(ws.Range(a1(r1, vc)))[0][0] else str(head[vc - c1] or col_name(vc))
            s.Values = box(ws, r1 + 1, vc, r2, vc)
            s.XValues = box(ws, r1 + 1, lc, r2, lc)
            if show_values:
                s.HasDataLabels = True
                if round_:
                    d = s.DataLabels()
                    d.ShowCategoryName, d.ShowPercentage = True, True
        ch.HasTitle = bool(title)
        if title:
            ch.ChartTitle.Text = title
        ch.HasLegend = len(vcs) > 1
        if len(vcs) > 1:
            ch.Legend.Position = -4107
        if not round_:
            if any((row[v - c1] or 0) < 0 for row in vals for v in vcs):
                ch.Axes(1).TickLabelPosition = -4134  # 有负数时，名称放到最下面，不压在柱子上
            if kind == "bar":
                ch.Axes(1).ReversePlotOrder = True  # 横条图默认从下往上排，倒过来和表里顺序一致
        hid = hidden_rows(ws, r1 + 1, r2)
        for vc, i in zip(vcs, _range(1, len(vcs) + 1)):  # 核对图取的是哪块数据；有空格子时 WPS 读不出图上的数，所以比对引用
            f = ch.SeriesCollection(i).Formula
            if not all(box(ws, r1 + 1, x, r2, x).Address in f for x in (vc, lc)):
                raise TableError(f"图取的数据不是表里的 {col_name(vc)} 列，没有保留这张图。")
        if image:
            ch.Export(image)
            if not os.path.exists(image):
                raise TableError("图片没有存成功")
    except BaseException:
        co.Delete()
        raise
    out = {"chart": co.Name, "kind": kind, "placed": f"{t.Address}:{k.Address}".replace("$", ""), "points": len(vals), "series": [str(ch.SeriesCollection(i).Name) for i in _range(1, len(vcs) + 1)]}
    notes = []
    names = Counter(str(from_wps(row[lc - c1], shown[i][lc - c1])) for i, row in enumerate(vals))
    if again := [k for k, n in names.items() if n > 1]:
        notes.append(f"「{'、'.join(few(again, 5))}」在表里有多行，图上是分开画的，没有加总")
    if hid:
        notes.append(f"第 {'、'.join(runs(hid))} 行是隐藏的，图上不显示")
    if len(vals) > 30:
        notes.append(f"有 {len(vals)} 个点，图会比较挤")
    return out | ({"image": image} if image else {}) | ({"notes": notes} if notes else {}) | {"unsaved": True}


@tool("write")
def delete_chart(ctx, path: Path_, sheet: Sheet, chart: Annotated[str, Field(description="图表名，inspect_sheet 会列出来")]) -> dict:
    """删除一张图表，表里的数据不动。要改图表就先删再重新画。"""
    b, ws = ctx.sheet(path, sheet, True)
    names = [c.Name for c in ws.ChartObjects()]
    if names.count(chart) != 1:
        raise TableError(f"没有叫「{chart}」的图表，或有重名。这张表里有：{'、'.join(names) or '没有图表'}")
    ctx.begin(b)
    ws.ChartObjects(chart).Delete()
    return {"deleted": chart, "left": [c.Name for c in ws.ChartObjects()], "unsaved": True}


# ---------- 透视表 ----------

def r1c1(sheet, r1, c1, r2, c2):
    return "'" + sheet.replace("'", "''") + f"'!R{r1}C{c1}:R{r2}C{c2}"


def pivot_total(how, nums, filled):
    if how == "count":
        return Decimal(filled)
    if not nums:
        return None
    return {"sum": sum(nums), "average": sum(nums) / len(nums), "max": max(nums), "min": min(nums)}[how]


def close(a, b):
    return b is None or (type(a) is float and abs(dec(a) - b) <= max(abs(b), 1) * Decimal("1e-9"))


@tool("write", 300)
def create_pivot(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="数据区，连标题行，不含合计行，如 A3:H50")],
                 rows: Annotated[list[str], Field(description="放在行上的列，如 [\"部门\"]")],
                 values: Annotated[list[dict[str, str]], Field(description='要统计的列：[{"column":"金额","how":"sum"}]，how 可用 sum count average max min')],
                 new_sheet: Annotated[str, Field(description="透视表放进这张新工作表")],
                 columns: Annotated[list[str] | None, Field(description="放在列上的列，如 [\"月份\"]")] = None,
                 filters: Annotated[list[str] | None, Field(description="放在顶上当筛选的列")] = None,
                 number_format: Annotated[str, Field(description="数字格式")] = "#,##0.00") -> dict:
    """建透视表（放在新工作表里），会把结果和原数据另外算一遍核对。只想知道数、不需要透视表时用 summarize。"""
    b, ws, head, vals, shown, r1, c1, r2, c2 = source(ctx, path, sheet, range, "透视表")
    ctx.writable(b)
    check_name(b.wb, new_sheet)
    own = grid(box(ws, r1, c1, r1, c2))[0]
    names = [str(from_wps(h)).strip() if h not in (None, "") else "" for h in own]
    if empty := [col_name(c1 + i) for i, n in enumerate(names) if not n]:
        raise TableError(f"{'、'.join(empty)} 列在标题行（第 {r1} 行）没有标题，透视表要求每列都有。两层表头或合并的标题要先整理成一行。")
    if dup := [n for n, k in Counter(names).items() if k > 1]:
        raise TableError(f"标题重复：{'、'.join(dup)}，透视表分不清，请先改成不一样的名字。")
    place = {}
    for kind, cols in ((1, rows), (2, columns or []), (3, filters or [])):
        for x in cols:
            c = column_of(x, head, c1, c2)
            if c in place:
                raise TableError(f"「{x}」用了两次")
            place[c] = kind
    if not rows or not values:
        raise TableError("rows 和 values 至少各写一列")
    data = []
    for v in values:
        if set(v) - {"column", "how"} or "column" not in v or v.get("how", "sum") not in HOW:
            raise TableError(f"统计方式看不懂：{v}")
        data.append((column_of(v["column"], head, c1, c2), v.get("how", "sum")))
    if len(set(data)) != len(data):
        raise TableError("同一列的同一种统计写了两次")
    if clash := [names[c - c1] for c, _ in data if c in place]:
        raise TableError(f"「{'、'.join(clash)}」不能既分组又统计")
    if bad := [x for c, how in data if how != "count" for x in not_numbers(vals, c, c1, r1)]:
        raise TableError(f"这些格子不是数字，透视表不会算进去：{'、'.join(few(bad, 10))}。存成文本的数字可先用 fix_text_numbers 转换。")

    ctx.begin(b)
    was = b.wb.ActiveSheet.Name
    ps = b.wb.Worksheets.Add(None, b.wb.Sheets(b.wb.Sheets.Count))
    try:
        ps.Name = new_sheet
        cache = b.wb.PivotCaches().Create(1, r1c1(sheet, r1, c1, r2, c2))
        top = len(filters or []) + 2 if filters else 1
        pt = cache.CreatePivotTable(r1c1(new_sheet, top, 1, top, 1).split(":")[0], f"透视_{new_sheet}"[:60])
        for kind in (3, 1, 2):
            for i, c in enumerate([c for c, k in place.items() if k == kind], 1):
                f = pt.PivotFields(names[c - c1])
                f.Orientation = kind
                f.Position = i if kind != 3 else 1
        for c, how in data:
            cap = names[c - c1] + HOW[how][1]
            f = pt.AddDataField(pt.PivotFields(names[c - c1]), cap + " " if cap in names else cap, HOW[how][0])
            f.NumberFormat = "0" if how == "count" else number_format
        pt.RowAxisLayout(1)
        table = grid(pt.TableRange1)
        n = len(data)
        want = [pivot_total(how, [dec(row[c - c1]) for row in vals if type(row[c - c1]) is float], sum(row[c - c1] not in (None, "") for row in vals)) for c, how in data]
        if not all(close(x, y) for x, y in zip(table[-1][-n:], want)):
            raise TableError(f"透视表的总计和原数据对不上（透视表 {table[-1][-n:]}，原数据 {[w and plain(w) for w in want]}），没有保留。")
        checked = "总计和原数据一致"
        if len(rows) == 1:  # 逐组核对
            k = next(c for c, x in place.items() if x == 1)
            groups = {}
            for i, row in enumerate(vals):
                groups.setdefault(flat(from_wps(row[k - c1], shown[i][k - c1]) or "(空白)"), []).append(row)
            area = pt.TableRange1
            wrong, seen = [], 0
            for i, line in enumerate(table[:-1]):
                g = groups.get(flat(from_wps(line[0]) if line[0] is not None else ""))
                if g is None or i == 0:
                    continue
                seen += 1
                for (c, how), x in zip(data, line[-n:]):
                    if not close(x, pivot_total(how, [dec(row[c - c1]) for row in g if type(row[c - c1]) is float], sum(row[c - c1] not in (None, "") for row in g))) and not (x is None and how == "count"):
                        wrong.append(a1(area.Row + i, 1))
            if wrong:
                raise TableError(f"透视表这几行和原数据对不上：{'、'.join(few(wrong))}，没有保留。")
            if seen == len(groups):
                checked = f"{seen} 组和总计都和原数据一致"
        ps.UsedRange.EntireColumn.AutoFit()
        shape = pt.TableRange2.Address.replace("$", "")
    except BaseException:
        ps.Delete()
        raise
    finally:
        b.wb.Sheets(was).Activate()
    preview = [[from_wps(v) for v in line] for line in table[:15]]
    return {"sheet": new_sheet, "range": shape, "source": f"{sheet}!{addr((r1, c1, r2, c2))}", "check": checked, "preview": preview,
            "note": "原数据改了，透视表不会自己变，要用 refresh_pivots 刷新", "unsaved": True}


def pivots(ws):
    return [ws.PivotTables(i) for i in _range(1, ws.PivotTables().Count + 1)]


def pivot_source(pt):
    """(表名, 行1, 列1, 行2, 列2)；不是本文件里的普通区域时返回 None。"""
    m = re.fullmatch(r"=?(?:'((?:[^']|'')+)'|([^'!\[\]]+))!R(\d+)C(\d+):R(\d+)C(\d+)", str(pt.SourceData))
    return (((m[1] or m[2]).replace("''", "'"), *map(int, m.groups()[2:])) if m else None)


@tool("write", 300)
def refresh_pivots(ctx, path: Path_) -> dict:
    """刷新文件里所有透视表。原数据下面接着新加的行（合计行除外）会自动包进来。"""
    b = ctx.book(path)
    ctx.writable(b)
    done, sheets = [], [w.Name for w in b.wb.Worksheets]
    for w in b.wb.Worksheets:
        for pt in pivots(w):
            if not done:
                ctx.begin(b)
            info = {"sheet": w.Name, "source": str(pt.SourceData).lstrip("=")}
            src = pivot_source(pt)
            if src and src[0] in sheets:
                name, r1, c1, r2, c2 = src
                s = b.wb.Worksheets(name)
                last, new = extent(s)[0], r2
                for row in grid(box(s, r2 + 1, c1, last, c2)) if last > r2 else []:
                    if all(v in (None, "") for v in row) or any(isinstance(v, str) and TOTAL.search(v) for v in row):
                        break
                    new += 1
                if new > r2:
                    pt.ChangePivotCache(b.wb.PivotCaches().Create(1, r1c1(name, r1, c1, new, c2)))
                    info["rows_added"] = f"第 {'、'.join(runs(_range(r2 + 1, new + 1)))} 行包进来了"
                info["source"] = f"{name}!{addr((r1, c1, new, c2))}"
            if not pt.RefreshTable():
                raise TableError(f"「{w.Name}」的透视表刷新失败，原数据可能删掉了或改了标题")
            info["last_row"] = [from_wps(v) for v in grid(pt.TableRange1)[-1]]
            done.append(info)
    if not done:
        raise TableError("这个文件里没有透视表")
    ctx.calc()
    return {"refreshed": done, "unsaved": True}


# ---------- 条件格式 ----------

def literal(v):
    """条件里的值 → 公式里的写法。日期写 2026-03-01。"""
    if isinstance(v, bool) or v is None:
        raise TableError("条件里的值要给数字、日期或文字")
    if isinstance(v, str) and (d := parse_date(v)):
        v = to_serial(d)
    if isinstance(v, (int, float)):
        return f"{v:.15g}", dec(float(v))
    raise TableError(f"「{v}」不是数字或日期；按文字标色请用 equals 或 contains")


def rule_of(when, x, area, nums):
    """条件 → (公式, 判断函数)。空白和文字不会被当成 0 或「很大的数」。"""
    num = lambda v: type(v) is float  # noqa: E731
    text = lambda s: '"' + str(s).replace('"', '""') + '"'  # noqa: E731
    k = set(when)
    if k == {"op", "value"} and when["op"] in (">", ">=", "<", "<=", "=", "!="):
        s, n = literal(when["value"])
        op = {"=": "==", "!=": "!="}.get(when["op"], when["op"])
        test = {">": lambda a: a > n, ">=": lambda a: a >= n, "<": lambda a: a < n, "<=": lambda a: a <= n, "==": lambda a: a == n, "!=": lambda a: a != n}[op]
        return f"=AND(ISNUMBER({x}),{x}{'<>' if op == '!=' else when['op']}{s})", lambda v, i: num(v) and test(dec(v))
    if k == {"between"} and isinstance(when["between"], list) and len(when["between"]) == 2:
        (s1, n1), (s2, n2) = map(literal, when["between"])
        return f"=AND(ISNUMBER({x}),{x}>={s1},{x}<={s2})", lambda v, i: num(v) and n1 <= dec(v) <= n2
    if k == {"equals"}:
        t = str(when["equals"])
        return f"=EXACT(UPPER({x}),UPPER({text(t)}))", lambda v, i: isinstance(v, str) and v.upper() == t.upper() or num(v) and str(from_wps(v)) == t
    if k == {"contains"} and str(when["contains"]):
        t = str(when["contains"])
        return f"=ISNUMBER(FIND(UPPER({text(t)}),UPPER({x})))", lambda v, i: v is not None and t.upper() in str(from_wps(v)).upper()
    if k == {"blank"} and when["blank"] is True:
        return f"=LEN({x})=0", lambda v, i: v in (None, "")
    if k == {"duplicates"} and when["duplicates"] is True:  # 不用 COUNTIF：它只比前 15 位，证件号会误报
        low = Counter(v.upper() if isinstance(v, str) else v for v in nums)
        return f"=AND(LEN({x})>0,SUMPRODUCT(--({area}={x}))>1)", lambda v, i: v not in (None, "") and low[v.upper() if isinstance(v, str) else v] > 1
    for name, f in (("top", "LARGE"), ("bottom", "SMALL")):
        if k == {name} and type(when[name]) is int and when[name] > 0:
            order = sorted((v for v in nums if num(v)), reverse=name == "top")
            if not order:
                raise TableError("这一列没有数字")
            n = min(when[name], len(order))
            edge = order[n - 1]
            return (f"=AND(ISNUMBER({x}),{x}{'>=' if name == 'top' else '<='}{f}({area},{n}))",
                    lambda v, i: num(v) and (v >= edge if name == "top" else v <= edge))
    if k == {"formula"} and isinstance(when["formula"], str):
        return "=" + when["formula"].strip().lstrip("="), None
    raise TableError(f'条件看不懂：{when}。可用 {{"op":">","value":1000}}、{{"between":[1,9]}}、{{"equals":"未交"}}、{{"contains":"补"}}、'
                     '{"blank":true}、{"duplicates":true}、{"top":3}、{"bottom":3}、{"formula":"$E3>$F3"}')


@tool("write")
def highlight(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="要标色的区域，只写数据，不含标题和合计行，如 A4:H50")],
              when: Annotated[dict[str, Any], Field(description=(
                  '条件，写一个：{"op":">","value":1000}（op 可用 > >= < <= = !=，value 也可以是 "2026-03-01"）、{"between":[a,b]}、{"equals":"未交"}、'
                  '{"contains":"补"}、{"blank":true}、{"duplicates":true} 重复、{"top":3} 最大几个、{"bottom":3}、'
                  '{"formula":"$E4>$F4"}（按区域第一行写）、{"bars":true} 数据条、{"scale":true} 红黄绿色阶'))],
              column: Annotated[str | None, Field(description="看哪一列来判断，写列字母；写了就整行标色，不写就每格看自己")] = None,
              fill: Annotated[str, Field(description="底色")] = "#FFC7CE", font_color: Annotated[str | None, Field(description="字色，如 #9C0006")] = None,
              bold: bool = False) -> dict:
    """条件格式：符合条件的自动标色，数据变了颜色跟着变。设完逐格核对标得对不对，返回标了哪些行。"""
    from .edit import color
    b, ws = ctx.sheet(path, sheet, True)
    last_r, last_c = extent(ws)
    r1, c1, r2, c2 = parse_range(range, last_r, last_c)
    r2, c2 = min(r2, max(last_r, r1)), min(c2, max(last_c, c1))
    rng = box(ws, r1, c1, r2, c2)
    bg, fc = color(fill), color(font_color) if font_color else None
    if when in ({"bars": True}, {"scale": True}):
        ctx.begin(b)
        n = ws.Cells.FormatConditions.Count
        rng.FormatConditions.AddDatabar() if "bars" in when else rng.FormatConditions.AddColorScale(3)
        if ws.Cells.FormatConditions.Count <= n:
            raise TableError("条件格式没有设成功")
        out = {"range": addr((r1, c1, r2, c2)), "rule": "数据条" if "bars" in when else "色阶（小红大绿）"}
        if "scale" in when:
            cs = rng.FormatConditions(rng.FormatConditions.Count).ColorScaleCriteria
            for i, x in enumerate(("#F8696B", "#FFEB84", "#63BE7B"), 1):
                cs(i).FormatColor.Color = color(x)
        return out | {"unsaved": True}
    key = parse_range(f"{column}1", 1, 1)[1] if column else None
    if column and not re.fullmatch(r"[A-Za-z]{1,3}", column):
        raise TableError("column 请写列字母，如 F")
    if "duplicates" in when and not column and c1 != c2:
        raise TableError("查重复一次看一列：把 range 写成一列，或用 column 指定哪一列（整行标色）")
    if "duplicates" in when and r2 - r1 > 5000:
        raise TableError("超过 5000 行时查重复的标色会让表很卡，没有设。可以用 summarize 按这一列分组计数来找重复。")
    kc1, kc2 = (key, key) if key else (c1, c2)
    judge = grid(box(ws, r1, kc1, r2, kc2))
    x = f"${col_name(key)}{r1}" if key else a1(r1, c1)
    area = box(ws, r1, kc1, r2, kc2).Address
    formula, test = rule_of(when, x, area, [v for row in judge for v in row])

    was = b.wb.ActiveSheet
    ctx.begin(b)
    b.wb.Activate()
    ws.Activate()
    here = ctx.app.ActiveCell.Address
    ws.Range(a1(r1, c1)).Select()  # 公式里的行号是相对选中的格子算的，不先选好，标色会整体错位
    try:
        fcs = rng.FormatConditions.Add(2, None, formula)
        fcs.Interior.Color = bg
        if fc is not None:
            fcs.Font.Color = fc
        if bold:
            fcs.Font.Bold = True
        ctx.calc()
        stop = min(r2, r1 + max(600 // (1 if key else c2 - c1 + 1), 1) - 1)  # 逐格核对颜色较慢，核对约 600 格
        lit = {(r, c) for r in _range(r1, stop + 1) for c in (_range(c1, c2 + 1) if not key else [c1])
               if ws.Range(a1(r, c)).DisplayFormat.Interior.Color == bg}
        plain_ = {(r, c) for r, c in lit if ws.Range(a1(r, c)).Interior.Color == bg}  # 本来就是这个底色的
    finally:
        ws.Range(here).Select()
        was.Activate()
    out = {"range": addr((r1, c1, r2, c2)), "rule": formula}
    if test:
        want = {(r1 + i, c1 if key else c1 + j) for i, row in enumerate(judge) for j, v in enumerate(row) if test(v, i)}
        checked = {p for p in want if p[0] <= stop}
        if lit - plain_ - checked:
            fcs.Delete()
            raise TableError(f"标色位置不对（{'、'.join(few((a1(*p) for p in sorted(lit - plain_ - checked)), 5))}），已去掉这条规则。")
        if miss := sorted(checked - lit):
            out["covered"] = f"{'、'.join(few((a1(*p) for p in miss), 10))} 符合条件，但被先设的规则盖住了，颜色没显示"
        lit = want
    out["matched"] = len({p[0] for p in lit}) if key else len(lit)
    out["rows" if key else "cells"] = few(runs(sorted({p[0] for p in lit})), 30) if key else few((a1(*p) for p in sorted(lit)), 30)
    if r2 > stop:
        out["check"] = f"颜色逐格核对了前 {stop - r1 + 1} 行"
    return out | {"unsaved": True}


@tool("write")
def remove_highlight(ctx, path: Path_, sheet: Sheet, range: Rng) -> dict:
    """去掉区域里的条件格式（自动标色），内容和普通底色不动。整张表就写整个区域。"""
    b, ws = ctx.sheet(path, sheet, True)
    rng = box(ws, *parse_range(range, *extent(ws)))
    n = rng.FormatConditions.Count
    if not n:
        return {"removed": 0, "note": "这里没有条件格式"}
    ctx.begin(b)
    rng.FormatConditions.Delete()
    return {"removed": n, "left_in_sheet": highlights(ws), "unsaved": True}


def highlights(ws) -> list[str]:
    fcs = ws.Cells.FormatConditions
    return few((f"{fcs(i).AppliesTo.Address.replace('$', '')} {RULES.get(fcs(i).Type, '其他')}" for i in _range(1, min(fcs.Count, 50) + 1)), 20)


def charts(ws) -> list[dict]:
    out = []
    for co in ws.ChartObjects():
        ch = co.Chart
        out.append({"name": co.Name, "title": ch.ChartTitle.Text if ch.HasTitle else None, "at": co.TopLeftCell.Address.replace("$", ""), "series": ch.SeriesCollection().Count})
    return out


def objects(ws) -> dict:
    """给体检用：表里已有的图表、透视表、条件格式。"""
    out = {}
    if c := charts(ws):
        out["charts"] = c
    if p := pivots(ws):
        out["pivots"] = [{"name": x.Name, "range": x.TableRange2.Address.replace("$", ""), "source": str(x.SourceData).lstrip("=")} for x in p]
    if h := highlights(ws):
        out["highlights"] = h
    return out
