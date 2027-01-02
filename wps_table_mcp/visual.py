"""图表、透视表、条件格式（自动标色）。"""

import os
import re
from collections import Counter
from decimal import Decimal
from typing import Annotated, Any, Literal

from pydantic import Field

from .engine import norm
from .grid import TOTAL, addr, box, check_name, column_of, extent, few, formula_grid, grid, hidden_rows, pivot_range, refs, runs, titles, whole_only
from .registry import Path_, Rng, Sheet, tool
from .values import TableError, a1, col_name, dec, from_wps, parse_date, parse_range, plain, to_serial
from .view import flat

_range = range  # 工具参数里也叫 range，留一个原来的
KINDS = {"column": 51, "stacked": 52, "bar": 57, "line": 65, "pie": 5, "area": 1, "doughnut": -4120, "scatter": -4169}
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

Kind = Literal["column", "stacked", "bar", "line", "pie", "area", "doughnut", "scatter"]
KIND_TEXT = "column 柱形，stacked 堆积柱形，bar 横条，line 折线，pie 饼图，area 面积，doughnut 圆环，scatter 散点（labels 要写数字列）"
ImagePath = Annotated[str | None, Field(description="同时存一张 PNG，可以看一眼效果；写完整路径")]


def suits(kind, series, xs):
    """这种图画不画得了。series 是每个系列的数，xs 是横轴的值。"""
    if kind in ("pie", "doughnut"):
        if len(series) > 1:
            raise TableError("饼图、圆环图只能画一列数字")
        if any(type(v) is float and v < 0 for v in series[0]):
            raise TableError("有负数，饼图表示不了，请换成柱形图")
    if kind == "scatter" and any(type(v) is not float for v in xs):
        raise TableError("散点图的横轴要是数字列，而且不能有空格子")


def chart_data(ctx, path, sheet, range_, labels, values, kind):
    b, ws, head, vals, shown, r1, c1, r2, c2 = source(ctx, path, sheet, range_, "图表")
    ctx.sheet(path, sheet, True)
    lc, vcs = column_of(labels, head, c1, c2), [column_of(v, head, c1, c2) for v in values]
    if not vcs or len(set(vcs)) != len(vcs):
        raise TableError("values 至少写一列，不能重复")
    if bad := [x for c in vcs for x in not_numbers(vals, c, c1, r1)]:
        raise TableError(f"这些格子不是数字，图上会当成 0：{'、'.join(few(bad, 10))}。存成文本的数字可先用 fix_text_numbers 转换。")
    suits(kind, [[row[c - c1] for row in vals] for c in vcs], [row[lc - c1] for row in vals])
    notes = []
    names = Counter(str(from_wps(row[lc - c1], shown[i][lc - c1])) for i, row in enumerate(vals))
    if kind != "scatter" and (again := [k for k, n in names.items() if n > 1]):
        notes.append(f"「{'、'.join(few(again, 5))}」在表里有多行，图上是分开画的，没有加总")
    if hid := hidden_rows(ws, r1 + 1, r2):
        notes.append(f"第 {'、'.join(runs(hid))} 行是隐藏的，图上不显示")
    if len(vals) > 30:
        notes.append(f"有 {len(vals)} 个点，图会比较挤")
    return b, ws, head, r1, c1, r2, lc, vcs, notes


def draw(ch, ws, sheet, head, r1, c1, r2, lc, vcs, show_values):
    """把图的数据换成这几列，并核对图取的就是它们。有空格子时 WPS 读不出图上的数，所以比对引用。"""
    while ch.SeriesCollection().Count:
        ch.SeriesCollection(1).Delete()
    quoted = "='" + sheet.replace("'", "''") + "'!"
    for i, vc in enumerate(vcs, 1):
        s = ch.SeriesCollection().NewSeries()
        s.Name = quoted + ws.Range(a1(r1, vc)).Address if grid(ws.Range(a1(r1, vc)))[0][0] else str(head[vc - c1] or col_name(vc))
        s.Values = box(ws, r1 + 1, vc, r2, vc)
        s.XValues = box(ws, r1 + 1, lc, r2, lc)
        s.HasDataLabels = show_values
        if not all(box(ws, r1 + 1, x, r2, x).Address in ch.SeriesCollection(i).Formula for x in (vc, lc)):
            raise TableError(f"图取的数据不是表里的 {col_name(vc)} 列。")


def polish(ch, kind, negative):
    """各种图的细节：饼图标百分比，横条图从上往下排，有负数时名称放最下面。"""
    round_ = kind in ("pie", "doughnut")
    for i in _range(1, ch.SeriesCollection().Count + 1):
        if ch.SeriesCollection(i).HasDataLabels:
            d = ch.SeriesCollection(i).DataLabels()
            d.ShowCategoryName, d.ShowPercentage = round_, round_
    if not round_:
        ch.Axes(1).TickLabelPosition = -4134 if negative else 4
        ch.Axes(1).ReversePlotOrder = kind == "bar"


def axes_ok(ch) -> bool:
    """饼图、圆环图换成别的图后，WPS 的坐标轴是坏的，一设就报错，换回来也不会好。"""
    import pywintypes
    try:
        ch.Axes(1).TickLabelPosition = ch.Axes(1).TickLabelPosition
    except pywintypes.com_error:
        return False
    return True


def redraw(ws, co, kind):
    """照原来的数据、位置、标题、图例新画一张，换掉坐标轴坏了的旧图。"""
    old = co.Chart
    new = ws.ChartObjects().Add(co.Left, co.Top, co.Width, co.Height)
    ch = new.Chart
    ch.ChartType = KINDS[kind]
    while ch.SeriesCollection().Count:
        ch.SeriesCollection(1).Delete()
    for i in _range(1, old.SeriesCollection().Count + 1):
        was, s = old.SeriesCollection(i), ch.SeriesCollection().NewSeries()
        s.Formula = was.Formula
        s.HasDataLabels = was.HasDataLabels
        if s.Formula != was.Formula:
            raise TableError("图表数据没有照搬过去。")
    set_title(ch, old.ChartTitle.Text if old.HasTitle else "")
    set_legend(ch, old.HasLegend)
    name = co.Name
    co.Delete()
    new.Name = name
    return new


def png_path(image_path):
    image = norm(image_path) if image_path else None
    if image and (not image.lower().endswith(".png") or os.path.exists(image) or not os.path.isdir(os.path.dirname(image))):
        raise TableError(f"图片请换一个还不存在的 .png 文件名，文件夹要已存在：{image}")
    return image


def export(ch, image):
    if image:
        ch.Export(image)
        if not os.path.exists(image):
            raise TableError("图片没有存成功")


def covers(ws, co):
    t, k = co.TopLeftCell, co.BottomRightCell
    return any(v not in (None, "") for row in grid(box(ws, t.Row, t.Column, k.Row, k.Column)) for v in row)


def set_title(ch, title):
    ch.HasTitle = bool(title)
    if title:
        ch.ChartTitle.Text = title


def set_legend(ch, on):
    ch.HasLegend = on
    if on:
        ch.Legend.Position = -4107


def chart_info(co):
    ch = co.Chart
    return {"chart": co.Name, "kind": {v: k for k, v in KINDS.items()}.get(ch.ChartType, "其他"), "title": ch.ChartTitle.Text if ch.HasTitle else None,
            "placed": f"{co.TopLeftCell.Address}:{co.BottomRightCell.Address}".replace("$", ""), "series": [str(ch.SeriesCollection(i).Name) for i in _range(1, ch.SeriesCollection().Count + 1)]}


def find_chart(ws, chart):
    found = [c for c in ws.ChartObjects() if c.Name == chart]
    if len(found) != 1:
        raise TableError(f"没有叫「{chart}」的图表，或有重名。这张表里有：{'、'.join(c.Name for c in ws.ChartObjects()) or '没有图表'}")
    return found[0]


@tool("write")
def add_chart(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="数据区，连标题行，不含合计行，如 A3:H50")],
              labels: Annotated[str, Field(description="当横轴（饼图的块名）的列，写列标题或列字母")],
              values: Annotated[list[str], Field(description="要画的数字列，可以多列；饼图只能一列")],
              kind: Annotated[Kind, Field(description=KIND_TEXT)] = "column",
              title: str | None = None,
              at: Annotated[str | None, Field(description="图表左上角放在哪一格；不写就放在数据右边")] = None,
              width: Annotated[float, Field(ge=100, le=2000)] = 480, height: Annotated[float, Field(ge=80, le=2000)] = 288,
              show_values: Annotated[bool, Field(description="在图上标出数字")] = True,
              image_path: ImagePath = None) -> dict:
    """在表里插入图表，会核对图取的就是这几列。同一个名称有多行时不会自动加总，要先用 create_pivot 或 summarize。"""
    b, ws, head, r1, c1, r2, lc, vcs, notes = chart_data(ctx, path, sheet, range, labels, values, kind)
    image = png_path(image_path)
    last_c = extent(ws)[1]
    r, c = parse_range(at, 1, 1)[:2] if at else (r1, last_c + 2)
    if not at and (used := [co.BottomRightCell.Row for co in ws.ChartObjects() if co.BottomRightCell.Column >= c]):
        r = max(used) + 2  # 已有图表就往下排，不叠在一起
    spot = ws.Range(a1(r, c))
    negative = any(type(v) is float and v < 0 for vc in vcs for (v,) in grid(box(ws, r1 + 1, vc, r2, vc)))

    ctx.begin(b)
    co = ws.ChartObjects().Add(spot.Left, spot.Top, width, height)
    try:
        if covers(ws, co):
            raise TableError(f"图表放在 {a1(r, c)} 会盖住表里的内容，请换个位置。")
        ch = co.Chart
        ch.ChartType = KINDS[kind]
        draw(ch, ws, sheet, head, r1, c1, r2, lc, vcs, show_values)
        set_title(ch, title)
        set_legend(ch, len(vcs) > 1)
        polish(ch, kind, negative)
        export(ch, image)
    except BaseException:
        co.Delete()
        raise
    return chart_info(co) | {"points": r2 - r1} | ({"image": image} if image else {}) | ({"notes": notes} if notes else {}) | {"unsaved": True}


def drawn(b, ch):
    """现有图表画的是哪些格子：([每个系列的数], 横轴的值)；有认不出的写法时返回 None。"""
    series, xs = [], None
    for i in _range(1, ch.SeriesCollection().Count + 1):
        got = [x for x in refs(ch.SeriesCollection(i).Formula, "") if x[5]]
        if not got or got[-1][0] not in [w.Name for w in b.wb.Worksheets]:
            return None
        cells = [[v for row in grid(box(b.wb.Worksheets(n), *p)) for v in row] for n, *p, _ in got]
        series.append(cells[-1])
        xs = cells[-2] if len(cells) > 1 else []
    return (series, xs) if series else None


@tool("write")
def change_chart(ctx, path: Path_, sheet: Sheet, chart: Annotated[str, Field(description="图表名，inspect_sheet 会列出来")],
                 kind: Annotated[Kind | None, Field(description="换成哪种图：" + KIND_TEXT)] = None,
                 title: Annotated[str | None, Field(description='新标题；写 "" 去掉标题')] = None,
                 legend: Annotated[bool | None, Field(description="要不要图例")] = None,
                 show_values: Annotated[bool | None, Field(description="要不要在图上标数字")] = None,
                 range: Annotated[str | None, Field(description="换数据时写，连标题行，不含合计行；要和 labels、values 一起写")] = None,
                 labels: Annotated[str | None, Field(description="换数据时写，当横轴的列")] = None,
                 values: Annotated[list[str] | None, Field(description="换数据时写，要画的数字列")] = None,
                 at: Annotated[str | None, Field(description="把左上角挪到哪一格")] = None,
                 width: Annotated[float | None, Field(ge=100, le=2000)] = None, height: Annotated[float | None, Field(ge=80, le=2000)] = None,
                 new_name: Annotated[str | None, Field(description="图表改名", min_length=1, max_length=60)] = None,
                 image_path: ImagePath = None) -> dict:
    """修改已有的图表：类型、标题、图例、数字、数据范围、位置、大小。没写的保持原样。"""
    b, ws = ctx.sheet(path, sheet, True)
    co = find_chart(ws, chart)
    ch = co.Chart
    if all(x is None for x in (kind, title, legend, show_values, range, labels, values, at, width, height, new_name)):
        raise TableError("没有写要改什么")
    fresh = [x is not None for x in (range, labels, values)]
    if any(fresh) and not all(fresh):
        raise TableError("换数据时 range、labels、values 要一起写")
    if new_name and new_name != chart and new_name.lower() in [c.Name.lower() for c in ws.ChartObjects() if c.Name != chart]:
        raise TableError(f"已经有叫「{new_name}」的图表")
    if ch.PivotLayout is not None and (any(fresh) or kind == "scatter"):
        raise TableError("这是透视图，数据跟着透视表走，要换数据请用 change_pivot 改透视表。")
    image = png_path(image_path)
    now = kind or {v: k for k, v in KINDS.items()}.get(ch.ChartType)
    notes, data, negative = [], None, None
    if any(fresh):
        if not now:
            raise TableError("这张图是特殊类型，换数据时请同时写 kind")
        _, _, head, r1, c1, r2, lc, vcs, notes = chart_data(ctx, path, sheet, range, labels, values, now)
        data = head, r1, c1, r2, lc, vcs
        negative = any(type(v) is float and v < 0 for vc in vcs for (v,) in grid(box(ws, r1 + 1, vc, r2, vc)))
    elif kind:
        if got := drawn(b, ch):
            suits(kind, *got)
            negative = any(type(v) is float and v < 0 for s in got[0] for v in s)
        elif kind in ("pie", "doughnut", "scatter"):
            raise TableError("认不出这张图的数据在哪，换成这种图请同时写 range、labels、values")
    ctx.begin(b)
    if at or width or height:
        was = co.Left, co.Top, co.Width, co.Height
        clear = not covers(ws, co)
        if at:
            spot = ws.Range(a1(*parse_range(at, 1, 1)[:2]))
            co.Left, co.Top = spot.Left, spot.Top
        if width:
            co.Width = width
        if height:
            co.Height = height
        if clear and covers(ws, co):
            co.Left, co.Top, co.Width, co.Height = was
            raise TableError("这样放会盖住表里的内容，图表没有动，请换个位置或大小。")
    try:
        if kind:
            ch.ChartType = KINDS[kind]
        if data and not ch.SeriesCollection().Count and ch.PivotLayout is None:  # 空图加系列时设不上名字，换一张新的
            co = redraw(ws, co, now)
            ch = co.Chart
        if now and now not in ("pie", "doughnut") and (kind or data or show_values) and not axes_ok(ch):
            if ch.PivotLayout is not None:
                raise TableError("这张透视图用过饼图样式，WPS 换不成别的图，请在 WPS 里删掉重插。")
            co = redraw(ws, co, now)
            ch = co.Chart
            notes.append("饼图、圆环图没有坐标轴，所以按原来的数据和位置重画了一张；单独调过的颜色、字体要重新设")
        if data:
            labelled = show_values if show_values is not None else any(ch.SeriesCollection(i).HasDataLabels for i in _range(1, ch.SeriesCollection().Count + 1))
            draw(ch, ws, sheet, *data, labelled)
            if ch.ChartType != KINDS[now]:  # 旧系列删光再加新的，类型有时会退回默认的
                ch.ChartType = KINDS[now]
            if legend is None:
                set_legend(ch, len(data[5]) > 1)
        elif show_values is not None:
            for i in _range(1, ch.SeriesCollection().Count + 1):
                ch.SeriesCollection(i).HasDataLabels = show_values
        if now and (kind or data or show_values):
            if negative is None:
                negative = bool((got := drawn(b, ch)) and any(type(v) is float and v < 0 for s in got[0] for v in s))
            polish(ch, now, negative)
        if title is not None:
            set_title(ch, title)
        if legend is not None:
            set_legend(ch, legend)
        if new_name:
            co.Name = new_name
        if now and (kind or data) and ch.ChartType != KINDS[now]:
            raise TableError("图表类型没有换成功。")
        export(ch, image)
    except TableError as e:
        raise TableError(f"{e} 图表可能只改了一半。") from None
    return chart_info(co) | ({"image": image} if image else {}) | ({"notes": notes} if notes else {}) | {"unsaved": True}


@tool("write")
def delete_chart(ctx, path: Path_, sheet: Sheet, chart: Annotated[str, Field(description="图表名，inspect_sheet 会列出来")]) -> dict:
    """删除一张图表，表里的数据不动。只想改样子用 change_chart。"""
    b, ws = ctx.sheet(path, sheet, True)
    co = find_chart(ws, chart)
    ctx.begin(b)
    co.Delete()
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


class Plan:
    """透视表的布局：检查好了再动手。"""

    def __init__(self, ctx, path, sheet, range_, rows, values, columns, filters):
        self.b, self.ws, head, self.vals, self.shown, r1, c1, r2, c2 = source(ctx, path, sheet, range_, "透视表")
        self.sheet, self.area = sheet, (r1, c1, r2, c2)
        own = grid(box(self.ws, r1, c1, r1, c2))[0]
        names = self.names = [str(from_wps(h)).strip() if h not in (None, "") else "" for h in own]
        if empty := [col_name(c1 + i) for i, n in enumerate(names) if not n]:
            raise TableError(f"{'、'.join(empty)} 列在标题行（第 {r1} 行）没有标题，透视表要求每列都有。两层表头或合并的标题要先整理成一行。")
        if dup := [n for n, k in Counter(names).items() if k > 1]:
            raise TableError(f"标题重复：{'、'.join(dup)}，透视表分不清，请先改成不一样的名字。")
        self.place = {}
        for kind, cols in ((1, rows), (2, columns or []), (3, filters or [])):
            for x in cols:
                c = column_of(x, head, c1, c2)
                if c in self.place:
                    raise TableError(f"「{x}」用了两次")
                self.place[c] = kind
        if not rows or not values:
            raise TableError("rows 和 values 至少各写一列")
        self.rows, self.filters = len(rows), len(filters or [])
        self.data = []
        for v in values:
            if set(v) - {"column", "how"} or "column" not in v or v.get("how", "sum") not in HOW:
                raise TableError(f"统计方式看不懂：{v}")
            self.data.append((column_of(v["column"], head, c1, c2), v.get("how", "sum")))
        if len(set(self.data)) != len(self.data):
            raise TableError("同一列的同一种统计写了两次")
        if clash := [names[c - c1] for c, _ in self.data if c in self.place]:
            raise TableError(f"「{'、'.join(clash)}」不能既分组又统计")
        if bad := [x for c, how in self.data if how != "count" for x in not_numbers(self.vals, c, c1, r1)]:
            raise TableError(f"这些格子不是数字，透视表不会算进去：{'、'.join(few(bad, 10))}。存成文本的数字可先用 fix_text_numbers 转换。")

    def build(self, sheet, row, col, name, number_format):
        """在 sheet 的 (row, col) 建表并核对，返回 (透视表, 核对结论)。"""
        c1, vals, data = self.area[1], self.vals, self.data
        cache = self.b.wb.PivotCaches().Create(1, r1c1(self.sheet, *self.area))
        top = row + (self.filters + 1 if self.filters else 0)
        pt = cache.CreatePivotTable(r1c1(sheet, top, col, top, col).split(":")[0], name)
        for kind in (3, 1, 2):
            for i, c in enumerate([c for c, k in self.place.items() if k == kind], 1):
                f = pt.PivotFields(self.names[c - c1])
                f.Orientation = kind
                f.Position = i if kind != 3 else 1
        for c, how in data:
            cap = self.names[c - c1] + HOW[how][1]
            f = pt.AddDataField(pt.PivotFields(self.names[c - c1]), cap + " " if cap in self.names else cap, HOW[how][0])
            f.NumberFormat = "0" if how == "count" else number_format
        pt.RowAxisLayout(1)
        table = grid(pt.TableRange1)
        n = len(data)
        want = [pivot_total(how, [dec(row[c - c1]) for row in vals if type(row[c - c1]) is float], sum(row[c - c1] not in (None, "") for row in vals)) for c, how in data]
        if not all(close(x, y) for x, y in zip(table[-1][-n:], want)):
            raise TableError(f"透视表的总计和原数据对不上（透视表 {table[-1][-n:]}，原数据 {[w and plain(w) for w in want]}），没有保留。")
        if self.rows > 1:
            return pt, "总计和原数据一致"
        k = next(c for c, x in self.place.items() if x == 1)  # 只有一层分组时，逐组核对
        area = pt.TableRange1

        def compare(same):
            key = lambda v: "(空白)" if v in (None, "") else same(v) if isinstance(v, str) else v  # noqa: E731
            groups, wrong, seen = {}, [], 0
            for row in vals:
                groups.setdefault(key(row[k - c1]), []).append(row)
            for i, line in enumerate(table[:-1]):
                g = groups.get(key(line[0]))
                if g is None or i == 0 or line[0] is None and 2 in self.place.values():  # 有列字段时，上面几行是标题
                    continue
                seen += 1
                wrong += check(i, line, g)
            return groups, wrong, seen

        def check(i, line, g):
            wrong = []
            for (c, how), x in zip(data, line[-n:]):
                if not close(x, pivot_total(how, [dec(row[c - c1]) for row in g if type(row[c - c1]) is float], sum(row[c - c1] not in (None, "") for row in g))) and not (x is None and how == "count"):
                    wrong.append(a1(area.Row + i, area.Column))
            return wrong
        # 「甲」和「甲 」在透视表里是两组，所以先按原文分组比
        groups, wrong, seen = compare(lambda v: str(v).lower())
        if wrong or seen != len(groups):
            loose = compare(flat)
            if not loose[1] and (wrong or loose[2] == len(loose[0])):
                groups, wrong, seen = loose
        near = {}
        for g in {str(from_wps(row[k - c1])).lower() for row in vals if isinstance(row[k - c1], str)}:
            near.setdefault(flat(g), []).append(g)
        self.near = [x for x in near.values() if len(x) > 1]
        if wrong:
            raise TableError(f"透视表这几行和原数据对不上：{'、'.join(few(wrong))}，没有保留。")
        return pt, f"{seen} 组和总计都和原数据一致" if seen == len(groups) else "总计和原数据一致"

    def fits(self, sheet, row, col, own=None):
        """先在临时工作表里建一遍，量出大小，看目标位置够不够空。own 是要被替换掉的旧透视表的区域。"""
        tmp = self.b.wb.Worksheets.Add(None, self.b.wb.Sheets(self.b.wb.Sheets.Count))
        try:
            pt, _ = self.build(tmp.Name, 1, 1, "量大小_临时", "General")
            t = pivot_range(pt)
            h, w = t.Row + t.Rows.Count - 1, t.Column + t.Columns.Count - 1
        finally:
            tmp.Delete()
        ws = self.b.wb.Worksheets(sheet)
        whole_only(ws, row, row + h - 1, "要放透视表的地方，")
        spot = row, col, row + h - 1, col + w - 1
        inside = lambda r, c: own and own[0] <= r <= own[2] and own[1] <= c <= own[3]  # noqa: E731
        rng = box(ws, *spot)
        full = [a1(row + i, col + j) for i, line in enumerate(grid(rng, "Formula")) for j, v in enumerate(line) if v not in (None, "") and not inside(row + i, col + j)]
        if full or rng.MergeCells is not False:
            raise TableError(f"透视表要占 {sheet}!{addr(spot)}，那里{'有内容（' + '、'.join(few(full, 5)) + '）' if full else '有合并单元格'}，放不下，请换个位置。")


def pivot_done(pt, plan, check, sheet):
    near = getattr(plan, "near", None)
    return ({"look_alike": "这些只差空格或全半角，透视表当成不同的组：" + "；".join(few(("、".join(f"「{y}」" for y in sorted(x)) for x in near), 5))} if near else {}) | {"sheet": sheet, "pivot": pt.Name, "range": pivot_range(pt).Address.replace("$", ""), "source": f"{plan.sheet}!{addr(plan.area)}", "check": check,
            "preview": [[from_wps(v) for v in line] for line in grid(pt.TableRange1)[:15]],
            "note": "原数据改了，透视表不会自己变，要用 refresh_pivots 刷新", "unsaved": True}


def widen(pt):
    """放在已有内容的表里时，列宽只加不减。"""
    pt.HasAutoFormat = False
    t = pt.TableRange1
    for i in _range(1, t.Columns.Count + 1):
        col = t.Columns(i)
        old = col.ColumnWidth
        col.AutoFit()
        if col.ColumnWidth < old:
            col.ColumnWidth = old


def free_name(wb, want):
    used = {p.Name.lower() for w in wb.Worksheets for p in pivots(w)}
    name, i = want[:60], 2
    while name.lower() in used:
        name, i = f"{want[:55]}_{i}", i + 1
    return name


Rows = Annotated[list[str], Field(description="放在行上的列，如 [\"部门\"]")]
Values = Annotated[list[dict[str, str]], Field(description='要统计的列：[{"column":"金额","how":"sum"}]，how 可用 sum count average max min')]


@tool("write", 300)
def create_pivot(ctx, path: Path_, sheet: Sheet, range: Annotated[str, Field(description="数据区，连标题行，不含合计行，如 A3:H50")],
                 rows: Rows, values: Values,
                 new_sheet: Annotated[str | None, Field(description="透视表放进这张新工作表（推荐）")] = None,
                 at: Annotated[str | None, Field(description="或者放到已有工作表的空白处，写左上角，如 汇总!F3；和 new_sheet 二选一")] = None,
                 columns: Annotated[list[str] | None, Field(description="放在列上的列，如 [\"月份\"]")] = None,
                 filters: Annotated[list[str] | None, Field(description="放在顶上当筛选的列")] = None,
                 number_format: Annotated[str, Field(description="数字格式")] = "#,##0.00") -> dict:
    """建透视表，会把结果和原数据另外算一遍核对。只想知道数、不需要透视表时用 summarize。"""
    if bool(new_sheet) == bool(at):
        raise TableError("new_sheet 和 at 要写而且只能写一个")
    plan = Plan(ctx, path, sheet, range, rows, values, columns, filters)
    b = plan.b
    ctx.structure(b)
    if new_sheet:
        check_name(b.wb, new_sheet)
    else:
        place, _, cell = at.lstrip("=").rpartition("!")
        place = place.strip("'").replace("''", "'") or sheet
        there = ctx.sheet(path, place, True)[1]
        row, col = parse_range(cell, 1, 1)[:2]
    ctx.begin(b)
    was = b.wb.ActiveSheet.Name
    try:
        if new_sheet:
            ps = b.wb.Worksheets.Add(None, b.wb.Sheets(b.wb.Sheets.Count))
            try:
                ps.Name = new_sheet
                pt, check = plan.build(new_sheet, 1, 1, free_name(b.wb, f"透视_{new_sheet}"), number_format)
                ps.UsedRange.EntireColumn.AutoFit()
            except BaseException:
                ps.Delete()
                raise
        else:
            plan.fits(place, row, col)
            name = free_name(b.wb, f"透视_{place}")
            try:
                pt, check = plan.build(place, row, col, name, number_format)
            except BaseException:
                for p in pivots(there):
                    if p.Name == name:
                        pivot_range(p).Clear()
                raise
            widen(pt)
    finally:
        b.wb.Sheets(was).Activate()
    return pivot_done(pt, plan, check, new_sheet or place)


def find_pivot(ws, name):
    found = [p for p in pivots(ws) if p.Name == name]
    if not found:
        raise TableError(f"没有叫「{name}」的透视表。这张表里有：{'、'.join(p.Name for p in pivots(ws)) or '没有透视表'}")
    return found[0]


def layout(pt):
    """现有透视表的布局：(行, 列, 筛选, 统计)。认不出的统计方式返回 None。"""
    import pywintypes
    sides = {1: [], 2: [], 3: []}
    for i in _range(1, pt.PivotFields().Count + 1):
        f = pt.PivotFields(i)
        if f.Orientation in sides:
            try:
                sides[f.Orientation].append((f.Position, str(f.SourceName)))
            except pywintypes.com_error:  # 统计两项以上时多出来的那个「值」，不是数据里的列
                continue
    how = {v[0]: k for k, v in HOW.items()}
    data = [{"column": str(f.SourceName), "how": how.get(f.Function)} for f in pt.DataFields]
    return [[n for _, n in sorted(sides[k], reverse=k == 3)] for k in (1, 2, 3)] + [data if all(d["how"] for d in data) else None]


def leaning(b, sheet, area):
    """哪些公式、图表靠着这块透视表。"""
    out = []
    for w in b.wb.Worksheets:
        wn = w.Name
        _, fs = formula_grid(w)
        out += [f"{wn}!{a1(r, c)}" for r, row in enumerate(fs, 1) for c, f in enumerate(row, 1) if f and any(
            n == sheet and x1 <= area[2] and x2 >= area[0] and y1 <= area[3] and y2 >= area[1] for n, x1, y1, x2, y2, _ in refs(f, wn))]
    return out


def pivot_charts(b, name):
    out = []
    for w in b.wb.Worksheets:
        for co in w.ChartObjects():
            pl = co.Chart.PivotLayout
            if pl is not None and pl.PivotTable.Name == name:
                out.append(f"{w.Name} 的图表 {co.Name}")
    return out


def area_of(pt):
    t = pivot_range(pt)
    return t.Row, t.Column, t.Row + t.Rows.Count - 1, t.Column + t.Columns.Count - 1


@tool("write", 300)
def change_pivot(ctx, path: Path_, sheet: Sheet, pivot: Annotated[str, Field(description="透视表名，inspect_sheet 会列出来")],
                 rows: Rows | None = None, values: Values | None = None,
                 columns: Annotated[list[str] | None, Field(description="放在列上的列；写 [] 去掉")] = None,
                 filters: Annotated[list[str] | None, Field(description="当筛选的列；写 [] 去掉")] = None,
                 range: Annotated[str | None, Field(description="换数据范围时写，连标题行，不含合计行")] = None,
                 number_format: Annotated[str | None, Field(description="数字格式")] = None) -> dict:
    """修改已有透视表的布局（在原位置重建并重新核对）。没写的保持原样；展开收起、手工筛选会还原。"""
    b, ws = ctx.sheet(path, sheet, True)
    pt = find_pivot(ws, pivot)
    if all(x is None for x in (rows, values, columns, filters, range, number_format)):
        raise TableError("没有写要改什么")
    src = pivot_source(pt)
    if not src or src[0] not in [w.Name for w in b.wb.Worksheets]:
        raise TableError("这个透视表的数据不是本文件里的普通区域，改不了")
    if linked := pivot_charts(b, pivot):
        raise TableError(f"{'、'.join(linked)} 连着这个透视表，重建会让图失去数据。请先删掉图，改完再画。")
    r0, c0, f0, d0 = layout(pt)
    if values is None and d0 is None:
        raise TableError("原来的统计方式比较特殊，请写明 values")
    nf = number_format or next((f.NumberFormat for f in pt.DataFields if f.Function != HOW["count"][0]), "#,##0.00")
    said = {str(x) for side in (rows, columns, filters) for x in side or []}  # 这次写明了位置的列，从原来的位置挪走
    r0, c0, f0 = ([n for n in side if n not in said] for side in (r0, c0, f0))
    plan = Plan(ctx, path, src[0], range or addr(src[1:]), r0 if rows is None else rows, d0 if values is None else values,
                c0 if columns is None else columns, f0 if filters is None else filters)
    old = area_of(pt)
    ctx.structure(b)
    whole_only(ws, old[0], old[2], "透视表")
    ctx.begin(b)
    was = b.wb.ActiveSheet.Name
    try:
        plan.fits(sheet, old[0], old[1], old)
        style = pt.TableStyle2
        style = getattr(style, "Name", style)
        pivot_range(pt).Clear()
        try:
            pt, check = plan.build(sheet, old[0], old[1], pivot, nf)
        except TableError as e:
            raise TableError(f"{e} 旧的透视表已经清掉。") from None
        if style:
            pt.TableStyle2 = style
        widen(pt)
    finally:
        b.wb.Sheets(was).Activate()
    out = pivot_done(pt, plan, check, sheet)
    if used := leaning(b, sheet, old):
        out["check_formulas"] = f"{'、'.join(few(used, 10))} 的公式取的是透视表里的格子，布局变了，请核对取数位置"
    return out


@tool("write")
def delete_pivot(ctx, path: Path_, sheet: Sheet, pivot: Annotated[str, Field(description="透视表名，inspect_sheet 会列出来")],
                 force: Annotated[bool, Field(description="还有公式或图表在用它时也删")] = False) -> dict:
    """只删这个透视表，原数据和表里其他内容不动。还有公式、图表在用时先拒绝。"""
    b, ws = ctx.sheet(path, sheet, True)
    pt = find_pivot(ws, pivot)
    area = area_of(pt)
    used = leaning(b, sheet, area) + pivot_charts(b, pivot)
    if used and not force:
        raise TableError(f"还在用「{pivot}」：{'、'.join(few(used, 10))}。删了它们就取不到数了，确定要删请用 force=true。")
    whole_only(ws, area[0], area[2], "透视表")
    ctx.begin(b)
    pivot_range(pt).Clear()
    ctx.calc()
    if pivot in [p.Name for p in pivots(ws)]:
        raise TableError("没有删掉。")
    return {"deleted": pivot, "range": addr(area), "was_used_by": few(used), "left": [p.Name for p in pivots(ws)], "unsaved": True}


def pivots(ws):
    return [ws.PivotTables(i) for i in _range(1, ws.PivotTables().Count + 1)]


def source_text(pt) -> str:
    """数据来源已经丢了的透视表，一问来源 WPS 就报错。"""
    import pywintypes
    try:
        return str(pt.SourceData).lstrip("=")
    except pywintypes.com_error:
        return "读不出来（来源可能已经不在了）"


def pivot_source(pt):
    """(表名, 行1, 列1, 行2, 列2)；不是本文件里的普通区域时返回 None。"""
    m = re.fullmatch(r"=?(?:'((?:[^']|'')+)'|([^'!\[\]]+))!R(\d+)C(\d+):R(\d+)C(\d+)", source_text(pt))
    return (((m[1] or m[2]).replace("''", "'"), *map(int, m.groups()[2:])) if m else None)


@tool("write", 300)
def refresh_pivots(ctx, path: Path_) -> dict:
    """刷新文件里所有透视表。原数据下面接着新加的行（合计行除外）会自动包进来。"""
    b = ctx.book(path)
    ctx.writable(b)
    done, sheets = [], [w.Name for w in b.wb.Worksheets]
    for w in b.wb.Worksheets:  # 标题改了名，WPS 刷新时会一声不吭把那一项扔掉，所以先看齐不齐
        for pt in pivots(w):
            if (src := pivot_source(pt)) and src[0] in sheets:
                head = {str(from_wps(h)).strip().lower() for h in grid(box(b.wb.Worksheets(src[0]), src[1], src[2], src[1], src[4]))[0] if h not in (None, "")}
                *sides, data = layout(pt)
                used = [n for x in sides for n in x] + [d["column"] for d in data or []]
                if gone := sorted({n for n in used if n.strip().lower() not in head}):
                    raise TableError(f"「{w.Name}」的透视表 {pt.Name} 用到的列「{'、'.join(gone)}」，在 {src[0]} 第 {src[1]} 行的标题里找不到了（改过名或删掉了）。直接刷新会丢掉这几项，所以没有刷新。请把标题改回来，或 delete_pivot 后重新建。")
    for w in b.wb.Worksheets:
        for pt in pivots(w):
            if not done:
                ctx.begin(b)
            info = {"sheet": w.Name, "source": source_text(pt)}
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
              fill: Annotated[str | None, Field(description="底色，默认浅红")] = None, font_color: Annotated[str | None, Field(description="字色，如 #9C0006")] = None,
              bold: bool | None = None, italic: bool | None = None, strike: Annotated[bool | None, Field(description="加删除线")] = None,
              replace: Annotated[int | None, Field(description="改掉已有的第几条规则（inspect_sheet 里 highlights 的编号），先后次序不变，没写的颜色、粗体照旧；不写就是新加一条", ge=1)] = None) -> dict:
    """条件格式：符合条件的自动标色，数据变了颜色跟着变。设完逐格核对标得对不对，返回标了哪些行。"""
    import pywintypes
    from .edit import color
    b, ws = ctx.sheet(path, sheet, True)
    last_r, last_c = extent(ws)
    r1, c1, r2, c2 = parse_range(range, last_r, last_c)
    r2, c2 = min(r2, max(last_r, r1)), min(c2, max(last_c, c1))
    rng = box(ws, r1, c1, r2, c2)
    old = rule_at(ws, replace) if replace else None
    bg, fc = color(fill or "#FFC7CE"), color(font_color) if font_color else None
    if old and not fill:
        bg = old.Interior.Color if old.Interior.ColorIndex not in (None, -4142) else None
    if old:
        if when in ({"bars": True}, {"scale": True}) or old.Type not in (1, 2):
            raise TableError("数据条、色阶和这类规则不能直接改，请先用 remove_highlight 去掉这一条，再重新加")
        if old.AppliesTo.Address != rng.Address:
            raise TableError(f"第 {replace} 条规则管的是 {old.AppliesTo.Address.replace('$', '')}，range 要写成一样的；要换区域请先去掉这条再重新加")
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

    ctx.begin(b)
    stop = min(r2, r1 + max(600 // (1 if key else c2 - c1 + 1), 1) - 1)  # 逐格核对颜色较慢，核对约 600 格

    def coloured():
        ctx.calc()
        return set() if bg is None else {(r, c) for r in _range(r1, stop + 1) for c in (_range(c1, c2 + 1) if not key else [c1])
                if ws.Range(a1(r, c)).DisplayFormat.Interior.Color == bg}
    with ctx.standing(b, ws, a1(r1, c1)):  # 公式里的行号是相对选中的格子算的，不先选好，标色会整体错位
        if old:
            was = (2, None, old.Formula1) if old.Type == 2 else (1, old.Operator, old.Formula1, *([old.Formula2] if old.Operator in (1, 2) else []))
            old.Modify(2, None, "=FALSE")
        plain_ = coloured()  # 没有这条规则时就已经是这个颜色的：本来的底色，或别的规则标的
        try:
            if old:
                fcs = old
                fcs.Modify(2, None, formula)
            else:
                fcs = rng.FormatConditions.Add(2, None, formula)
        except pywintypes.com_error:
            if old:
                old.Modify(*was)
            raise TableError(f"WPS 不接受这个公式：{formula}。" + ("原来那条规则没有动。" if old else "没有加规则。")) from None
        if bg is not None:
            fcs.Interior.Color = bg
        if fc is not None:
            fcs.Font.Color = fc
        if bold is not None:
            fcs.Font.Bold = bold
        if italic is not None:
            fcs.Font.Italic = italic
        if strike is not None:
            fcs.Font.Strikethrough = strike
        lit = coloured()
    out = {"range": addr((r1, c1, r2, c2)), "rule": formula}
    if test:
        want = {(r1 + i, c1 if key else c1 + j) for i, row in enumerate(judge) for j, v in enumerate(row) if test(v, i)}
        checked = {p for p in want if p[0] <= stop} if bg is not None else set()
        if lit - plain_ - checked:
            fcs.Delete()
            raise TableError(f"标色位置不对（{'、'.join(few((a1(*p) for p in sorted(lit - plain_ - checked)), 5))}），已去掉这条规则。")
        if miss := sorted(checked - lit):
            out["covered"] = f"{'、'.join(few((a1(*p) for p in miss), 10))} 符合条件，但被先设的规则盖住了，颜色没显示"
        lit = want
    else:
        lit = lit - plain_
    out["matched"] = len({p[0] for p in lit}) if key else len(lit)
    out["rows" if key else "cells"] = few(runs(sorted({p[0] for p in lit})), 30) if key else few((a1(*p) for p in sorted(lit)), 30)
    if bg is None:
        out["check"] = "这条规则没有底色，标色位置没有逐格核对"
        if not test:
            del out["matched"], out["rows" if key else "cells"]
    elif r2 > stop:
        out["check"] = f"颜色逐格核对了前 {stop - r1 + 1} 行"
    return out | {"unsaved": True}


@tool("write")
def remove_highlight(ctx, path: Path_, sheet: Sheet, range: Rng | None = None,
                     rule: Annotated[int | None, Field(description="只去掉第几条规则（inspect_sheet 里 highlights 的编号）；和 range 二选一", ge=1)] = None) -> dict:
    """去掉条件格式（自动标色）：写 range 去掉这块区域的全部规则，写 rule 只去掉一条。内容和普通底色不动。"""
    b, ws = ctx.sheet(path, sheet, True)
    if (range is None) == (rule is None):
        raise TableError("range 和 rule 要写而且只能写一个")
    if rule:
        fc = rule_at(ws, rule)
        n = ws.Cells.FormatConditions.Count
        what = one_rule(fc)
        ctx.begin(b)
        fc.Delete()
        if ws.Cells.FormatConditions.Count != n - 1:
            raise TableError("没有去掉。")
        return {"removed": 1, "rule": what, "left_in_sheet": highlights(ws), "note": "后面规则的编号往前补了一位", "unsaved": True}
    rng = box(ws, *parse_range(range, *extent(ws)))
    n = rng.FormatConditions.Count
    if not n:
        return {"removed": 0, "note": "这里没有条件格式"}
    ctx.begin(b)
    rng.FormatConditions.Delete()
    return {"removed": n, "left_in_sheet": highlights(ws), "unsaved": True}


def rule_at(ws, i):
    n = ws.Cells.FormatConditions.Count
    if i > n:
        raise TableError(f"没有第 {i} 条规则，这张表共 {n} 条：{'；'.join(highlights(ws)) or '没有条件格式'}")
    return ws.Cells.FormatConditions(i)


def one_rule(fc) -> str:
    text = f"{fc.AppliesTo.Address.replace('$', '')} {RULES.get(fc.Type, '其他')}"
    return f"{text} {fc.Formula1}" if fc.Type in (1, 2) else text


def highlights(ws) -> list[str]:
    """带编号；只列前 50 条"""
    fcs = ws.Cells.FormatConditions
    return few((f"{i}. {one_rule(fcs(i))}" for i in _range(1, min(fcs.Count, 50) + 1)), 50)


def charts(ws) -> list[dict]:
    out = []
    for co in ws.ChartObjects():
        ch = co.Chart
        out.append({"name": co.Name, "kind": {v: k for k, v in KINDS.items()}.get(ch.ChartType, "其他"), "title": ch.ChartTitle.Text if ch.HasTitle else None, "at": co.TopLeftCell.Address.replace("$", ""), "series": ch.SeriesCollection().Count})
    return out


def objects(ws) -> dict:
    """给体检用：表里已有的图表、透视表、条件格式。"""
    out = {}
    if c := charts(ws):
        out["charts"] = c
    if p := pivots(ws):
        out["pivots"] = [{"name": x.Name, "range": pivot_range(x).Address.replace("$", ""), "source": source_text(x)} for x in p]
    if h := highlights(ws):
        out["highlights"] = h
    return out
