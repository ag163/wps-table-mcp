"""填写限制、格式、查找、改图表、改透视表、改条件格式、改超级表、本表名称。  uv run --group test python tests/test_more.py [用例名…]"""

import asyncio
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
import zipfile
from datetime import datetime, time as clock
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).parents[1]))

from wps_table_mcp import data, edit, structure, view, visual  # noqa: F401
from wps_table_mcp.registry import TOOLS, engine
from wps_table_mcp.values import TableError

sys.stdout.reconfigure(encoding="utf-8")
W = Path(tempfile.mkdtemp(prefix="wps补充_"))
FN = {f.__name__: f for f, _ in TOOLS}
FAIL = []
S = "支 出"
ROWS = [["部门", "月份", "金额", "人次"], ["教务处", "1月", 1200.5, 3], ["总务处", "1月", 800, 4], ["教务处", "2月", 300, 5], ["德育处", "2月", 50, 6], ["总务处", "2月", 99, 2]]


def ok(name, cond, info=""):
    if not cond:
        FAIL.append(name)
    print(("  ✔ " if cond else "  ✘ ") + name + ("" if cond else f"  → {str(info)[:900]}"), flush=True)


async def c(tool, /, **kw):
    try:
        r = await FN[tool](**{k: str(v) if isinstance(v, Path) else v for k, v in kw.items()})
        return json.loads(r[0] if isinstance(r, list) else r)
    except TableError as e:
        return {"ERR": str(e)}


def book(name, rows=ROWS, more=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = S
    for r in rows:
        ws.append(r)
    wb.create_sheet("别的")["A1"] = "x"
    if more:
        more(wb)
    wb.active = 1
    wb.save(W / name)
    return W / name


async def save(p):
    q = W / f"{p.stem}-out.xlsx"
    r = await c("save_book", path=p, as_path=q)
    assert "ERR" not in r, r
    return q


async def limits():
    p = book("限制.xlsx", [["数", "额", "日期", "时间", "备注", "上限"], [1, 5.5, datetime(2026, 3, 1), clock(9, 0), "短", 10], [2.5, 99, datetime(2025, 1, 1), clock(20, 0), "这句话太长了", 1], ["三", None, None, None, None, None]])
    kw = dict(path=p, sheet=S)
    r = await c("limit_input", **kw, range="A2:A4", kind="whole", op="between", value=0, value2=100, prompt="填整数", message="只能填 0 到 100")
    ok("整数范围，列出不合规的", r.get("already_wrong") == ["A3 2.5", "A4 三"], r)
    r = await c("limit_input", **kw, range="B2:B4", kind="decimal", op="<=", value="=F2")
    ok("边界写格子，逐行对应", r.get("already_wrong") == ["B3 99"], r)
    r = await c("limit_input", **kw, range="C2:C4", kind="date", op=">=", value="2026-01-01", strict="warning")
    ok("日期", r.get("already_wrong") == ["C3 2025-01-01"], r)
    r = await c("limit_input", **kw, range="D2:D4", kind="time", op="not_between", value="18:00", value2="23:59")
    ok("时间", r.get("already_wrong") == ["D3 20:00:00"], r)
    r = await c("limit_input", **kw, range="E2:E4", kind="length", op="<=", value=5)
    ok("字数", r.get("already_wrong") == ["E3 这句话太长了"], r)
    r = await c("limit_input", **kw, range="F2:F4", kind="formula", value="=F2>B2", strict="info")
    ok("公式，不管当前选中哪一格都不错位", r.get("already_wrong") == ["F3 1"], r)
    for name, bad in {"写反": dict(kind="whole", op="between", value=9, value2=1), "缺一头": dict(kind="whole", op="between", value=9), "小数当整数": dict(kind="whole", op=">", value=1.5), "日期写错": dict(kind="date", op=">", value="3-1"),
                      "时间写错": dict(kind="time", op=">", value="25:00"), "没写类型": {}, "公式还写 op": dict(kind="formula", op=">", value="=A1")}.items():
        r = await c("limit_input", **kw, range="A2", **bad)
        ok("拒绝：" + name, "ERR" in r and "discard" not in r["ERR"], r)
    r = await c("fill_cells", **kw, cells={"A2": 101})
    ok("写进不合规的数会提醒", "A2" in str(r.get("notes")), r)
    r = await c("inspect_sheet", **kw)
    ok("体检列出 6 条限制", len(r.get("input_limits", [])) == 6 and "整数在 0 ~ 100 之间" in r["input_limits"][0], r.get("input_limits"))
    r = await c("set_dropdown", **kw, range="G2:G4", options=["甲", "乙"], prompt="选一个", message="不能乱填")
    q = await save(p)
    dv = {str(v.sqref): v for v in openpyxl.load_workbook(q)[S].data_validations.dataValidation}
    g = {k: (v.type, v.operator or "between", v.formula1, v.formula2, v.errorStyle or "stop", v.prompt, v.error) for k, v in dv.items()}
    ok("文件里的规则对", g.get("A2:A4") == ("whole", "between", "0", "100", "stop", "填整数", "只能填 0 到 100") and g["B2:B4"][:3] == ("decimal", "lessThanOrEqual", "F2") and g["C2:C4"][:3] == ("date", "greaterThanOrEqual", "46023") and g["C2:C4"][4] == "warning"
       and g["D2:D4"][:2] == ("time", "notBetween") and abs(float(g["D2:D4"][2]) - 0.75) < 1e-9 and g["E2:E4"][:3] == ("textLength", "lessThanOrEqual", "5") and g["F2:F4"][0] == "custom" and g["F2:F4"][2] == "F2>B2" and g["F2:F4"][4] == "information" and g["G2:G4"][5:] == ("选一个", "不能乱填"), g)
    await c("limit_input", path=q, sheet=S, range="A2:A4", remove=True)
    r = await c("inspect_sheet", path=q, sheet=S)
    ok("去掉一条", len(r["input_limits"]) == 5, r.get("input_limits"))


async def looks():
    p = book("格式.xlsx", [["标题", "日期", "数"], ["Abc", datetime(2026, 3, 1), 5], ["abc*", "x y", 7], ["ABCD", "很长" * 20, None]], lambda wb: wb[S].merge_cells("A6:B6"))
    kw = dict(path=p, sheet=S)
    r = await c("format_range", **kw, range="A1:C1", italic=True, vertical="center", border_style="dash", border_color="#FF0000")
    r2 = await c("format_range", **kw, range="B4", wrap=True, autofit_rows=True, column_width=10)
    r3 = await c("format_range", **kw, range="A2:C2", borders=True)
    r4 = await c("format_range", **kw, range="A2:C2", border_color="#00FF00")
    r5 = await c("format_range", **kw, range="A3:C3", border_style="double")
    ok("设格式", not any("ERR" in x for x in (r, r2, r3, r4, r5)), [r, r2, r3, r4, r5])
    ok("没边框只改颜色拒绝", "边框" in (await c("format_range", **kw, range="E8:F9", border_color="#00FF00")).get("ERR", ""))
    ok("互相矛盾的拒绝", "ERR" in await c("format_range", **kw, range="A1", borders=False, border_style="thin") and "ERR" in await c("format_range", **kw, range="A1", autofit_rows=True, row_height=9))
    q = await save(p)
    s = openpyxl.load_workbook(q)[S]
    a, b, d = s["A1"], s["B2"], s["B3"]
    ok("文件里对", a.font.i and a.alignment.vertical == "center" and a.border.top.style == "dashed" and a.border.top.color.rgb[-6:] == "FF0000" and b.border.bottom.color.rgb[-6:] == "00FF00" and b.border.left.style == "thin" and d.border.bottom.style == "double" and s.row_dimensions[4].height > 30,
       [a.border.top.style, b.border.left.style, d.border.bottom.style, s.row_dimensions[4].height])
    f = lambda r: [h["cell"].split("!")[1] for h in r.get("hits", [])]  # noqa: E731
    for name, args, want in (("默认不分大小写", dict(text="abc"), ["A2", "A3", "A4"]), ("区分大小写", dict(text="abc", match_case=True), ["A3"]), ("通配符", dict(text="a?c*", wildcard=True, exact=True), ["A2", "A3", "A4"]),
                             ("通配符找星号", dict(text="c~*", wildcard=True), ["A3"]), ("问号只代表一个字", dict(text="abc?", wildcard=True, exact=True), ["A3", "A4"]), ("区分时空格也算", dict(text="xy", match_case=True), []), ("默认忽略空格", dict(text="xy"), ["B3"]), ("数字照样能找", dict(text="5", exact=True), ["C2"])):
        r = await c("find_cells", **kw | {"path": q}, **args)
        ok("查找：" + name, f(r) == want, r)
    r = await c("clear_range", path=q, sheet=S, range="A1:C6", what="formats")
    ok("只清格式：说明日期和拆开的合并", "B2" in r.get("note", "") and r.get("unmerged") == ["A6:B6"], r)
    r = await c("clear_range", path=q, sheet=S, range="A3:C3", what="all")
    ok("全清", r.get("cleared") == 3, r)
    q2 = await save(q)
    s = openpyxl.load_workbook(q2)[S]
    ok("清完内容还在、格式没了", [x.value for x in s[1]] == ["标题", "日期", "数"] and s["B2"].value in (46082, datetime(2026, 3, 1)) and not s["A1"].font.i and not s["A1"].border.top.style and s["A3"].value is None and not s.merged_cells.ranges, [s["B2"].value, s.merged_cells.ranges])


async def charts():
    p = book("图.xlsx")
    kw = dict(path=p, sheet=S)
    r = await c("add_chart", **kw, range="A1:D6", labels="部门", values=["金额", "人次"], title="旧")
    n = r["chart"]
    r = await c("change_chart", **kw, chart=n, kind="pie")
    ok("两列数字不能换饼图，图没动", "一列" in r.get("ERR", ""), r)
    r = await c("change_chart", **kw, chart=n, kind="line", title="新标题", legend=False, new_name="趋势图", width=600)
    ok("换类型、标题、图例、名字", r.get("kind") == "line" and r.get("title") == "新标题" and r.get("chart") == "趋势图", r)
    ok("旧名字找不到", "没有叫" in (await c("change_chart", **kw, chart=n, title="x")).get("ERR", ""))
    r = await c("change_chart", **kw, chart="趋势图", range="A1:D4", labels="月份", values=["人次"], kind="pie", title="")
    ok("换数据加换饼图", r.get("series") == ["人次"] and r.get("title") is None and r.get("kind") == "pie", r)
    ok("换数据要写全", "一起写" in (await c("change_chart", **kw, chart="趋势图", labels="月份")).get("ERR", ""))
    ok("挪到数据上拒绝，原位不动", "盖住" in (await c("change_chart", **kw, chart="趋势图", at="B2")).get("ERR", ""))
    r = await c("change_chart", **kw, chart="趋势图", at="H20", show_values=False)
    ok("挪位置", r.get("placed", "").startswith("H20:"), r)
    r = await c("add_chart", **kw, range="A1:D6", labels="人次", values=["金额"], kind="scatter")
    ok("散点图", r.get("kind") == "scatter", r)
    r = await c("change_chart", **kw, chart=r["chart"], kind="column", range="A1:D6", labels="部门", values=["金额"])
    r2 = await c("change_chart", **kw, chart=r["chart"], kind="scatter", range="A1:D6", labels="人次", values=["金额"])
    ok("一边换类型一边换数据", (r.get("kind"), r2.get("kind")) == ("column", "scatter"), [r, r2])
    ok("散点图横轴要数字", "数字列" in (await c("add_chart", **kw, range="A1:D6", labels="部门", values=["金额"], kind="scatter")).get("ERR", ""))
    for k in ("bar", "stacked", "area", "doughnut", "column", "scatter"):
        r = await c("change_chart", **kw, chart=r["chart"], kind=k)
        ok("散点图换成 " + k, r.get("kind") == k, r)
        if "ERR" in r:
            break
    r = await c("inspect_sheet", **kw)
    ok("体检写明类型", [x["kind"] for x in r["charts"]] == ["pie", "scatter"], r.get("charts"))
    q = await save(p)
    with zipfile.ZipFile(q) as z:
        x = [z.read(n).decode() for n in sorted(z.namelist()) if n.startswith("xl/charts/chart")]
    ok("文件里：饼图取 B2:B4、D2:D4，散点图取 D2:D6、C2:C6", any("pieChart" in t and "$B$2:$B$4" in t and "$D$2:$D$4" in t for t in x) and any("scatterChart" in t and "$D$2:$D$6" in t and "$C$2:$C$6" in t for t in x), [t[:300] for t in x])
    ok("表里数据没变", [[y.value for y in r] for r in openpyxl.load_workbook(q)[S].iter_rows()][:6] == ROWS)


async def pivots():
    p = book("透视.xlsx", more=lambda wb: wb["别的"].append(["占位", None, None]))
    kw = dict(path=p, sheet=S, range="A1:D6")
    r = await c("create_pivot", **kw, rows=["部门"], values=[{"column": "金额"}], at="别的!A1")
    ok("位置有内容拒绝", "放不下" in r.get("ERR", "") and "A1" in r["ERR"], r)
    r = await c("create_pivot", **kw, rows=["部门"], values=[{"column": "金额"}], at="别的!E3", number_format="0.0")
    name = r.get("pivot")
    ok("放在指定位置", r.get("range") == "E3:F7" and "3 组" in r.get("check", ""), r)
    r = await c("create_pivot", **kw, rows=["部门"], values=[{"column": "金额"}], at="F2")
    ok("放在数据旁边", r.get("sheet") == S and r.get("range") == "F2:G6", r)
    second = r.get("pivot")
    r = await c("open_book", path=p)
    ok("临时工作表没留下", [s["name"] for s in r["sheets"]] == [S, "别的"], r)
    r = await c("change_pivot", path=p, sheet="别的", pivot=name, columns=["月份"], filters=["人次"])
    ok("加列和筛选，行和统计保持原样", "3 组" in r.get("check", "") and "E3" in r.get("range", "") and r["preview"][-1][-1] == 2449.5, r)
    r = await c("change_pivot", path=p, sheet="别的", pivot=name, rows=["月份", "部门"], columns=[], filters=[], values=[{"column": "金额", "how": "max"}, {"column": "人次", "how": "count"}])
    ok("整个换布局", r.get("pivot") == name and r["preview"][-1][-2:] == [1200.5, 5], r)
    r = await c("change_pivot", path=p, sheet="别的", pivot=name, number_format="#,##0")
    ok("只改数字格式，两级分组和统计方式都保住", r["preview"][-1][-2:] == [1200.5, 5] and r["preview"][0][:2] == ["月份", "部门"], r)
    r = await c("fill_cells", path=p, sheet="别的", cells={"G9": 1})
    ok("不让往透视表里写数", "透视表" in r.get("ERR", ""), r)
    await c("fill_cells", path=p, sheet="别的", cells={"G14": 1, "L3": {"formula": "E4&\"\""}})
    r = await c("change_pivot", path=p, sheet="别的", pivot=name, rows=["人次", "部门", "月份"], values=[{"column": "金额"}])
    ok("变大会盖住别的内容时拒绝，旧的还在", "G14" in r.get("ERR", "") and "discard" not in r["ERR"], r)
    r = await c("inspect_sheet", path=p, sheet="别的")
    ok("旧透视表完好", r["pivots"][0]["name"] == name, r.get("pivots"))
    r = await c("delete_pivot", path=p, sheet="别的", pivot=name)
    ok("有公式在用先拒绝", "L3" in r.get("ERR", ""), r)
    r = await c("delete_pivot", path=p, sheet="别的", pivot=name, force=True)
    ok("强制删", r.get("left") == [], r)
    r = await c("refresh_pivots", path=p)
    ok("另一个不受影响，还能刷新", len(r.get("refreshed", [])) == 1 and r["refreshed"][0]["last_row"][-1] == 2449.5, [r, second])
    q = await save(p)
    v = openpyxl.load_workbook(q)
    ok("文件里剩一个透视表，别的内容还在", len(v[S]._pivots) == 1 and not v["别的"]._pivots and v["别的"]["A2"].value == "占位" and v["别的"]["G14"].value == 1 and [[y.value for y in r[:4]] for r in v[S].iter_rows(max_row=6)] == ROWS, [len(v[S]._pivots), len(v["别的"]._pivots), v["别的"]["A2"].value, v["别的"]["G14"].value, [[y.value for y in r[:4]] for r in v[S].iter_rows(max_row=6)]])


async def colours():
    p = book("标色.xlsx")
    kw = dict(path=p, sheet=S)
    await c("highlight", **kw, range="C2:C6", when={"op": ">", "value": 500})
    r = await c("highlight", **kw, range="C2:C6", when={"op": "<", "value": 90})
    ok("同一块区域用同一种颜色设两条", r.get("cells") == ["C5"], r)
    r = await c("highlight", **kw, range="D2:D6", when={"op": ">", "value": 4}, fill="#FFFF00", italic=True, strike=True)
    ok("斜体、删除线", r.get("cells") == ["D4", "D5"], r)
    r = await c("highlight", **kw, range="C2:C6", when={"op": ">", "value": 1000}, replace=1, fill="#00FF00", bold=True)
    ok("改第 1 条", r.get("cells") == ["C2"], r)
    r = await c("highlight", **kw, range="C2:C5", when={"op": ">", "value": 1000}, replace=1)
    ok("区域不一样拒绝", "range" in r.get("ERR", ""), r)
    ok("编号超了会说", "没有第 9 条" in (await c("highlight", **kw, range="C2:C6", when={"blank": True}, replace=9)).get("ERR", ""))
    r = await c("inspect_sheet", **kw)
    h = r.get("highlights", [])
    ok("次序没变，编号列出", len(h) == 3 and h[0].startswith("1. C2:C6") and "1000" in h[0] and h[1].startswith("2. C2:C6") and h[2].startswith("3. D2:D6"), h)
    r = await c("remove_highlight", **kw, rule=2)
    ok("只去掉第 2 条", len(r.get("left_in_sheet", [])) == 2 and "D2:D6" in r["left_in_sheet"][1], r)
    ok("两个都写、都不写拒绝", "ERR" in await c("remove_highlight", **kw, rule=1, range="A1") and "ERR" in await c("remove_highlight", **kw))
    q = await save(p)
    cf = {str(k.sqref): v for k, v in openpyxl.load_workbook(q)[S].conditional_formatting._cf_rules.items()}
    a, b = cf["C2:C6"], cf["D2:D6"]
    ok("文件里对", len(a) == 1 and "C2>1000" in a[0].formula[0] and a[0].dxf.fill.bgColor.rgb[-6:] == "00FF00" and a[0].dxf.font.b and b[0].dxf.font.i and b[0].dxf.font.strike, [a[0].formula, a[0].dxf.fill.bgColor.rgb])


async def tables():
    p = book("超级.xlsx", [["部门", "金额", "号"], ["甲", 1, "001"], ["乙", 2, "002"], ["丙", 4, "003"], ["丁", 8, "004"], [None, None, None], ["共", "=SUM(B2:B4)", None]], lambda wb: wb["别的"].__setitem__("B1", f"=SUM('{S}'!B2:B4)"))
    kw = dict(path=p, sheet=S)
    await c("make_table", **kw, range="A1:C4", name="表一")
    await c("fill_cells", **kw, cells={"E1": {"formula": "SUM(表一[金额])"}})
    r = await c("change_table", **kw, table="表一", range="A1:C5", new_name="支出表", style="TableStyleLight9", banded_rows=False, bold_first_column=True)
    ok("扩大、改名、换外观", r.get("table") == "支出表" and r.get("range") == "A1:C5" and r.get("used_by", {}).get("cells") == [f"{S}!E1"], r)
    r = await c("read_range", **kw, range="A1:E7", formulas=True)
    ok("普通合计公式没被偷偷改", r["rows"]["7"][1] == "=SUM(B2:B4)" and "支出表" in r["rows"]["1"][4], r)
    r = await c("change_table", **kw, table="支出表", range="A1:B3")
    ok("缩小", r.get("range") == "A1:B3", r)
    for name, bad in {"标题挪行": dict(range="A2:B4"), "名字不合规": dict(new_name="A1"), "外观不存在": dict(style="没有这个"), "什么都没写": {}}.items():
        ok("拒绝：" + name, "ERR" in await c("change_table", **kw, table="支出表", **bad))
    q = await save(p)
    f, v = openpyxl.load_workbook(q), openpyxl.load_workbook(q, data_only=True)
    t = f[S].tables["支出表"]
    ok("文件里：表对，内容公式都在", t.ref == "A1:B3" and t.tableStyleInfo.name == "TableStyleLight9" and not t.tableStyleInfo.showRowStripes and t.tableStyleInfo.showFirstColumn and [x.value for x in f[S]["C"]][:5] == ["号", "001", "002", "003", "004"]
       and f[S]["B7"].value == "=SUM(B2:B4)" and v[S]["B7"].value == 7 and v[S]["E1"].value == 3 and v["别的"]["B1"].value == 7, [t.ref, f[S]["B7"].value, v[S]["E1"].value, v["别的"]["B1"].value])
    r = await c("remove_table", path=q, sheet=S, table="支出表", delete_data=True)
    ok("连内容一起删，列出删了什么", r.get("deleted_rows") == 3 and ["甲", 1] in r["deleted_content"], r)
    s = openpyxl.load_workbook(await save(q))[S]
    ok("只清了那一块", s["A2"].value is None and s["C2"].value == "001" and s["A4"].value == "丙" and not s.tables)


async def scoped():
    r = await c("create_book", path=W / "空白.xlsx", sheet="表")
    ok("新文件不误报外部链接", "sheets" in r and "external_links" not in r, r)
    p = book("名称.xlsx", [["部门", "金额"], ["甲", 1], ["乙", 2]], lambda wb: wb["别的"].append([10]))
    r1 = await c("name_range", path=p, sheet=S, range="B2:B3", name="额", only_this_sheet=True)
    r2 = await c("name_range", path=p, sheet="别的", range="A2", name="额", only_this_sheet=True)
    r3 = await c("name_range", path=p, sheet=S, range="B2", name="额")
    ok("两张表各一个同名的，再加一个全文件的", not any("ERR" in x for x in (r1, r2, r3)), [r1, r2, r3])
    await c("fill_cells", path=p, sheet=S, cells={"D1": {"formula": "SUM(额)"}, "D2": {"formula": "SUM(别的!额)"}})
    await c("fill_cells", path=p, sheet="别的", cells={"D1": {"formula": "SUM(额)"}, "D2": {"formula": f"SUM('{S}'!额)"}})
    r = await c("open_book", path=p)
    ok("都列得出", len(r.get("names", {})) == 3, r.get("names"))
    r = await c("name_range", path=p, sheet=S, range="B3", name="额", only_this_sheet=True, replace=True)
    ok("改指向，只列真正在用的", sorted(r.get("used_by", [])) == sorted([f"{S}!D1", "别的!D2"]), r)
    ok("在用的先拒绝", "D2" in (await c("delete_name", path=p, name="别的!额")).get("ERR", ""))
    r = await c("delete_name", path=p, name="额")
    ok("全文件的那个没人用，直接删", r.get("deleted") == "额", r)
    q = await save(p)
    v = openpyxl.load_workbook(q, data_only=True)
    ok("算得对", [v[S]["D1"].value, v[S]["D2"].value, v["别的"]["D1"].value, v["别的"]["D2"].value] == [2, 10, 10, 2], [v[S]["D1"].value, v[S]["D2"].value, v["别的"]["D1"].value, v["别的"]["D2"].value])
    f = openpyxl.load_workbook(q)
    ok("文件里两个本表名称", list(f[S].defined_names) == ["额"] and list(f["别的"].defined_names) == ["额"] and not list(f.defined_names))


async def traps():
    """WPS 不报错、其实没做或只做了一半的地方"""
    hide = dict(range="A1:D6", conditions=[{"column": "部门", "values": ["教务处"]}])
    p = book("筛选.xlsx")
    kw = dict(path=p, sheet=S)
    await c("filter_range", **kw, **hide)
    await c("write_range", **kw, start="C2", rows=[[i, i * 10] for i in range(1, 6)])
    await c("format_range", **kw, range="B2:B6", fill="#FF0000")
    r = await c("clear_range", **kw, range="D2:D4")
    ok("筛选中：写入、清空都没跳过隐藏行", "mismatch" not in r and "ERR" not in r, r)
    r = await c("delete_rows", **kw, first=4, last=5)
    w = openpyxl.load_workbook(await save(p))[S]
    got = [[x.value for x in r[2:4]] for r in w.iter_rows(min_row=2)]
    ok("筛选中：删行删干净", got == [[1, None], [2, None], [5, 50]], got)
    ok("筛选中：格式都设上", all(w[f"B{i}"].fill.fgColor.rgb == "FFFF0000" for i in (2, 3, 4)))
    p = book("筛选跨表.xlsx", more=lambda wb: [wb["别的"].append([n, f"=SUM('{S}'!C2:C6)"]) for n in "甲乙甲乙"])
    await c("filter_range", path=p, sheet="别的", range="A1:B5", conditions=[{"column": "A", "values": ["甲"]}])
    r = await c("insert_rows", path=p, sheet=S, before=7, rows=[["新", "3月", 1, 1]])
    v = (await c("read_range", path=p, sheet="别的", range="B2:B5"))["rows"]
    ok("别的表筛选着，隐藏行里的合计也跟着扩", [x[0] for x in v.values()] == [2450.5] * 4, [r, v])

    p = book("挡路.xlsx")
    kw["path"] = p
    r = await c("create_pivot", **kw, range="A1:D6", rows=["部门"], values=[{"column": "金额"}], at="F2")
    was = await c("read_range", **kw, range="A1:G8")
    for name, tool, args in (("加行", "insert_rows", dict(before=4, rows=[["x", "y", 1, 1]])), ("删行", "delete_rows", dict(first=4, last=4)), ("删列", "delete_columns", dict(first="G", last="G")),
                             ("清空", "clear_range", dict(range="G3")), ("排序", "sort_range", dict(range="F2:G5", keys=[{"column": "G"}]))):
        r = await c(tool, **kw, **args)
        ok(f"透视表挡着时{name}：拒绝，一格没变", "透视表" in r.get("ERR", "") and await c("read_range", **kw, range="A1:G8") == was, r)
    ok("在透视表上面加行可以", "ERR" not in await c("insert_rows", **kw, before=1))
    p = book("数组.xlsx")
    kw["path"] = p

    def arr(x):
        x.book(str(p)).wb.Worksheets(S).Range("F2:F4").FormulaArray = "=C2:C4*2"
    await engine.run(arr)
    was = await c("read_range", **kw, range="A1:F8")
    for tool, args in (("insert_rows", dict(before=3, rows=[["x"]])), ("delete_rows", dict(first=3, last=3))):
        r = await c(tool, **kw, **args)
        ok(f"数组公式挡着时 {tool}：拒绝，一格没变", "数组" in r.get("ERR", "") and await c("read_range", **kw, range="A1:F8") == was, r)
    p = book("满.xlsx", more=lambda wb: wb[S].__setitem__("A1048576", "底"))
    r = await c("insert_rows", path=p, sheet=S, before=3, rows=[["x"]])
    ok("表满了不能插", "满" in r.get("ERR", ""), r)

    p = book("隐藏.xlsx", more=lambda wb: [setattr(wb[S].row_dimensions[r], "hidden", True) for r in (3, 4)] + [setattr(wb[S].column_dimensions["B"], "hidden", True)])
    kw["path"] = p
    for args in (dict(row_height=30), dict(autofit_rows=True), dict(column_width=12), dict(autofit=True)):
        r = await c("format_range", **kw, range="A1:D6", **args)
        i = await c("inspect_sheet", **kw)
        ok(f"{list(args)[0]} 不会把隐藏的行列放出来", i.get("hidden_rows") == ["3-4"] and i.get("hidden_columns") == ["B:B"] and "kept_hidden" in r, [r, i])
    p = book("隐藏表.xlsx", more=lambda wb: setattr(wb[S], "sheet_state", "hidden"))
    kw["path"] = p
    r = [await c("limit_input", **kw, range="C2:C6", kind="decimal", op=">", value=60), await c("highlight", **kw, range="C2:C6", when={"op": ">", "value": 500})]
    ok("隐藏的工作表也能设限制和标色", r[0].get("already_wrong") == ["C5 50"] and r[1].get("cells") == ["C2", "C3"], r)
    ok("设完还是隐藏的", openpyxl.load_workbook(await save(p))[S].sheet_state == "hidden")

    p = book("规则.xlsx")
    kw["path"] = p
    await c("highlight", **kw, range="C2:C6", when={"op": ">", "value": 500}, fill="#FFFF00", bold=True)
    was = (await c("inspect_sheet", **kw))["highlights"]
    r = await c("highlight", **kw, range="C2:C6", when={"formula": "SUM((C2"}, replace=1)
    ok("公式写错时原来的规则还在", "没有动" in r.get("ERR", "") and (await c("inspect_sheet", **kw))["highlights"] == was, r)
    await c("highlight", **kw, range="C2:C6", when={"op": ">", "value": 90}, replace=1)
    x = [r for rs in openpyxl.load_workbook(await save(p))[S].conditional_formatting._cf_rules.values() for r in rs]
    ok("只改条件，颜色和粗体照旧", len(x) == 1 and "90" in x[0].formula[0] and x[0].dxf.fill.bgColor.rgb == "FFFFFF00" and x[0].dxf.font.b is True, x)

    p = book("删表.xlsx")
    kw["path"] = p
    await c("create_pivot", **kw, range="A1:D6", rows=["部门"], values=[{"column": "金额"}], new_sheet="透")
    await c("name_range", **kw, range="C2:C6", name="钱")
    await c("set_dropdown", path=p, sheet="别的", range="B1:B9", source=f"{S}!A2:A6")
    r = await c("delete_sheet", **kw)
    ok("删表前指出透视表、名称、下拉还在用它", all(x in r.get("ERR", "") for x in ("透视表", "钱", "下拉")), r)
    ok("没人用的表直接删", "ERR" not in await c("delete_sheet", path=p, sheet="别的"))
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet(S)
    for i in range(65600):
        ws.append([i])
    wb.save(W / "长.xlsx")
    r = await c("save_book", path=W / "长.xlsx", as_path=W / "长.xls")
    ok("放不下的不存成 .xls", "65536" in r.get("ERR", "") and not (W / "长.xls").exists(), r)


async def stars():
    """带 * ? 的规格名，勾一项、两项、三项都要筛对"""
    vs = ["A4*80g", "A3*70g", "甲", "12", "?", "=1", "~x"]
    p = book("星号.xlsx", [["规格"]] + [[v] for v in vs * 2], lambda wb: [setattr(x[0], "data_type", "s") for x in wb[S].iter_rows(min_row=2)])
    for pick in (vs[:1], vs[:2], vs[:3], ["甲", "?", "~x"], ["?"], ["?", "甲"], ["~x"], ["=1", "A4*80g", "12"], vs):
        r = await c("filter_range", path=p, sheet=S, range="A1:A15", conditions=[{"column": "规格", "values": pick}])
        ok(f"筛 {'、'.join(pick)}", r.get("visible_rows") == 2 * len(pick), r)


async def mixed():
    """加行加列时，横着的一行、竖着的一列不能被扩成两行两列；超级表、透视表混着用"""
    from openpyxl.chart import BarChart, Reference
    from openpyxl.workbook.protection import WorkbookProtection

    def more(wb):
        o, ws = wb["别的"], wb[S]
        o["A1"], o["A2"], o["A3"] = f"=SUM('{S}'!C2:C6)", f"=SUM('{S}'!C4:D4)", f"=SUM('{S}'!C2:D6)"
        b = BarChart()
        b.add_data(Reference(ws, min_col=3, max_col=4, min_row=6), from_rows=True)
        b.set_categories(Reference(ws, min_col=3, max_col=4, min_row=1))
        ws.add_chart(b, "H2")
    p = book("方向.xlsx", more=more)
    kw = dict(path=p, sheet=S)

    async def now():
        r = await c("read_range", path=p, sheet="别的", range="A1:A3", formulas=True)
        return [x[0].split("!")[1].strip(")") for x in r["rows"].values()]
    await c("insert_columns", **kw, before="D")
    ok("插列：竖着加的不变，横着加的扩", await now() == ["C2:C6", "C4:E4", "C2:E6"], await now())
    await c("insert_rows", **kw, before=5)
    r = await c("insert_rows", **kw, before=8)
    ok("插行：竖着加的扩，横着的一行不变", await now() == ["C2:C8", "C4:E4", "C2:E8"], [await now(), r])
    r = await c("insert_rows", **kw, before=2, like="above")
    ok("插在第一行明细前又照着标题：提醒合计没算进去", "C3:C9" in json.dumps(r, ensure_ascii=False), r)
    x = await engine.run(lambda x: x.book(str(p)).wb.Worksheets(S).ChartObjects(1).Chart.SeriesCollection(1).Formula)
    ok("按行画的图没被扩成两行", "$C$1:$E$1" in x and "$C$8:$E$8" in x, x)

    p = book("超级表.xlsx", [r + (["人均"] if i == 0 else [None]) for i, r in enumerate(ROWS)])
    kw["path"] = p
    await c("make_table", **kw, range="A1:E6", name="支出表")
    await c("write_range", **kw, start="E2", rows=[[{"formula": "支出表[[#This Row],[金额]]/支出表[[#This Row],[人次]]"}]] * 5)
    await c("fill_cells", **kw, cells={"G3": {"formula": "SUM(支出表[人均])"}})
    r = [await c("insert_rows", **kw, before=4, rows=[["新", "3月", 10, 2]]), await c("insert_rows", **kw, before=8, rows=[["尾", "3月", 20, 4]])]
    v = (await c("read_range", **kw, range="A1:G9"))["rows"]
    ok("超级表中间、末尾加行：本行公式接上，旁边的汇总不往下抄", v["4"][4] == 5 and v["8"][4] == 5 and v["4"][5:] == [] and (await c("inspect_sheet", **kw))["tables"][0]["range"] == "A1:E8", [r, v])
    for a in ("A1:E5", "A1:D8"):
        r = await c("change_table", **kw, table="支出表", range=a)
        ok(f"改成 {a} 会弄坏公式：拒绝", "公式" in r.get("ERR", "") and (await c("read_range", **kw, range="A1:G9"))["rows"] == v, r)
    r = await c("delete_rows", **kw, first=2, last=8)
    ok("超级表数据不能删光", "至少要留一行" in r.get("ERR", ""), r)
    r = await c("filter_range", **kw, range="A1:E6", conditions=[{"column": "部门", "values": ["教务处"]}])
    ok("筛选范围和超级表对不上：说清楚", "A1:E8" in r.get("ERR", ""), r)

    p = book("相近.xlsx", [["部门", "日期", "金额"], ["甲 ", datetime(2026, 1, 3), 10], ["甲", datetime(2026, 1, 3), 20], ["乙", datetime(2026, 2, 3), 30], [None, None, 40]])
    kw["path"] = p
    r = await c("create_pivot", **kw, range="A1:C5", rows=["部门"], values=[{"column": "金额"}], new_sheet="透")
    ok("只差空格的部门：照建，提醒是两组", "4 组" in r.get("check", "") and "「甲 」" in r.get("look_alike", ""), r)
    n = r.get("pivot")
    r = await c("change_pivot", path=p, sheet="透", pivot=n, rows=["日期"])
    ok("按日期逐组核对", "3 组" in r.get("check", ""), r)
    r = await c("change_pivot", path=p, sheet="透", pivot=n, rows=["部门"], columns=["日期"], values=[{"column": "金额"}, {"column": "金额", "how": "count"}])
    ok("行列都有、两项统计", "ERR" not in r and r["preview"][-1][-2:] == [100, 4], r)
    r = await c("change_pivot", path=p, sheet="透", pivot=n, filters=["日期"])
    ok("从列挪到筛选", "ERR" not in r and r["preview"][-1] == ["总计", 100, 4], r)
    await c("fill_cells", **kw, cells={"C1": "实付"})
    r = await c("refresh_pivots", path=p)
    ok("标题改名后不硬刷新", "金额" in r.get("ERR", "") and (await c("read_range", path=p, sheet="透", range="A3:C8"))["rows"]["8"] == ["总计", 100, 4], [r, await c("read_range", path=p, sheet="透", range="A1:C8")])

    p = book("结构保护.xlsx", more=lambda wb: setattr(wb, "security", WorkbookProtection(lockStructure=True)))
    r = [await c("add_sheet", path=p, name="n"), await c("copy_sheet", path=p, sheet=S, new_name="n"), await c("rename_sheet", path=p, sheet=S, new_name="n"), await c("delete_sheet", path=p, sheet="别的"),
         await c("create_pivot", path=p, sheet=S, range="A1:D6", rows=["部门"], values=[{"column": "金额"}], at="H2")]
    ok("工作簿结构保护：都说清楚", all("结构被保护" in x.get("ERR", "") for x in r), r)


async def shares():
    """占比列、小计后面加行、直接接着写、1904 日期、怪 CSV、放不下的 .xls"""
    rows = [["项目", "金额", "占比", "占比二"], *[[x, v, f"=B{i}/B$6", f"=B{i}/SUM(B$2:B$5)"] for i, (x, v) in enumerate(zip("甲乙丙丁", (10, 20, 30, 40)), 2)], ["合计", "=SUM(B2:B5)"]]
    for name, tool, args, want in (("中间加行", "insert_rows", dict(before=4, rows=[["新", 100]]), [10, 20, 100, 30, 40]), ("末尾加行", "insert_rows", dict(before=6, rows=[["新", 100]]), [10, 20, 30, 40, 100]),
                                   ("删行", "delete_rows", dict(first=3, last=3), [10, 30, 40])):
        p = book(f"占比{name}.xlsx", rows)
        r = await c(tool, path=p, sheet=S, **args)
        v = list((await c("read_range", path=p, sheet=S, range="B2:D9"))["rows"].values())[:len(want)]
        ok(f"占比列：{name}后每行都除以现在的合计", [x[0] for x in v] == want and all(abs(x[1] - x[0] / sum(want)) < 1e-9 and abs(x[2] - x[0] / sum(want)) < 1e-9 for x in v), [v, r])

    p = book("段.xlsx", [["项目", "金额"], ["纸", 10], ["小计", "=SUM(B2:B2)"], ["灯", 30], ["锁", 40], ["小计", "=SUM(B4:B5)"]])
    r = await c("insert_rows", path=p, sheet=S, before=4, rows=[["新", 5]])
    f = (await c("read_range", path=p, sheet=S, range="A3:B7", formulas=True))["rows"]
    ok("小计后面加下一段的第一行：照下面那行，小计包进去", f["7"][1] == "=SUM(B4:B6)" and f["3"][1] == "=SUM(B2:B2)" and "后一行" in r.get("format_from", ""), [r, f])

    for name, head, first in (("第一行金额空着", ["项目", "金额", "累计"], None), ("标题里有年份", ["科目", 2025, 2026], 10)):
        p = book(f"头{name}.xlsx", [head, ["纸", first, "=SUM(B$2:B2)"], ["灯", 20, "=SUM(B$2:B3)"], ["合计", "=SUM(B2:B3)"]])
        r = await c("insert_rows", path=p, sheet=S, before=2, rows=[["新", 5]])
        v = list((await c("read_range", path=p, sheet=S, range="B2:C5"))["rows"].values())
        t = (first or 0) + 25
        ok(f"标题下面加行（{name}）：合计、累计都包进去", v[3][0] == t and [x[1] for x in v[:3]] == [5, t - 20, t], [v, r])
    p = book("倒着累计.xlsx", [["项目", "金额", "剩下"], ["纸", 10, "=SUM(B2:B$3)"], ["灯", 20, "=SUM(B3:B$3)"], ["合计", "=SUM(B2:B3)"]])
    r = await c("insert_rows", path=p, sheet=S, before=4, rows=[["新", 5]])
    v = list((await c("read_range", path=p, sheet=S, range="B2:C5"))["rows"].values())
    ok("从下往上累计的列，末尾加行也对", v[3][0] == 35 and [x[1] for x in v[:3]] == [35, 25, 5], [v, r])

    p = book("接着写.xlsx", more=lambda wb: wb["别的"].__setitem__("B1", f"=SUM('{S}'!C2:C6)"))
    r = await c("write_range", path=p, sheet=S, start="A7", rows=[["教务处", "3月", 1000, 1]])
    ok("直接接着写，提醒合计没包进去", "别的!B1" in str(r.get("not_including_new")), r)

    from openpyxl.utils.datetime import CALENDAR_MAC_1904
    p = book("苹果.xlsx", [["日期", "额"], [datetime(2026, 3, 1), 1], [datetime(2026, 4, 1), 2]], lambda wb: setattr(wb, "epoch", CALENDAR_MAC_1904))
    kw = dict(path=p, sheet=S)
    await c("fill_cells", **kw, cells={"A4": {"date": "2026-05-01"}, "B4": 3})
    v = [x[0] for x in (await c("read_range", **kw, range="A2:A4"))["rows"].values()]
    r = [await c("filter_range", **kw, range="A1:B4", conditions=[{"column": "日期", "op": ">=", "value": "2026-04-01"}]), await c("highlight", **kw, range="A2:A4", when={"op": ">=", "value": "2026-04-01"}),
         await c("limit_input", **kw, range="A2:A4", kind="date", op=">=", value="2026-04-01")]
    ok("苹果电脑的 1904 日期：读、筛、标色、限制都对", v == ["2026-03-01", "2026-04-01", "2026-05-01"] and r[0].get("visible_rows") == 2 and r[1].get("cells") == ["A3", "A4"] and r[2].get("already_wrong") == ["A2 2026-03-01"] and r[2]["limit"] == "日期 >= 2026/4/1", [v, r])
    f = openpyxl.load_workbook(await save(p))[S]
    ok("写进文件的日期也对", f["A4"].value == datetime(2026, 5, 1), f["A4"].value)

    for name, raw, want in (("首行是标题的制表符文件", "银行流水清单\n日期\t摘要\t金额\n2026-03-01\t纸\t1,200.50\n2026-03-02\t笔,墨\t30\n".encode(), ["2026-03-02", "笔,墨", 30]),
                            ("没写标记的 UTF-16", "日期\t摘要\t金额\n2026-03-01\t纸\t1,200.50\n".encode("utf-16-le"), ["2026-03-01", "纸", 1200.5])):
        (W / f"{name}.csv").write_bytes(raw)
        r = await c("import_csv", csv_path=W / f"{name}.csv", path=W / f"{name}.xlsx", sheet="导")
        v = list((await c("read_range", path=W / f"{name}.xlsx", sheet="导", range="A1:F9"))["rows"].values()) if "ERR" not in r else r
        ok(name, v[-1] == want if isinstance(v, list) else False, [r, v])
    (W / "长.csv").write_text("i,v\n" + "1,1\n" * 65600, encoding="utf-8")
    r = await c("import_csv", csv_path=W / "长.csv", path=W / "长.xls", sheet="导")
    ok("放不下的 CSV 不导进 .xls", "65536" in r.get("ERR", "") and not (W / "长.xls").exists(), r)
    await c("create_book", path=W / "短.xls", sheet="表")
    await c("write_range", path=W / "短.xls", sheet="表", start="A65530", rows=[[i] for i in range(20)])
    r = await c("save_book", path=W / "短.xls")
    ok(".xls 写超了不让存", "65536" in r.get("ERR", ""), r)

    a, b = book("甲.xlsx", [["姓名", "额"], ["张 三", 100], ["李四", 200]]), book("乙.xlsx", [["姓名", "额"], ["张三", 100], ["李四", 200]])
    r = await c("reconcile", a=data.Side(path=str(a), sheet=S, range="A1:B3", keys=["姓名"], amount="额"), b=data.Side(path=str(b), sheet=S, range="A1:B3", keys=["姓名"], amount="额"))
    ok("对账：只差空格的名字提醒", r.get("look_alike", {}).get("names") == ["「张 三」和「张三」"], r)


async def layouts():
    """一张工作表里几块表、两层表头，都要认出来；只有一块的别硬拆"""
    async def look(name, rows, more=None, **kw):
        r = await c("inspect_sheet", path=book(f"样{name}.xlsx", rows, more), sheet=S, **kw)
        cols = {k: (v.get("group", ""), v["title"]) for k, v in r.get("columns", {}).items()}
        return r, cols, [(t.get("title"), t["range"], t["header_row"]) for t in r.get("other_tables", [])]

    def merge(*a):
        return lambda wb: [wb[S].merge_cells(x) for x in a]
    top = [["3月经费"], ["部门", "收入", None, "支出", None, "结余"], [None, "拨款", "其他", "人员", "公用", None], ["教务", 1, 2, 3, 4, "=B4+C4"], ["总务", 1, 2, 3, 4, "=B5+C5"], ["合计", "=SUM(B4:B5)"]]
    want = {"A": ("", "部门"), "B": ("收入", "拨款"), "C": ("收入", "其他"), "D": ("支出", "人员"), "E": ("支出", "公用"), "F": ("", "结余")}
    for name, more in (("合并", merge("A1:F1", "A2:A3", "B2:C2", "D2:E2", "F2:F3")), ("没合并", None)):
        r, cols, others = await look("两层" + name, top, more)
        ok(f"两层表头（{name}）", cols == want and r["header_row"] == 3 and r["header_rows"] == "2-3" and not others and "range" not in r, r)
    r, cols, others = await look("三层", [["部门", "全年", None, None, None], [None, "上半年", None, "下半年", None], [None, "预算", "实际", "预算", "实际"], ["甲", 1, 2, 3, 4], ["乙", 1, 2, 3, 4]], merge("A1:A3", "B1:E1", "B2:C2", "D2:E2"))
    ok("三层表头", r["header_rows"] == "1-3" and cols["A"] == ("", "部门") and cols["D"] == ("全年/下半年", "预算"), r)
    r, cols, others = await look("天数", [["用餐表"], ["序号", "姓名", "用餐情况（单位：次）", None, None, None, "合计"], [None, None, 1, 2, datetime(2026, 3, 3), None, None], [1, "甲", 1, 0, 1, None, "=SUM(C4:E4)"], [2, "乙", 1, 1, 1, None, "=SUM(C5:E5)"]],
                                 merge("A1:G1", "A2:A3", "B2:B3", "C2:F2", "G2:G3"))
    ok("下层是 1、2 号这种数字和日期", r["header_row"] == 3 and cols["C"] == ("用餐情况（单位：次）", 1) and cols["E"][1] == "2026-03-03" and cols["B"] == ("", "姓名") and r["columns"]["C"]["数字"] == 2, r)

    loan = [["附：借款明细"], ["姓名", "日期", "金额"], ["李四", "2026-03-01", 500], ["小计", None, "=SUM(C10:C10)"]]
    r, cols, others = await look("上下", top + [[]] + loan, merge("A2:A3", "B2:C2", "D2:E2", "F2:F3"))
    ok("上下两块表", r["range"] == "A2:F6" and others == [("附：借款明细", "A9:C11", 9)] and r["columns"]["A"]["文本"] == 3 and r["other_tables"][0]["columns"]["C"] == {"title": "金额", "数字": 1, "公式": 1}, r)
    r, cols, others = await look("紧挨", [["部门", "金额"], ["甲", 1], ["合计", "=SUM(B2:B2)"], ["二、支出"], ["项目", "金额", "经手"], ["纸", 2, "张"], ["笔", 3, "李"]])
    ok("中间没空行也分得开", r["range"] == "A1:B3" and others == [("二、支出", "A5:C7", 5)], r)
    r, cols, others = await look("左右", [["部门", "金额", None, "科目", "预算"], ["甲", 1, None, "办公", 9], ["乙", 2, None, "水电", 8], ["丙", 3]])
    ok("左右两块表", r["range"] == "A1:B4" and others == [(None, "D1:E3", 1)], r)
    r, cols, others = await look("田字", [["部门", "金额", None, "科目", "预算"], ["甲", 1, None, "办公", 9], ["乙", 2, None, "水电", 8], [], ["姓名", "班级", "电话", "次数", "钱"], ["丁", "3-1", "x", 1, 2], ["戊", "3-2", "y", 1, 2]])
    ok("上面左右两块、下面一块", r["range"] == "A1:B3" and [x[1] for x in others] == ["D1:E3", "A5:E7"], r)
    r, cols, others = await look("每页重复", [["姓名", "班级"], ["甲", "3-1"], ["乙", "3-2"], [], ["姓名", "班级"], ["丙", "3-3"], ["丁", "3-4"]])
    ok("全是字、标题重复的两段", r["range"] == "A1:B3" and [x[1] for x in others] == ["A5:B7"], r)
    r, cols, others = await look("指定", top + [[]] + loan, header_row=9)
    ok("指定标题行就以那块为主", r["header_row"] == 9 and r["range"] == "A9:C11" and cols["C"] == ("", "金额"), r)

    one = {"空行": [["部门", "经手", "金额"], ["甲", "张", 1], [], ["乙", "李", None], ["丙", "王", 3], [], ["丁", "赵", 4]],
           "空列": [["部门", "预算", None, "实际", "差额"], ["甲", 1, None, 2, "=B2-D2"], ["乙", 1, None, 2, "=B3-D3"]],
           "分部门小计": [["部门", "项目", "金额"], ["教务处"], ["教务", "纸", 1], ["小计", None, "=SUM(C3:C3)"], ["总务处"], ["总务", "灯", 2], ["小计", None, "=SUM(C6:C6)"], ["合计", None, "=C4+C7"]],
           "表头上面有说明": [["3月明细表"], ["单位：某某小学", None, "日期：3月"], ["部门", "项目", "金额"], ["甲", "纸", 1], ["乙", "笔", 2]],
           "表尾签字": [["部门", "项目", "金额"], ["甲", "纸", 1], ["合计", None, "=SUM(C2:C2)"], [], ["制表：张三", "审核：李四", "日期：3月"]],
           "备注": [["部门", "项目", "金额"], ["甲", "纸", 1], ["乙", "笔", 2], ["注：以上含税"]],
           "电话": [["姓名", "联系方式", None], ["甲", "138", "qq"], ["乙", "139", "微信"]]}
    for name, rows in one.items():
        r, cols, others = await look("一块" + name, rows, merge("B1:C1") if name == "电话" else None)
        head = 3 if name == "表头上面有说明" else 1
        ok(f"只有一块表的不拆（{name}）", not others and "range" not in r and "header_rows" not in r and r["header_row"] == head and not any(g for g, _ in cols.values()), r)


async def undoing():
    """退回一步、做到一半出错自动退回、退回后保存"""
    async def state(p):
        return [(await c("read_range", path=p, sheet=S, range="A1:F12", formulas=True))["rows"], {k: v for k, v in (await c("inspect_sheet", path=p, sheet=S)).items()}]
    rows = [*ROWS, ["合计", None, "=SUM(C2:C6)", "=SUM(D2:D6)"]]
    for ext in (".xlsx", ".xls", ".xlsm"):
        p = book(f"退{ext[1:]}.xlsx", rows)
        kw = dict(path=p, sheet=S)
        for tool, a in (("add_chart", dict(range="A1:D6", labels="部门", values=["金额"], title="图", at="H2")), ("highlight", dict(range="C2:C6", when={"op": ">", "value": 500})), ("set_dropdown", dict(range="B2:B6", options=["1月", "2月"]))):
            r = await c(tool, **kw, **a)
            ok(f"备料 {tool}{ext}", "ERR" not in r, r)
        if ext != ".xlsx":
            q = W / f"退{ext[1:]}{ext}"
            await c("save_book", path=p, as_path=q)
            p = q
        else:
            await c("save_book", path=p, overwrite_original=True)
        await c("close_book", path=p)
        kw["path"] = p
        raw = p.read_bytes()
        s0 = await state(p)
        await c("insert_rows", **kw, before=4, rows=[["新", "1月", 7, 1]])
        s1 = await state(p)
        await c("sort_range", **kw, range="A1:D7", keys=[{"column": "金额"}])
        await c("delete_columns", **kw, first="B", last="B")
        r = await c("undo", path=p, steps=2)
        ok(f"退两步，回到加行之后{ext}", await state(p) == s1 and r["can_undo_more"] == 1 and r["unsaved"] and r["undone"][0].startswith("delete_columns"), r)
        r = await c("undo", path=p)
        ok(f"再退一步，和刚打开时一样，也不算有改动{ext}", await state(p) == s0 and not r["unsaved"] and "ERR" in await c("undo", path=p) and p.read_bytes() == raw, r)
        await c("fill_cells", **kw, cells={"C2": 9999})
        await c("fill_cells", **kw, cells={"C3": 8888})
        await c("undo", path=p)
        r = await c("save_book", path=p, overwrite_original=True)
        ok(f"退回以后存回原文件，先备份{ext}", Path(r["saved"]).samefile(p) and Path(r["backup"]).read_bytes() == raw and p.read_bytes()[:2] == raw[:2], r)
        r = [await c("close_book", path=p), await c("read_range", **kw, range="C2:C3")]
        ok(f"重新打开，只有没退掉的改动{ext}", list(r[1]["rows"].values()) == [[9999], [800]], r)
        i = await c("inspect_sheet", **kw)
        ok(f"图表、标色、下拉都在{ext}", i.get("charts") and i.get("highlights") and i.get("dropdowns") and {k: v for k, v in i.items() if k != "columns"} == {k: v for k, v in s0[1].items() if k != "columns"}, [i, s0[1]])

    p = book("存后退.xlsx", rows)
    kw = dict(path=p, sheet=S)
    await c("fill_cells", **kw, cells={"C2": 1})
    q = W / "存后退-新.xlsx"
    await c("save_book", path=p, as_path=q)
    r = await c("undo", path=q)
    ok("另存以后还能退，并提醒没保存", r.get("unsaved") is True and "ERR" in await c("close_book", path=q), r)
    await c("save_book", path=q)
    ok("再存，新文件是退回后的样子，原文件没动", openpyxl.load_workbook(q)[S]["C2"].value == 1200.5 == openpyxl.load_workbook(p)[S]["C2"].value)
    await c("fill_cells", path=q, sheet=S, cells={"C2": 2})
    await c("fill_cells", path=q, sheet=S, cells={"C3": 2})
    await c("undo", path=q)
    wb = openpyxl.load_workbook(q)
    wb[S]["A1"] = "别人改的"
    wb.save(q)
    r = await c("save_book", path=q)
    ok("退回后文件又被别人改过，不覆盖", "没有覆盖" in r.get("ERR", "") and openpyxl.load_workbook(q)[S]["A1"].value == "别人改的", r)
    r = await c("undo", path=q, steps=5)
    ok("退的步数太多时说清楚", "最多能退 1 步" in r.get("ERR", ""), r)

    p = book("空步.xlsx", [*rows, [None]])
    kw = dict(path=p, sheet=S)
    await c("fill_cells", **kw, cells={"C2": 5})
    for _ in range(2):
        r = await c("clear_range", **kw, range="F1:F3")
    a = await c("undo", path=p)
    b = await c("read_range", **kw, range="C2:C2")
    ok("上一步其实没改到东西，退一步不会把更早的也退掉", "没有改动" in str(a.get("undone")) and a["can_undo_more"] == 2 and b["rows"]["2"] == [5], [r, a, b])
    a = await c("undo", path=p, steps=2)
    b = await c("read_range", **kw, range="C2:C2")
    ok("连着空步一起退也对", a["can_undo_more"] == 0 and not a["unsaved"] and b["rows"]["2"] == [1200.5], [a, b])
    await c("clear_range", **kw, range="F1:F3")
    await c("fill_cells", **kw, cells={"C2": 6})
    await c("fill_cells", **kw, cells={"C2": 7})
    a = await c("undo", path=p, steps=3)
    b = await c("read_range", **kw, range="C2:C2")
    ok("空步在最前面也对", a["can_undo_more"] == 0 and b["rows"]["2"] == [1200.5], [a, b])

    await engine.run(lambda x: setattr(x.book(str(p)), "slow", True))
    await c("fill_cells", **kw, cells={"C2": 8})
    r = await c("undo", path=p)
    ok("表太大不留存档时，说清楚不能退，不乱退", "没有留存档" in r.get("ERR", ""), r)

    import pywintypes
    import win32api
    import win32event
    import win32file
    from wps_table_mcp.engine import sweep
    p = book("半途.xlsx", rows)
    kw = dict(path=p, sheet=S)
    await c("fill_cells", **kw, cells={"C2": 5})
    was = await state(p)
    for name, err in (("WPS 报错", pywintypes.com_error(-2147352567, "坏", (0, "", "坏", "", 0, -2146827284), None)), ("核对不上", TableError("对不上。")), ("程序出错", KeyError("x"))):
        def boom(*a, _e=err, **k):
            raise _e
        old, edit.match_borders = edit.match_borders, boom
        try:
            r = await c("insert_rows", **kw, before=3, rows=[["新", None, 1]])
        except KeyError:
            r = {"ERR": "已经退回"}
        except pywintypes.com_error as e:
            r = {"ERR": f"没翻译 {e}"}
        edit.match_borders = old
        ok(f"插到一半{name}：自动退回，前面的改动还在", "已经退回" in r.get("ERR", "") and await state(p) == was, [r, was])
    r = await c("insert_rows", **kw, before=3, rows=[["新", None, 1]])
    ok("退回后能接着改", "ERR" not in r and (await c("undo", path=p))["can_undo_more"] == 1, r)
    folder = Path(engine.session.folder)
    dead = folder.parent / "wps-table-mcp-存档-99999999-x"
    dead.mkdir(exist_ok=True)
    child = subprocess.Popen([sys.executable, "-c", "import os, time; print(os.getpid(), flush=True); time.sleep(60)"], stdout=subprocess.PIPE, text=True)
    pid = int(child.stdout.readline())
    held = folder.parent / f"wps-table-mcp-存档-{pid}-x"  # 进程被强行结束了，启动它的程序还拿着不放
    held.mkdir()
    sweep()
    live = held.exists()
    h = win32api.OpenProcess(1 | 0x100000, False, pid)
    win32api.TerminateProcess(h, 1)
    win32event.WaitForSingleObject(h, 5000)
    other = folder.parent / f"wps-table-mcp-存档-{os.getppid()}-x"  # 编号被别的程序用了：文件夹比那个程序还早
    other.mkdir()
    os_time = datetime(2020, 1, 1).timestamp()
    sf = win32file.CreateFile(str(other), 0x40000000, 7, None, 3, 0x02000000, None)
    win32file.SetFileTime(sf, pywintypes.Time(os_time), None, None)
    sf.Close()
    n = len(list(folder.iterdir()))
    await c("close_book", path=p, discard=True)
    sweep()
    win32api.CloseHandle(h)
    child.wait(5)
    ok("强行结束后的存档会清，还在跑的不碰，编号被别的程序用了也清", live and not held.exists() and not other.exists(), [live, held, other])
    ok("关掉就删存档；上次没删干净的也清掉，正在用的不碰", len(list(folder.iterdir())) < n and not dead.exists() and folder.exists(), [n, folder])
    engine.shutdown()
    ok("退出后不留存档", not folder.exists(), folder)


async def arrays():
    """整块一起算的公式、自动铺开的公式、条件区"""
    def more(wb):
        x = wb.create_sheet("条件")
        for r in [["部门", "金额"], ["教务处", None], [None, None], ["=DSUM('支 出'!A1:D6,\"金额\",A1:B2)", None]]:
            x.append(r)
    p = book("数组.xlsx", [[*r, "最小", "去重"] if i == 0 else r for i, r in enumerate(ROWS)], more)
    kw = dict(path=p, sheet=S)
    r = await c("fill_cells", **kw, cells={f"E{i}": {"formula": f"=MIN(IF(C{i}:D{i}>0,C{i}:D{i}))"} for i in range(2, 7)} | {"H1": {"formula": "=SUM(C2:C6*D2:D6)"}, "F2": {"formula": "=UNIQUE(A2:A6)"}})
    ok("整块一起算的公式算得对", r.get("formula_results") == {"E2": 3, "E3": 4, "E4": 5, "E5": 6, "E6": 2, "H1": 1200.5 * 3 + 3200 + 1500 + 300 + 198, "F2": "教务处"}, r)
    q = await save(p)
    await c("close_book", path=p, discard=True)
    kw["path"] = q
    await c("open_book", path=q)
    r = await c("fill_cells", **kw, cells={"F3": "x"})
    ok("自动铺出来的格子不让写", "F2 的公式自动铺出来" in r.get("ERR", ""), r)
    t0 = time.time()
    r = await c("write_range", **kw, start="E100", rows=[[1, 2, 3, 4]] * 1000)
    r2 = await c("write_range", **kw, start="E3", rows=[[1, None, 2, 3]] * 1000, overwrite_formulas=True)
    ok("旁边有自动铺开的公式，大片写入也不慢", r.get("written") == 4000 and r2.get("written") == 3000 and time.time() - t0 < 6, [time.time() - t0, r, r2])
    await c("undo", path=q, steps=2)

    async def col(a):
        return [x[0] for x in (await c("read_range", **kw, range=a))["rows"].values()]
    r = await c("insert_rows", **kw, before=4, rows=[["新处", "1月", 7, 9]])
    ok("插行后整列还是对的，新行也算了", await col("E2:E7") == [3, 4, 7, 5, 6, 2] and "new_errors" not in r, [r, await col("E2:E7")])
    ok("自动铺开的公式没有重复抄", await col("F2:F7") == ["教务处", "总务处", "新处", "德育处"] and "F3" not in str(r.get("formulas_filled")), [r, await col("F2:F7")])
    await c("fill_cells", **kw, cells={"E5": {"formula": "=C5+1"}}, overwrite_formulas=True)
    ok("改其中一格，别的格子不跟着变", await col("E2:E7") == [3, 4, 7, 301, 6, 2], await col("E2:E7"))
    await c("delete_rows", **kw, first=3, last=3)
    ok("删行后还是对的", await col("E2:E6") == [3, 7, 301, 6, 2], await col("E2:E6"))
    await c("clear_range", **kw, range="F1:F2", clear_formulas=True)
    await c("clear_range", **kw, range="H1:H1", clear_formulas=True)
    r = await c("sort_range", **kw, range="A1:E6", keys=[{"column": "金额"}])
    ok("排序后还是对的", await col("E2:E6") == [7, 6, 2, 301, 3], [r, await col("E2:E6")])
    r = await c("insert_rows", path=q, sheet="条件", before=3)
    ok("DSUM 的条件区不跟着扩", (await c("read_range", path=q, sheet="条件", range="A5:A5"))["rows"]["5"] == [1500.5], r)


async def mirrors():
    """一行对一行去别的表取数的"""
    def more(wb):
        x = wb.create_sheet("汇")
        x.append(["部门", "金额", "累计"])
        for i in range(2, 7):
            x.append([f"='{S}'!A{i}", f"='{S}'!C{i}", f"='{S}'!D{i}+B{i}"])
        x.append(["合计", "=SUM(B2:B6)", None])
        y = wb.create_sheet("滚")
        y.append(["金额", "余额"])
        for i in range(2, 7):
            y.append([None, f"=N(B{i - 1})+'{S}'!C{i}"])
    p = book("取数.xlsx", more=more)

    async def rows(sheet, a):
        return list((await c("read_range", path=p, sheet=sheet, range=a))["rows"].values())
    was = await rows("汇", "A2:C6")
    r = await c("insert_rows", path=p, sheet="汇", before=4)
    now = await rows("汇", "A2:C7")
    ok("插在中间：老行取数不变，新行不照抄，合计没多算", now == was and await rows("汇", "A4:C4") == [] and "A4、B4、C4" in r.get("needs_source", "") and (await rows("汇", "B8:B8")) == [[2449.5]], [r, now])
    await c("undo", path=p)
    r = await c("delete_rows", path=p, sheet="汇", first=3, last=3)
    ok("删中间一行：别的行取数不变", await rows("汇", "A2:C5") == was[:1] + was[2:], [r, await rows("汇", "A2:C5")])
    await c("undo", path=p)
    await c("fill_cells", path=p, sheet=S, cells={"A7": "新处", "C7": 11, "D7": 1})
    r = await c("insert_rows", path=p, sheet="汇", before=7)
    ok("加在最后：接着取下一行", await rows("汇", "A7:C8") == [["新处", 11, 12], ["合计", 2460.5]], [r, await rows("汇", "A7:C8")])
    was = (await c("read_range", path=p, sheet="滚", range="B2:B6"))["rows"]
    r = await c("delete_rows", path=p, sheet="滚", first=3, last=4)
    got = (await c("read_range", path=p, sheet="滚", range="B2:B4", formulas=True))["rows"]
    ok("又滚动又取数的，删中间两行：余额接上，取数还对着自己那行", f"'{S}'!C5" in str(got["3"]) and "B2" in str(got["3"]) and "new_errors" not in r, [r, was, got])
    await c("undo", path=p)
    r = await c("insert_rows", path=p, sheet="滚", before=4)
    f = (await c("read_range", path=p, sheet="滚", range="B5:B5", formulas=True))["rows"]
    ok("又滚动又取数的：只把滚动那半接上，取数那半不动", f"'{S}'!C4" in str(f) and "B4" in str(f), [r, f])


async def odd():
    """保护并藏起公式的、图表页、格式刷到底的、合并特别多的"""
    from openpyxl.styles import PatternFill, Protection

    def more(wb):
        x = wb.create_sheet("藏")
        x.append(["金额", "两倍"])
        for i in range(2, 30):
            x.append([i, f"=A{i}*2"])
            x.cell(i, 2).protection = Protection(hidden=True)
        x.protection.sheet = True
        y = wb.create_chartsheet("图页")
        ch = openpyxl.chart.BarChart()
        ch.add_data(openpyxl.chart.Reference(wb[S], min_col=3, min_row=1, max_row=6), titles_from_data=True)
        y.add_chart(ch)
        z = wb.create_sheet("到底")
        for r in ROWS:
            z.append(r)
        for i in range(1, 5):
            z.cell(1048576, i).fill = PatternFill("solid", fgColor="FFFF00")
        m = wb.create_sheet("合并")
        for i in range(1, 36):
            for j in range(1, 40, 3):
                m.cell(i, j, i * j)
                m.merge_cells(start_row=i, end_row=i, start_column=j, end_column=j + 1)
        m.row_dimensions[30].hidden = True
        n = wb.copy_worksheet(m)
        n.title = "合并2"
        n.row_dimensions[30].hidden = False  # 没有隐藏行的走另一条查法
        v = wb.create_sheet("合并3")
        for a in ("A1:A2", "C1:C4", "D3:F3", "B6:D7", "E8:E12", "A9:B9"):
            v[a.split(":")[0]] = 1
            v.merge_cells(a)
        v["H14"] = 1
    p = book("怪.xlsx", more=more)
    o = await c("open_book", path=p)
    note = {s["name"]: s.get("note", s.get("size")) for s in o["sheets"]}
    ok("图表页有说明，刷到底的按有内容的算", "图表页" in note["图页"] and note["到底"] == "6行×4列", note)
    ok("图表页说得清为什么不能用", "图表页" in (await c("inspect_sheet", path=p, sheet="图页")).get("ERR", ""))
    r = await c("inspect_sheet", path=p, sheet="藏")
    ok("藏起公式的保护表也能体检", r.get("header_row") == 1 and "藏起来" in str(r.get("protected")) and r["columns"]["B"].get("数字") == 28, r)
    r = await c("insert_rows", path=p, sheet=S, before=3)
    ok("别的表藏着公式，不妨碍这张表插行，并说明那张表查不了", "ERR" not in r and "藏" in r.get("cannot_check", ""), r)
    r = await c("insert_rows", path=p, sheet="到底", before=7, rows=[["新", "3月", 1, 1]])
    ok("格式刷到底的表能加行", "ERR" not in r, r)
    t0 = time.time()
    got = [len((await c("read_range", path=p, sheet=n, range="A1:AN35"))["merged"]) for n in ("合并", "合并2")]
    ok("合并特别多也找得全、不慢", got[0] == got[1] and time.time() - t0 < 30, [got, time.time() - t0])
    got = (await c("read_range", path=p, sheet="合并3", range="A1:H14")).get("merged")
    ok("竖着、成块的合并格也不漏", sorted(got) == ["A1:A2", "A9:B9", "B6:D7", "C1:C4", "D3:F3", "E8:E12"], got)


async def crossed():
    """几个文件轮着处理：1904 日期不串；删表时认得准谁在引用它"""
    from openpyxl.utils.datetime import CALENDAR_MAC_1904
    rows = [["日期", "额"], [datetime(2026, 3, 1), 1], [datetime(2026, 4, 1), 2]]
    mac = lambda wb: setattr(wb, "epoch", CALENDAR_MAC_1904)  # noqa: E731
    m, m2, n = book("苹1.xlsx", rows, mac), book("苹2.xlsx", rows, mac), book("普.xlsx", rows)
    (W / "日.csv").write_text("日期,额\n2026-03-01,1\n2026-04-01 08:30,2\n", encoding="utf-8")
    for i, (say, before, to) in enumerate((("1904 之后导入普通表", m, n), ("1904 之后新建", m, W / "导新.xlsx"), ("普通之后导入 1904", n, m2), ("1904 之后导入 1904", m, m2))):
        await c("inspect_sheet", path=before, sheet=S)
        r = await c("import_csv", csv_path=W / "日.csv", path=to, sheet=f"导{i}")
        got = [x[0] for x in (await c("read_range", path=to, sheet=f"导{i}", range="A2:A3"))["rows"].values()]
        ok(f"{say}，日期不变", got == ["2026-03-01", "2026-04-01 08:30:00"], [r, got])

    for i, (sheet, f, hit) in enumerate((("表1", "=总表1!A1", False), ("表1", '="见表1!"&总表1!A1', False), ("表1", "=表1!A1", True), ("表1", "=SUM(表1!A:A)", True), ("表1", "=SUM(表1!1:1)", True),
                                         ("表1", "=SUM(总表1!A1,表1!$A$1)", True), ("中", "=SUM(表1:总表1!A1)", True), ("总表1", "=SUM(表1:总表1!A1)", True), ("用", "=1", False), ("it's 1", "='it''s 1'!A1", True), ("总 表", "='总 表'!A1*2", True))):
        def more(wb, f=f):
            for name in ("表1", "中", "总表1", "it's 1", "总 表", "用", "算"):
                wb.create_sheet(name)["A1"] = 5
            wb["算"]["A1"] = f
        p = book(f"删{i}.xlsx", more=more)
        r = await c("delete_sheet", path=p, sheet=sheet)
        ok(f"删「{sheet}」，公式 {f}：{'拦下' if hit else '放行'}", ("算!A1" in r.get("ERR", "")) == hit and ("deleted" in r) != hit, r)
        await c("close_book", path=p, discard=True)


async def main():
    for t in (limits, looks, charts, pivots, colours, tables, scoped, traps, mixed, stars, shares, layouts, undoing, arrays, mirrors, odd, crossed):
        if len(sys.argv) > 1 and t.__name__ not in sys.argv[1:]:
            continue
        t0 = time.time()
        print(t.__name__)
        try:
            await t()
        except Exception:
            ok(t.__name__ + " 没跑完", False, traceback.format_exc(limit=-3))
        print(f"  {time.time() - t0:.1f} 秒", flush=True)
    engine.shutdown()
    print("没过：", FAIL)
    shutil.rmtree(W, ignore_errors=True)
    return bool(FAIL)


sys.exit(asyncio.run(main()))
