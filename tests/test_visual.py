"""图表、透视表、条件格式、超级表、名称、预览。  uv run --group test python tests/test_visual.py [用例名…]"""

import asyncio
import json
import shutil
import sys
import tempfile
import time
import traceback
import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl
from PIL import Image

sys.path.insert(0, str(Path(__file__).parents[1]))

from wps_table_mcp import data, edit, structure, view, visual  # noqa: F401
from wps_table_mcp.registry import TOOLS, engine
from wps_table_mcp.values import TableError

sys.stdout.reconfigure(encoding="utf-8")
W = Path(tempfile.mkdtemp(prefix="wps图表_"))
FN = {f.__name__: f for f, _ in TOOLS}
FAIL = []
S = "支 出"
ROWS = [["部门", "月份", "金额", "人次", "证件号", "日期"], ["教务处", "1月", 1200.5, 3, "999999199001010001", datetime(2026, 1, 5)], ["总务处", "1月", 800, 4, "999999199001010002", datetime(2026, 1, 9)],
        ["教务处", "2月", 300, 5, "999999199001010001", datetime(2026, 2, 1)], ["德育处", "2月", -50, 6, "999999199001010003", datetime(2026, 2, 2)], [None, "2月", 99, None, None, None],
        ["合计", None, "=SUM(C2:C6)", "=SUM(D2:D6)", None, None]]


def ok(name, cond, info=""):
    if not cond:
        FAIL.append(name)
    print(("  ✔ " if cond else "  ✘ ") + name + ("" if cond else f"  → {str(info)[:800]}"), flush=True)


async def c(tool, /, **kw):
    try:
        r = await FN[tool](**{k: str(v) if isinstance(v, Path) else v for k, v in kw.items()})
        return json.loads(r[0]) | {"图": r[1].data} if isinstance(r, list) else json.loads(r)
    except TableError as e:
        return {"ERR": str(e)}


def book(name, rows=ROWS):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = S
    for r in rows:
        ws.append(r)
    wb.create_sheet("别的")["A1"] = "x"
    wb.active = 1
    wb.save(W / name)
    return W / name


async def save(p):
    q = W / f"{p.stem}-out.xlsx"
    r = await c("save_book", path=p, as_path=q)
    assert "ERR" not in r, r
    return q, r


async def chart():
    p = book("图.xlsx")
    r = await c("add_chart", path=p, sheet=S, range="A1:F7", labels="部门", values=["金额"])
    ok("含合计行拒绝", "合计" in r.get("ERR", ""), r)
    r = await c("add_chart", path=p, sheet=S, range="A1:F6", labels="部门", values=["金额"], kind="pie")
    ok("饼图有负数拒绝", "负数" in r.get("ERR", ""), r)
    r = await c("add_chart", path=p, sheet=S, range="A1:F6", labels="部门", values=["证件号"])
    ok("文本列不画成 0", "不是数字" in r.get("ERR", ""), r)
    r = await c("add_chart", path=p, sheet=S, range="A1:F6", labels="部门", values=["金额"], at="B3")
    ok("不盖住数据", "盖住" in r.get("ERR", ""), r)
    r = await c("add_chart", path=p, sheet=S, range="A1:F6", labels="部门", values=["金额", "人次"], title="各部门支出", image_path=W / "图.png")
    ok("画柱形图并存图", "ERR" not in r and (W / "图.png").read_bytes()[:4] == b"\x89PNG", r)
    ok("同名多行会提醒", "教务处" in str(r.get("notes")), r)
    for k in ("bar", "line", "stacked", "area"):
        ok("图形 " + k, "ERR" not in await c("add_chart", path=p, sheet=S, range="A1:F6", labels="月份", values=["人次"], kind=k, at=f"P{1 + 25 * len(k)}"))
    r = await c("inspect_sheet", path=p, sheet=S)
    ok("失败的图没有留下，体检能列出", len(r.get("charts", [])) == 5 and r["charts"][0]["title"] == "各部门支出", r.get("charts"))
    r2 = await c("insert_rows", path=p, sheet=S, before=7, rows=[["后勤", "3月", 7, 1]])
    ok("末尾加行后图表包进新行", "图表" in str(r2.get("formulas_adjusted")), r2)
    r = await c("delete_chart", path=p, sheet=S, chart=r["charts"][1]["name"])
    ok("删图", len(r.get("left", [])) == 4, r)
    q, _ = await save(p)
    with zipfile.ZipFile(q) as z:
        xml = [z.read(n).decode() for n in z.namelist() if n.startswith("xl/charts/chart")]
    ok("文件里 4 张图，范围含新行", len(xml) == 4 and any("$C$2:$C$7" in x for x in xml), [x[:200] for x in xml])


async def pivot():
    p = book("透视.xlsx")
    kw = dict(path=p, sheet=S, range="A1:F6")
    r = await c("create_pivot", **kw | {"range": "A1:F7"}, rows=["部门"], values=[{"column": "金额"}], new_sheet="汇")
    ok("含合计行拒绝", "合计" in r.get("ERR", ""), r)
    r = await c("create_pivot", **kw, rows=["部门"], values=[{"column": "金额"}, {"column": "金额", "how": "count"}, {"column": "人次", "how": "average"}], new_sheet="汇")
    ok("按部门：合计、笔数、平均逐组核对", "4 组" in r.get("check", ""), r)
    r = await c("create_pivot", **kw, rows=["部门"], columns=["月份"], filters=["日期"], values=[{"column": "金额"}], new_sheet="交叉")
    ok("部门×月份，带筛选", "4 组" in r.get("check", ""), r)
    r = await c("create_pivot", **kw, rows=["部门", "月份"], values=[{"column": "金额", "how": "max"}, {"column": "金额", "how": "min"}], new_sheet="两级")
    ok("两级分组", "总计" in r.get("check", ""), r)
    r = await c("create_pivot", **kw, rows=["部门"], values=[{"column": "证件号"}], new_sheet="坏")
    ok("文本列不能求和", "不是数字" in r.get("ERR", ""), r)
    r = await c("create_pivot", **kw, rows=["部门"], values=[{"column": "证件号", "how": "count"}], new_sheet="计数")
    ok("文本列可以计数", "ERR" not in r, r)
    r = await c("open_book", path=p)
    ok("失败时不留空表", [s["name"] for s in r["sheets"]] == [S, "别的", "汇", "交叉", "两级", "计数"], r)
    await c("fill_cells", path=p, sheet=S, cells={"C3": 1000})
    await c("insert_rows", path=p, sheet=S, before=7, rows=[["后勤", "3月", 7, 1]])
    r = await c("refresh_pivots", path=p)
    want = 1200.5 + 1000 + 300 - 50 + 99 + 7
    ok("改数、加行后刷新", len(r.get("refreshed", [])) == 4 and r["refreshed"][0]["last_row"][1] == want and r["refreshed"][1]["last_row"][-1] == want, r)
    r = await c("inspect_sheet", path=p, sheet="汇")
    ok("体检列出透视表", r.get("pivots", [{}])[0].get("source", "").endswith("R1C1:R7C6"), r.get("pivots"))
    q, r = await save(p)
    ok("保存时提醒刷新", "refresh_pivots" in r.get("pivots", ""), r)
    v = openpyxl.load_workbook(q)
    ok("文件里有真透视表，原表没变", len(v["汇"]._pivots) == 1 and v[S]["C8"].value == "=SUM(C2:C7)" and v.active.title == "别的", [v["汇"]._pivots, v.active.title])
    p = book("坏标题.xlsx", [["部门", None, "额", "额"], ["a", 1, 2, 3], ["b", 1, 2, 3]])
    ok("没标题的列拒绝", "没有标题" in (await c("create_pivot", path=p, sheet=S, range="A1:D3", rows=["部门"], values=[{"column": "C"}], new_sheet="x")).get("ERR", ""))
    p = book("坏标题2.xlsx", [["部门", "额", "额"], ["a", 2, 3], ["b", 2, 3]])
    ok("标题重复拒绝", "重复" in (await c("create_pivot", path=p, sheet=S, range="A1:C3", rows=["部门"], values=[{"column": "C"}], new_sheet="x")).get("ERR", ""))


async def color():
    p = book("标色.xlsx")
    async def hl(when, rng="C2:C6", **kw):
        r = await c("highlight", path=p, sheet=S, range=rng, when=when, **kw)
        await c("remove_highlight", path=p, sheet=S, range="A1:F7")
        return r.get("rows", r.get("cells", r))
    for name, args, want in (
            ("大于", ({"op": ">", "value": 500},), ["C2", "C3"]),
            ("小于 0", ({"op": "<", "value": 0},), ["C5"]),
            ("空白不当成 0", ({"op": "<", "value": 4}, "D2:D6"), ["D2"]),
            ("文字不当成大数", ({"op": ">", "value": 1}, "A2:D6"), ["C2", "D2", "C3", "D3", "C4", "D4", "D5", "C6"]),
            ("介于", ({"between": [99, 800]},), ["C3", "C4", "C6"]),
            ("日期", ({"op": ">=", "value": "2026-02-01"}, "F2:F6"), ["F4", "F5"]),
            ("等于文字", ({"equals": "教务处"}, "A2:A6"), ["A2", "A4"]),
            ("包含", ({"contains": "务"}, "A2:A6"), ["A2", "A3", "A4"]),
            ("空白", ({"blank": True}, "A2:B6"), ["A6"]),
            ("前两名", ({"top": 2},), ["C2", "C3"]), ("末一名", ({"bottom": 1},), ["C5"]),
            ("证件号查重，后三位不同不误报", ({"duplicates": True}, "E2:E6"), ["E2", "E4"]),
            ("公式", ({"formula": "$C2>$D2*100"}, "C2:C6"), ["C2", "C3", "C6"])):
        got = await hl(*args)
        ok("标色：" + name, got == want, got)
    got = await hl({"op": "<", "value": 100}, "A2:F6", column="C")
    ok("整行标色", got == ["5-6"], got)
    ok("条件写错会说", "可用" in str(await hl({"xx": 1})) and "不是数字" in str(await hl({"op": ">", "value": "很多"})))
    await c("highlight", path=p, sheet=S, range="A2:F6", column="C", when={"op": ">", "value": 500})
    r = await c("highlight", path=p, sheet=S, range="C2:C6", when={"top": 1}, fill="#FFFF00")
    ok("被先前规则盖住会说", "C2" in r.get("covered", ""), r)
    ok("数据条、色阶", "ERR" not in await c("highlight", path=p, sheet=S, range="D2:D6", when={"bars": True}) and "ERR" not in await c("highlight", path=p, sheet=S, range="C2:C6", when={"scale": True}))
    await c("insert_rows", path=p, sheet=S, before=7, rows=[["后勤", "3月", 888, 1]])
    r = await c("inspect_sheet", path=p, sheet=S)
    ok("体检列出 4 条规则", len(r.get("highlights", [])) >= 4, r.get("highlights"))
    lit = await engine.run(lambda x: [i for i in range(2, 9) if x.sheet(str(p), S)[1].Range(f"A{i}").DisplayFormat.Interior.Color == 0xCEC7FF])
    ok("加的新行也会标色", lit == [2, 3, 7], lit)
    q, _ = await save(p)
    v = openpyxl.load_workbook(q)
    f = [x.formula[0] for k, y in v[S].conditional_formatting._cf_rules.items() for x in y if x.type == "expression" and str(k.sqref).startswith("A2")]
    ok("文件里的公式没错位", f and f[0] == "AND(ISNUMBER($C2),$C2>500)" and v.active.title == "别的", [f, v.active.title])


async def super_table():
    p = book("超级.xlsx", [["部门", "金额", "双倍"], ["甲", 1, "=B2*2"], ["乙", 2, "=B3*2"], ["合计", "=SUM(B2:B3)", "=SUM(C2:C3)"], [None, "=B2+1"]])
    kw = dict(path=p, sheet=S)
    ok("含合计行拒绝", "合计" in (await c("make_table", **kw, range="A1:C4", name="支出表")).get("ERR", ""))
    for n in ("A1", "1月", "有 空格", "R1C1", "c", ""):
        ok(f"名字 {n!r} 拒绝", "名字不合规" in (await c("make_table", **kw, range="A1:C3", name=n)).get("ERR", ""))
    r = await c("make_table", **kw, range="A1:C3", name="支出表")
    ok("变超级表，内容公式不变", "ERR" not in r, r)
    ok("重复建拒绝", "已经有" in (await c("make_table", **kw, range="A1:C3", name="别的表")).get("ERR", ""))
    r = await c("fill_cells", **kw, cells={"E1": {"formula": "SUM(支出表[金额])"}})
    ok("公式能用表名", r.get("formula_results") == {"E1": 3}, r)
    r = await c("insert_rows", **kw, before=4, rows=[["丙", 10]])
    ok("末尾加行，超级表和合计都包进去", "ERR" not in r and "new_errors" not in r, r)
    r = await c("inspect_sheet", **kw)
    ok("体检列出超级表", r.get("tables") == [{"name": "支出表", "range": "A1:C4", "style": "TableStyleMedium2"}], r.get("tables"))
    r = await c("sort_range", **kw, range="A1:C4", keys=[{"column": "金额", "descending": True}])
    ok("超级表里能排序", r.get("first") == [[10], [2], [1]], r)
    r = await c("filter_range", **kw, range="A1:C4", conditions=[{"column": "金额", "op": ">", "value": 1}])
    ok("超级表里能筛选", r.get("visible_rows") == 2, r)
    r = await c("filter_range", **kw, range="A1:C4", conditions=[])
    r2 = await c("inspect_sheet", **kw)
    ok("取消筛选，全部显示，表还在", "hidden_rows" not in r2 and r2.get("tables"), [r, r2.get("hidden_rows"), r2.get("tables")])
    q, _ = await save(p)
    v, f = openpyxl.load_workbook(q, data_only=True)[S], openpyxl.load_workbook(q)[S]
    ok("存进文件", "支出表" in f.tables and f.tables["支出表"].ref == "A1:C4" and v["E1"].value == 13 and v["B5"].value == 13 and v["C5"].value == 26, [f.tables, v["E1"].value, v["B5"].value, v["C5"].value])
    r = await c("remove_table", path=q, sheet=S, table="支出表")
    r2 = await c("read_range", path=q, sheet=S, range="E1", formulas=True)
    ok("变回普通区域，公式换成格子范围", "ERR" not in r and "$B$2:$B$4" in str(r2["rows"]), [r, r2])
    p = book("数字标题.xlsx", [["部门", 2025, None], ["甲", 1, 2]])
    ok("数字标题、空标题拒绝", "B、C" in (await c("make_table", path=p, sheet=S, range="A1:C2", name="x表")).get("ERR", ""))


async def naming():
    p = book("名称.xlsx", [["部门", "金额"], ["甲", 1], ["乙", 2], ["合计", None]])
    r = await c("name_range", path=p, sheet=S, range="B2:B3", name="支出金额")
    ok("起名", "ERR" not in r, r)
    r = await c("fill_cells", path=p, sheet=S, cells={"B4": {"formula": "SUM(支出金额)"}, "C4": {"formula": "SUM(支出金额)*2"}})
    ok("公式用名称", r.get("formula_results") == {"B4": 3, "C4": 6}, r)
    ok("重名先拒绝", "replace" in (await c("name_range", path=p, sheet=S, range="B2", name="支出金额")).get("ERR", ""))
    ok("在用的名称不直接删", "B4" in (await c("delete_name", path=p, name="支出金额")).get("ERR", ""))
    r = await c("insert_rows", path=p, sheet=S, before=4, rows=[["丙", 10]])
    r2 = await c("open_book", path=p)
    ok("末尾加行，名称跟着扩", r2.get("names") == {"支出金额": "'支 出'!$B$2:$B$4"}, [r, r2.get("names")])
    q, _ = await save(p)
    ok("合计对", openpyxl.load_workbook(q, data_only=True)[S]["B5"].value == 13)
    r = await c("name_range", path=q, sheet=S, range="B2:B3", name="支出金额", replace=True)
    ok("改指向，列出谁在用", len(r.get("used_by", [])) == 2, r)
    r = await c("delete_name", path=q, name="支出金额", force=True)
    ok("强制删，列出坏掉的公式", len(r.get("broken_formulas", [])) == 2, r)
    ok("没有的名称会说", "没有叫" in (await c("delete_name", path=q, name="xx")).get("ERR", ""))


async def preview():
    p = book("预览.xlsx", ROWS + [[f"部门{i}", "3月", i] for i in range(120)])
    r = await c("preview_page", path=p, sheet=S, image_path=W / "页.png")
    ok("出图", r.get("pages", 0) >= 2 and r["图"][:4] == b"\x89PNG" and (W / "页.png").read_bytes() == r["图"], {k: v for k, v in r.items() if k != "图"})
    with Image.open(W / "页.png") as im:
        ok("图能打开，不是空白", im.width > 500 and len(im.convert("L").getcolors()) > 5, im.size)
    ok("页数超了会说", "页" in (await c("preview_page", path=p, sheet=S, page=99)).get("ERR", ""))
    await c("add_sheet", path=p, name="空")
    ok("空表会说", "空" in (await c("preview_page", path=p, sheet="空")).get("ERR", ""))


async def main():
    for t in (chart, pivot, color, super_table, naming, preview):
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
