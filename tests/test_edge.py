"""边角情况：直接调引擎，不走 MCP 协议。  uv run --group test python tests/test_edge.py [用例名…]"""

import asyncio
import csv
import json
import os
import random
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
from pathlib import Path

import openpyxl
from openpyxl.styles import Border, Side
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table

sys.path.insert(0, str(Path(__file__).parents[1]))

from wps_table_mcp import data, edit, view  # noqa: F401
from wps_table_mcp.registry import TOOLS, engine
from wps_table_mcp.values import TableError

sys.stdout.reconfigure(encoding="utf-8")
W = Path(tempfile.mkdtemp(prefix="wps边角_"))
FN = {f.__name__: f for f, _ in TOOLS}
FAIL = []


def ok(name, cond, info=""):
    if not cond:
        FAIL.append(name)
    print(("  ✔ " if cond else "  ✘ ") + name + ("" if cond else f"  → {str(info)[:700]}"), flush=True)


async def c(tool, /, **kw):
    if tool == "reconcile":
        kw = {k: data.Side(**v) for k, v in kw.items()}
    try:
        return json.loads(await FN[tool](**{k: str(v) if isinstance(v, Path) else v for k, v in kw.items()}))
    except TableError as e:
        return {"ERR": str(e)}


def book(name, sheets, after=None):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for s, rows in sheets.items():
        ws = wb.create_sheet(s)
        for r in rows:
            ws.append(r)
    if after:
        after(wb)
    wb.save(W / name)
    return W / name


async def saved(p, name="out"):
    q = W / f"{Path(p).stem}-{name}{Path(p).suffix}"
    r = await c("save_book", path=p, as_path=q)
    assert "ERR" not in r, r
    return openpyxl.load_workbook(q), openpyxl.load_workbook(q, data_only=True)


async def insert_shapes():
    rows = [["标题", None, None, None], ["部门", "项目", "金额", "累计"]] + [["甲" if i < 5 else "乙", f"p{i}", i * 10, f"=SUM($C$3:C{i})"] for i in range(3, 9)]
    rows += [["合计", None, "=SUM(C3:C8)", None]]

    def deco(wb):
        ws = wb["表"]
        ws.merge_cells("A3:A5")
        ws.merge_cells("A6:A8")
        wb["外"].append(["=SUM(表!C3:C8)", "=AVERAGE('表'!$C$3:$C$8)", "=\"C3:C8\"&表!C9", "=SUM(表!C:C)"])
    p = book("形状.xlsx", {"表": rows, "外": []}, deco)
    r = await c("insert_rows", path=p, sheet="表", before=9, rows=[[None, "尾", 7]])
    r2 = await c("insert_rows", path=p, sheet="表", before=3, rows=[["新", "头", 5]])
    f, v = await saved(p)
    s = f["表"]
    ok("首尾各插一行，合计都含进去", s["C11"].value == "=SUM(C3:C10)" and v["表"]["C11"].value == 330 + 12, [s["C11"].value, v["表"]["C11"].value, r, r2])
    ok("别的表里的合计也含进去", f["外"]["A1"].value == "=SUM(表!C3:C10)" and "$C$3:$C$10" in f["外"]["B1"].value and '"C3:C8"' in f["外"]["C1"].value,
       [x.value for x in f["外"][1]])
    ok("累计列正确", [v["表"][f"D{i}"].value for i in range(3, 11)] == [5, 35, 75, 125, 185, 255, 335, 342], [s[f"D{i}"].value for i in range(3, 11)])
    p = book("竖合并.xlsx", {"表": rows}, lambda wb: wb["表"].merge_cells("A3:A5"))
    r = await c("insert_rows", path=p, sheet="表", before=5, rows=[[None, "中", 1]])
    f, v = await saved(p)
    ok("竖向合并中间插行", "A3:A6" in map(str, f["表"].merged_cells.ranges) and v["表"]["C10"].value == 331, [r, list(map(str, f["表"].merged_cells.ranges))])


async def insert_random():
    """随机表、随机插删：WPS 算出来的合计和余额，跟 Python 自己算的比"""
    rnd = random.Random(7)
    bad = []
    for k in range(6):
        n = rnd.randint(2, 7)
        d = [[rnd.randint(1, 900) / 4, rnd.randint(1, 900) / 4] for _ in range(n)]
        rows = [["收", "支", "差", "余额"]] + [[a, b, f"=A{i}-B{i}", f"=C{i}" if i == 2 else f"=D{i - 1}+C{i}"] for i, (a, b) in enumerate(d, 2)]
        rows += [[f"=SUM(A2:A{n + 1})", f"=SUM(B2:B{n + 1})", f"=A{n + 2}-B{n + 2}", "合计"]]
        p = book(f"随机{k}.xlsx", {"表": rows, "引": [[f"=SUM(表!B2:B{n + 1})", f"=表!A{n + 2}"]]})
        for _ in range(5):
            if rnd.random() < 0.65 or len(d) < 3:
                at, m = rnd.randint(1, len(d)), rnd.randint(1, 3)
                new = [[rnd.randint(1, 900) / 4, rnd.randint(1, 900) / 4] for _ in range(m)]
                r = await c("insert_rows", path=p, sheet="表", before=at + 2, count=m, like="above", rows=new)
                d[at:at] = new
                if at == 1:  # 照第一行（期初）填的余额公式和别行不同，这里补成正常写法
                    await c("write_range", path=p, sheet="表", start="D3", overwrite_formulas=True, rows=[[{"formula": f"D{i - 1}+C{i}"}] for i in range(3, len(d) + 2)])
            else:
                at = rnd.randint(1, len(d) - 1)
                r = await c("delete_rows", path=p, sheet="表", first=at + 2, last=at + 2)
                d.pop(at)
                if at == 1 and "new_errors" in r:
                    await c("write_range", path=p, sheet="表", start="D3", overwrite_formulas=True, rows=[[{"formula": f"D{i - 1}+C{i}"}] for i in range(3, len(d) + 2)])
            if "ERR" in r:
                bad.append(r)
        got = (await c("read_range", path=p, sheet="表", range="A1:D99"))["rows"]
        ref = (await c("read_range", path=p, sheet="引", range="A1:B1"))["rows"]["1"]
        sa, sb, run = sum(a for a, _ in d), sum(b for _, b in d), 0
        want = {"1": ["收", "支", "差", "余额"]}
        for i, (a, b) in enumerate(d, 2):
            run += a - b
            want[str(i)] = [a, b, a - b, run]
        want[str(len(d) + 2)] = [sa, sb, sa - sb, "合计"]
        if got != want or ref != [sb, sa]:
            bad.append((k, got, want, ref))
        await c("close_book", path=p, discard=True)
    ok("随机插删 30 次，结果都和手算一致", not bad, bad)


async def special_formulas():
    def deco(wb):
        ws = wb["表"]
        ws["D1"] = ArrayFormula("D1", "=SUM(A2:A4*B2:B4)")
        ws.add_table(Table(displayName="T1", ref="F1:G4"))
        ws.auto_filter.ref = "A1:B4"
    p = book("特殊.xlsx", {"表": [["数", "价", None, None, None, "列一", "列二"], [1, 2, None, None, None, "a", 1], [3, 4, None, None, None, "b", 2], [5, 6, None, None, None, "c", 3]]}, deco)
    r = await c("insert_rows", path=p, sheet="表", before=5, rows=[[7, 8]])
    ok("数组公式不乱改，会列出来", "表!D1" in str(r.get("not_including_new")), r)
    f, _ = await saved(p)
    ok("超级表和筛选还在", "T1" in f["表"].tables and f["表"].auto_filter.ref, [f["表"].tables, f["表"].auto_filter.ref])


async def register_form():
    """登记表：两层表头、序号 01、手机号、合并的合计行（来自真实表格里发现的问题）"""
    side = Side(style="thin")

    def deco(wb):
        ws = wb["登记"]
        for m in ("A1:F1", "A2:A3", "B2:B3", "D2:E2", "F2:F3", "A7:B7"):
            ws.merge_cells(m)
        for row in ws["A2:F7"]:
            for x in row:
                x.border = Border(left=side, right=side, top=side, bottom=side)
    p = book("登记.xlsx", {"登记": [["用餐登记"], ["序号", "姓 名", "手机号", "用餐情况", None, "合计"], [None, None, None, "1日", "2日", None],
                                 ["01", "甲", "13800000001", 1, 1, "=SUM(D4:E4)"], ["15", "乙", "13800000002", 0, 1, "=SUM(D5:E5)"], ["28", "丙", "13800000003", 1, 0, "=SUM(D6:E6)"],
                                 ["合  计", None, None, "=SUM(D4:D6)", "=SUM(E4:E6)", "=SUM(D7:E7)"]]}, deco)
    r = await c("inspect_sheet", path=p, sheet="登记")
    ok("两层表头认得出，编号不误报", r["columns"]["A"]["title"] == "序号" and r["columns"]["F"]["title"] == "合计" and "数字存成文本" not in str(r["columns"]), r)
    r = await c("fix_text_numbers", path=p, sheet="登记", range="A4:C6")
    ok("转数字不误伤序号和手机号", r.get("converted") == 0, r)
    r = await c("insert_rows", path=p, sheet="登记", before=7, rows=[["30", "丁", "13800000004", 1, 1]])
    ok("同列都是编号时不啰嗦", "notes" not in r.get("written", r), r)
    r = await c("sort_range", path=p, sheet="登记", range="A3:F7", keys=[{"column": "合计", "descending": True}, {"column": "序号"}])
    ok("按两层表头的标题排序", r.get("first") == [[2, "01"], [2, "30"], [1, "15"], [1, "28"]], r)
    r = await c("insert_rows", path=p, sheet="登记", before=9, rows=[["人均", None, None, None, None, {"formula": "F8/4"}]])
    ok("自己写的公式优先", r.get("written", {}).get("formula_results") == {"F9": 1.5}, r)
    f, _ = await saved(p)
    ok("新行格子间的竖线还在", all(f["登记"][x].border.right.style == "thin" or f["登记"][y].border.left.style == "thin" for x, y in (("A7", "B7"), ("A5", "B5"))), f["登记"]["A7"].border.right.style)
    r = await c("reconcile", a={"path": str(W / "登记-out.xlsx"), "sheet": "登记", "range": "A3:F8", "keys": ["姓名"]}, b={"path": str(p), "sheet": "登记", "range": "A3:F6", "keys": ["姓名"]})
    ok("只对名单", r.get("same") == 3 and len(r["only_in_甲"]) == 1, r)


async def tidy():
    """清空、查找、冻结、下拉"""
    def deco(wb):
        wb["表"].merge_cells("A5:B5")
        wb["表"]["C2"].number_format = "#,##0.00"
        wb["藏"].sheet_state = "hidden"
        wb.active = 1
    p = book("整理.xlsx", {"表": [["部门", "人", "额"], ["教务处", "张 三", 1200], ["总务处", "李四", 35.5], ["教务", "王五", "=C2+C3"], ["备注", None, "A4纸"]],
                         "名单": [["选项"], ["教务处"], ["总务处"]], "藏": [["张三"]]}, deco)
    r = await c("clear_range", path=p, sheet="表", range="C2:C4")
    ok("清空遇到公式先拒绝", "C4" in r.get("ERR", ""), r)
    r = await c("clear_range", path=p, sheet="表", range="B4:B5")
    ok("只盖住一半合并格会拒绝", "A5:B5" in r.get("ERR", ""), r)
    r = await c("find_cells", path=p, text="张三")
    ok("查找忽略空格，隐藏表也找", [h["cell"] for h in r["hits"]] == ["表!B2", "藏!A1"], r)
    ok("找 1,200 能找到数字", [h["cell"] for h in (await c("find_cells", path=p, text="1,200", sheet="表"))["hits"]] == ["表!C2"])
    ok("整格相同", (await c("find_cells", path=p, text="教务", exact=True))["found"] == 1 and (await c("find_cells", path=p, text="教务"))["found"] == 3)
    ok("在公式里找", (await c("find_cells", path=p, text="c2+", in_formulas=True))["hits"][0]["cell"] == "表!C4")
    r = await c("set_dropdown", path=p, sheet="表", range="A2:A4", options=["教务处", "总务处"])
    ok("设下拉，指出不在选项里的", r.get("not_in_options") == ["A4 教务"], r)
    r = await c("set_dropdown", path=p, sheet="表", range="B2:B4", source="名单!A2:A3")
    ok("下拉取自另一张表", "ERR" not in r and len(r["not_in_options"]) == 3, r)
    r = await c("inspect_sheet", path=p, sheet="表")
    ok("体检列出下拉", len(r.get("dropdowns", {})) == 2, r)
    for bad in ({"options": ["a,b"]}, {"options": ["a"], "remove": True}, {}, {"source": "名单!A1:B3"}, {"source": "没有!A1:A3"}):
        ok(f"下拉拒绝 {bad}", "ERR" in await c("set_dropdown", path=p, sheet="表", range="A2", **bad))
    await c("freeze_panes", path=p, sheet="名单", rows=3)
    r = await c("freeze_panes", path=p, sheet="表", rows=1, columns=2)
    ok("冻结完窗口又藏好了", not await engine.run(lambda x: x.app.Visible))
    ok("冻结", "ERR" not in r, r)
    r = await c("freeze_panes", path=p, sheet="藏", rows=1)
    ok("隐藏的表不设冻结", "ERR" in r, r)
    r = await c("clear_range", path=p, sheet="表", range="C2:C3")
    ok("清空并列出内容", r.get("content") == ["C2 1200", "C3 35.5"], r)
    f, v = await saved(p)
    s = f["表"]
    ok("清空后格式和公式还在", s["C2"].value is None and s["C2"].number_format == "#,##0.00" and v["表"]["C4"].value == 0, [s["C2"].value, s["C2"].number_format])
    ok("以后打开窗口不会跑到屏幕外", (f.views[0].xWindow or 0) >= 0 and (f.views[0].yWindow or 0) >= 0, f.views[0])
    ok("另一张表也冻结了 3 行", f["名单"].freeze_panes == "A4", f["名单"].freeze_panes)
    ok("冻结和下拉存进文件", s.freeze_panes == "C2" and f.active.title == "名单" and sorted(d.formula1 for d in s.data_validations.dataValidation)[0] == '"教务处,总务处"',
       [s.freeze_panes, f.active.title, [d.formula1 for d in s.data_validations.dataValidation]])
    q = W / "整理-out.xlsx"
    await c("freeze_panes", path=q, sheet="表")
    await c("set_dropdown", path=q, sheet="表", range="A2:B4", remove=True)
    await c("save_book", path=q)
    s = openpyxl.load_workbook(q)["表"]
    ok("取消冻结、去掉下拉", s.freeze_panes is None and not s.data_validations.dataValidation, [s.freeze_panes, s.data_validations.dataValidation])


async def filtering():
    from datetime import datetime

    def deco(wb):
        for i in range(2, 9):
            wb["表"][f"C{i}"].number_format = "#,##0.00"
            wb["表"][f"D{i}"].number_format = "yyyy/m/d"
    deps = ["教务处", "总务处", "教务处", None, "德育处", "教 务处", "总务处*"]
    amts = [1200, 1200.004, 35.5, 9999, -5, 1000, 2000]
    p = book("筛.xlsx", {"表": [["部门", "摘要", "金额", "日期"]] + [[d, f"买纸{i}" if i % 2 else "修~门", a, datetime(2026, 3, i + 1)] for i, (d, a) in enumerate(zip(deps, amts))]
                        + [["合计", None, "=SUM(C2:C8)", None]]}, deco)
    async def run(*conds):
        r = await c("filter_range", path=p, sheet="表", range="A1:D8", conditions=list(conds))
        return r.get("rows", r)
    ok("含合计行会拒绝", "合计" in (await c("filter_range", path=p, sheet="表", range="A1:D9", conditions=[{"column": "部门", "contains": "x"}])).get("ERR", ""))
    for name, conds, want in (
            ("按选项（忽略空格）", [{"column": "部门", "values": ["教务处"]}], ["2", "4", "7"]),
            ("选项里带 * 号", [{"column": "部门", "values": ["总务处*"]}], ["8"]),
            ("包含", [{"column": "摘要", "contains": "~"}], ["2", "4", "6", "8"]),
            ("金额 >= 1000", [{"column": "金额", "op": ">=", "value": 1000}], ["2-3", "5", "7-8"]),
            ("金额按数字选", [{"column": "金额", "values": [35.5, "9,999"]}], ["4-5"]),
            ("负数", [{"column": "金额", "op": "<", "value": 0}], ["6"]),
            ("日期范围", [{"column": "日期", "op": ">", "value": "2026-3-5"}], ["7-8"]),
            ("两列同时", [{"column": "部门", "values": ["教务处"]}, {"column": "金额", "op": ">", "value": 100}], ["2", "7"]),
            ("空白", [{"column": "部门", "values": [""]}], ["5"])):
        got = await run(*conds)
        ok("筛选：" + name, got == want, got)
    r = await run({"column": "金额", "op": "=", "value": 1200})
    ok("显示一样但数不同时不骗人", r == ["2"] or "对不上" in str(r), r)
    print("    显示都是 1,200.00 时：", r)
    r = await run({"column": "部门", "values": ["没有这个"]})
    ok("没有符合的不设筛选", r.get("visible_rows") == 0, r)
    ok("条件写错会说", "写法" in str(await run({"column": "部门", "xx": 1})) and "要给数字" in str(await run({"column": "部门", "op": ">", "value": "a"})))
    await run({"column": "部门", "values": ["教务处"]})
    f, v = await saved(p)
    ok("筛选存进文件，数据没少，合计行还看得见", f["表"].auto_filter.ref and f["表"].row_dimensions[3].hidden and not f["表"].row_dimensions[9].hidden and v["表"]["C9"].value == sum(amts) and v["表"].max_row == 9,
       [f["表"].auto_filter.ref, f["表"].row_dimensions[3].hidden, v["表"]["C9"].value, sum(amts), v["表"].max_row])
    r = await c("filter_range", path=W / "筛-out.xlsx", sheet="表", range="A1:D8", conditions=[])
    r2 = await c("inspect_sheet", path=W / "筛-out.xlsx", sheet="表")
    ok("取消筛选后全部显示", "hidden_rows" not in r2 and "filter" not in r2, [r, r2])


async def writing():
    p = book("写.xlsx", {"表": [["a", 1, 2], ["b", 3, 4]]}, lambda wb: [setattr(wb["表"]["E1"], "number_format", "@"), setattr(wb["表"]["E2"], "number_format", "0.00%")])
    long = "长" * 3000 + "\n第二行"
    r = await c("write_range", path=p, sheet="表", start="A3", rows=[["'0012", None, True], [long, 0.1 + 0.2, -5], ["#N/A", "TRUE", "1E5"], ["2026-12-29", "12%", " 空格 "]])
    r2 = await c("fill_cells", path=p, sheet="表", cells={"E1": 12.5, "E2": 0.35, "G1": {"formula": "=1/0"}, "G2": {"date": "2026-12-29 08:30"}})
    f, v = await saved(p)
    s = v["表"]
    ok("各种文字原样存", [s["A3"].value, s["A4"].value, s["A5"].value, s["B5"].value, s["C5"].value, s["A6"].value, s["B6"].value, s["C6"].value]
       == ["'0012", long, "#N/A", "TRUE", "1E5", "2026-12-29", "12%", " 空格 "] and s["A5"].data_type == "s" and s["B5"].data_type == "s" and "mismatch" not in r, [r, [x.value for x in s[5]], s["A3"].value])
    ok("布尔、小数、空位", s["C3"].value is True and s["B3"].value is None and abs(s["B4"].value - 0.3) < 1e-15)
    ok("文本格式的格子也能存进数字", s["E1"].value == 12.5 and s["E2"].value == 0.35 and f["表"]["E2"].number_format == "0.00%", [s["E1"].value, r2])
    ok("公式出错会说", r2.get("formula_errors") == ["G1"] and s["G2"].value.minute == 30, r2)
    for bad in ({"A1": {"x": 1}}, {"A1:B2": 1}, {"A1": {"date": "3-1"}}, {"A1": [1]}, {}):
        r = await c("fill_cells", path=p, sheet="表", cells=bad)
        ok(f"拒绝 {bad}", "ERR" in r, r)


async def filters():
    p = book("筛选.xlsx", {"表": [["部门", "额"], ["甲", 3], ["乙", 2], ["甲", 1], ["乙", 5]]})
    b = await engine.run(lambda x: x.book(str(p)) and None)
    await engine.run(lambda x: x.book(str(p)).wb.Worksheets(1).Range("A1:B5").AutoFilter(1, "甲") and None)
    r = await c("sort_range", path=p, sheet="表", range="A1:B5", keys=[{"column": "额"}])
    ok("筛选中会停下", "隐藏" in r.get("ERR", ""), [b, r])
    r = await c("sort_range", path=p, sheet="表", range="A1:B5", keys=[{"column": "额"}], unhide=True)
    ok("显示全部后排序", r.get("first") == [[1], [2], [3], [5]], r)
    r = await c("sort_range", path=p, sheet="表", range="A1:B5", keys=[{"column": "没有"}])
    ok("列名写错会提示", "可选" in r.get("ERR", ""), r)


async def old_formats():
    src = book("旧.xlsx", {"表": [["项", "额"], ["a", 1], ["b", 2], ["计", "=SUM(B2:B3)"]]})
    for ext in (".xls",):
        p = W / f"旧{ext}"
        r = await c("save_book", path=src, as_path=p)
        r = await c("insert_rows", path=p, sheet="表", before=4, rows=[["c", 3]])
        r2 = await c("save_book", path=p)
        await c("close_book", path=p)
        r3 = await c("read_range", path=p, sheet="表", range="A1:B9")
        ok(f"{ext} 能改能存", r3.get("rows", {}).get("5") == ["计", 6], [r, r2, r3])
        ok(f"{ext} 写日期太长的行会拒绝", "ERR" in await c("write_range", path=p, sheet="表", start="A65537", rows=[[1]]))
        await c("close_book", path=p, discard=True)
    et = W / "金山.et"
    await engine.run(lambda x: x.app.Workbooks.Add().SaveAs(str(et), 1) if False else None)
    r = await c("open_book", path=str(W).replace("\\", "/").upper() + "/旧.XLS")
    ok("路径大小写、斜杠不同也认得", len(r.get("sheets", [])) == 1, r)
    r = await c("create_book", path=W / "新建.xlsx", sheet="第一张")
    r2 = await c("write_range", path=W / "新建.xlsx", sheet="第一张", start="A1", rows=[[1]])
    r3 = await c("save_book", path=W / "新建.xlsx")
    ok("新建的表可以直接保存", "ERR" not in r3 and "backup" not in r3, [r, r2, r3])


async def protect():
    def deco(wb):
        wb["保护"].protection.sheet = True
        wb["正常"].column_dimensions["B"].hidden = True
        wb["藏"].sheet_state = "hidden"
        wb.create_chartsheet("图表页")
    p = book("保护.xlsx", {"正常": [["甲", 1], ["乙", 2]], "保护": [[1]], "藏": [[1]]}, deco)
    r = await c("open_book", path=p)
    ok("标出保护、隐藏、图表页", '"protected": true' in json.dumps(r) and '"hidden": true' in json.dumps(r) and len(r["sheets"]) == 4, r)
    r = await c("fill_cells", path=p, sheet="保护", cells={"A1": 2})
    ok("保护的表不硬改", "保护" in r.get("ERR", ""), r)
    r = await c("inspect_sheet", path=p, sheet="正常")
    ok("体检指出隐藏列", r.get("hidden_columns") == ["B:B"], r)
    r = await c("format_range", path=p, sheet="正常", range="A1:A2", merge=True)
    ok("合并会丢内容时拒绝", "左上角" in r.get("ERR", ""), r)
    (W / "坏.xlsx").write_bytes(b"not a workbook")
    r = await c("open_book", path=W / "坏.xlsx")
    ok("坏文件有说明", "不是真正的表格文件" in r.get("ERR", ""), r)
    html = "<html><meta charset=gbk><table><tr><td>编号<td>班级<td>额</tr><tr><td>999999199001010001<td>3-1<td>12.5</tr></table></html>"
    (W / "网页.xls").write_bytes(html.encode("gbk"))
    r = await c("open_book", path=W / "网页.xls")
    ok("网页冒充的 xls 不直接打开", "import_csv" in r.get("ERR", ""), r)
    r = await c("import_csv", csv_path=W / "网页.xls", path=W / "网页转.xlsx", sheet="数据")
    v = openpyxl.load_workbook(W / "网页转.xlsx")["数据"]
    ok("改用导入，编号和班级不变样", [x.value for x in v[2]] == ["999999199001010001", "3-1", 12.5], [r, [x.value for x in v[2]]])
    (W / "跨格.xls").write_text("<html><style>td{}</style><table><tr><th colspan=2>名</th><th>额</th></tr><tr><td rowspan=2>甲</td><td>a&amp;b</td>"
                              "<td>1</td></tr><tr><td>c</td><td>2</td></tr></table></html>", encoding="utf-8")
    await c("import_csv", csv_path=W / "跨格.xls", path=W / "网页转.xlsx", sheet="跨格")
    r = await c("read_range", path=W / "网页转.xlsx", sheet="跨格", range="A1:C3")
    ok("网页表格跨行跨列不串位", r["rows"] == {"1": ["名", None, "额"], "2": ["甲", "a&b", 1], "3": [None, "c", 2]}, r)


async def csvs():
    cases = {"bom.csv": ("\ufeffa,b\n1,x\n", "utf-8"), "u16.csv": ("a\tb\n1\tx\n", "utf-16"), "分号.csv": ("a;b\n\"1;2\";\"多\n行\"\n", "gbk"),
             "单列.csv": ("数\n1\n2\n", "utf-8"), "单格.csv": ("数\n9\n", "utf-8"), "仅标题.csv": ("a,b\n", "utf-8"), "不齐.csv": ("a,b\n1,2,3\n\n4\n", "utf-8")}
    for n, (t, enc) in cases.items():
        (W / n).write_bytes(t.encode(enc))
        r = await c("import_csv", csv_path=W / n, path=W / "csv集.xlsx", sheet=n)
        ok(f"{n} 导入", "ERR" not in r and "一致" in r["check"], r)
        if n == "不齐.csv":
            ok("行长短不一会说", "uneven_lines" in r and "blank_lines_skipped" in r, r)
    r = await c("read_range", path=W / "csv集.xlsx", sheet="分号.csv", range="A1:B2")
    ok("引号里的分号和换行", r["rows"]["2"] == ["1;2", "多\n行"], r)


async def big():
    p = W / "大.csv"
    with open(p, "w", newline="", encoding="gbk") as fh:
        w = csv.writer(fh)
        w.writerow(["姓名", "学号", "班级", "金额", "备注"])
        w.writerows([f"学生{i}", f"{i:08d}", f"{i % 9 + 1}-{i % 12 + 1}", f"{i * 7 % 100000}.25", "无"] for i in range(50000))
    q = W / "大.xlsx"
    for name, kw in (("import_csv", {"csv_path": p, "path": q, "sheet": "大"}), ("inspect_sheet", {"path": q, "sheet": "大"}),
                     ("sort_range", {"path": q, "sheet": "大", "range": "A1:E50001", "keys": [{"column": "班级"}, {"column": "金额", "descending": True}]}),
                     ("summarize", {"path": q, "sheet": "大", "range": "A1:E50001", "group_by": ["班级"], "sum_columns": ["金额"]}), ("save_book", {"path": q})):
        t = time.time()
        r = await c(name, **kw)
        ok(f"5 万行 {name} {time.time() - t:.1f} 秒", "ERR" not in r and time.time() - t < 60, r)


async def recover():
    p = book("恢复.xlsx", {"表": [[1]]})
    await c("fill_cells", path=p, sheet="表", cells={"A1": 2})
    pid = engine.session.pid
    try:
        await engine.run(lambda x: time.sleep(4), timeout=1)
        ok("超时", False)
    except TableError as e:
        ok("卡住会超时，并说明丢了哪个文件", "恢复.xlsx" in str(e), e)
    r = await c("open_book", path=p)
    ok("之后能继续用", "sheets" in r and engine.session.pid != pid, r)
    subprocess.run(["taskkill", "/PID", str(engine.session.pid), "/F"], capture_output=True)
    r = await c("read_range", path=p, sheet="表", range="A1")
    r2 = await c("read_range", path=p, sheet="表", range="A1")
    ok("WPS 崩了能自己恢复", "意外退出" in r.get("ERR", "") and r2.get("rows") == {"1": [1]}, [r, r2])


async def links():
    p = os.environ.get("LINKED")
    if not p:
        return print("  （没给 LINKED，跳过）")
    q = W / "外链.xlsx"
    shutil.copy(p, q)
    r = await c("open_book", path=q)
    print("   ", json.dumps(r, ensure_ascii=False)[:600])
    ok("列出外部链接", r.get("external_links"), r)


async def last_blank():
    """乱测抓到的：最后一行明细金额空着，在合计上面加行，合计也要包进新行"""
    p = book("空.xlsx", {"表": [["姓名", "金额"], ["甲", 100], ["乙", None], ["合计", "=SUM(B2:B3)"]]})
    r = await c("insert_rows", path=p, sheet="表", before=4, rows=[["丙", 50]])
    f, v = await saved(p)
    ok("合计包进新行", f["表"]["B5"].value == "=SUM(B2:B4)" and v["表"]["B5"].value == 150, (r, f["表"]["B5"].value))
    p = book("空2.xlsx", {"表": [["姓名", "金额"], ["甲", 100], ["乙", 5], ["合计", "=SUM(B2:B3)"]]})
    r = await c("insert_rows", path=p, sheet="表", before=4, like="below")
    ok("指定照下一行的样子时，提醒合计没包进新行", "B5" in str(r.get("not_including_new")), r)
    p = book("名.xlsx", {"表": [["物品", "金额"], ["小计算器", 30], ["工作总计划印刷", 20], ["本月合计", 50], ["本年累计", 50]]})
    r = await c("summarize", path=p, sheet="表", range="A1:B5", group_by=[], sum_columns=["金额"])
    ok("「小计算器」是明细，「本年累计」是合计", r.get("total") == [2, 50], r)
    p = book("撇.xlsx", {"表": [["a"]]})
    (W / "撇.csv").write_text("'题,数\n'文,1\n''x,2\n", encoding="utf-8")
    r = await c("import_csv", csv_path=W / "撇.csv", path=p, sheet="入")
    r = await c("read_range", path=p, sheet="入", range="A1:B3")
    ok("撇号开头的文字原样导入", r.get("rows") == {"1": ["'题", "数"], "2": ["'文", 1], "3": ["''x", 2]}, r)


async def network():
    """共享路径（\\\\服务器\\…）：用本机自带的管理共享来试，没有权限的电脑上跳过"""
    share = Path("\\\\localhost\\" + str(W)[0] + "$" + str(W)[2:])
    if not share.exists():
        print("  跳过：这台电脑访问不了本机共享")
        return
    book("网.xlsx", {"表": [["姓名", "金额"], ["甲", 100], ["合计", "=SUM(B2:B2)"]]})
    p = share / "网.xlsx"
    for kw, n in (({"sheet": "表"}, "单张.pdf"), ({}, "整本.pdf")):
        r = await c("export_pdf", path=p, pdf_path=share / n, **kw)
        ok("导出到共享路径：" + n, "ERR" not in r and (W / n).read_bytes()[:4] == b"%PDF" and (W / n).stat().st_size == r["bytes"], r)
    ok("同名不覆盖", "还不存在" in (await c("export_pdf", path=p, pdf_path=share / "单张.pdf")).get("ERR", ""))
    ok("文件夹不存在会说", "文件夹不存在" in (await c("export_pdf", path=p, pdf_path=share / "没有" / "a.pdf")).get("ERR", ""))
    r = await c("fill_cells", path=p, sheet="表", cells={"B2": 200})
    r = await c("save_book", path=p, overwrite_original=True)
    ok("改共享里的原文件，先备份", openpyxl.load_workbook(W / "网.xlsx", data_only=True)["表"]["B3"].value == 200 and Path(r["backup"]).exists(), r)


async def main():
    cases = [register_form, tidy, filtering, insert_shapes, insert_random, last_blank, special_formulas, writing, filters, old_formats, protect, csvs, big, recover, network, links]
    for t in cases:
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
    time.sleep(1)
    print("没过：", FAIL)
    shutil.rmtree(W, ignore_errors=True)
    return bool(FAIL)


sys.exit(asyncio.run(main()))
