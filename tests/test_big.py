"""大数据量：10 万行级，结果都用 Python 另算一遍。  uv run --group test python tests/test_big.py [用例名…]"""

import asyncio
import csv
import json
import random
import shutil
import sys
import tempfile
import time
import traceback
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).parents[1]))

from wps_table_mcp import data, edit, structure, view, visual  # noqa: F401
from wps_table_mcp.registry import TOOLS, engine
from wps_table_mcp.values import TableError

sys.stdout.reconfigure(encoding="utf-8")
W = Path(tempfile.mkdtemp(prefix="wps大表_"))
FN = {f.__name__: f for f, _ in TOOLS}
FAIL = []
DEPS = ["教务处", "总务处", "德育处", "校办", "工会", "食堂", "图书馆"]


def ok(name, cond, info=""):
    if not cond:
        FAIL.append(name)
    print(("  ✔ " if cond else "  ✘ ") + name + ("" if cond else f"  → {str(info)[:600]}"), flush=True)


async def c(tool, /, **kw):
    if tool == "reconcile":
        kw = {k: data.Side(**v) for k, v in kw.items()}
    t = time.time()
    try:
        r = json.loads(await FN[tool](**{k: str(v) if isinstance(v, Path) else v for k, v in kw.items()}))
    except TableError as e:
        r = {"ERR": str(e)}
    t = time.time() - t
    if t > 1:
        print(f"      {tool} {t:.1f} 秒", flush=True)
    if t > 45:
        ok(f"{tool} 太慢", False, f"{t:.0f} 秒")
    return r


def flow(n, seed=1):
    rnd = random.Random(seed)
    return [[f"{i:07d}", f"9999991990{rnd.randint(1, 12):02d}{rnd.randint(1, 28):02d}{i % 10000:04d}", rnd.choice(DEPS), f"{rnd.randint(1, 6)}-{rnd.randint(1, 12)}",
             Decimal(rnd.randint(-50000, 5000000)) / 100, date(2026, 1, 1) + timedelta(rnd.randint(0, 364)), rnd.choice(["买纸", "修门,窗", "他说\"好\"", "", "水电 费"])] for i in range(1, n + 1)]


HEAD = ["流水号", "身份证号", "部门", "班级", "金额", "日期", "备注"]


async def imported(n, seed=1):
    rows = flow(n, seed)
    p = W / f"流水{n}.csv"
    with open(p, "w", newline="", encoding="gb18030") as fh:
        w = csv.writer(fh)
        w.writerow(HEAD)
        w.writerows([*r[:4], f"{r[4]:,.2f}", r[5].isoformat(), r[6]] for r in rows)
    q = W / f"流水{n}.xlsx"
    r = await c("import_csv", csv_path=p, path=q, sheet="流水")
    ok(f"导入 {n} 行，合计对", r.get("rows") == n and Decimal(str(r["columns"]["E"]["sum"])) == sum(x[4] for x in rows), r)
    return rows, q


async def flowing():
    n = 100000
    rows, p = await imported(n)
    kw = dict(path=p, sheet="流水", range=f"A1:G{n + 1}")
    r = await c("inspect_sheet", path=p, sheet="流水")
    ok("体检", r["columns"]["E"].get("数字") == n, r)
    r = await c("summarize", **kw, group_by=["部门", "班级"], sum_columns=["金额"])
    want = defaultdict(lambda: [0, Decimal(0)])
    for x in rows:
        want[x[2], x[3]][0] += 1
        want[x[2], x[3]][1] += x[4]
    ok("分组汇总", {(a, b): [k, Decimal(str(s))] for a, b, k, s in r["groups"]} == dict(want), r)
    r = await c("sort_range", **kw, keys=[{"column": "部门"}, {"column": "日期", "descending": True}, {"column": "金额"}])
    ok("三级排序", r.get("sorted_rows") == n, r)
    r = await c("find_cells", path=p, text="0099999", exact=True)
    ok("查找", r.get("found") == 1, r)
    r = await c("create_pivot", **kw, rows=["部门"], columns=["班级"], values=[{"column": "金额"}], new_sheet="透视")
    ok("透视表逐组核对", "7 组" in r.get("check", ""), r)
    r = await c("save_book", path=p)
    ok("保存", "ERR" not in r, r)
    got = [[*r[:4], Decimal(str(r[4])), r[5].date(), r[6] or ""] for r in openpyxl.load_workbook(p, read_only=True)["流水"].iter_rows(min_row=2, values_only=True)]
    ok("文件里每一行都在，一格不差", sorted(map(str, got)) == sorted(map(str, rows)), [len(got), got[:2]])
    order = [(x[2], -x[5].toordinal(), x[4]) for x in got]
    groups = [k for i, k in enumerate(x[0] for x in order) if i == 0 or order[i - 1][0] != k]
    ok("排序顺序对", len(groups) == 7 and all(a[1:] <= b[1:] for a, b in zip(order, order[1:]) if a[0] == b[0]), groups)


async def filtering():
    n = 30000
    rows, p = await imported(n, 2)
    kw = dict(path=p, sheet="流水", range=f"A1:G{n + 1}")
    r = await c("filter_range", **kw, conditions=[{"column": "部门", "values": ["食堂", "校办"]}])
    ok("按部门筛选", r.get("visible_rows") == sum(x[2] in ("食堂", "校办") for x in rows), r)
    r = await c("filter_range", **kw, conditions=[{"column": "金额", "op": ">", "value": 25000}])
    ok("按金额筛选", r.get("visible_rows") == sum(x[4] > 25000 for x in rows), r)
    r = await c("sort_range", **kw, keys=[{"column": "金额"}])
    ok("筛选中排序会停下", "隐藏" in r.get("ERR", ""), r)
    r = await c("sort_range", **kw, keys=[{"column": "金额"}], unhide=True)
    ok("取消后排序", r.get("sorted_rows") == n, r)
    r = await c("read_range", path=p, sheet="流水", range=f"A1:G{n + 1}", max_cells=20000)
    ok("读到上限会说", "truncated" in r, r.get("range"))
    r = await c("highlight", path=p, sheet="流水", range=f"A2:G{n + 1}", column="E", when={"op": "<", "value": 0})
    ok("整行标色", r.get("matched") == sum(x[4] < 0 for x in rows), r)
    r = await c("add_chart", path=p, sheet="流水", range="A1:G200", labels="流水号", values=["金额"])
    ok("画图", "ERR" not in r, r)


async def ledger():
    """2 万行滚动余额台账：中间、末尾插，删，余额和合计都对"""
    n = 20000
    rnd = random.Random(3)
    d = [[rnd.randint(0, 9000), rnd.randint(0, 9000)] for _ in range(n)]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "台账"
    ws.append(["收", "支", "余额", "部门"])
    for i, (a, b) in enumerate(d, 2):
        ws.append([a, b, "=A2-B2" if i == 2 else f"=C{i - 1}+A{i}-B{i}", DEPS[i % 7]])
    ws.append([f"=SUM(A2:A{n + 1})", f"=SUM(B2:B{n + 1})", None, "合计"])
    s = wb.create_sheet("汇总")
    for i, k in enumerate(DEPS, 1):
        s.append([k, f"=SUMIF(台账!D2:D{n + 1},A{i},台账!B2:B{n + 1})"])
    p = W / "台账.xlsx"
    wb.save(p)
    deps = [DEPS[i % 7] for i in range(2, n + 2)]
    for at, m in ((n, 500), (9000, 3), (1, 2)):
        new = [[rnd.randint(0, 9000), rnd.randint(0, 9000)] for _ in range(m)]
        r = await c("insert_rows", path=p, sheet="台账", before=at + 2, count=m, like="above", rows=[[*x, {"formula": f"C{at + 1 + j}+A{at + 2 + j}-B{at + 2 + j}"} if at == 1 else None, "工会"] for j, x in enumerate(new)])
        ok(f"第 {at + 2} 行前插 {m} 行", "ERR" not in r and "new_errors" not in r, r)
        d[at:at] = new
        deps[at:at] = ["工会"] * m
        if at == 1:
            await c("write_range", path=p, sheet="台账", start=f"C{at + m + 2}", rows=[[{"formula": f"C{at + m + 1}+A{at + m + 2}-B{at + m + 2}"}]], overwrite_formulas=True)
    r = await c("delete_rows", path=p, sheet="台账", first=5000, last=5999)
    ok("删 1000 行", "ERR" not in r and "new_errors" not in r, r)
    del d[4998:5998], deps[4998:5998]
    q = W / "台账2.xlsx"
    await c("save_book", path=p, as_path=q)
    v = openpyxl.load_workbook(q, data_only=True)
    got = list(v["台账"].iter_rows(min_row=2, max_col=4, values_only=True))
    run, want = 0, []
    for (a, b), k in zip(d, deps):
        run += a - b
        want.append((a, b, run, k))
    bad = [(i + 2, x, y) for i, (x, y) in enumerate(zip(got, want)) if x != y]
    ok("每一行余额都对", len(got) == len(want) + 1 and not bad, [len(got), len(want), bad[:3]])
    ok("合计对", got[-1][:2] == (sum(x[0] for x in d), sum(x[1] for x in d)), got[-1])
    by = defaultdict(int)
    for (_, b), k in zip(d, deps):
        by[k] += b
    ok("汇总表对", [x[1] for x in v["汇总"].iter_rows(values_only=True)] == [by[k] for k in DEPS], [list(v["汇总"].iter_rows(values_only=True)), dict(by)])


async def matching():
    """2 万人对账、清洗文本数字、隔行隐藏"""
    n = 20000
    rnd = random.Random(4)
    a = {f"老师{i}": rnd.randint(100, 99999) / 4 for i in range(n)}
    b = dict(a)
    for i in range(0, n, 97):
        b[f"老师{i}"] += 1
    for i in range(5, n, 211):
        b.pop(f"老师{i}")
    b["外聘"] = 5
    for name, t in (("甲", a), ("乙", b)):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "表"
        ws.append(["姓名", "金额", "编号"])
        for i, (k, v) in enumerate(t.items()):
            ws.append([k, f"{v:,.2f}" if name == "乙" else v, f"{i:06d}"])
        wb.save(W / f"{name}.xlsx")
    r = await c("fix_text_numbers", path=W / "乙.xlsx", sheet="表", range=f"B2:C{len(b) + 1}")
    ok("2 万个文本数字转换，编号不动", r.get("converted") == len(b) and abs(r["sum_of_converted"] - sum(b.values())) < 1e-6, r)
    side = lambda x, t: {"path": str(W / f"{x}.xlsx"), "sheet": "表", "range": f"A1:B{len(t) + 1}", "keys": ["姓名"], "amount": "金额"}  # noqa: E731
    r = await c("reconcile", a=side("甲", a), b=side("乙", b))
    diff = sum(k in b and b[k] != v for k, v in a.items())
    ok("对账", r.get("same") == sum(k in b and b[k] == v for k, v in a.items()) and f"共 {diff} 处" in str(r["different(名称,甲,乙,差)"][-1]) and r["only_in_乙"][0][0] == "外聘", r)
    await engine.run(lambda x: [setattr(x.sheet(str(W / "甲.xlsx"), "表")[1].Range(f"{i}:{i}").EntireRow, "Hidden", True) for i in range(3, 6000, 2)] and None)
    r = await c("inspect_sheet", path=W / "甲.xlsx", sheet="表")
    ok("隔行隐藏也列得出", len(r.get("hidden_rows", [])) == 2999, len(r.get("hidden_rows", [])))


async def wide():
    """300 列、60 张表"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "宽"
    ws.append(["姓名"] + [f"第{i}天" for i in range(1, 300)] + ["合计"])
    from openpyxl.utils import get_column_letter as L
    for r in range(2, 202):
        ws.append([f"人{r}"] + [(r * k) % 3 for k in range(1, 300)] + [f"=SUM(B{r}:{L(300)}{r})"])
    ws.append(["合计"] + [f"=SUM({L(k)}2:{L(k)}201)" for k in range(2, 302)])
    for i in range(60):
        s = wb.create_sheet(f"表{i}")
        s.append(["额", "=宽!B202"])
        for j in range(50):
            s.append([j, f"=A{j + 2}*2+SUM(宽!$B$2:$B$201)"])
    p = W / "宽.xlsx"
    wb.save(p)
    r = await c("open_book", path=p)
    ok("打开 61 张表", len(r.get("sheets", [])) == 61, r)
    r = await c("insert_rows", path=p, sheet="宽", before=202, rows=[["新人"] + [1] * 299])
    ok("加一行，3000 多个公式都跟上", "ERR" not in r and "new_errors" not in r, r)
    r = await c("insert_columns", path=p, sheet="宽", before=L(301))
    await c("write_range", path=p, sheet="宽", start=f"{L(301)}1", rows=[["新天"]] + [[1]] * 201)
    q = W / "宽2.xlsx"
    r = await c("save_book", path=p, as_path=q)
    v = openpyxl.load_workbook(q, data_only=True)
    s = v["宽"]
    ok("横竖合计都对", s.cell(202, 302).value == 300 and s.cell(203, 302).value == sum(s.cell(r, k).value for r in range(2, 203) for k in range(2, 302)) and s.cell(203, 301).value == 201,
       [s.cell(202, 302).value, s.cell(203, 302).value, s.cell(203, 301).value])
    b = s.cell(203, 2).value
    ok("60 张表的引用都跟上", all(v[f"表{i}"]["B1"].value == b and v[f"表{i}"]["B51"].value == 49 * 2 + b for i in range(60)), [v["表3"]["B1"].value, v["表3"]["B51"].value, b])


async def main():
    for t in (flowing, filtering, ledger, matching, wide):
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
