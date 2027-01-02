"""随机乱测：怪内容、随机连续改表、多文件同时用、卡死后恢复。  uv run --group test python tests/test_fuzz.py [用例名…] [种子]"""

import asyncio
import csv
import json
import random
import re
import shutil
import sys
import tempfile
import time
import traceback
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).parents[1]))

from wps_table_mcp import data, edit, structure, view, visual  # noqa: F401
from wps_table_mcp.registry import TOOLS, engine
from wps_table_mcp.values import TableError, col_name

sys.stdout.reconfigure(encoding="utf-8")
W = Path(tempfile.mkdtemp(prefix="wps乱测_"))
FN = {f.__name__: f for f, _ in TOOLS}
FAIL = []
SEED = next((int(a) for a in sys.argv[1:] if a.isdigit()), 1)
ODD = ["=1+1", "+5", "-3-1", "@x", "'abc", "''", "TRUE", "false", "1E5", "1/2", "3-1", "00", "0.10", "１２３", " 12 ", "1,23", "￥1,000", "(5)", "12%", "#REF!", "a\nb", "😀表情", "长" * 400, "NaN",
       "2026-02-30", "2026/2/3", "2026年3月1日", "0", "-0", "1e400", "999999199001010001", "13800000000", "-", "—", "合计", "\"引号\"", "a,b", "0.1", "-1,234.56", "+3", "1.", ".5", "1 000", "元", "5元", "12:30", "1月", "\\", "~*?", "Ａ", "　全角空格", "10%", "=", "==1", "{=1}", "[红色]"]


def ok(name, cond, info=""):
    if not cond:
        FAIL.append(name)
    print(("  ✔ " if cond else "  ✘ ") + name + ("" if cond else f"  → {str(info)[:2500]}"), flush=True)


async def c(tool, /, **kw):
    try:
        r = await FN[tool](**{k: str(v) if isinstance(v, Path) else v for k, v in kw.items()})
        return json.loads(r[0] if isinstance(r, list) else r)
    except TableError as e:
        return {"ERR": str(e)}


def same(raw, got):
    """CSV 里的原文和表里的内容是不是一回事（单独写的一套判断）"""
    if raw == "":
        return got is None
    if isinstance(got, str):
        return got == raw
    if isinstance(got, datetime):
        return tuple(map(int, re.findall(r"\d+", raw)[:3])) == (got.year, got.month, got.day)
    s = raw.strip().translate(str.maketrans("０１２３４５６７８９，．", "0123456789,.")).replace("￥", "").replace(",", "").replace("元", "")
    neg = s.startswith("(")
    s = s.strip("()")
    n = Decimal(s[:-1]) / 100 if s.endswith("%") else Decimal(s)
    return abs(Decimal(repr(float(got))) - (-n if neg else n)) < Decimal("1e-12") * max(1, abs(n))


async def odd_csv():
    rnd = random.Random(SEED)
    bad = []
    for k in range(8):
        cols, n = rnd.randint(1, 8), rnd.randint(1, 60)
        mix = [rnd.choice(["odd", "num", "both"]) for _ in range(cols)]
        rows = [[rnd.choice(ODD) if m == "odd" or m == "both" and rnd.random() < 0.3 else f"{rnd.randint(-10**7, 10**7) / 100:,.2f}" if rnd.random() < 0.95 else "" for m in mix] for _ in range(n)]
        rows = [r for r in rows if any(x.strip() for x in r)] or [["x"] * cols]
        p, q = W / f"怪{k}.csv", W / f"怪{k}.xlsx"
        with open(p, "w", newline="", encoding=rnd.choice(["utf-8-sig", "gb18030"])) as fh:
            w = csv.writer(fh, quoting=csv.QUOTE_ALL if rnd.random() < 0.5 else csv.QUOTE_MINIMAL)
            head = ["列0", *(rnd.choice([rnd.choice(ODD), "", f"列{i}"]) for i in range(1, cols))]
            w.writerow(head)
            w.writerows(rows)
        r = await c("import_csv", csv_path=p, path=q, sheet="数")
        if "ERR" in r:
            bad.append((k, r))
            continue
        ws = openpyxl.load_workbook(q)["数"]
        if [ws.cell(1, j).value or "" for j in range(1, cols + 1)] != head:
            bad.append((k, "标题", head, [x.value for x in ws[1]]))
        for i, row in enumerate(rows, 2):
            for j, raw in enumerate(row, 1):
                got = ws.cell(i, j).value
                try:
                    good = same(raw, got) and ws.cell(i, j).data_type != "f"
                except ArithmeticError:
                    good = False
                if not good:
                    bad.append((k, i, j, raw, got))
        await c("close_book", path=q)
    ok("怪内容 CSV 导入，一格不走样", not bad, bad[:6])


async def odd_write():
    rnd = random.Random(SEED + 100)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "写"
    fmts = ["General", "@", "0.00%", "yyyy-mm-dd", "#,##0.00", "0"]
    for r in range(1, 81):
        for k in range(1, 9):
            ws.cell(r, k).number_format = rnd.choice(fmts)
    wb.save(W / "写.xlsx")
    vals = [[rnd.choice([rnd.choice(ODD), rnd.choice(ODD), rnd.randint(-10**14, 10**14), round(rnd.uniform(-1e6, 1e6), rnd.randint(0, 6)), None, True, {"date": "2026-03-05"}, {"formula": "1+2"}]) for _ in range(8)] for _ in range(80)]
    r = await c("write_range", path=W / "写.xlsx", sheet="写", start="A1", rows=vals)
    ok("往各种格式的格子里写，没有报不一致", "ERR" not in r and "mismatch" not in r, r)
    await c("save_book", path=W / "写.xlsx", as_path=W / "写2.xlsx")
    f, v = openpyxl.load_workbook(W / "写2.xlsx")["写"], openpyxl.load_workbook(W / "写2.xlsx", data_only=True)["写"]
    bad = []
    for i, row in enumerate(vals, 1):  # 日期格式里的数 openpyxl 读不准，下面用自己的 read_range 再查一遍
        for j, x in enumerate(row, 1):
            a, b = v.cell(i, j), f.cell(i, j)
            if isinstance(x, dict):
                good = a.value == datetime(2026, 3, 5) if "date" in x else b.value == "=1+2" and (a.value == 3 or isinstance(a.value, datetime))
            elif isinstance(x, str):
                good = a.value == x and b.data_type != "f"
            elif x is None or isinstance(x, bool):
                good = a.value is x
            else:
                good = a.value == x or a.is_date or a.value == "#VALUE!" or isinstance(a.value, (int, float)) and abs(a.value - x) < 1e-9 * max(1, abs(x))
            if not good:
                bad.append((a.coordinate, x, b.value, a.value, a.number_format))
    ok("存进文件后都对", not bad, bad[:6])
    r = await c("read_range", path=W / "写2.xlsx", sheet="写", range="A1:H80", max_cells=1000)
    got = r.get("rows", {})
    bad = [(i, j, x, got.get(str(i))) for i, row in enumerate(vals, 1) for j, x in enumerate(row) if isinstance(x, (int, float)) and not isinstance(x, bool)
           and (x < 0 or x > 3e6) and (got.get(str(i)) or [None] * 8)[j] != x]
    await c("close_book", path=W / "写2.xlsx")
    ok("日期格式的格子里有超大数、负数，也读得出来", got and not bad, [r if "ERR" in r else 0, *bad[:6]])


async def random_ops():
    """随机连续改一张表，每一步都和 Python 里的影子表比"""
    rnd = random.Random(SEED + 200)
    bad = []
    for k in range(5):
        cols = ["编号", "部门", "金额", "数量"]
        body = [[f"{i:04d}", rnd.choice("甲乙丙丁"), rnd.randint(-999, 9999) / 4, rnd.randint(0, 9)] for i in range(rnd.randint(4, 40))]
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "表"
        ws.append(cols)
        for r in body:
            ws.append(r)
        n = len(body)
        ws.append(["合计", None, f"=SUM(C2:C{n + 1})", f"=SUM(D2:D{n + 1})"])
        wb.create_sheet("引").append([f"=表!C{n + 2}", f"=COUNTA(表!A2:A{n + 1})"])
        p = W / f"乱{k}.xlsx"
        wb.save(p)
        log = []
        for _ in range(14):
            n, kw = len(body), dict(path=p, sheet="表")
            op = rnd.choice(["insert", "insert", "delete", "sort", "fill", "col", "clear", "clear", "block", "filter", "delcol"])
            old = [list(x) for x in body]
            if op == "insert":
                m, at = rnd.randint(1, 4), rnd.randint(0, n)
                new = [[f"N{rnd.randint(0, 9999)}", rnd.choice("甲乙丙丁"), rnd.randint(-999, 9999) / 4, rnd.randint(0, 9)] + [None] * (len(cols) - 4) for _ in range(m)]
                r = await c("insert_rows", **kw, before=at + 2, count=m, rows=new)
                body[at:at] = new
            elif op == "delete" and n > 3:
                a = rnd.randint(1, n - 2)
                z = min(n - 2, a + rnd.randint(0, 2))
                r = await c("delete_rows", **kw, first=a + 2, last=z + 2)
                del body[a:z + 1]
            elif op == "sort":
                r = await c("sort_range", **kw, range=f"A1:{col_name(len(cols))}{n + 1}", keys=[{"column": "部门"}, {"column": "金额", "descending": True}, {"column": "编号"}], unhide=True)
                body.sort(key=lambda x: ("丙丁甲乙".index(x[1]) if x[1] else 9, x[2] is None, -(x[2] or 0), x[0]))
                if "ERR" not in r:  # 金额空着的一组里先后随 WPS，照实际顺序对齐
                    got = [x[0] for x in openpyxl_rows(await rows_of(p, n, len(cols)))]
                    if sorted(got) == sorted(x[0] for x in body) and len(set(got)) == len(got):
                        ks = {x[0]: x for x in body}
                        want = [(x[1], x[2]) for x in body]
                        body = [ks[g] for g in got]
                        if [(x[1], x[2]) for x in body] != want:
                            bad.append((k, log, "排序顺序", [(x[1], x[2]) for x in body][:12], want[:12]))
            elif op == "fill":
                i = rnd.randrange(n)
                v = rnd.randint(-999, 9999) / 4
                r = await c("fill_cells", **kw, cells={f"C{i + 2}": v})
                body[i][2] = v
            elif op == "clear":
                i = rnd.randrange(n)
                z = min(n - 1, i + rnd.randint(0, 5))
                r = await c("clear_range", **kw, range=f"C{i + 2}:D{z + 2}")
                for x in body[i:z + 1]:
                    x[2] = x[3] = None
            elif op == "block":
                i = rnd.randrange(n)
                z = min(n, i + rnd.randint(2, 8))
                new = [[rnd.randint(-999, 9999) / 4, rnd.randint(0, 9)] for _ in range(z - i)]
                r = await c("write_range", **kw, start=f"C{i + 2}", rows=new)
                for x, y in zip(body[i:z], new):
                    x[2:4] = y
            elif op == "col":
                name = f"新{len(log)}"
                r = await c("insert_columns", **kw, before=col_name(len(cols) + 1))
                r = await c("write_range", **kw, start=f"{col_name(len(cols) + 1)}1", rows=[[name]] + [[f"{i}x"] for i in range(n)])
                cols.append(name)
                for i, x in enumerate(body):
                    x.append(f"{i}x")
            elif op == "delcol" and len(cols) > 4:
                r = await c("delete_columns", **kw, first=col_name(len(cols)), last=col_name(len(cols)))
                cols.pop()
                for x in body:
                    x.pop()
            elif op == "filter":
                r = await c("filter_range", **kw, range=f"A1:{col_name(len(cols))}{n + 1}", conditions=[{"column": "部门", "values": ["甲", "乙"]}])
                if rnd.random() < .3:  # 多数时候留着筛选，后面的操作就在有隐藏行的情况下做
                    r = await c("filter_range", **kw, range="A1:D2", conditions=[])
            else:
                continue
            log.append(op)
            if "ERR" in r or "new_errors" in r:
                bad.append((k, log[-4:], r))
                break
            if op in ("insert", "delete", "sort", "fill", "clear", "block") and rnd.random() < .3:  # 改完又退回
                r = await c("undo", path=p)
                body = old
                log.append("undo")
                if "ERR" in r:
                    bad.append((k, log[-4:], r))
                    break
            got = openpyxl_rows(await rows_of(p, len(body), len(cols)))
            if got != [list(x) for x in body]:
                i = next((i for i, (a, b) in enumerate(zip(got, body)) if a != list(b)), -1)
                bad.append((k, log[-4:], i, got[i], body[i]))
                break
            t = (await c("read_range", path=p, sheet="表", range=f"A{len(body) + 2}:D{len(body) + 2}"))["rows"][str(len(body) + 2)]
            ref = (await c("read_range", path=p, sheet="引", range="A1:B1"))["rows"]["1"]
            want = [sum(x[2] or 0 for x in body), sum(x[3] or 0 for x in body)]
            if t[2:4] != want or ref != [want[0], len(body)]:
                bad.append((k, log[-4:], "合计", t, want, ref, len(body), op == "insert" and (at, m), r, await c("read_range", path=p, sheet="表", range=f"A{len(body) + 2}:D{len(body) + 2}", formulas=True),
                            await c("read_range", path=p, sheet="引", range="A1:B1", formulas=True), body))
                break
        await c("close_book", path=p, discard=True)
    ok("随机连续改表，内容、合计、跨表引用都对", not bad, bad[:3])


async def sections():
    """分部门小计的表：随机加删改，每步核对小计、总计、别的表里的汇总、名称、图表、下拉、标色的范围"""
    from openpyxl.chart import BarChart, Reference
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation
    rnd = random.Random(SEED + 400)
    bad = []
    for k in range(3):
        top = rnd.random() < .3  # 有的表小计写在明细上面
        secs = [[[f"{s}{i}", rnd.randint(1, 999) / 4] for i in range(rnd.randint(2, 6))] for s in "甲乙丙"]
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "分"
        ws.append(["2026 年支出明细"])
        ws.append(["项目", "金额", "占比"])
        o, r, subs = wb.create_sheet("汇"), 3, []
        for s, body in zip("甲乙丙", secs):
            a = r + top
            z = a + len(body) - 1
            sub = r if top else z + 1
            for i, x in enumerate(body):
                ws.cell(a + i, 1, x[0])
                ws.cell(a + i, 2, x[1])
                ws.cell(a + i, 3, f"=B{a + i}/SUM(B${a}:B${z})" if k % 2 else f"=B{a + i}/B${sub}")
            ws.cell(sub, 1, "小计").font = Font(bold=True)
            ws.cell(sub, 2, f"=SUM(B{a}:B{z})")
            o.append([s, f"=SUM(分!B{a}:B{z})", f'=SUMIF(分!$A${a}:$A${z},"{s}*",分!$B${a}:$B${z})', f"=COUNT({s}额)"])
            wb.defined_names[f"{s}额"] = DefinedName(f"{s}额", attr_text=f"分!$B${a}:$B${z}")
            ch = BarChart()
            ch.add_data(Reference(ws, min_col=2, min_row=a, max_row=z))
            ch.set_categories(Reference(ws, min_col=1, min_row=a, max_row=z))
            ws.add_chart(ch, f"H{2 + 16 * len(subs)}")
            dv = DataValidation(type="decimal", operator="greaterThan", formula1="0")
            dv.add(f"B{a}:B{z}")
            ws.add_data_validation(dv)
            ws.conditional_formatting.add(f"B{a}:B{z}", CellIsRule(operator="greaterThan", formula=["200"], fill=PatternFill("solid", bgColor="FFC7CE")))
            subs.append(sub)
            r = max(z, sub) + 1
        ws.cell(r, 1, "总计")
        ws.cell(r, 2, "=" + "+".join(f"B{x}" for x in subs))
        p = W / f"段{k}.xlsx"
        wb.save(p)
        kw, log = dict(path=p, sheet="分"), []
        for _ in range(8):
            s = rnd.randrange(3)
            at = 3 + sum(len(x) + 1 for x in secs[:s]) + top
            n = len(secs[s])
            op = rnd.choice(["ins", "ins", "ins", "del", "fill", "hide"])
            if op == "ins":
                i, m = rnd.choice([0, n, rnd.randint(0, n)]), rnd.randint(1, 3)
                new = [[f"{'甲乙丙'[s]}新{len(log)}{j}", rnd.randint(1, 999) / 4] for j in range(m)]
                # 小计在上面时，这一段末尾后面就是下一段的小计，照上面那行
                res = await c("insert_rows", **kw, before=at + i, rows=new, **({"like": "above"} if top and i == n else {}))
                secs[s][i:i] = new
                log.append((op, s, i, m))
            elif op == "del" and n > 2:
                i = rnd.randrange(n)
                z = min(i + rnd.randint(0, 1), i + n - 3 + 1, n - 1)
                if z - i + 1 >= n - 1:
                    continue
                res = await c("delete_rows", **kw, first=at + i, last=at + z)
                del secs[s][i:z + 1]
                log.append((op, s, i, z))
            elif op == "fill":
                i, v = rnd.randrange(n), rnd.randint(1, 999) / 4
                res = await c("fill_cells", **kw, cells={f"B{at + i}": v})
                secs[s][i][1] = v
                log.append((op, s, i))
            else:
                continue
            if "ERR" in res or "new_errors" in res:
                bad.append((k, top, log[-3:], res))
                break
            got = (await c("read_range", **kw, range="A3:C80"))["rows"]
            got = {int(a): x for a, x in got.items()}
            want, r = {}, 3
            for body in secs:
                t = sum(x[1] for x in body)
                det = [[x[0], x[1], x[1] / t] for x in body]
                for x in ([["小计", t]] + det if top else det + [["小计", t]]):
                    want[r] = x
                    r += 1
            want[r] = ["总计", sum(x[1] for b in secs for x in b)]
            near = lambda x, y: len(x) == len(y) and all(a == b or isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) < 1e-9 for a, b in zip(x, y))  # noqa: E731
            off = [(i, got.get(i), want.get(i)) for i in sorted(set(got) | set(want)) if not near(got.get(i, []), want.get(i, []))]
            sums = list((await c("read_range", path=p, sheet="汇", range="A1:D3"))["rows"].values())
            exp = [[s, sum(x[1] for x in b), sum(x[1] for x in b), len(b)] for s, b in zip("甲乙丙", secs)]
            if off or not all(near(x, y) for x, y in zip(sums, exp)):
                bad.append((k, "小计在上" if top else "小计在下", log[-3:], off[:3], sums, exp, res))
                break

            def scope(x):
                ws = x.book(str(p)).wb.Worksheets("分")
                return [ws.ChartObjects(i).Chart.SeriesCollection(1).Formula for i in (1, 2, 3)]
            a, miss = 3, []
            f = await engine.run(scope)
            info = await c("inspect_sheet", **kw)
            marks = ",".join(",".join(info.get("input_limits", [])).split()) + " " + " ".join(info.get("highlights", []))
            for b, x in zip(secs, f):
                lo = a + top
                hi = lo + len(b) - 1
                if f"$B${lo}:$B${hi}" not in x:
                    miss.append(("图", x, lo, hi))
                a += len(b) + 1
            if miss:
                bad.append((k, top, log[-3:], miss, marks))
                break
        await c("close_book", path=p, discard=True)
    ok("分段小计随机加删，小计、总计、汇总、名称、图表都对", not bad, bad[:2])


async def monthly():
    """月份横着排的表：随机插列、删列、加行、删行，核对横向合计、占比、竖向合计、别的表里的引用"""
    rnd = random.Random(SEED + 500)
    bad = []
    L = col_name
    for k in range(3):
        m, n = rnd.randint(3, 6), rnd.randint(3, 7)
        nums = [[rnd.randint(1, 999) for _ in range(m)] for _ in range(n)]
        names = [f"项{i}" for i in range(n)]
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "月"
        ws.append(["项目"] + [f"{i + 1}月" for i in range(m)] + ["合计", "占比", "累计占比"])
        t, e = L(m + 2), L(m + 1)
        for i, x in enumerate(nums, 2):
            ws.append([names[i - 2]] + x + [f"=SUM(B{i}:{e}{i})", f"={t}{i}/${t}${n + 2}", f"=SUM(${t}$2:{t}{i})/${t}${n + 2}"])
        ws.append(["合计"] + [f"=SUM({L(c)}2:{L(c)}{n + 1})" for c in range(2, m + 3)])
        wb.create_sheet("引").append([f"=SUM(月!B2:{e}{n + 1})", f"=月!{t}{n + 2}", f"=SUM(月!C2:C{n + 1})", f"=SUM(月!B3:{e}3)"])
        p = W / f"月{k}.xlsx"
        wb.save(p)
        kw, log, second, third = dict(path=p, sheet="月"), [], 1, 1
        for _ in range(9):
            op = rnd.choice(["col", "col", "delcol", "row", "row", "delrow"])
            m, n = len(nums[0]), len(nums)
            if op == "col":
                at = rnd.choice([m, rnd.randint(1, m)])  # 插在第几个月后面
                r = await c("insert_columns", **kw, before=L(at + 2))
                new = [rnd.randint(1, 99) for _ in nums]
                r2 = await c("write_range", **kw, start=f"{L(at + 2)}1", rows=[["新月"]] + [[v] for v in new])
                r = r if "ERR" in r else {**r, **{x: y for x, y in r2.items() if x in ("ERR", "mismatch")}}
                for x, v in zip(nums, new):
                    x.insert(at, v)
                second += at <= second
            elif op == "delcol" and m > 3:
                at = rnd.choice([i for i in range(1, m - 1) if i != second] or [0])
                if not at:
                    continue
                r = await c("delete_columns", **kw, first=L(at + 2), last=L(at + 2))
                for x in nums:
                    x.pop(at)
                second -= at < second
            elif op == "row":
                at = rnd.choice([n, rnd.randint(1, n)])
                new = [rnd.randint(1, 99) for _ in range(m)]
                names.insert(at, f"新{len(log)}")
                r = await c("insert_rows", **kw, before=at + 2, rows=[[names[at]] + new])
                nums.insert(at, new)
                third += at <= third
            elif op == "delrow" and n > 3:
                at = rnd.choice([i for i in range(1, n - 1) if i != third] or [0])
                if not at:
                    continue
                r = await c("delete_rows", **kw, first=at + 2, last=at + 2)
                nums.pop(at)
                names.pop(at)
                third -= at < third
            else:
                continue
            log.append((op, at))
            m, n, all_ = len(nums[0]), len(nums), sum(map(sum, nums))
            want, run = [], 0
            for x, y in zip(names, nums):
                run += sum(y)
                want.append([x, *y, sum(y), sum(y) / all_, run / all_])
            want.append(["合计", *(sum(y[i] for y in nums) for i in range(m)), all_])
            want.append([all_, all_, sum(y[second] for y in nums), sum(nums[third])])
            got = list((await c("read_range", **kw, range=f"A2:{L(m + 4)}{n + 2}"))["rows"].values()) + list((await c("read_range", path=p, sheet="引", range="A1:D1"))["rows"].values())
            near = lambda x, y: len(x) == len(y) and all(a == b or isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) < 1e-9 for a, b in zip(x, y))  # noqa: E731
            if "ERR" in r or "new_errors" in r or len(got) != len(want) or not all(near(x, y) for x, y in zip(got, want)):
                f = await c("read_range", **kw, range=f"A2:{L(m + 4)}{n + 2}", formulas=True)
                bad.append((k, log[-3:], [(x, y) for x, y in zip(got, want) if not near(x, y)][:3], r, list(f.get("rows", {}).values())[:3], (await c("read_range", path=p, sheet="引", range="A1:D1", formulas=True))["rows"]))
                break
        await c("close_book", path=p, discard=True)
    ok("月份横排的表随机插删行列，合计、占比、累计、引用都对", not bad, bad[:2])


async def rows_of(p, n, w):
    r = await c("read_range", path=p, sheet="表", range=f"A2:{col_name(w)}{n + 1}", max_cells=20000)
    return [(r["rows"].get(str(i)) or []) + [None] * w for i in range(2, n + 2)], w


def openpyxl_rows(x):
    rows, w = x
    return [r[:w] for r in rows]


async def random_query():
    """汇总、筛选、查找、透视表、对账，和 Python 算的比"""
    rnd = random.Random(SEED + 300)
    bad = []
    names = ["教务处", "总务处", "小计算器组", "总计划办", "a*b", "?", "~x", ">5", "=", "=1", "12", "007", "10%", "2026-01-02", "长" * 60, "A", "德育 处", "<>", "O'Brien", '"引"', "1.50", "TRUE"]
    for k in range(3):
        deps = rnd.sample(names, 6)
        rows = [[f"D{i}", rnd.choice(deps) if rnd.random() < 0.95 else None, rnd.choice([rnd.randint(-500, 500), round(rnd.uniform(-1000, 1000), 2), None if rnd.random() < 0.3 else 0, "欠" if rnd.random() < 0.2 else 7.5]),
                 datetime(2026, rnd.randint(1, 12), rnd.randint(1, 28))] for i in range(rnd.randint(5, 80))]
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "表"
        ws.append(["单号", "部门", "金额", "日期"])
        for r in rows:
            ws.append(r)
        for i in range(len(rows)):
            ws.cell(i + 2, 2).data_type = "s" if rows[i][1] else "n"
            ws.cell(i + 2, 3).number_format = rnd.choice(["General", "#,##0.00", "0"])
            ws.cell(i + 2, 4).number_format = rnd.choice(["yyyy-mm-dd", "m月d日"]) if k % 2 else "yyyy/m/d"
        p = W / f"查{k}.xlsx"
        wb.save(p)
        rng, n = f"A1:D{len(rows) + 1}", len(rows)
        kw = dict(path=p, sheet="表", range=rng)
        num = [Decimal(repr(x[2])) if isinstance(x[2], (int, float)) else Decimal(0) for x in rows]
        want = {}
        for x, v in zip(rows, num):
            g = want.setdefault(x[1] or "", [0, Decimal(0)])
            g[0] += 1
            g[1] += v
        r = await c("summarize", **kw, group_by=["部门"], sum_columns=["金额"])
        if "ERR" in r or {g[0]: [g[1], Decimal(str(g[2]))] for g in r["groups"]} != want:
            bad.append((k, "summarize", r, want))
        for _ in range(8):
            conds, test = [], [True] * n
            for col in rnd.sample(["部门", "金额", "日期"], rnd.randint(1, 2)):
                if col == "部门" and rnd.random() < 0.6:
                    vs = rnd.sample(deps, rnd.randint(1, 3))
                    conds.append({"column": col, "values": vs})
                    test = [t and x[1] in vs for t, x in zip(test, rows)]
                elif col == "部门":
                    s = rnd.choice(deps)[:2]
                    conds.append({"column": col, "contains": s})
                    test = [t and s in (x[1] or "") for t, x in zip(test, rows)]
                else:
                    op = rnd.choice([">", ">=", "<", "<="])
                    v = rnd.choice([0, 7.5, rnd.randint(-500, 500)]) if col == "金额" else f"2026-{rnd.randint(1, 12):02d}-15"
                    conds.append({"column": col, "op": op, "value": v})
                    lim = v if col == "金额" else datetime.fromisoformat(v)
                    j = 2 if col == "金额" else 3
                    f = {">": lambda a, b: a > b, ">=": lambda a, b: a >= b, "<": lambda a, b: a < b, "<=": lambda a, b: a <= b}[op]
                    test = [t and x[j] is not None and not isinstance(x[j], str) and f(x[j], lim) for t, x in zip(test, rows)]
            r = await c("filter_range", **kw, conditions=conds)
            hid = {i for a in (await c("read_range", path=p, sheet="表", range=rng)).get("hidden_rows", []) for i in range(int(a.split("-")[0]), int(a.split("-")[-1]) + 1)}
            if "ERR" in r or any(test) and hid != {i + 2 for i, t in enumerate(test) if not t}:
                bad.append((k, "filter", conds, r, sorted(hid)[:10], [i + 2 for i, t in enumerate(test) if not t][:10]))
        await c("filter_range", **kw, conditions=[])
        if any(isinstance(x[2], (int, float)) for x in rows):
            r = await c("create_pivot", **kw, rows=["部门"], values=[{"column": "金额", "how": "sum"}], new_sheet="透视")
            if ("不是数字" not in r.get("ERR", "")) if any(isinstance(x[2], str) for x in rows) else "都和原数据一致" not in r.get("check", ""):  # 金额里夹着文字要拒绝
                bad.append((k, "pivot", r, deps))
        # 对账：改几行、删几行、加几行
        other = {x[0]: x[2] if isinstance(x[2], (int, float)) else 0 for x in rows}
        gone = rnd.sample(sorted(other), 2)
        chg = rnd.sample(sorted(set(other) - set(gone)), 2)
        for g in gone:
            del other[g]
        for g in chg:
            other[g] += 0.1
        other["新"] = 1
        wb = openpyxl.Workbook()
        wb.active.append(["编号", "数"])
        for x in rnd.sample(sorted(other), len(other)):
            wb.active.append([x, other[x]])
        wb.active.title = "乙"
        wb.save(W / f"乙{k}.xlsx")
        side = data.Side
        r = await c("reconcile", a=side(path=str(p), sheet="表", range=rng, keys=["单号"], amount="金额"), b=side(path=str(W / f"乙{k}.xlsx"), sheet="乙", range=f"A1:B{len(other) + 1}", keys=["编号"], amount="数"))
        if "ERR" in r or {x[0] for x in r["only_in_甲"]} != set(gone) or [x[0] for x in r["only_in_乙"]] != ["新"] or {(x[0], x[3]) for x in r["different(名称,甲,乙,差)"]} != {(g, -0.1) for g in chg}:
            bad.append((k, "reconcile", r, gone, chg))
        await c("close_book", path=p, discard=True)
        await c("close_book", path=W / f"乙{k}.xlsx")
    ok("随机汇总、筛选、透视、对账都和 Python 算的一样", not bad, bad[:4])


async def many_files():
    async def one(i):
        p = W / f"并{i}.xlsx"
        await c("create_book", path=p, sheet="表")
        await c("write_range", path=p, sheet="表", start="A1", rows=[[i, {"formula": "A1*2"}]] * 1)
        r = await c("read_range", path=p, sheet="表", range="A1:B1")
        s = await c("save_book", path=p)
        await c("close_book", path=p)
        return r.get("rows") == {"1": [i, i * 2]} and "ERR" not in s
    ok("25 个文件同时处理，互不串", all(await asyncio.gather(*(one(i) for i in range(25)))))
    left = await engine.run(lambda x: [w.Name for w in x.app.Workbooks])
    ok("用完都关了", not left, left)


async def stuck():
    p = W / "卡.xlsx"
    await c("create_book", path=p, sheet="表")

    def heavy(ctx):
        ws = ctx.sheet(str(p), "表")[1]
        for i in range(10**6):
            ws.Range("A1").Value2 = i
    bad = []
    for k in range(3):
        try:
            await engine.run(heavy, timeout=2)
        except TableError as e:
            if "没有反应" not in str(e):
                bad.append(str(e))
        for r in [await c("open_book", path=p), await c("fill_cells", path=p, sheet="表", cells={"B1": k}), await c("save_book", path=p, as_path=W / f"卡{k}.xlsx")]:
            if "ERR" in r:
                bad.append(r)
        await c("close_book", path=W / f"卡{k}.xlsx")
    ok("忙到一半被关掉，马上能接着用", not bad, bad)


async def main():
    names = [a for a in sys.argv[1:] if not a.isdigit()]
    for t in (odd_csv, odd_write, random_ops, sections, monthly, random_query, many_files, stuck):
        if names and t.__name__ not in names:
            continue
        t0 = time.time()
        print(t.__name__, "种子", SEED)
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
