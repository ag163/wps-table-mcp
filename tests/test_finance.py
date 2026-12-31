"""财务场景实测：真的启动 MCP 服务，像 AI 一样调用，再用 openpyxl 独立核对结果。

需要装了 WPS 的 Windows：  uv run --group test python tests/test_finance.py
"""

import asyncio
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
import zipfile
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree

import openpyxl
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

sys.stdout.reconfigure(encoding="utf-8")
W = Path(tempfile.mkdtemp(prefix="wps表格测试_"))
PASS, FAIL = [], []


def ok(name, cond, info=""):
    (PASS if cond else FAIL).append(name)
    print(("  ✔ " if cond else "  ✘ ") + name + ("" if cond else f"  → {info}"), flush=True)


def et_pids():
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq et.exe", "/FO", "CSV", "/NH"], capture_output=True).stdout.decode("gbk", "replace")
    return {line.split('","')[1] for line in out.splitlines() if line.lower().startswith('"et.exe')}


class Client:
    def __init__(self, s):
        self.s = s

    async def __call__(self, tool, /, **kw):
        kw = {k: str(v) if isinstance(v, Path) else v for k, v in kw.items()}
        r = await self.s.call_tool(tool, kw)
        text = r.content[0].text
        return {"ERR": text} if r.isError else json.loads(text)


# ---------- 造表 ----------

def ledger(p):
    """支出台账 + 滚动余额 + 合计 + 汇总表引用"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "支出"
    ws["A1"] = "2026年公用经费支出台账"
    ws.merge_cells("A1:G1")
    ws.append(["日期", "凭证号", "部门", "摘要", "收入", "支出", "余额"])
    data = [("0001", "教务处", "期初拨款", 50000, None), ("0002", "总务处", "购办公用品", None, 1200.5),
            ("0003", "教务处", "印试卷", None, 860), ("0004", "德育处", "研学交通", None, 3400), ("0005", "总务处", "修水管", None, 520.3)]
    for i, (n, d, m, a, b) in enumerate(data, 3):
        ws.append([datetime(2026, 9, i), n, d, m, a, b, "=E3-F3" if i == 3 else f"=G{i - 1}+E{i}-F{i}"])
        ws[f"A{i}"].number_format = "yyyy/m/d"
        ws[f"B{i}"].number_format = "@"
        for c in "EFG":
            ws[f"{c}{i}"].number_format = "#,##0.00"
        ws[f"D{i}"].fill = PatternFill("solid", fgColor="FFF2CC")
        ws.row_dimensions[i].height = 24
    ws.append(["合计", None, None, None, "=SUM(E3:E7)", "=SUM(F3:F7)", None])
    dv = DataValidation(type="list", formula1='"教务处,总务处,德育处"')
    dv.add("C3:C7")
    ws.add_data_validation(dv)
    s = wb.create_sheet("汇总")
    s.append(["部门", "支出"])
    for i, d in enumerate(("教务处", "总务处", "德育处"), 2):
        s.append([d, f"=SUMIF(支出!$C$3:$C$7,A{i},支出!$F$3:$F$7)"])
    s.append(["总支出", "=支出!F8"])
    wb.save(p)


def template(p):
    """报销单：合并单元格模板"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "报销单"
    ws["A1"] = "费用报销单"
    ws.merge_cells("A1:F1")
    ws["A2"], ws["D2"] = "部门", "日期"
    ws.merge_cells("B2:C2")
    ws.merge_cells("E2:F2")
    ws["E2"].number_format = 'yyyy"年"m"月"d"日"'
    ws["B2"].font = Font(name="宋体", size=14, bold=True)
    ws.append(["序号", "事由", None, "数量", "单价", "金额"])
    ws.merge_cells("B3:C3")
    for r in (4, 5):
        ws[f"A{r}"] = r - 3
        ws.merge_cells(f"B{r}:C{r}")
        ws[f"F{r}"] = f"=D{r}*E{r}"
        ws[f"F{r}"].number_format = "#,##0.00"
    ws["A6"], ws["F6"] = "合计", "=SUM(F4:F5)"
    wb.save(p)


def salary(p, hide=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "工资"
    ws.append(["姓名", "部门", "基本工资", "补贴", "应发", "备注"])
    rows = [("王一", "语文组", 5200, 300), ("李二", "数学组", 6100, 200), ("张三", "语文组", 4800, 500), ("赵四", "数学组", 6100, 150),
            ("钱五", "英语组", 5500, 0), ("孙六", "语文组", 5200, 100)]
    for i, r in enumerate(rows, 2):
        ws.append([*r, f"=C{i}+D{i}", f"备注{r[0]}"])
    ws.append(["合计", None, "=SUM(C2:C7)", "=SUM(D2:D7)", "=SUM(E2:E7)"])
    if hide:
        ws.row_dimensions[4].hidden = True
    wb.save(p)


def load(p, values=True):
    return openpyxl.load_workbook(p, data_only=values)


def num_fmt(p, cell):
    """openpyxl 不认识 31 号内置格式（yyyy年m月d日），直接看文件里写的编号"""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with zipfile.ZipFile(p) as z:
        sheet, styles = (ElementTree.fromstring(z.read(f"xl/{n}.xml")) for n in ("worksheets/sheet1", "styles"))
    xf = next(int(c.get("s")) for c in sheet.iter(ns + "c") if c.get("r") == cell.coordinate)
    i = styles.find(ns + "cellXfs")[xf].get("numFmtId")
    return next((n.get("formatCode") for n in styles.iter(ns + "numFmt") if n.get("numFmtId") == i), i)


def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


# ---------- 场景 ----------

async def t_insert(c):
    p, q = W / "台账.xlsx", W / "台账-改.xlsx"
    ledger(p)
    h = sha(p)
    r = await c("open_book", path=p)
    ok("打开并列出工作表", [s["name"] for s in r["sheets"]] == ["支出", "汇总"], r)
    r = await c("inspect_sheet", path=p, sheet="支出")
    ok("体检认出标题行和合计", r["header_row"] == 2 and r["total_labels"] == ["A8"], r)
    r = await c("insert_rows", path=p, sheet="支出", before=8, count=2,
                rows=[[{"date": "2026-9-8"}, "0006", "教务处", "买粉笔", None, 100, None], [{"date": "2026-9-9"}, "0007", "德育处", "班牌", None, 200.25, None]])
    ok("合计上面插 2 行", "ERR" not in r and "new_errors" not in r, r)
    r = await c("insert_rows", path=p, sheet="支出", before=5, rows=[[{"date": "2026-9-4"}, "0002-1", "总务处", "中间补一笔", None, 10]])
    ok("中间插 1 行", "ERR" not in r and "new_errors" not in r, r)
    r = await c("save_book", path=p, as_path=q)
    ok("另存", "ERR" not in r, r)
    ws, wf = load(q), load(q, False)
    s, f = ws["支出"], wf["支出"]
    total = 1200.5 + 10 + 860 + 3400 + 520.3 + 100 + 200.25
    ok("支出合计含新行", abs(s["F11"].value - total) < 1e-6, s["F11"].value)
    ok("合计公式范围", f["F11"].value == "=SUM(F3:F10)" and f["E11"].value == "=SUM(E3:E10)", f["F11"].value)
    ok("滚动余额接上", abs(s["G10"].value - (50000 - total)) < 1e-6, [s[f"G{i}"].value for i in range(3, 11)])
    ok("余额公式逐行正确", all(f[f"G{i}"].value == f"=G{i - 1}+E{i}-F{i}" for i in range(4, 11)), [f[f"G{i}"].value for i in range(3, 11)])
    ok("汇总表 SUMIF 含新行", abs(sum(ws["汇总"][f"B{i}"].value for i in (2, 3, 4)) - total) < 1e-6 and abs(ws["汇总"]["B5"].value - total) < 1e-6,
       [ws["汇总"][f"B{i}"].value for i in (2, 3, 4, 5)] + [wf["汇总"]["B2"].value])
    ok("新行格式一致", all(f[f"{x}9"].number_format == f[f"{x}4"].number_format for x in "ABEFG") and f["D9"].fill.fgColor.rgb[-6:] == "FFF2CC"
       and f.row_dimensions[9].height == 24, [f[f"{x}9"].number_format for x in "ABEFG"] + [f.row_dimensions[9].height])
    ok("凭证号仍是文本", s["B9"].value == "0006", s["B9"].value)
    ok("日期是真日期", s["A9"].value == datetime(2026, 9, 8), s["A9"].value)
    ok("下拉框覆盖新行", any("C9" in d.sqref for d in f.data_validations.dataValidation), [str(d.sqref) for d in f.data_validations.dataValidation])
    ok("原文件没动", sha(p) == h)
    r = await c("fill_cells", path=q, sheet="支出", cells={"C5": "总务外"})
    ok("填的不在下拉选项里会提醒", "下拉" in json.dumps(r.get("notes", []), ensure_ascii=False), r)
    r = await c("delete_rows", path=q, sheet="支出", first=5, last=5)
    ok("删中间行，余额自动接上", "new_errors" not in r and r.get("formulas_reconnected"), r)
    r = await c("save_book", path=q)
    s = load(q)["支出"]
    ok("删后余额和合计", abs(s["G9"].value - (50000 - total + 10)) < 1e-6 and abs(s["F10"].value - total + 10) < 1e-6, [s["G9"].value, s["F10"].value, r])
    r = await c("delete_columns", path=q, sheet="支出", first="F", last="F")
    ok("删被引用的列会报新错误", "#REF!" in json.dumps(r.get("new_errors", {})), r)
    r = await c("close_book", path=q)
    ok("没保存不让关", "ERR" in r, r)
    r = await c("close_book", path=q, discard=True)
    ok("放弃改动", "ERR" not in r and load(q)["支出"]["F2"].value == "支出", r)


async def t_template(c):
    p, q = W / "报销单.xlsx", W / "报销单-填好.xlsx"
    template(p)
    r = await c("fill_cells", path=p, sheet="报销单", cells={"C2": "总务处"})
    ok("写到合并格内部会拒绝", "左上角 B2" in r.get("ERR", ""), r)
    r = await c("fill_cells", path=p, sheet="报销单", cells={"F4": 1})
    ok("不盖公式", "ERR" in r and "F4" in r["ERR"], r)
    r = await c("fill_cells", path=p, sheet="报销单", cells={"D4": 999999199001011234})
    ok("18 位数字会拒绝", "15 位" in r.get("ERR", ""), r)
    r = await c("fill_cells", path=p, sheet="报销单", cells={
        "B2": "总务处", "E2": {"date": "2026-12-29"}, "B4": "A4 纸", "D4": 10, "E4": 25.5, "B5": "=不是公式", "D5": 2, "E5": 100})
    ok("填模板", "ERR" not in r and "mismatch" not in r, r)
    r = await c("insert_rows", path=p, sheet="报销单", before=6, rows=[[3, "3-1", None, 1, 9.9]])
    ok("模板加一行", "ERR" not in r and "new_errors" not in r, r)
    r = await c("save_book", path=p)
    ok("不写新文件名会拒绝", "ERR" in r, r)
    await c("save_book", path=p, as_path=q)
    s, f = load(q)["报销单"], load(q, False)["报销单"]
    ok("合计", abs(s["F7"].value - 464.9) < 1e-9, s["F7"].value)
    ok("新行也合并了", "B6:C6" in [str(m) for m in f.merged_cells.ranges], [str(m) for m in f.merged_cells.ranges])
    ok("3-1 没变日期", s["B6"].value == "3-1", s["B6"].value)
    ok("= 开头文字没变公式", s["B5"].value == "=不是公式" or f["B5"].value == "=不是公式", f["B5"].value)
    ok("原字体和日期格式保留", f["B2"].font.sz == 14 and f["B2"].font.b and f["E2"].style_id and num_fmt(q, f["E2"]) in ("31", 'yyyy"年"m"月"d"日"'), [f["B2"].font.sz, num_fmt(q, f["E2"])])
    r = await c("save_book", path=q, as_path=W / "报销单.xlsx")
    ok("另存不覆盖已有文件", "已存在" in r.get("ERR", ""), r)
    await c("open_book", path=p)
    await c("fill_cells", path=p, sheet="报销单", cells={"B2": "教务处"})
    r = await c("save_book", path=p, overwrite_original=True)
    ok("改原文件前自动备份", r.get("backup") and load(r["backup"])["报销单"]["B2"].value is None and load(p)["报销单"]["B2"].value == "教务处", r)
    r = await c("export_pdf", path=q, sheet="报销单", pdf_path=W / "报销单.pdf")
    ok("导出 PDF", "ERR" not in r and (W / "报销单.pdf").read_bytes()[:4] == b"%PDF", r)


async def t_sort(c):
    p = W / "工资.xlsx"
    salary(p, hide=True)
    keys = [{"column": "部门"}, {"column": "基本工资", "descending": True}, {"column": "补贴", "descending": True}]
    r = await c("sort_range", path=p, sheet="工资", range="A1:F8", keys=keys)
    ok("含合计行会拒绝", "合计" in r.get("ERR", ""), r)
    r = await c("sort_range", path=p, sheet="工资", range="A1:E7", keys=keys)
    ok("只排部分列会拒绝", "F 列" in r.get("ERR", ""), r)
    r = await c("sort_range", path=p, sheet="工资", range="A1:F7", keys=keys)
    ok("有隐藏行会停下", "隐藏" in r.get("ERR", ""), r)
    r = await c("sort_range", path=p, sheet="工资", range="A1:F7", keys=keys, unhide=True)
    ok("显示后排序", "ERR" not in r, r)
    await c("save_book", path=p, as_path=W / "工资-排序.xlsx")
    s = load(W / "工资-排序.xlsx")["工资"]
    names = [s[f"A{i}"].value for i in range(2, 8)]
    ok("三级排序正确", names == ["李二", "赵四", "钱五", "王一", "孙六", "张三"], names)
    ok("整行一起动", all(s[f"F{i}"].value == "备注" + s[f"A{i}"].value and s[f"E{i}"].value == s[f"C{i}"].value + s[f"D{i}"].value for i in range(2, 8)))
    ledger(W / "台账2.xlsx")
    r = await c("sort_range", path=W / "台账2.xlsx", sheet="支出", range="A2:G7", keys=[{"column": "支出"}])
    ok("滚动余额不让排", "引用了别的行" in r.get("ERR", ""), r)


async def t_csv(c):
    src = W / "流水.csv"
    lines = ["姓名,学号,身份证号,班级,金额,比例,日期,备注"]
    for i in range(1, 301):
        amt = f'"{i * 1000 + 0.55:,.2f}"' if i != 7 else "待定"
        lines.append(f"学生{i},{i:05d},99999919900101{i:04d},{i % 6 + 1}-{i % 4 + 1},{amt},{i % 100}%,2026-{i % 12 + 1:02d}-15,1E5")
    lines.append("合计,,,,\"1,234,567.89\",,,")
    src.write_bytes("\r\n".join(lines).encode("gbk"))
    q = W / "导入.xlsx"
    r = await c("import_csv", csv_path=src, path=q, sheet="流水")
    ok("导入 GBK CSV", r.get("encoding") == "GBK" and r.get("rows") == 301, r)
    s = load(q)["流水"]
    ok("学号、证件号、班级、1E5 原样", [s["B2"].value, s["C2"].value, s["D2"].value, s["H2"].value] == ["00001", "999999199001010001", "2-2", "1E5"],
       [s["B2"].value, s["C2"].value, s["D2"].value, s["H2"].value])
    want = round(sum(i * 1000 + 0.55 for i in range(1, 301) if i != 7) + 1234567.89, 2)
    ok("金额是数字且合计对", abs(r["columns"]["E"]["sum"] - want) < 1e-6 and isinstance(s["E2"].value, float), [r["columns"]["E"], want])
    ok("待定保留并指出", s["E8"].value == "待定" and "待定" in json.dumps(r["columns"]["E"]["kept_as_text"], ensure_ascii=False), r["columns"]["E"])
    ok("比例和日期", abs(s["F2"].value - 0.01) < 1e-12 and s["G2"].value == datetime(2026, 2, 15), [s["F2"].value, s["G2"].value])
    r = await c("import_csv", csv_path=src, path=q, sheet="流水")
    ok("重名工作表拒绝", "ERR" in r, r)
    r = await c("summarize", path=q, sheet="流水", range="A1:H302", group_by=["班级"], sum_columns=["金额"])
    ok("汇总不重复算合计行", abs(r["total"][1] - (want - 1234567.89)) < 1e-6 and r["total"][0] == 300 and "待定" in json.dumps(r["not_counted"], ensure_ascii=False), r)
    n = W / "文本数.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "表"
    for row in (["编号", "金额"], ["00123", "1,200.50"], ["00456", "￥300"], ["999999199001011234", "暂缺"]):
        ws.append(row)
    wb.save(n)
    r = await c("inspect_sheet", path=n, sheet="表")
    ok("体检指出文本数字", r["columns"]["B"].get("数字存成文本") == ["B2", "B3"] and "数字存成文本" not in r["columns"]["A"], r)
    r = await c("fix_text_numbers", path=n, sheet="表", range="A2:B4")
    ok("文本转数字，编号不动", r.get("converted") == 2 and r["sum_of_converted"] == 1500.5 and len(r["left_as_text"]) == 4, r)
    r = await c("write_range", path=n, sheet="表", start="A5", rows=[["0009", 5], ["x", {"formula": "SUM(B2:B5)"}]])
    ok("写公式当场算出结果", r.get("formula_results") == {"B6": 1505.5}, r)


async def t_reconcile(c):
    salary(W / "甲.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "银行"
    for row in (["户名", "实发"], ["王一", 5500], ["李二", 6300], ["张三", 5200], ["赵四", 6250], ["钱五", 5500], ["周七", 88], ["王一", 0]):
        ws.append(row)
    wb.save(W / "乙.xlsx")
    r = await c("reconcile", a={"path": str(W / "甲.xlsx"), "sheet": "工资", "range": "A1:F8", "keys": ["姓名"], "amount": "应发"},
                b={"path": str(W / "乙.xlsx"), "sheet": "银行", "range": "A1:B8", "keys": ["户名"], "amount": "实发"})
    ok("对账", r.get("same") == 4 and r["different(名称,甲,乙,差)"] == [["张三", 5300, 5200, 100]] and r["only_in_甲"][0][0] == "孙六" and r["only_in_乙"][0][0] == "周七", r)
    ok("对账指出重复", "王一" in json.dumps(r.get("notes", {}), ensure_ascii=False), r)


async def t_sheets(c):
    p, d = W / "多表.xlsx", W / "目标.xlsx"
    ledger(p)
    template(d)
    r = await c("copy_sheet", path=p, sheet="汇总", new_name="来自台账", to_path=d)
    ok("跨文件复制并指出外部链接", "new_external_links" in r and r["sheets"][-1] == "来自台账", r)
    r = await c("copy_sheet", path=p, sheet="支出", new_name="支出备份")
    ok("同文件复制", r.get("check") == "复制后的内容和原表一致" and r["sheets"][-1] == "支出备份", r)
    r = await c("delete_sheet", path=p, sheet="支出")
    ok("被引用的表不直接删", "ERR" in r and "汇总" in r["ERR"], r)
    r = await c("rename_sheet", path=p, sheet="支出", new_name="支出（新）")
    r2 = await c("read_range", path=p, sheet="汇总", range="A1:B5", formulas=True)
    ok("改名后引用跟着变", "支出（新）" in json.dumps(r2, ensure_ascii=False) and "ERR" not in r, r2)
    r = await c("add_sheet", path=p, name="新表")
    ok("新表加在最后", r["sheets"][-1] == "新表", r)
    r = await c("format_range", path=p, sheet="新表", range="A1:C1", fill="#FFFF00", bold=True, borders=True, merge=True)
    ok("设格式", "ERR" not in r, r)
    r = await c("read_range", path=p, sheet="没有这张", range="A1")
    ok("表名写错会列出有哪些", "支出备份" in r.get("ERR", ""), r)
    r = await c("insert_columns", path=p, sheet="支出（新）", before="G")
    ok("插入列", "ERR" not in r and "new_errors" not in r, r)
    r = await c("read_range", path=p, sheet="支出（新）", range="A2:H8", max_cells=16)
    ok("没读完会说", "A4:H8" in r.get("truncated", ""), r)


async def t_locked(c):
    p = W / "带密码.xls"
    import win32com.client
    app = win32com.client.DispatchEx("KET.Application")
    try:
        app.DisplayAlerts = False
        for name, fmt in (("带密码.xls", 56), ("带密码.xlsx", 51)):
            wb = app.Workbooks.Add()
            wb.SaveAs(str(W / name), fmt, "123")
            wb.Close(False)
        for name in ("带密码.xls", "带密码.xlsx"):
            t = time.time()
            r = await c("open_book", path=W / name)
            ok(f"{name} 立刻说明原因", "密码" in r.get("ERR", "") and time.time() - t < 10, r)
        salary(W / "开着.xlsx")
        app.Workbooks.Open(str(W / "开着.xlsx"))
        r = await c("open_book", path=W / "开着.xlsx")
        ok("别处开着的文件会提醒", "占用" in r.get("ERR", ""), r)
        r = await c("open_book", path=W / "开着.xlsx", read_only=True)
        ok("开着时可以只读", "ERR" not in r, r)
        r = await c("fill_cells", path=W / "开着.xlsx", sheet="工资", cells={"A2": "x"})
        ok("只读时不能改", "只读" in r.get("ERR", ""), r)
        ok("没碰别的 WPS 窗口", app.Workbooks.Count == 1 and app.Workbooks(1).Name == "开着.xlsx")
    finally:
        app.Quit()
    r = await c("open_book", path=p.with_name("x.csv"))
    ok("CSV 不直接打开", "import_csv" in r.get("ERR", ""), r)
    r = await c("open_book", path="预算.xlsx")
    ok("要求完整路径", "完整路径" in r.get("ERR", ""), r)


async def main():
    only = sys.argv[1:]
    before = et_pids()
    server = StdioServerParameters(command=sys.executable, args=["-m", "wps_table_mcp"], cwd=str(Path(__file__).parents[1]))
    async with stdio_client(server) as (r, w), ClientSession(r, w) as s:
        await s.initialize()
        for t in (t_insert, t_template, t_sort, t_csv, t_reconcile, t_sheets, t_locked):
            if only and t.__name__ not in only:
                continue
            print(t.__name__, flush=True)
            t0 = time.time()
            try:
                await t(Client(s))
            except Exception:
                ok(t.__name__ + " 没跑完", False, traceback.format_exc(limit=-3))
            print(f"  {time.time() - t0:.1f} 秒")
    for _ in range(20):
        if not (left := et_pids() - before):
            break
        time.sleep(0.5)
    ok("退出后没有残留 WPS", not left, left)
    print(f"\n通过 {len(PASS)}，没过 {len(FAIL)}：{FAIL}")
    shutil.rmtree(W, ignore_errors=True)
    return bool(FAIL)


sys.exit(asyncio.run(main()))
