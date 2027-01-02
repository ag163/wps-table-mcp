"""MCP 入口。"""

from contextlib import asynccontextmanager

from mcp.server.fastmcp import FastMCP
from mcp.types import ToolAnnotations

from . import data, edit, structure, view, visual  # noqa: F401  导入时登记工具
from .registry import TOOLS, engine

GUIDE = """用本机 WPS 处理表格（.xlsx .xls .xlsm .et .csv）。只要是看表、改表、填表、对账，就用这里的工具，不要另写脚本。
顺序：open_book → inspect_sheet → 改 → 看返回里的核对结果 → save_book → close_book。
1. 改动先在后台的 WPS 里，save_book 之后才写进文件。默认另存新文件；用户明确要改原文件才用 overwrite_original。
2. 编号、身份证号、卡号、班级 3-1 用带引号的文字传，不要当数字传。
3. 返回里有 new_errors、mismatch、notes、not_counted、not_including_new、kept_as_text 时，要告诉用户。
4. 工具拒绝时，先看原因；需要 unhide、overwrite_formulas、clear_formulas、force 时先问用户。
5. 合计、小计写公式，不要写算好的数。
6. 有透视表的文件，改完数据要先 refresh_pivots 再保存。
7. 要打印、改了版式、做了图表时，用 preview_page 看一眼页面。
8. 改错了用 undo 退回上一步，不要关掉重来，也不要反着改回去。
9. inspect_sheet 里有 other_tables 时，一张工作表里不止一块表：range 只写要处理的那一块。
10. 图表、透视表、超级表、标色规则要调整时，用 change_chart、change_pivot、change_table、highlight(replace=…) 改原来的，不要删了重做。
11. 同一张表要改好几处时，合成一次 fill_cells 或 write_range，连续加几行用一次 insert_rows 带上 rows，不要一格一格、一行一行地调：每调一次都要存一份档。"""


@asynccontextmanager
async def lifespan(_):
    try:
        yield {}
    finally:
        engine.shutdown()


mcp = FastMCP("wps-table", instructions=GUIDE, lifespan=lifespan, log_level="WARNING")
for fn, kind in TOOLS:
    mcp.add_tool(fn, structured_output=False, annotations=ToolAnnotations(
        readOnlyHint=kind == "read", destructiveHint=fn.__name__ in ("delete_rows", "delete_columns", "delete_sheet"), openWorldHint=False))


def main():
    mcp.run()
