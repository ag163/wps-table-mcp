"""读表和检查表的公用函数，都在 WPS 线程里用。"""

import re

from pywintypes import com_error

from .values import ERRORS, TableError, a1, col_index, col_name, from_wps, is_error

# 合计行：以「合计」开头，或以它收尾（后面可带冒号、括号）。「小计算器」「工作总计划」「三项合计5箱」是普通明细
_SUM = r"(?:[合总小累]\s*计|总\s*和)"
TOTAL = re.compile(rf"^\s*{_SUM}(?![算划生入])|{_SUM}\s*(?:金\s*额|数\s*额|数|人\s*数)?\s*(?:[:：(（].*)?$", re.S)
_REF = re.compile(
    r'(?P<str>"(?:[^"]|"")*")'
    r"|(?P<sheet>(?:'(?:[^']|'')+'|[^\s!'\"(),+\-*/&=<>^:;{}]+)!)?"
    r"(?<![A-Za-z0-9_.])(?P<c1>\$?[A-Z]{1,3})(?P<r1>\$?\d+)(?::(?P<c2>\$?[A-Z]{1,3})(?P<r2>\$?\d+))?(?![\w(.!])")


def box(ws, r1, c1, r2, c2):
    return ws.Range(f"{a1(r1, c1)}:{a1(r2, c2)}")


def grid(rng, attr="Value2") -> list[list]:
    try:
        v = getattr(rng, attr)
    except com_error:
        if attr != "Value":
            raise
        # 日期或货币格式的格子里放了超出范围的数，整块的 Value 都读不出来：对半拆开，只有那一格改读 Value2
        ws, r, c, n, m = rng.Worksheet, rng.Row, rng.Column, rng.Rows.Count, rng.Columns.Count
        if n > 1:
            mid = r + n // 2
            return grid(box(ws, r, c, mid - 1, c + m - 1), attr) + grid(box(ws, mid, c, r + n - 1, c + m - 1), attr)
        if m > 1:
            mid = c + m // 2
            return [grid(box(ws, r, c, r, mid - 1), attr)[0] + grid(box(ws, r, mid, r, c + m - 1), attr)[0]]
        v = rng.Value2
    return [list(row) for row in v] if isinstance(v, tuple) else [[v]]


def extent(ws) -> tuple[int, int]:
    u = ws.UsedRange
    return u.Row + u.Rows.Count - 1, u.Column + u.Columns.Count - 1


def formula_grid(ws, attr="Formula"):
    """整张表的 (值, 公式)；不是公式的格子公式记为 None。从 A1 起算。"""
    r, c = extent(ws)
    rng = box(ws, 1, 1, r, c)
    vals, fs = grid(rng), grid(rng, attr)
    for vr, fr in zip(vals, fs):
        for i, f in enumerate(fr):
            if not (isinstance(f, str) and f.startswith("=") and f != vr[i]):
                fr[i] = None
    return vals, fs


def span(ws, r1, c1, r2, c2, attr, limit=500, budget=10**9) -> list[tuple[int, int, int, int]] | None:
    """找出隐藏行 / 隐藏列 / 合并单元格，对半分着查，大表也快。"""
    out, seen, stack = [], set(), [(r1, c1, r2, c2)]
    while stack and len(out) < limit:
        if (budget := budget - 1) < 0:
            return None
        t, le, bo, ri = stack.pop()
        rng = box(ws, t, le, bo, ri)
        if attr == "merge":
            v = rng.MergeCells
        else:
            v = (rng.EntireRow if attr == "row" else rng.EntireColumn).Hidden
        if v is False:
            continue
        if attr != "merge" and v is True:
            out.append((t, le, bo, ri))
        elif t == bo and le == ri:
            m = rng.MergeArea
            k = (m.Row, m.Column, m.Row + m.Rows.Count - 1, m.Column + m.Columns.Count - 1)
            if k not in seen:
                seen.add(k)
                out.append(k)
        elif attr == "row" or (attr == "merge" and bo - t >= ri - le):
            mid = (t + bo) // 2
            stack += [(mid + 1, le, bo, ri), (t, le, mid, ri)]
        else:
            mid = (le + ri) // 2
            stack += [(t, mid + 1, bo, ri), (t, le, bo, mid)]
    return sorted(out)


def hidden_rows(ws, r1, r2) -> list[int]:
    """一次问一行太慢（每问一次约 1 毫秒），隐藏得零碎时改用 SUBTOTAL(103) 成批数：被藏起来的行数出来是 0。"""
    if r2 < r1:
        return []
    few_ = span(ws, r1, 1, r2, 1, "row", 10**9, 120)
    if few_ is not None:
        return [r for t, _, b, _ in few_ for r in range(t, b + 1)]
    width = extent(ws)[1]
    zero = []
    for top in range(r1, r2 + 1, 10000):
        n = min(10000, r2 - top + 1)
        got = ws.Evaluate(f"SUBTOTAL(103,OFFSET($A${top},ROW($1:${n})-1,0,1,{width}))")
        got = got if isinstance(got, tuple) else ((got,),)
        if len(got) != n or any(type(x[0]) not in (int, float) for x in got):  # 数不出来就老老实实一段段问
            return [r for t, _, b, _ in span(ws, r1, 1, r2, 1, "row", 10**9) for r in range(t, b + 1)]
        zero += [top + i for i, x in enumerate(got) if x[0] == 0]
    out, i = [], 0
    vals = {r1 + i: any(v is not None for v in row) for i, row in enumerate(grid(box(ws, r1, 1, r2, width)))}
    blank = [r for r in zero if not vals[r]]  # 整行空白的数出来也是 0，要单独问
    out = [r for r in zero if vals[r]]
    while i < len(blank):
        j = i
        while j + 1 < len(blank) and blank[j + 1] == blank[j] + 1:
            j += 1
        out += [r for t, _, b, _ in span(ws, blank[i], 1, blank[j], 1, "row", 10**9) for r in range(t, b + 1)]
        i = j + 1
    return sorted(out)


def whole_only(ws, r1, r2, what):
    """透视表所在的行有被筛掉的，WPS 就不让动它。"""
    if len(pieces(ws, r1, r2)) > 1:
        raise TableError(f"这张表正在筛选，{what}所在的第 {r1}-{r2} 行里有被筛掉的，WPS 不让动。请先用 filter_range 取消筛选（conditions 写 []），改完再筛。")


def pieces(ws, r1, r2) -> list[tuple[int, int]]:
    """正在筛选时，WPS 对一整块写入、清空、设格式、删行，都只动看得见的行，还不报错。
    把这几行切成一段段「全看得见」或「全藏着」的，分开动手就都有效；没在筛选时就是一整段。"""
    if not (ws.FilterMode or any(lo.ShowAutoFilter and lo.AutoFilter.FilterMode for lo in ws.ListObjects)):
        return [(r1, r2)]
    hid, out = set(hidden_rows(ws, r1, r2)), []
    for r in range(r1, r2 + 1):
        if out and (r in hid) == (r - 1 in hid):
            out[-1][1] = r
        else:
            out.append([r, r])
    if len(out) > 3000:
        raise TableError("这张表正在筛选，藏起来的行太零碎，这样改会很慢。请先用 filter_range 取消筛选（conditions 写 []），改完再筛。")
    return [tuple(x) for x in out]


def no_pivot(ws, hit, why):
    """hit(行1, 列1, 行2, 列2) 说这块区域碰到了透视表，就拒绝。"""
    for i in range(1, ws.PivotTables().Count + 1):
        pt = ws.PivotTables(i)
        t = pt.TableRange2
        if x := hit(t.Row, t.Column, t.Row + t.Rows.Count - 1, t.Column + t.Columns.Count - 1):
            raise TableError(f"{x + ' ' if isinstance(x, str) else '这块区域'}碰到了透视表 {pt.Name}（{t.Address.replace('$', '')}），{why}")


def crosses(r1, c1, r2, c2):
    return lambda t, le, bo, ri: r1 <= bo and t <= r2 and c1 <= ri and le <= c2


def runs(nums) -> list[str]:
    """[3,4,5,9] → ['3-5','9']"""
    out = []
    for n in nums:
        if out and out[-1][1] == n - 1:
            out[-1][1] = n
        else:
            out.append([n, n])
    return [str(a) if a == b else f"{a}-{b}" for a, b in out]


def addr(t) -> str:
    return a1(t[0], t[1]) if t[:2] == t[2:] else f"{a1(t[0], t[1])}:{a1(t[2], t[3])}"


def few(items, n=20):
    items = list(items)
    return items if len(items) <= n else items[:n] + [f"……共 {len(items)} 处"]


def errors(wb) -> dict[str, list[str]]:
    """每张表里的公式错误，如 {'支出': ['C5 #REF!']}"""
    out = {}
    for ws in wb.Worksheets:
        u = ws.UsedRange
        found = [f"{a1(u.Row + i, u.Column + j)} {ERRORS[v]}"
                 for i, row in enumerate(grid(u)) for j, v in enumerate(row) if is_error(v)]
        if found:
            out[ws.Name] = found
    return out


def new_errors(before, after) -> dict[str, list[str]]:
    """改动后变多的错误。行号会移动，所以按每张表每种错误的个数比。"""
    out = {}
    for name, now in after.items():
        old = [e.split()[1] for e in before.get(name, [])]
        kinds = {k for k in {e.split()[1] for e in now} if sum(e.endswith(k) for e in now) > old.count(k)}
        if kinds:
            out[name] = few(e for e in now if e.split()[1] in kinds)
    return out


def _sheet_of(m, own):
    if not m["sheet"]:
        return own
    return m["sheet"][:-1].strip("'").replace("''", "'")


def refs(formula: str, own: str):
    """公式里引用到的 (表名, 行1, 列1, 行2, 列2, 是否区域)"""
    for m in _REF.finditer(formula):
        if m["str"] or not m["c1"]:
            continue
        r1, c1 = int(m["r1"].strip("$")), col_index(m["c1"].strip("$"))
        r2, c2 = (int(m["r2"].strip("$")), col_index(m["c2"].strip("$"))) if m["r2"] else (r1, c1)
        yield _sheet_of(m, own), r1, c1, r2, c2, bool(m["r2"])


_PART = r"(?:R(?:\[-?\d+\]|\d+)?C(?:\[-?\d+\]|\d+)?|R(?:\[-?\d+\]|\d+)|C(?:\[-?\d+\]|\d+))"
_RC = re.compile(
    r'(?P<str>"(?:[^"]|"")*")'
    r"|(?P<sheet>(?:'(?:[^']|'')+'|[^\s!'\"(),+\-*/&=<>^:;{}\[\]]+)!)?"
    rf"(?<![\w.\]])(?P<ref>{_PART}(?::{_PART})?)(?![\w(.!\[])")


def moved(f, own, target, axis, edge, count, at_end=None):
    """插入前记下的公式（R1C1 写法）里，写死的行号（列号）在插入位置之后的，要跟着往后挪，如占比 =B5/B$20 里的合计那一行。
    at_end 给往新行里填的公式用：写死的区域正好停在插入位置旁边的（如 SUM(B$3:B$16)），顺便把新行包进去。"""
    num = re.compile(r"(?<=R)\d+" if axis == "row" else r"(?<=C)\d+")
    cross = re.compile(r"C.*" if axis == "row" else r"R(?:\[-?\d+\]|\d+)?")

    def sub(m):
        if m["str"] or _sheet_of(m, own) != target:
            return m[0]
        ends = m["ref"].split(":")
        at = [int(n[0]) if (n := num.search(x)) else None for x in ends]
        new = [n and (n + count if n >= edge else n) for n in at]
        if at_end is not None and len(ends) == 2 and all(re.match("R.*C", x) for x in ends):
            over = [x[0] if (x := cross.search(e)) else "" for e in ends]
            # 横着的一行（插列时是竖着的一列）不能扩成两行，和 stretch 一样
            if not (at[0] is not None and at[0] == at[1] and (axis == "col" or over[0] != over[1])):
                if at_end and at[1] == edge - 1:
                    new[1] += count
                elif not at_end and at[0] == edge:
                    new[0] = edge
        return (m["sheet"] or "") + ":".join(num.sub(str(n), x) if n else x for n, x in zip(new, ends))
    return _RC.sub(sub, f)


def stretch(formula, own, target, axis, edge, count, at_end, home=None):
    """区域正好停在插入位置旁边时，把新行（列）包进去。home 是公式自己所在的行（列）。"""
    lo, hi = ("r1", "r2") if axis == "row" else ("c1", "c2")

    def num(s):
        s = s.strip("$")
        return int(s) if axis == "row" else col_index(s)

    def put(s, n):
        return ("$" if s.startswith("$") else "") + (str(n) if axis == "row" else col_name(n))

    def sub(m):
        if m["str"] or not m["r2"] or _sheet_of(m, own) != target:
            return m[0]
        a, b = num(m[lo]), num(m[hi])
        # SUM(B2:B9) 是竖着加的，插列时不能扩成两列；B5:F5 是横着的一行（合计、标题、图表的系列），插行时也不能扩成两行
        r1, r2, c1, c2 = m["r1"].strip("$"), m["r2"].strip("$"), m["c1"].strip("$"), m["c2"].strip("$")
        if a == b and (axis == "col" or (r1 == r2 and c1 != c2)):
            return m[0]
        # 累计公式 SUM($C$3:C8) 停在自己这一行，不能往后伸；带 $ 的那一头是固定起点，要跟着伸
        edge_ref = m[hi if at_end else lo]
        if home == num(edge_ref) and not edge_ref.startswith("$"):
            return m[0]
        parts = {k: m[k] for k in ("c1", "r1", "c2", "r2")}
        if at_end and b == edge - 1:
            parts[hi] = put(m[hi], b + count)
        elif not at_end and a == edge + count:
            parts[lo] = put(m[lo], edge)
        else:
            return m[0]
        return f"{m['sheet'] or ''}{parts['c1']}{parts['r1']}:{parts['c2']}{parts['r2']}"

    return _REF.sub(sub, formula)


def check_name(wb, name: str):
    if not name or len(name) > 31 or re.search(r"[\\/?*\[\]:]", name) or name[0] == "'" or name[-1] == "'":
        raise TableError(f"工作表名不合规：{name}（最多 31 个字，不能有 \\ / ? * [ ] :）")
    if name.lower() in [w.Name.lower() for w in wb.Sheets]:
        raise TableError(f"已经有叫「{name}」的工作表")


def titles(ws, row, c1, c2) -> list:
    """标题行的文字。两层表头里竖着合并的标题（如「姓名」占两行），也能取到。"""
    out = grid(box(ws, row, c1, row, c2))[0]
    for t, le, bo, ri in span(ws, row, c1, row, c2, "merge", 500):
        if t < row and le == ri and out[le - c1] is None:
            out[le - c1] = ws.Range(a1(t, le)).Value2
    return out


def column_of(text, header: list, c1: int, c2: int) -> int:
    """列可以写列标题，也可以写列字母。"""
    t = re.sub(r"\s", "", str(text))
    names = [re.sub(r"\s", "", str(from_wps(h))) if h is not None else "" for h in header]
    if (n := names.count(t)) == 1:
        return c1 + names.index(t)
    if n > 1:
        raise TableError(f"有 {n} 列都叫「{t}」，请改用列字母")
    if re.fullmatch(r"[A-Za-z]{1,3}", t) and c1 <= col_index(t) <= c2:
        return col_index(t)
    raise TableError(f"找不到「{t}」这一列。可选：{'、'.join(n for n in names if n)}")
