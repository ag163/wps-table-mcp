"""认清一张工作表的样子：里面有几块表、各在哪儿、表头是一层还是几层。认不准的不硬分，当成一块表。"""

import re
from dataclasses import dataclass, field

from .grid import TOTAL, span
from .values import parse_number

INFO = re.compile(r"[^（(]{1,8}[:：]")  # 「单位：某某」「日期：…」这种说明，不是标题


@dataclass
class Part:
    """一块表，行列都从 0 数。head 是表头最下面一层。"""
    top: int
    left: int
    bottom: int
    right: int
    head: int
    title: str | None = None
    first: int = -1  # 表头最上面一层
    groups: dict[int, str] = field(default_factory=dict)  # 上层表头里管着这一列的大标题
    names: dict[int, str] = field(default_factory=dict)  # 下层空着时，用上层的字当标题


class Sheet:
    def __init__(self, vals, formulas, wide=()):
        self.v, self.f = vals, formulas
        self.wide = {(t - 1, le - 1): ri - le + 1 for t, le, bo, ri in wide}  # 横着合并的格子占几列

    def full(self, r, c):
        v = self.v[r][c]
        return v is not None and v != ""

    def text(self, r, c):
        v = self.v[r][c]
        return isinstance(v, str) and bool(v.strip()) and not self.f[r][c]

    def cells(self, r, c1, c2):
        row = self.v[r]
        return [c for c in range(c1, c2 + 1) if row[c] is not None and row[c] != ""]

    def below(self, r, r2, c1, c2):
        """紧挨着下面几行里，哪些列是数（或公式），哪些列是字。"""
        nums, words = set(), set()
        for k in range(r + 1, min(r + 12, r2) + 1):
            cs = self.cells(k, c1, c2)
            if not cs:
                break
            for c in cs:
                (words if self.text(k, c) else nums).add(c)
        return nums, words

    def is_head(self, r, r2, c1, c2):
        """像不像标题行：全是字，下面有数，而且有数的列都有标题。"""
        cs = self.cells(r, c1, c2)
        if len(cs) < 2 or not all(self.text(r, c) for c in cs) or TOTAL.search(self.v[r][cs[0]]) or any(parse_number(self.v[r][c]) for c in cs):
            return False
        nums, words = self.below(r, r2, c1, c2)
        return bool(nums and words) and any(self.text(r, c) for c in nums) and all(self.text(r, c) or self.text(r + 1, c) for c in nums)

    def widest(self, r1, r2, c1, c2):
        """字最多的那一行当标题行；横着合并的按占几列算，整行只有一格的是大标题，不算。"""
        words = [[c for c in range(c1, c2 + 1) if self.text(r, c)] for r in range(r1, min(r1 + 20, r2 + 1))]
        width = [sum(self.wide.get((r, c), 1) for c in cs) if len(cs) > 1 else len(cs) for r, cs in enumerate(words, r1)]
        return r1 + width.index(max(width)) if any(width) else r1

    def stacked(self, r1, r2, c1, c2):
        """一块区域里从上往下有几张表。"""
        count = [len(self.cells(r, c1, c2)) for r in range(r1, r2 + 1)]
        n = lambda r: count[r - r1]  # noqa: E731
        heads = [r for r in range(r1, r2) if n(r) > 1 and (r == r1 or n(r - 1) < 2) and self.is_head(r, r2, c1, c2)]
        real = lambda a, z: sum(n(r) > 1 for r in range(a, z)) > 1  # noqa: E731  至少两行有内容才算表
        if not heads or real(r1, heads[0]):
            heads.insert(0, self.widest(r1, heads[0] - 1 if heads else r2, c1, c2))
        row = lambda r: [self.v[r][c] for c in range(c1, c2 + 1)]  # noqa: E731
        main = row(heads[0])
        if n(heads[0]) > 1 and all(self.text(heads[0], c) for c in self.cells(heads[0], c1, c2)):  # 每段都重复一遍同样的标题
            heads = sorted(set(heads) | {r for r in range(heads[0] + 1, r2) if n(r) == n(heads[0]) and row(r) == main})
        tops, names = [], []
        for h in heads:
            t, name = h, None
            while t > r1 and h - t < 3 and n(t - 1) == 1 and (c := self.cells(t - 1, c1, c2)[0]) >= 0 and self.text(t - 1, c) and not TOTAL.search(self.v[t - 1][c]):
                t, name = t - 1, self.v[t - 1][c].strip()
            tops.append(t)
            names.append(name)
        out = []
        for i, h in enumerate(heads):
            end = tops[i + 1] - 1 if i + 1 < len(heads) else r2
            while end > h and not n(end):
                end -= 1
            out.append(Part(tops[i], c1, end, c2, h, names[i]))
        return out

    def trim(self, p):
        """左右两边整列空着的去掉。"""
        used = [c for c in range(p.left, p.right + 1) if any(self.full(r, c) for r in range(p.top, p.bottom + 1))]
        if used:
            p.left, p.right = used[0], used[-1]
        return p

    def split(self, r1, r2, c1, c2):
        used = [any(self.full(r, c) for r in range(r1, r2 + 1)) for c in range(c1, c2 + 1)]
        groups = []
        for c, u in enumerate(used, c1):
            if u and groups and groups[-1][1] == c - 1:
                groups[-1][1] = c
            elif u:
                groups.append([c, c])
        whole = lambda g: any(self.is_head(r, r2, *g) for r in range(r1, r2) if r == r1 or len(self.cells(r - 1, *g)) < 2)  # noqa: E731
        merged = []
        for g in groups:  # 隔着空列、自己又有完整标题和数据的，才算并排的另一张表
            if merged and not (whole(g) and whole(merged[-1])):
                merged[-1][1] = g[1]
            else:
                merged.append(g)
        if len(merged) > 1:
            return [p for g in merged for p in self.split(r1, r2, *g)]
        parts = self.stacked(r1, r2, c1, c2)
        if len(parts) == 1:
            return [self.trim(parts[0])]
        return [q for p in parts for q in self.again(p)]

    def again(self, p):
        """上下分开以后，每一段再看看是不是左右并排。"""
        got = self.split(p.top, p.bottom, p.left, p.right)
        return got if len(got) > 1 else [self.trim(p)]


def layers(s: Sheet, ws, p: Part):
    """表头上下还有没有别的层：看横着合并的大标题、上下合并的标题；没合并的，看是不是一行字补着另一行的空。"""
    lo, hi = max(p.top, p.head - 2), min(p.bottom, p.head + 2)
    boxes = {}
    for t, le, bo, ri in span(ws, lo + 1, p.left + 1, hi + 1, p.right + 1, "merge") or []:
        for r in range(t - 1, bo):
            for c in range(le - 1, ri):
                boxes[r, c] = (t - 1, le - 1, bo - 1, ri - 1)

    def over(u):
        """第 u 行是不是下一行的上层；是的话，返回每列归哪个大标题。"""
        low = u + 1
        cols = range(p.left, p.right + 1)
        ups, lows = [c for c in cols if s.full(u, c)], [c for c in cols if s.full(low, c)]
        tall = any(boxes.get((u, c), (0, 0, u, 0))[2] > u for c in ups)  # 有上下合并的标题，下一行就肯定还是表头，可以是 1、2、3 号这种数
        if len(ups) < 2 or not lows or not all(s.text(u, c) for c in ups) or not (tall or all(s.text(low, c) for c in lows)) or any(INFO.match(s.v[u][c].strip()) for c in ups):
            return None
        group, alone, wide = {}, 0, False
        for i, c in enumerate(ups):
            t, le, bo, ri = boxes.get((u, c), (u, c, u, c))
            if bo > u:  # 上下合并，自己就是完整的标题
                alone += 1
                continue
            end = ri
            if ri == c and (u, c + 1) not in boxes:  # 没合并：后面空着、下一行有字的都归它
                stop = ups[i + 1] if i + 1 < len(ups) else p.right + 1
                while end + 1 < stop and s.full(low, end + 1) and not s.full(u, end + 1):
                    end += 1
            kids = [k for k in range(c, end + 1) if s.full(low, k)]
            if not kids:
                alone += 1
            elif end > c:
                wide = True
                group |= {k: s.v[u][c].strip() for k in (range(c, end + 1) if ri > c else kids)}
            else:
                return None
        if not wide or any(c not in group and s.full(u, c) for c in lows) or not (alone or any(b[0] == u and b[3] > b[1] for b in boxes.values())):
            return None
        return group

    first = last = p.head
    found = []
    while last < hi and last - p.head < 2 and (g := over(last)) is not None:
        found.append(g)
        last += 1
    while first > lo and (g := over(first - 1)) is not None:
        found.insert(0, g)
        first -= 1
    p.first, p.head = first, last
    for c in range(p.left, p.right + 1):
        chain = []
        for r, g in zip(range(first, last), found):
            if c in g and g[c] not in chain:
                chain.append(g[c])
            elif s.text(r, c):
                p.names[c] = s.v[r][c].strip()
        if chain:
            p.groups[c] = "/".join(chain)


def parts(vals, formulas, ws, head: int | None = None) -> list[Part]:
    """第一块是主表（给了 head 就是标题行所在的那块）。"""
    last_r, last_c = len(vals) - 1, len(vals[0]) - 1
    s = Sheet(vals, formulas, span(ws, 1, 1, min(20, last_r + 1), last_c + 1, "merge") or [])
    out = s.split(0, last_r, 0, last_c)
    if len(out) == 1:  # 只有一块表时不缩小范围，整张表都要看
        out = [Part(0, 0, last_r, last_c, s.widest(0, last_r, 0, last_c))]
    if head is not None:
        main = next((p for p in out if p.top <= head <= p.bottom), None)
        out = [main or Part(0, 0, last_r, last_c, head)] + [p for p in out if p is not main] if main else [Part(0, 0, last_r, last_c, min(head, last_r))]
        out[0].head = min(head, last_r)
    for p in out[:20]:
        layers(s, ws, p)
    return out
