"""单元格的值：WPS 与 JSON 之间的转换，以及数字、日期、编号的识别。不依赖 WPS。"""

import re
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation

ERRORS = {
    -2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?", -2146826288: "#NULL!",
    -2146826252: "#NUM!", -2146826265: "#REF!", -2146826273: "#VALUE!", -2146826243: "#SPILL!",
    -2146826238: "#CALC!",
}
EPOCH = datetime(1899, 12, 30)
MAC = 1462  # 苹果电脑做的表格常用「1904 日期系统」，同一天的序号小 1462
shift = 0  # 正在处理的那个文件要减多少，打开时设
MAX_EXACT = 10**15
ID_TITLE = re.compile(r"[学工编单证账帐卡]号|号码|电话|手机|代码|编码|班级|身份证")


class TableError(Exception):
    """能直接讲给用户听的错误。"""


def col_name(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(s: str) -> int:
    n = 0
    for ch in s.upper():
        n = n * 26 + ord(ch) - 64
    return n


def a1(r: int, c: int) -> str:
    return f"{col_name(c)}{r}"


def parse_range(text: str, last_row: int, last_col: int) -> tuple[int, int, int, int]:
    """'B2:D9'、'B2'、'C:C'、'3:5' → (行1, 列1, 行2, 列2)。整行整列只取到已用区域。"""
    t = text.strip().replace("$", "").upper()
    if m := re.fullmatch(r"([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?", t):
        c1, r1 = col_index(m[1]), int(m[2])
        c2, r2 = (col_index(m[3]), int(m[4])) if m[3] else (c1, r1)
    elif m := re.fullmatch(r"([A-Z]{1,3}):([A-Z]{1,3})", t):
        c1, r1, c2, r2 = col_index(m[1]), 1, col_index(m[2]), max(last_row, 1)
    elif m := re.fullmatch(r"(\d+):(\d+)", t):
        c1, r1, c2, r2 = 1, int(m[1]), max(last_col, 1), int(m[2])
    else:
        raise TableError(f"看不懂的区域：{text}。请写成 A1:D20 这样，表名放在 sheet 参数里。")
    r1, r2, c1, c2 = min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)
    if r1 < 1 or r2 > 1048576 or c2 > 16384:
        raise TableError(f"区域超出表格范围：{text}")
    return r1, c1, r2, c2


def looks_like_id(text: str) -> bool:
    """学号、证件号、卡号：开头有 0，或超过 15 位。这类只能按文字存。"""
    t = text.strip()
    return t.isascii() and t.isdigit() and len(t) > 1 and (t[0] == "0" or len(t) > 15)


def is_id_column(titles, texts) -> bool:
    """整列看是不是编号：标题像编号，或列里有 01、手机号、12 位以上的号码。"""
    return any(isinstance(t, str) and ID_TITLE.search(t) for t in titles) or any(
        looks_like_id(x) or re.fullmatch(r"1[3-9]\d{9}|\d{12,}", x.strip()) for x in texts)


def parse_number(text: str) -> tuple[Decimal, bool] | None:
    """把 1,234.50、￥5、12%、(100) 认成数字，返回 (数值, 是否百分比)。编号、1E5、3-1 不算数字。"""
    t = unicodedata.normalize("NFKC", text).strip().replace("−", "-")
    if not t or looks_like_id(t):
        return None
    m = re.fullmatch(r"(\()?([+-])?\s*[¥$]?\s*([+-])?(\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?\s*(元)?(%)?(\))?", t)
    if not m or bool(m[1]) != bool(m[8]) or (m[2] and m[3]) or (m[6] and m[7]):
        return None
    whole = m[4].replace(",", "")
    if len(whole) > 15 or (len(whole) > 1 and whole[0] == "0"):
        return None
    try:
        n = Decimal(whole + (m[5] or ""))
    except InvalidOperation:
        return None
    if m[1] or "-" in (m[2], m[3]):
        n = -n
    return (n / 100, True) if m[7] else (n, False)


def parse_date(text: str) -> datetime | None:
    """只认带年份的完整日期；'3-1' 这种班级号不会被当成日期。"""
    t = unicodedata.normalize("NFKC", text).strip()
    m = re.fullmatch(r"(\d{4})(?:-(\d{1,2})-(\d{1,2})|/(\d{1,2})/(\d{1,2})|年(\d{1,2})月(\d{1,2})日)"
                     r"(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?", t)
    if not m:
        return None
    mo, d = next((int(m[i]), int(m[i + 1])) for i in (2, 4, 6) if m[i])
    try:
        return datetime(int(m[1]), mo, d, int(m[8] or 0), int(m[9] or 0), int(m[10] or 0))
    except ValueError:
        return None


def serial(d: datetime) -> float:
    """普通（1900）日期系统的序号，不管手上正开着哪个文件。"""
    delta = d - EPOCH
    s = delta.days + delta.seconds / 86400
    if s < 61:
        raise TableError(f"日期太早，表格里存不准：{d:%Y-%m-%d}")
    return s


def to_serial(d: datetime) -> float:
    """写进正在处理的那个文件用的序号。"""
    return serial(d) - shift


def use_dates(mac: bool):
    global shift
    shift = MAC if mac else 0


def from_wps(raw, shown=None):
    """raw 是 Value2，shown 是 Value（只用来判断是不是日期）。"""
    if raw is None or isinstance(raw, (bool, str)):
        return raw
    if type(raw) is int:
        return ERRORS.get(raw, raw)
    if isinstance(shown, datetime) and raw >= 0:
        d = EPOCH + timedelta(seconds=round(raw * 86400))
        if raw >= 1 and abs((datetime(shown.year, shown.month, shown.day) - d).days - MAC) <= 1:
            d += timedelta(days=MAC)
        if raw < 1:
            return f"{d:%H:%M:%S}"
        return f"{d:%Y-%m-%d}" if d.time() == datetime.min.time() else f"{d:%Y-%m-%d %H:%M:%S}"
    x = float(f"{raw:.15g}")
    return int(x) if x.is_integer() and abs(x) < MAX_EXACT else x


def is_error(raw) -> bool:
    return type(raw) is int and raw in ERRORS


def dec(x) -> Decimal:
    return Decimal(f"{x:.15g}") if isinstance(x, float) else Decimal(x)


def plain(x: Decimal):
    f = float(x)
    return int(f) if f.is_integer() and abs(f) < MAX_EXACT else f


class Cell:
    """要写进去的一格。kind: num / text / date / formula / bool"""

    __slots__ = ("kind", "value")

    def __init__(self, kind, value):
        self.kind, self.value = kind, value

    def native(self):
        return "'" + self.value if self.kind == "text" else self.value


def to_cell(v, where: str, notes: list[str]) -> Cell | None:
    """JSON → 要写的内容；None 表示这一格不动。"""
    if v is None:
        return None
    if isinstance(v, bool):
        return Cell("bool", v)
    if isinstance(v, (int, float)):
        if v != v or v in (float("inf"), float("-inf")):
            raise TableError(f"{where} 不是有效数字")
        if abs(v) >= MAX_EXACT:
            raise TableError(f"{where} 的数字超过 15 位，按数字存会丢尾数。证件号、卡号请加引号按文字传。")
        return Cell("num", float(v))
    if isinstance(v, dict):
        if set(v) == {"formula"} and isinstance(v["formula"], str) and v["formula"].strip("= \t"):
            return Cell("formula", "=" + v["formula"].strip().lstrip("="))
        if set(v) == {"date"} and isinstance(v["date"], str) and (d := parse_date(v["date"])):
            return Cell("date", to_serial(d))
        raise TableError(f'{where} 看不懂：{v}。公式写 {{"formula": "=SUM(A1:A3)"}}，日期写 {{"date": "2026-12-29"}}。')
    if isinstance(v, str):
        if len(v) > 32767:
            raise TableError(f"{where} 超过一格能放的 32767 个字")
        if v.startswith("="):
            notes.append(f'{where} 以 = 开头，已按文字写入；要写公式请用 {{"formula": "..."}}')
        return Cell("text", v)
    raise TableError(f"{where} 的类型不支持：{type(v).__name__}")


def today() -> str:
    return f"{date.today():%Y%m%d}"
