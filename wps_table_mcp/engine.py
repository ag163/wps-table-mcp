"""单独的后台 WPS：不碰用户正开着的窗口；服务退出时自动关掉，不留残留进程。"""

import asyncio
import os
import queue
import shutil
import threading
import zipfile
from concurrent.futures import Future
from contextlib import contextmanager
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from .values import TableError, use_dates

EXTS = {".xlsx": 51, ".xlsm": 52, ".xls": 56, ".et": None}
OLE = b"\xd0\xcf\x11\xe0"
WRONG_PASSWORD = "\x01wps-table-mcp"  # 让带密码的文件立刻报错，而不是弹出看不见的密码框
DEAD = {-2147023174, -2147023170, -2147417848, -2147220995}  # WPS 已退出


@dataclass
class Book:
    path: str
    wb: object
    read_only: bool
    dirty: bool = False
    ours: bool = False  # 本服务新建或另存出来的，再保存不用备份
    backed_up: str | None = None
    mac: bool = False  # 1904 日期系统


@dataclass
class Session:
    jobs: queue.Queue = field(default_factory=queue.Queue)
    books: dict[str, Book] = field(default_factory=dict)
    app: object = None
    pid: int = 0
    job_handle: object = None
    process: object = None


def norm(path: str) -> str:
    if not isinstance(path, str) or not os.path.isabs(path):
        raise TableError(f"请写文件的完整路径，例如 D:\\财务\\预算.xlsx（现在是：{path}）")
    p, tail = os.path.abspath(path), []
    head = p
    while not os.path.exists(head) and os.path.dirname(head) != head:  # 还不存在的文件，也要把上级文件夹的短名换成长名
        head, last = os.path.split(head)
        tail.insert(0, last)
    import win32api
    try:
        head = win32api.GetLongPathName(head)
    except win32api.error:
        pass  # 取不到长名就用原来的写法，路径本身没错
    return os.path.join(head, *tail)


def key(path: str) -> str:
    return os.path.normcase(path)


def is_encrypted(path: str) -> bool:
    """有打开密码的表：xlsx 变成 OLE 容器；xls/et 里有 FILEPASS 记录。"""
    import olefile
    if not olefile.isOleFile(path):
        return False
    with olefile.OleFileIO(path) as ole:
        if ole.exists("EncryptedPackage"):
            return True
        for name in ("Workbook", "Book"):
            if not ole.exists(name):
                continue
            data, i = ole.openstream(name).read(4096), 0
            while i + 4 <= len(data):
                kind, size = int.from_bytes(data[i:i + 2], "little"), int.from_bytes(data[i + 2:i + 4], "little")
                if kind == 0x2F:
                    return True
                if kind == 0x0A:
                    break
                i += 4 + size
    return False


class Engine:
    def __init__(self):
        self.session: Session | None = None
        self.lock = asyncio.Lock()

    # ---- 线程与进程 ----
    def _loop(self, s: Session):
        import pythoncom
        pythoncom.CoInitialize()
        while (item := s.jobs.get()) is not None:
            fut, fn = item
            if not fut.set_running_or_notify_cancel():
                continue
            ctx = Ctx(self, s)
            try:
                try:
                    result = fn(ctx)
                finally:
                    ctx.resume()
            except BaseException as e:  # 原样交回给调用方
                e.changing = ctx.changing
                fut.set_exception(e)
            else:
                fut.set_result(result)

    def _start(self) -> Session:
        s = Session()
        threading.Thread(target=self._loop, args=(s,), daemon=True, name="wps").start()
        return s

    def _kill(self):
        s, self.session = self.session, None
        if s and s.job_handle:
            import win32job
            import win32event
            win32job.TerminateJobObject(s.job_handle, 1)
            win32event.WaitForSingleObject(s.process, 10000)  # 等它真正退出，文件才解锁
        if s:
            s.jobs.put(None)
        return [b.path for b in s.books.values() if b.dirty] if s else []

    async def run(self, fn, timeout: float = 90):
        import pywintypes
        async with self.lock:
            if self.session is None:
                self.session = self._start()
            fut: Future = Future()
            self.session.jobs.put((fut, fn))
            try:
                return await asyncio.wait_for(asyncio.wrap_future(fut), timeout)
            except asyncio.TimeoutError:
                lost = self._kill()
                tail = "没保存的改动已丢失：" + "、".join(lost) if lost else "没有丢失未保存的改动。"
                raise TableError(f"WPS 超过 {timeout:.0f} 秒没有反应，已关掉后台 WPS，原文件没动。{tail}") from None
            except pywintypes.com_error as e:
                if e.hresult in DEAD:
                    lost = self._kill()
                    raise TableError("后台 WPS 意外退出，下次操作会重新启动。" + ("没保存的改动已丢失：" + "、".join(lost) if lost else "")) from None
                if not self._alive():
                    lost = self._kill()
                    raise TableError("后台 WPS 意外退出，下次操作会重新启动。" + ("没保存的改动已丢失：" + "、".join(lost) if lost else "")) from None
                detail = (e.excepinfo and e.excepinfo[2]) or e.strerror or ""
                raise TableError(f"WPS 拒绝了这个操作：{detail.strip()}（代码 {e.excepinfo[5] if e.excepinfo else e.hresult}）"
                                 + ("。这一步可能只做了一半，原文件没动，请 close_book(discard=true) 后重来。" if e.changing else "")) from None

    def _alive(self) -> bool:
        import win32event
        s = self.session
        return not (s and s.process) or win32event.WaitForSingleObject(s.process, 0) != 0

    def shutdown(self):
        self._kill()


class Ctx:
    """在 WPS 线程里用的操作入口。"""

    def __init__(self, engine: Engine, s: Session):
        self.engine, self.s = engine, s
        self.changing = self.paused = False

    def begin(self, b: Book):
        """检查都通过、马上要动表格了。"""
        b.dirty = self.changing = True
        if self.app.Calculation == -4105:  # 改的时候先不自动重算，不然每写一格都算一遍，公式多的表会很慢
            self.app.Calculation = -4135
            self.paused = True

    def resume(self):
        if self.paused and self.app.Workbooks.Count:
            self.app.Calculation = -4105
        self.paused = False

    @contextmanager
    def offscreen(self):
        """冻结窗格要求窗口有大小：临时在屏幕外显示一下，不抢焦点、不上任务栏，用完再藏起来。"""
        import win32gui
        h, side = self.app.Hwnd, 0x0010 | 0x0004  # 不激活、不改前后顺序
        win32gui.SetWindowLong(h, -20, win32gui.GetWindowLong(h, -20) | 0x80)
        win32gui.SetWindowPos(h, 0, -9000, -9000, 1600, 1000, side)
        win32gui.ShowWindow(h, 4)
        try:
            yield
        finally:
            self.app.Visible = False
            win32gui.SetWindowPos(h, 0, 0, 0, 1600, 1000, side)

    @contextmanager
    def standing(self, b: Book, ws, cell: str):
        """公式里的行号是相对选中的格子算的：先站到这一格，用完回到原处。隐藏的工作表选不了，临时显示一下。"""
        import pywintypes
        was, seen = b.wb.ActiveSheet, ws.Visible
        try:
            if seen != -1:
                ws.Visible = -1
            b.wb.Activate()
            ws.Activate()
            here = self.app.ActiveCell.Address
            ws.Range(cell).Select()
        except pywintypes.com_error:
            raise TableError(f"「{ws.Name}」是隐藏的，工作簿结构又被保护了，设不了。请先在 WPS 里取消隐藏。") from None
        try:
            yield
        finally:
            ws.Range(here).Select()
            was.Activate()
            if seen != -1:
                ws.Visible = seen

    def calc(self):
        if self.app.Calculation != -4105:
            self.app.Calculate()

    @property
    def app(self):
        s = self.s
        if s.app is None:
            import pywintypes
            import win32api
            import win32com.client
            import win32con
            import win32job
            import win32process
            try:
                app = win32com.client.DispatchEx("KET.Application")
            except pywintypes.com_error:
                raise TableError("启动不了 WPS 表格，请确认这台电脑装了 WPS Office（Windows 版）。") from None
            s.pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
            job = win32job.CreateJobObject(None, "")
            info = win32job.QueryInformationJobObject(job, win32job.JobObjectExtendedLimitInformation)
            info["BasicLimitInformation"]["LimitFlags"] = win32job.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
            win32job.SetInformationJobObject(job, win32job.JobObjectExtendedLimitInformation, info)
            if app.Workbooks.Count or app.Visible:
                raise TableError("没能启动独立的后台 WPS，为了不碰你开着的文件，已停下。")
            h = win32api.OpenProcess(win32con.PROCESS_SET_QUOTA | win32con.PROCESS_TERMINATE | win32con.SYNCHRONIZE, False, s.pid)
            win32job.AssignProcessToJobObject(job, h)
            s.job_handle, s.process = job, h
            app.DisplayAlerts = False
            app.AutomationSecurity = 3  # 不运行宏
            s.app = app
        return s.app

    def book(self, path: str, read_only: bool = False) -> Book:
        """取已打开的文件；没打开就打开。"""
        import pywintypes
        p = norm(path)
        if b := self.s.books.get(key(p)):
            use_dates(b.mac)
            return b
        ext = os.path.splitext(p)[1].lower()
        if ext in (".csv", ".tsv", ".txt"):
            raise TableError("CSV 请用 import_csv 导入，直接打开会把 3-1 变成日期。")
        if ext not in EXTS:
            raise TableError(f"不支持 {ext or '没有扩展名'} 的文件，支持 {'、'.join(EXTS)}")
        if not os.path.isfile(p):
            raise TableError(f"找不到文件：{p}")
        if is_encrypted(p):
            raise TableError(f"{os.path.basename(p)} 设了打开密码，请先在 WPS 里去掉密码。")
        with open(p, "rb") as fh:
            start = fh.read(4096)
        if not start.startswith((b"PK", OLE)):  # 财务系统常把网页或文本改名成 .xls，WPS 直接打开会弄坏长编号
            raise TableError(f"{os.path.basename(p)} 不是真正的表格文件（网页或文本改了扩展名，或者已损坏）。"
                             "系统导出的请用 import_csv 导入，编号不会变样。")
        if not read_only:
            try:
                with open(p, "r+b"):
                    pass
            except PermissionError:
                raise TableError(f"{os.path.basename(p)} 正被别的程序占用（多半是你在 WPS 里开着），或文件是只读的。请先关掉，或用 read_only=true 只读打开。") from None
        try:
            wb = self.app.Workbooks.Open(p, 0, read_only, None, WRONG_PASSWORD, WRONG_PASSWORD, True)
        except pywintypes.com_error as e:
            if e.hresult in DEAD or not self.engine._alive():
                raise
            raise TableError(f"打不开 {os.path.basename(p)}：文件可能损坏，或设了修改密码。") from None
        b = Book(p, wb, read_only, mac=bool(wb.Date1904))
        use_dates(b.mac)
        self.s.books[key(p)] = b
        return b

    def sheet(self, path: str, sheet: str, write: bool = False):
        b = self.book(path)
        names = [w.Name for w in b.wb.Worksheets]
        if sheet not in names:
            raise TableError(f"没有叫「{sheet}」的工作表。这个文件里有：{'、'.join(names)}")
        ws = b.wb.Worksheets(sheet)
        if write:
            self.writable(b)
            if ws.ProtectContents:
                raise TableError(f"「{sheet}」设了工作表保护，请先在 WPS 里撤销保护。")
        return b, ws

    def writable(self, b: Book):
        if b.read_only:
            raise TableError("这个文件是只读打开的，不能改。先另存成新文件再改，或 close_book 后重新打开。")

    def structure(self, b: Book):
        """要增删、改名工作表时用"""
        self.writable(b)
        if b.wb.ProtectStructure:
            raise TableError("这个文件的工作簿结构被保护了，不能增加、删除、改名工作表，透视表也建不了。请先在 WPS 里撤销工作簿保护（审阅 → 撤消工作簿保护）。")

    def create(self, path: str, sheet: str) -> Book:
        p = norm(path)
        if os.path.exists(p):
            raise TableError(f"文件已存在：{p}")
        fmt = EXTS.get(os.path.splitext(p)[1].lower())
        if not fmt or fmt == 52:
            raise TableError("新文件请用 .xlsx 或 .xls")
        if not os.path.isdir(os.path.dirname(p)):
            raise TableError(f"文件夹不存在：{os.path.dirname(p)}")
        wb = self.app.Workbooks.Add(-4167)
        wb.Worksheets(1).Name = sheet
        wb.SaveAs(p, fmt)
        b = Book(p, wb, False, ours=True)
        use_dates(False)
        self.s.books[key(p)] = b
        return b

    def fits_xls(self, b: Book, dst: str):
        """旧格式放不下的行列，WPS 存的时候会直接丢掉，一声不吭。"""
        if not dst.lower().endswith((".xls", ".et")):
            return
        for w in b.wb.Worksheets:
            r, c = w.UsedRange.Row + w.UsedRange.Rows.Count - 1, w.UsedRange.Column + w.UsedRange.Columns.Count - 1
            if r > 65536 and self.app.WorksheetFunction.CountA(w.Range(f"65537:{r}")) or c > 256 and self.app.WorksheetFunction.CountA(w.Range(w.Cells(1, 257), w.Cells(r, c))):
                raise TableError(f"「{w.Name}」有 {r} 行、{c} 列，.xls 最多放 65536 行、256 列，多出来的会丢。请用 as_path 存成 .xlsx。")

    def save(self, path: str, as_path: str | None, overwrite: bool) -> dict:
        b = self.book(path)
        self.app.Calculate()
        if as_path is None or key(norm(as_path)) == key(b.path):
            self.writable(b)
            if not overwrite and not b.ours:
                raise TableError("默认不覆盖原文件。请给 as_path 另存；用户明确要改原文件时才用 overwrite_original=true（会自动先备份）。")
            self.fits_xls(b, b.path)
            if not b.backed_up and not b.ours:
                p = Path(b.path)
                b.backed_up = str(p.with_name(f"{p.stem}.备份-{datetime.now():%Y%m%d-%H%M%S}{p.suffix}"))
                shutil.copy2(p, b.backed_up)
            b.wb.Save()
            out = {"saved": b.path} | ({"backup": b.backed_up} if b.backed_up else {})
        else:
            dst = norm(as_path)
            ext = os.path.splitext(dst)[1].lower()
            fmt = EXTS.get(ext)
            if not fmt:
                raise TableError("另存请用 .xlsx、.xlsm 或 .xls")
            if os.path.exists(dst):
                raise TableError(f"文件已存在，不覆盖：{dst}。请换个文件名。")
            if not os.path.isdir(os.path.dirname(dst)):
                raise TableError(f"文件夹不存在：{os.path.dirname(dst)}")
            if ext == ".xlsx" and b.wb.HasVBProject:
                raise TableError("这个文件带宏，存成 .xlsx 会丢掉宏，请存成 .xlsm。")
            self.fits_xls(b, dst)
            old = b.path
            b.wb.SaveAs(dst, fmt)
            del self.s.books[key(old)]
            b.path, b.read_only, b.backed_up, b.ours = dst, False, None, True
            self.s.books[key(dst)] = b
            out = {"saved": dst, "original_untouched": old, "next": "后面的操作请用新路径"}
        if b.path.lower().endswith((".xlsx", ".xlsm")) and not zipfile.is_zipfile(b.path):
            raise TableError(f"保存后的文件不完整：{b.path}")
        b.dirty = False
        return out

    def close(self, path: str, discard: bool) -> dict:
        p = norm(path)
        b = self.s.books.get(key(p))
        if not b:
            return {"closed": p, "note": "本来就没有打开"}
        if b.dirty and not discard:
            raise TableError("还有没保存的改动。先 save_book，或用 discard=true 放弃改动。")
        b.wb.Close(False)
        del self.s.books[key(p)]
        return {"closed": p}
