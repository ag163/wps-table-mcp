"""单独的后台 WPS：不碰用户正开着的窗口；服务退出时自动关掉，不留残留进程。"""

import asyncio
import os
import queue
import shutil
import tempfile
import threading
import time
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
KEEP = "wps-table-mcp-存档-"
STEPS = 20  # 最多能退几步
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
    steps: list = field(default_factory=list)  # 每步改动之前的存档，用来退回
    slow: bool = False  # 表太大，存一次要很久，不再留存档
    loose: tuple | None = None  # 退回以后，WPS 里开着的是存档；这里记着原文件当时的大小和时间

    @property
    def macros(self) -> bool:
        """.xlsx 里放不了宏，可 WPS 对个别 .xlsx 也会说有。"""
        return bool(self.wb.HasVBProject) and not self.path.lower().endswith(".xlsx")


@dataclass
class Step:
    what: str
    file: str | None  # None：这一步其实什么都没改
    dirty: bool


@dataclass
class Session:
    jobs: queue.Queue = field(default_factory=queue.Queue)
    books: dict[str, Book] = field(default_factory=dict)
    app: object = None
    pid: int = 0
    job_handle: object = None
    process: object = None
    folder: str | None = None  # 放存档的临时文件夹
    count: int = 0


def stamp(path: str) -> tuple | None:
    try:
        st = os.stat(path)
    except FileNotFoundError:
        return None
    return st.st_size, st.st_mtime_ns


def sweep():
    """上次被强行结束、没来得及删的存档文件夹，清掉。"""
    import pywintypes
    import win32api
    import win32con
    import win32event
    import win32process
    for p in Path(tempfile.gettempdir()).glob(f"{KEEP}*-*"):
        pid = p.name[len(KEEP):].split("-")[0]
        if not pid.isdigit() or int(pid) == os.getpid():
            continue
        try:
            h = win32api.OpenProcess(win32con.PROCESS_QUERY_LIMITED_INFORMATION | win32con.SYNCHRONIZE, False, int(pid))
        except pywintypes.error as e:
            gone = e.winerror == 87  # 没有这个进程了
        else:
            # 已经结束、只是启动它的程序还没放手；或者编号被后来的别的程序用了
            gone = win32event.WaitForSingleObject(h, 0) == 0 or win32process.GetProcessTimes(h)["CreationTime"].timestamp() > p.stat().st_ctime + 2
            win32api.CloseHandle(h)
        if gone:
            shutil.rmtree(p, ignore_errors=True)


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
            fut, fn, what = item
            if not fut.set_running_or_notify_cancel():
                continue
            ctx = Ctx(self, s, what)
            try:
                try:
                    result = fn(ctx)
                finally:
                    ctx.resume()
            except BaseException as e:  # 原样交回给调用方
                e.changing, e.undone = ctx.changing, ctx.recover() if ctx.changing else False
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
        if s and s.folder:
            shutil.rmtree(s.folder, ignore_errors=True)
        if s:
            s.jobs.put(None)
        return [b.path for b in s.books.values() if b.dirty] if s else []

    async def run(self, fn, timeout: float = 90, what: str = ""):
        import pywintypes

        def after(e):
            if not e.changing:
                return ""
            return " 这一步已经退回，前面的改动都还在。" if e.undone else " 这一步可能只做了一半，原文件没动，请 close_book(discard=true) 后重来。"
        async with self.lock:
            if self.session is None:
                self.session = self._start()
            fut: Future = Future()
            self.session.jobs.put((fut, fn, what))
            try:
                return await asyncio.wait_for(asyncio.wrap_future(fut), timeout)
            except asyncio.TimeoutError:
                lost = self._kill()
                tail = "没保存的改动已丢失：" + "、".join(lost) if lost else "没有丢失未保存的改动。"
                raise TableError(f"WPS 超过 {timeout:.0f} 秒没有反应，已关掉后台 WPS，原文件没动。{tail}") from None
            except TableError as e:
                if tail := after(e) if hasattr(e, "changing") else "":
                    raise TableError(f"{e}{tail}") from None
                raise
            except pywintypes.com_error as e:
                if e.hresult in DEAD:
                    lost = self._kill()
                    raise TableError("后台 WPS 意外退出，下次操作会重新启动。" + ("没保存的改动已丢失：" + "、".join(lost) if lost else "")) from None
                if not self._alive():
                    lost = self._kill()
                    raise TableError("后台 WPS 意外退出，下次操作会重新启动。" + ("没保存的改动已丢失：" + "、".join(lost) if lost else "")) from None
                detail = (e.excepinfo and e.excepinfo[2]) or e.strerror or ""
                raise TableError(f"WPS 拒绝了这个操作：{detail.strip()}（代码 {e.excepinfo[5] if e.excepinfo else e.hresult}）。{after(e)}") from None

    def _alive(self) -> bool:
        import win32event
        s = self.session
        return not (s and s.process) or win32event.WaitForSingleObject(s.process, 0) != 0

    def shutdown(self):
        self._kill()


class Ctx:
    """在 WPS 线程里用的操作入口。"""

    def __init__(self, engine: Engine, s: Session, what: str = ""):
        self.engine, self.s, self.what = engine, s, what
        self.changing = self.paused = False
        self.kept: dict[int, tuple[Book, Step | None]] = {}

    def begin(self, b: Book):
        """检查都通过、马上要动表格了：先留一份存档。"""
        if id(b) not in self.kept:
            self.resume()
            self.kept[id(b)] = b, self.keep(b)
        b.dirty = self.changing = True
        if self.app.Calculation == -4105:  # 改的时候先不自动重算，不然每写一格都算一遍，公式多的表会很慢
            self.app.Calculation = -4135
            self.paused = True

    def temp(self, b: Book) -> str:
        if not self.s.folder:
            self.s.folder = tempfile.mkdtemp(prefix=f"{KEEP}{os.getpid()}-")
        self.s.count += 1
        d = os.path.join(self.s.folder, str(self.s.count))
        os.mkdir(d)
        name = os.path.basename(b.path)
        return os.path.join(d, name if len(d) + len(name) < 200 else "表" + os.path.splitext(name)[1])  # 太长的路径 WPS 打不开

    def copy(self, b: Book) -> str | None:
        """把 WPS 里现在的样子存一份，不影响正开着的文件。存不了就算了，不耽误改表。"""
        import pywintypes
        try:
            self.fits_xls(b, b.path)
            p = self.temp(b)
            b.wb.SaveCopyAs(p)
        except pywintypes.com_error as e:
            if e.hresult in DEAD:
                raise
            return None
        except (TableError, OSError):
            return None
        return p if os.path.exists(p) else None

    def keep(self, b: Book) -> Step | None:
        if b.slow:
            b.steps.clear()  # 这一步不留存档了，再早的也接不上
            return None
        t = time.monotonic()
        p = self.copy(b)
        b.slow = time.monotonic() - t > 8
        if not p:
            b.steps.clear()  # 中间缺一步，再早的也不能接着退了
            return None
        b.steps.append(Step(self.what, p, b.dirty))
        self.trim(b)
        return b.steps[-1]

    def idle(self, path: str):
        """工具跑完了但什么都没改：也记一步，免得 undo 把更早的那步退掉。"""
        b = self.s.books.get(key(norm(path)))
        if b and not self.kept and not b.slow:
            b.steps.append(Step(self.what + "（没有改动）", None, b.dirty))
            self.trim(b)

    def trim(self, b: Book):
        for old in b.steps[:-STEPS]:
            if old.file:
                shutil.rmtree(os.path.dirname(old.file), ignore_errors=True)
        del b.steps[:-STEPS]

    def back(self, b: Book, step: Step):
        """换成存档里的样子。存档打不开时，换回现在的样子。"""
        import pywintypes
        now = self.copy(b)
        if not now:
            raise TableError("退回之前没能给现在的样子留底，没有动。")
        was = b.loose or stamp(b.path)
        b.wb.Close(False)
        try:
            b.wb = self.app.Workbooks.Open(step.file, 0, False, None, WRONG_PASSWORD, WRONG_PASSWORD, True)
        except pywintypes.com_error:
            b.wb, b.loose = self.app.Workbooks.Open(now, 0, False, None, WRONG_PASSWORD, WRONG_PASSWORD, True), was
            raise TableError("存档打不开，没有退回，还是原来的样子。") from None
        b.loose, b.dirty = was, step.dirty
        del b.steps[b.steps.index(step):]

    def recover(self) -> bool:
        """这一步中途出错：自动退回到动手之前。"""
        import pywintypes
        try:
            for b, step in self.kept.values():
                if not step or step not in b.steps:
                    return False
                self.back(b, step)
        except (pywintypes.com_error, TableError, AttributeError):
            return False
        return True

    def undo(self, path: str, steps: int) -> dict:
        b = self.book(path)
        if not b.steps:
            raise TableError("这个文件没有可以退回的改动。" + ("表太大，没有留存档；不要了可以 close_book(discard=true)。" if b.slow else ""))
        if steps > len(b.steps):
            raise TableError(f"最多能退 {len(b.steps)} 步：{'、'.join(s.what for s in reversed(b.steps))}")
        left = len(b.steps) - steps
        last = b.steps[left:]
        gone = [s.what for s in reversed(last)]
        if step := next((s for s in last if s.file), None):  # 前面没改动的几步，样子和它之前一样
            self.back(b, step)
        del b.steps[left:]
        return {"undone": gone, "can_undo_more": len(b.steps), "unsaved": b.dirty}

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
            sweep()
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
            if sheet in [w.Name for w in b.wb.Sheets]:
                raise TableError(f"「{sheet}」是图表页或老式宏表，不是工作表，看不了也改不了。")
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
            if b.loose:  # 退回过：WPS 里开着的是存档，要存回原来的位置
                if stamp(b.path) != b.loose:
                    raise TableError(f"退回之后，{os.path.basename(b.path)} 又被别的程序改过，没有覆盖。请用 as_path 另存。")
                try:
                    with open(b.path, "r+b"):
                        pass
                except PermissionError:
                    raise TableError(f"{os.path.basename(b.path)} 正被别的程序占用（多半是你在 WPS 里开着）。请先关掉再保存，或用 as_path 另存。") from None
            if not b.backed_up and not b.ours:
                p = Path(b.path)
                b.backed_up = str(p.with_name(f"{p.stem}.备份-{datetime.now():%Y%m%d-%H%M%S}{p.suffix}"))
                shutil.copy2(p, b.backed_up)
            if b.loose:
                b.wb.SaveAs(b.path, b.wb.FileFormat)
                b.loose = None
            else:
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
            if ext == ".xlsx" and b.macros:
                raise TableError("这个文件带宏，存成 .xlsx 会丢掉宏，请存成 .xlsm。")
            self.fits_xls(b, dst)
            old = b.path
            b.wb.SaveAs(dst, fmt)
            del self.s.books[key(old)]
            if os.path.splitext(old)[1].lower() != ext:
                b.steps.clear()  # 换了格式，以前的存档接不上
            b.path, b.read_only, b.backed_up, b.ours, b.loose = dst, False, None, True, None
            self.s.books[key(dst)] = b
            out = {"saved": dst, "original_untouched": old, "next": "后面的操作请用新路径"}
        if b.path.lower().endswith((".xlsx", ".xlsm")) and not zipfile.is_zipfile(b.path):
            raise TableError(f"保存后的文件不完整：{b.path}")
        b.dirty = False
        for s in b.steps:
            s.dirty = True  # 硬盘上的已经是新的了，再退回就又有没保存的改动
        return out

    def close(self, path: str, discard: bool) -> dict:
        p = norm(path)
        b = self.s.books.get(key(p))
        if not b:
            return {"closed": p, "note": "本来就没有打开"}
        if b.dirty and not discard:
            raise TableError("还有没保存的改动。先 save_book，或用 discard=true 放弃改动。")
        b.wb.Close(False)
        for s in b.steps:
            if s.file:
                shutil.rmtree(os.path.dirname(s.file), ignore_errors=True)
        del self.s.books[key(p)]
        return {"closed": p}
