"""把「在 WPS 线程里跑的函数」登记成 MCP 工具。"""

import functools
import inspect
import json
from typing import Annotated, Any

from mcp.server.fastmcp import Image
from pydantic import Field

from .engine import Engine

engine = Engine()
TOOLS = []

Path_ = Annotated[str, Field(description="表格文件的完整路径")]
Sheet = Annotated[str, Field(description="工作表名，必须写明")]
Rng = Annotated[str, Field(description="区域，如 A1:H30")]
Row = list[Any]


def tool(kind: str = "read", timeout: float = 120):
    """kind: read 只看 / write 改内存里的表 / save 写到硬盘"""
    def deco(fn):
        @functools.wraps(fn)
        async def run(**kw):
            result = await engine.run(lambda ctx: fn(ctx, **kw), timeout)
            png = result.pop("png", None)
            text = json.dumps(result, ensure_ascii=False, separators=(",", ":"), default=str)
            return [text, Image(data=png, format="png")] if png else text

        sig = inspect.signature(fn)
        run.__signature__ = sig.replace(parameters=list(sig.parameters.values())[1:], return_annotation=str)
        del run.__wrapped__
        TOOLS.append((run, kind))
        return fn
    return deco
