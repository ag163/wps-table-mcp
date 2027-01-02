# wps-table-mcp：专门处理表格的 MCP

> 本项目根据 [ELDment/wps-mcp](https://github.com/ELDment/wps-mcp)（作者 ELDment，AGPL-3.0）二次开发。
> 沿用了它“通过 WPS 的 COM 接口，让 AI 直接操作 WPS”的思路，去掉文字和演示部分，专做表格；表格部分的代码重新编写，并加了防改错、改完自动核对等功能。感谢原作者。

让 AI 用电脑里的 WPS 看表、改表、填表、查找、筛选、导入流水、对账，做图表、透视表、自动标色、超级表，限制格子能填什么，给区域起名，出页面预览图。它自己开一个看不见的 WPS，不碰你正开着的窗口。

## 需要什么

- Windows，装了 WPS Office（家用免费版即可）
- [uv](https://docs.astral.sh/uv/)（没有就运行下面第 1 步）
- 第一次安装要联网下载依赖，之后不用。处理表格时不联网

## 安装

下载本仓库（Code → Download ZIP），解压后把文件夹改名放到 `C:\tools\wps-table-mcp`（放别处也行，命令里的路径跟着改），在 PowerShell 里依次运行：

1. 装 uv（已有就跳过，装完重开 PowerShell）

```powershell
winget install --id astral-sh.uv -e
```

2. 下载依赖（以后换了新版文件夹，也要再运行一次）

```powershell
uv sync --directory C:\tools\wps-table-mcp
```

3. 登记到你用的 AI 工具：在它的 MCP 配置里加上

```json
{
  "mcpServers": {
    "wps-table": {
      "command": "uv",
      "args": ["run", "--directory", "C:\\tools\\wps-table-mcp", "python", "-m", "wps_table_mcp"]
    }
  }
}
```

4. 重启 AI 工具，在它的 MCP 列表里看到 `wps-table` 已连接就好了

如果原来装了 wps-mcp，建议停用，免得 AI 用错工具。

## 建议写进 AI 工具的规则文件

```
- 看表、改表、填表、导入流水、对账，一律用 wps-table 的工具，不要写 Python 脚本改表。
- 默认另存新文件。我说“直接改原文件”时才覆盖。
```

## 它会守住的规矩

- 每次都要写明文件和工作表，不会写错地方
- 默认另存新文件；要改原文件时先自动备份
- 学号、证件号、卡号、班级 3-1 不会变成日期或科学计数
- 合计上面加行：格式、公式、滚动余额、合计范围都跟上，并列出改了哪些公式
- 有隐藏行、合并单元格、合计行、滚动余额时，不硬排序，先说明原因
- 盖掉公式、删掉被引用的内容、下拉选项填错，都会提醒
- 改错了能退回一步（最多 20 步），前面改对的不会丢；做到一半出错会自动退回。为此每步之前会在电脑的临时文件夹里留一份存档，关掉文件就删
- 一张工作表里有几块表、表头有两三层时，会分别认出来告诉 AI，免得看错列；样子太特别认不准时，当成一块表
- 导入后逐格核对，合计对不上就报错
- 图表、透视表遇到合计行会拒绝，免得重复算；透视表结果会另外算一遍核对
- 自动标色设完逐格核对位置
- 正在筛选时照样能改：WPS 对一整块写入、清空、删行会漏掉藏起来的行，这里会分段处理
- 透视表、数组公式挡着时，WPS 会假装插入成功，这里会拒绝，不会把新内容盖到老数据上
- 超过 65536 行的表不让存成 .xls，免得多出来的行丢掉
- 不让直接往透视表里写数（WPS 不拦，写进去统计结果就是假的）
- 调整超级表大小时，表外面的合计公式不会被 WPS 悄悄改范围

## 做不到的

- 有打开密码的文件：先在 WPS 里去掉密码
- 你在 WPS 里正开着的文件：只能看，要改请先关掉
- 透视表不会自己跟着数据变，要刷新；两层表头的表要先整理成一行标题才能做透视表
- 图表能改类型、标题、图例、数据、位置和大小；单根柱子的颜色、字体要在 WPS 里调。饼图换成柱形图这类要重画，单独调过的颜色会丢
- 改透视表的布局是在原位置重建，手工展开、筛选会还原；连着透视图的要先删掉图
- 筛选后自己再手工改筛选条件，WPS 可能把紧挨着的合计行也藏掉，取消筛选就回来
- 数组公式：加行后不会自动扩大，会列出来
- 预览图是按打印的样子出的，一次一页
- 十万行的表能处理，但导入、排序这类操作要等十几到二十几秒
- 只能用在 Windows + WPS 上

## 自测

```powershell
uv run --directory C:\tools\wps-table-mcp --group test python tests/test_finance.py
```

```powershell
uv run --directory C:\tools\wps-table-mcp --group test python tests/test_edge.py
```

```powershell
uv run --directory C:\tools\wps-table-mcp --group test python tests/test_visual.py
```

```powershell
uv run --directory C:\tools\wps-table-mcp --group test python tests/test_more.py
```

下面两个是大数据量和随机乱测，各要几分钟；后面的数字换一个，就换一批随机内容

```powershell
uv run --directory C:\tools\wps-table-mcp --group test python tests/test_big.py
```

```powershell
uv run --directory C:\tools\wps-table-mcp --group test python tests/test_fuzz.py 1
```

## 来源和许可证

- 原项目：[ELDment/wps-mcp](https://github.com/ELDment/wps-mcp)，作者 ELDment，许可证 AGPL-3.0-only
- 本项目：由 [ag163](https://github.com/ag163) 于 2026 年 12 月二次开发，同样以 [AGPL-3.0-only](LICENSE) 发布
- 本项目和金山办公（WPS）、原作者都没有隶属关系；出了问题请在本仓库提，不要去打扰原作者
- 不提供任何担保。处理重要表格前请自己留一份备份

## 友情链接

- [LINUX DO](https://linux.do/)：本项目认可 LINUX DO 社区
