# 保存 XLSX 详解

本文档详细说明用 datraxlsx 把 DataFrame 写入 `.xlsx` 文件的完整工作流：从创建工作簿、绑定数据，到写标题、表头、数据、合计行、任意单元格，最后保存。所有写入方法都基于"样式对象"API，样式相关的细节请参阅 [格式化信息复用详解](./styles_usage.md)。

## 整体流程

一次写入的生命周期如下：

1. `ExcelWriter(filename, theme=..., start_row=..., start_col=...)` —— 创建工作簿，绑定主题与写入起点。
2. `wb.sheet(name)` —— 创建（或复用首张）工作表，返回 `Sheet`。
3. `sheet.use(df, columns=...)` —— 绑定 DataFrame（pandas 或 polars），可选重排/选取列。
4. 按需调用 `write_title` / `write_data` / `write_summary` / `write_cell`，每个方法把游标推进到下一行。
5. 保存：作为上下文管理器 `with ExcelWriter(...) as wb:` 退出时自动保存；或显式调用 `wb.save()`。

最小零配置示例：

```python
import pandas as pd

from datraxlsx import ExcelWriter

df = pd.DataFrame(
    {"产品": ["A", "B", "C"], "数量": [10, 20, 30], "金额": [100.5, 200.5, 300.5]}
)

with ExcelWriter("output.xlsx") as wb:
    ws = wb.sheet("销售")
    ws.use(df)
    ws.write_title("销售报表")
    ws.write_data()
    ws.write_summary(agg_cols=["数量", "金额"], merge_cols=["产品"])
```

不传 `theme` 时使用 `TableTheme.default()`（微软雅黑中文主题），不传 `start_row`/`start_col` 时从 A1 开始。

## ExcelWriter 详解

### 构造函数

```python
ExcelWriter(
    filename: str | Path,
    *,
    theme: TableTheme | None = None,
    start_row: int = 1,
    start_col: int = 1,
)
```

| 参数 | 类型 | 缺省 | 含义 |
| --- | --- | --- | --- |
| `filename` | `str \| pathlib.Path` | 必填 | 输出 `.xlsx` 路径 |
| `theme` | `TableTheme \| None` | `None` | 主题；`None` 时使用 `TableTheme.default()`，该主题会被之后所有 `sheet()` 创建的 sheet 继承 |
| `start_row` | `int` | `1` | 每个 sheet 内表格写入的起始行（1-based） |
| `start_col` | `int` | `1` | 每个 sheet 内表格写入的起始列（1-based） |

注意：`start_row`/`start_col` 是 writer 级别的设置，对该 writer 创建的每一个 sheet 都生效。

### `sheet(name=None, *, show_gridlines=False)`

每次调用创建一张新的工作表并返回 `Sheet` 对象。第一次调用会复用 openpyxl 默认创建的活动 sheet，之后的调用会新建 sheet。`show_gridlines` 控制是否显示网格线，默认 `False`（隐藏）。`name` 为 `None` 时保留 openpyxl 默认 sheet 名，否则把 sheet 标题设为 `name`。

多 sheet 示例：

```python
import pandas as pd

from datraxlsx import ExcelWriter

df1 = pd.DataFrame({"产品": ["A", "B"], "数量": [10, 20]})
df2 = pd.DataFrame({"产品": ["A", "B"], "数量": [5, 8]})

with ExcelWriter("multi.xlsx") as wb:
    ws1 = wb.sheet("销售")
    ws1.use(df1)
    ws1.write_title("销售")
    ws1.write_data()

    ws2 = wb.sheet("库存")
    ws2.use(df2)
    ws2.write_title("库存")
    ws2.write_data()
```

### `save()` 与上下文管理器

- `save()` 显式把工作簿写入 `filename`。
- 作为上下文管理器使用时，`__exit__` 在 **正常退出**（无异常）时自动调用 `save()`；若 `with` 块内抛出异常，则 **不会保存**。

这一点很重要：它意味着写入过程中出错不会产出一个半成品文件覆盖掉已有文件，便于安全重试。如果你需要在异常时也保留部分结果，请改用显式 `save()` 并自行处理异常。

```python
from datraxlsx import ExcelWriter

# 上下文管理器：正常退出自动保存
with ExcelWriter("a.xlsx") as wb:
    ws = wb.sheet("s")
    # ...写入...

# 显式保存
wb = ExcelWriter("b.xlsx")
ws = wb.sheet("s")
# ...写入...
wb.save()
```

## Sheet.use(df, *, columns=None)

把 DataFrame 绑定到当前 sheet，后续的 `write_title` / `write_data` / `write_summary` / `set_column_width` 都要求先调用 `use`。

- `df` 可以是 `pandas.DataFrame` 或 `polars.DataFrame`；polars 会被自动 `to_pandas()` 转换。
- `columns` 为 `None` 时使用 `df.columns` 的原始顺序；传入列表时可重排列顺序或选取列子集（列表中的名字必须存在于 df 列名中，否则后续按列索引时会报错）。

polars 示例：

```python
import polars as pl

from datraxlsx import ExcelWriter

df = pl.DataFrame(
    {"产品": ["A", "B", "C"], "数量": [10, 20, 30], "金额": [100.5, 200.5, 300.5]}
)

with ExcelWriter("polars.xlsx") as wb:
    ws = wb.sheet("销售")
    # 自动转换 polars -> pandas
    ws.use(df, columns=["产品", "金额"])  # 丢弃"数量"列，并调整顺序
    ws.write_title("销售")
    ws.write_data()
```

## Sheet.write_title

```python
write_title(
    text: str,
    *,
    crossline: int = 0,
    style: CellStyle | None = None,
    border: RowBorder | None = None,
    height: int | None = None,
)
```

| 参数 | 缺省 | 含义 |
| --- | --- | --- |
| `text` | 必填 | 标题文字 |
| `crossline` | `0` | 标题额外跨越的行数；`0` 表示单行标题，`1` 表示跨 2 行，依此类推 |
| `style` | `None` | 标题样式；`None` 时回退到 `theme.title` |
| `border` | `None` | 标题区域边框；`None` 时回退到 `theme.title_border`（默认主题下为 `None`，不画边框） |
| `height` | `None` | 标题行高（磅）；`None` 时回退到 `theme.title_height`（默认 75） |

标题始终横跨当前表格的全部列（即 `use` 绑定的列数）。`crossline > 0` 时再纵向合并多行，形成一个多行高的合并标题块。`border` 在多行区域上施加时，`top` 只作用于首行上边、`bottom` 只作用于末行下边（详见 RowBorder 的 `apply_to_range` 语义）。

调用前必须先 `use(df)`，否则抛出 `ValueError`。

单次覆盖样式示例：

```python
from openpyxl.styles import Alignment, Font

from datraxlsx import CellStyle

ws.write_title(
    "年度汇总",
    crossline=1,  # 跨 2 行
    style=CellStyle(
        font=Font(name="微软雅黑", size=18, bold=True, color="1F4E78"),
        alignment=Alignment(horizontal="center", vertical="center"),
    ),
    height=60,
)
```

## Sheet.write_data

```python
write_data(
    *,
    header_style: CellStyle | None = None,
    body_style: CellStyle | None = None,
    header_border: RowBorder | None = None,
    body_border: RowBorder | None = None,
    number_format: str | dict | None = None,
    height: int | None = None,
)
```

| 参数 | 缺省 | 含义 |
| --- | --- | --- |
| `header_style` | `None` | 表头样式；`None` 回退 `theme.header` |
| `body_style` | `None` | 数据行样式；`None` 回退 `theme.body` |
| `header_border` | `None` | 表头行边框；`None` 回退 `theme.header_border` |
| `body_border` | `None` | 数据行边框；`None` 回退 `theme.body_border` |
| `number_format` | `None` | 数字格式，字符串或字典（见下） |
| `height` | `None` | 行高；`None` 回退 `theme.row_height`（默认 33） |

写入分两步：先在当前游标位置写一行表头（列名），再逐行写数据。表头与每条数据行各自按 **单行区域** 施加边框，因此 `RowBorder` 的 `top`/`bottom` 会出现在每一行上。

### number_format

- 字符串：应用到所有列的所有数据行单元格。
- 字典：键是 **列名**（不是列字母），值是该列的格式字符串；只对出现的列生效，未出现的列不变。
- 该格式 **只作用于数据行，不作用于表头**。

按列名指定格式示例：

```python
ws.write_data(
    number_format={"金额": "#,##0.00", "比例": "0.00%"},
    header_border=RowBorder(
        top=Side(border_style="thick", color="000000"),
        bottom=Side(border_style="double", color="000000"),
    ),
)
```

### 表头边框示例

```python
from openpyxl.styles import Side

from datraxlsx import RowBorder

ws.write_data(
    header_border=RowBorder(
        top=Side(border_style="thick", color="000000"),
        bottom=Side(border_style="double", color="000000"),
    ),
)
```

表头那一行会同时画出粗顶边和双下边。

## Sheet.write_summary

```python
write_summary(
    *,
    agg_cols: list[str] | None = None,
    pass_cols: list[str] | None = None,
    agg_fun: str = "sum",
    row_name: str = "总计",
    merge_cols: list[str] | None = None,
    pass_seq: str = "--",
    style: CellStyle | None = None,
    border: RowBorder | None = None,
    number_format: str | dict | None = None,
    height: int | None = None,
)
```

| 参数 | 缺省 | 含义 |
| --- | --- | --- |
| `agg_cols` | `None` | 显式指定要聚合的列名列表 |
| `pass_cols` | `None` | 填占位符的列名列表（不参与聚合） |
| `agg_fun` | `"sum"` | pandas 聚合函数名，如 `"sum"`、`"mean"`、`"max"` |
| `row_name` | `"总计"` | 合并前导列后显示的文字 |
| `merge_cols` | `None` | 要合并的前导列名列表（必须是 `use` 绑定列的前缀） |
| `pass_seq` | `"--"` | `pass_cols` 列填入的占位字符串 |
| `style` | `None` | 合计行样式；`None` 回退 `theme.summary` |
| `border` | `None` | 合计行边框；`None` 回退 `theme.summary_border` |
| `number_format` | `None` | 数字格式，作用于本合计行，规则同 `write_data` |
| `height` | `None` | 行高；`None` 回退 `theme.row_height` |

### 聚合逻辑

对 `merge_cols` 之后（即非合并前导）的每一列，按以下优先级取值：

1. 若列在 `agg_cols` 中：`df[col].agg(agg_fun)`；
2. 否则若列在 `pass_cols` 中：填 `pass_seq`；
3. 否则若列是数值类型：自动 `df[col].agg(agg_fun)`；
4. 否则（非数值且未显式指定）：取 `df[col].iloc[0]`（首行值）。

也就是说，数值列默认就会被聚合；`pass_cols` 用于让某些数值列跳过聚合改填占位符；`agg_cols` 用于显式声明要聚合的列（对非数值列也会尝试调用 `agg_fun`，需自行确保该函数对该列有意义）。

`merge_cols` 必须是绑定列的 **前缀**（即 `self._columns[:len(merge_cols)] == merge_cols`），否则抛出 `ValueError("merge_cols must be the leading columns")`。合并后的单元格写入 `row_name`。

### 示例：带合并标签与占位列的合计行

```python
import pandas as pd

from datraxlsx import ExcelWriter

df = pd.DataFrame(
    {
        "产品": ["A", "B", "C"],
        "数量": [10, 20, 30],
        "金额": [120.5, 230.0, 310.75],
        "比例": [0.1, 0.2, 0.3],
        "备注": ["x", "y", "z"],
    }
)

with ExcelWriter("summary.xlsx") as wb:
    ws = wb.sheet("销售")
    ws.use(df)
    ws.write_title("销售")
    ws.write_data(number_format={"金额": "#,##0.00", "比例": "0.00%"})
    ws.write_summary(
        agg_cols=["数量", "金额"],          # 显式求和
        pass_cols=["比例"],                 # 比例列不汇总，填 "--"
        merge_cols=["产品"],                # 产品列合并，显示"总计"
        row_name="总计",
        pass_seq="--",
        number_format={"金额": "#,##0.00"},  # 合计行的金额列也保留两位小数
    )
```

结果：`产品` 列合并为"总计"；`数量`、`金额` 列求和；`比例` 列显示 `--`；`备注` 列非数值，取首行值 `"x"`。

## Sheet.write_cell

```python
write_cell(
    range: str,
    value=None,
    *,
    style: CellStyle | None = None,
    height: int | None = None,
)
```

| 参数 | 缺省 | 含义 |
| --- | --- | --- |
| `range` | 必填 | 单元格区域字符串，`"A1"` 或合并区域 `"A1:C3"` |
| `value` | `None` | 写入的值；`None` 时不写入值（保留原值） |
| `style` | `None` | 样式；`None` 时不施加样式 |
| `height` | `None` | 行高；`None` 回退 `theme.row_height`。合并区域时区域内所有行都设为该高度 |

`write_cell` 按绝对坐标写入，**不推进游标**，也不要求先 `use(df)`。典型用途是在表格下方写备注/注释。

- 单个单元格：`range="A10"`，只设置该单元格的值/样式/行高。
- 合并区域：`range="A10:C12"`，先合并，再把值与样式施加到左上角单元格，并把区域内每一行的行高都设为 `height`。

示例：

```python
from openpyxl.styles import Alignment, Font

from datraxlsx import CellStyle

# 表格下方写一行备注
ws.write_cell(
    "A8",
    "注：以上数据为示例值，最终以财务系统为准。",
    style=CellStyle(
        font=Font(name="微软雅黑", size=9, italic=True, color="808080"),
        alignment=Alignment(horizontal="left", vertical="center"),
    ),
    height=20,
)

# 也可以合并一个区域写大段说明
ws.write_cell(
    "A10:C11",
    "说明：本表统计口径见附录。",
    style=CellStyle(
        font=Font(name="微软雅黑", size=10),
        alignment=Alignment(horizontal="left", vertical="center", wrapText=True),
    ),
    height=30,
)
```

## Sheet.set_column_width

```python
set_column_width(width: float, *, columns: str | list[str] | None = None)
```

| 参数 | 含义 |
| --- | --- |
| `width` | 列宽（字符单位） |
| `columns` | `None` 表示当前绑定的全部列；`str` 表示单个列名或 Excel 列字母（如 `"A"`）；`list[str]` 表示多个列名 |

`columns` 为字符串时，若该字符串是绑定的列名之一，则按列名定位；否则视为 Excel 列字母直接使用（例如要给未在 df 中的列设宽）。调用前必须先 `use(df)`。

示例：

```python
ws.use(df)
ws.set_column_width(25)                       # 全部列宽设为 25
ws.set_column_width(30, columns="金额")        # 仅"金额"列
ws.set_column_width(12, columns=["数量", "比例"])  # 多列
ws.set_column_width(8, columns="A")           # 直接按字母设 A 列
```

## 写入起点 start_row / start_col

`ExcelWriter` 的 `start_row` / `start_col` 决定每个 sheet 内表格从哪个单元格开始。默认 `1, 1`（即 A1）。设为 `2, 2` 则从 B2 开始，整个标题、表头、数据、合计行的写入坐标都会随之偏移。这在需要给页眉/页边留白时很有用。

注意：`write_cell` 使用绝对坐标，不受 `start_row`/`start_col` 影响，需要你自行计算位置。

```python
import pandas as pd

from datraxlsx import ExcelWriter

df = pd.DataFrame({"产品": ["A", "B"], "数量": [10, 20]})

# 从 B2 开始写，给首行首列留白
with ExcelWriter("offset.xlsx", start_row=2, start_col=2) as wb:
    ws = wb.sheet("销售")
    ws.use(df)
    ws.write_title("销售")     # 实际写在 B2
    ws.write_data()            # 表头从 B3 开始
    ws.write_summary(agg_cols=["数量"], merge_cols=["产品"])
```

## 完整工作流示例

下面是一个较完整的例子：自定义主题、多 sheet、标题 + 带数字格式的数据 + 表头边框 + 合计行 + 列宽 + 表格下方备注单元格，一个脚本搞定。

```python
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill, Side

from datraxlsx import CellStyle, ExcelWriter, RowBorder, TableTheme

# 1) 自定义主题
theme = TableTheme.default().replace(
    header=CellStyle(
        font=Font(name="微软雅黑", size=12, bold=True, color="FFFFFF"),
        fill=PatternFill(patternType="solid", fgColor="1F4E78"),
        alignment=Alignment(horizontal="center", vertical="center", wrapText=True),
    ),
    header_border=RowBorder(
        top=Side(border_style="thick", color="000000"),
        bottom=Side(border_style="double", color="000000"),
    ),
    body_border=RowBorder(
        top=Side(border_style="thin", color="BFBFBF"),
        bottom=Side(border_style="thin", color="BFBFBF"),
        inner_vertical=Side(border_style="thin", color="BFBFBF"),
    ),
    summary_border=RowBorder(
        top=Side(border_style="thick", color="000000"),
        bottom=Side(border_style="thick", color="000000"),
    ),
    column_width=18,
)

# 2) 两张表的数据
sheets = {
    "销售": pd.DataFrame(
        {
            "产品": ["A", "B", "C"],
            "数量": [10, 20, 30],
            "金额": [120.5, 230.0, 310.75],
            "比例": [0.10, 0.20, 0.30],
        }
    ),
    "库存": pd.DataFrame(
        {
            "产品": ["A", "B", "C"],
            "数量": [5, 8, 12],
            "金额": [60.0, 96.0, 144.0],
            "比例": [0.05, 0.08, 0.12],
        }
    ),
}

# 3) 写入：从 B2 起，多 sheet，标题+数据+合计+备注
with ExcelWriter("report.xlsx", theme=theme, start_row=2, start_col=2) as wb:
    for name, df in sheets.items():
        ws = wb.sheet(name)
        ws.use(df)
        # 标题
        ws.write_title(f"{name}明细")
        # 数据：按列名指定数字格式
        ws.write_data(number_format={"金额": "#,##0.00", "比例": "0.00%"})
        # 合计：前导列合并、指定列求和、比例列占位
        ws.write_summary(
            agg_cols=["数量", "金额"],
            pass_cols=["比例"],
            merge_cols=["产品"],
            row_name="总计",
            pass_seq="--",
            number_format={"金额": "#,##0.00"},
        )
        # 列宽
        ws.set_column_width(16, columns="产品")
        ws.set_column_width(24, columns=["金额", "比例"])
        # 表格下方备注（绝对坐标；此处合计行结束后游标已推进，备注写在再下方一行）
        note_style = CellStyle(
            font=Font(name="微软雅黑", size=9, italic=True, color="808080"),
            alignment=Alignment(horizontal="left", vertical="center"),
        )
        ws.write_cell("B9", "注：数据为示例值，最终以系统为准。", style=note_style, height=18)
```

这个例子涵盖了：主题定制、`start_row`/`start_col` 偏移、多 sheet、`write_title` / `write_data` / `write_summary` / `set_column_width` / `write_cell` 全套方法、按列名的 `number_format`、`RowBorder` 边框、上下文管理器自动保存。

## 工具函数 transColname2Letter

```python
def transColname2Letter(colnames: list[str], xlsDataRange: str) -> dict[str, str]
```

把列名映射到 Excel 列字母。

- `colnames`：列名列表。
- `xlsDataRange`：对应的 Excel 区域字符串，如 `"A1:D10"`。
- 返回 `{列名: 列字母}` 字典，顺序与 `colnames` 一一对应。

列名数量必须与区域的列数一致，否则抛出 `ValueError("colnames must be equal to xlsDataRange")`。

```python
from datraxlsx import transColname2Letter

mapping = transColname2Letter(["产品", "数量", "金额", "比例"], "A1:D10")
# {"产品": "A", "数量": "B", "金额": "C", "比例": "D"}
```

该函数常用于拿到列字母后对 openpyxl 单元格做进一步手工处理（如条件格式、数据验证等）。
