# 格式化信息复用详解

datraxlsx 把"什么样的样式"与"在哪里应用样式"彻底分离：样式被建模为不可变的值对象（`CellStyle`、`RowBorder`、`TableTheme`），可以在任意多次写入、任意多个 sheet、任意多个文件之间共享。本文档详细说明这三个对象及其复用模式。

## 为什么需要样式复用

直接操作 openpyxl 时，样式信息（字体、填充、边框）往往与"写到哪个单元格"的代码纠缠在一起：每个单元格都要重复构造 `Font`/`PatternFill`/`Border`，改一处风格要搜遍全文。

datraxlsx 的做法是把样式抽成独立对象：

- 定义一次：在写入流程之外构造 `CellStyle` / `RowBorder` / `TableTheme`。
- 复用多次：把同一对象传给任意 `write_data` / `write_summary` / `write_title` 调用，或把同一 `TableTheme` 传给多个 `ExcelWriter`。
- 单次覆盖：某次写入需要特殊风格时，通过关键字参数临时传入，不修改主题本身。

由于这些对象都是 frozen dataclass（不可变），共享它们是线程安全且无副作用的——不必担心某处修改了对象影响别处。

## CellStyle 详解

`CellStyle` 聚合单元格的五个可视属性，全部可选，缺省值为 `None`。

```python
from openpyxl.styles import Alignment, Border, Font, PatternFill

from datraxlsx import CellStyle

style = CellStyle(
    font=Font(name="微软雅黑", size=12, bold=True, color="FFFFFF"),
    fill=PatternFill(patternType="solid", fgColor="1F4E78"),
    alignment=Alignment(horizontal="center", vertical="center", wrapText=True),
)
```

### 字段说明

| 字段 | 类型 | 缺省 | 含义 |
| --- | --- | --- | --- |
| `font` | `openpyxl.styles.Font \| None` | `None` | 字体名称、字号、粗体、颜色等 |
| `fill` | `openpyxl.styles.PatternFill \| None` | `None` | 单元格填充（底色） |
| `alignment` | `openpyxl.styles.Alignment \| None` | `None` | 水平/垂直对齐、自动换行等 |
| `border` | `openpyxl.styles.Border \| None` | `None` | 单元格四边边框（整块指定） |
| `number_format` | `str \| None` | `None` | Excel 数字格式字符串，如 `"#,##0.00"`、`"0.00%"` |

`None` 的语义是"不触碰"——`apply` 时遇到 `None` 字段会跳过，保留单元格原有的该属性。这意味着你可以构造一个只管字体的 `CellStyle(font=Font(italic=True))`，应用到单元格时不会清掉原有的填充或对齐。

### `apply(cell)` 语义

```python
def apply(self, cell) -> None:
    if self.font is not None:
        cell.font = self.font
    if self.fill is not None:
        cell.fill = self.fill
    # ...其余字段同理
```

`apply` 接收一个 openpyxl 的 `Cell` 对象，逐字段写入非 `None` 的属性。它由 `Sheet` 的各写入方法在内部调用，通常不需要手动调用；但当你想对一个任意单元格应用同一套样式时，也可以直接 `style.apply(ws._ws["A1"])`。

### 复用示例

定义一个 `CellStyle` 后，可在多次写入调用中复用：

```python
import pandas as pd

from datraxlsx import CellStyle, ExcelWriter
from openpyxl.styles import Alignment, Font, PatternFill

highlight = CellStyle(
    font=Font(name="微软雅黑", size=11.5, bold=True, color="C00000"),
    fill=PatternFill(patternType="solid", fgColor="FFF2CC"),
    alignment=Alignment(horizontal="center", vertical="center"),
)

df = pd.DataFrame({"产品": ["A", "B"], "数量": [10, 20]})

with ExcelWriter("reuse.xlsx") as wb:
    ws = wb.sheet("销售")
    ws.use(df)
    ws.write_title("销售")
    ws.write_data()
    # 把同一 highlight 样式用作合计行
    ws.write_summary(
        agg_cols=["数量"], merge_cols=["产品"], row_name="合计", style=highlight
    )

    ws2 = wb.sheet("退货")
    ws2.use(df)
    ws2.write_title("退货")
    ws2.write_data()
    # 同一个对象在第二个 sheet 再次复用
    ws2.write_summary(
        agg_cols=["数量"], merge_cols=["产品"], row_name="合计", style=highlight
    )
```

因为 `CellStyle` 是 `frozen=True`，你完全可以把常用样式定义为模块级常量，在项目的任意位置导入复用，无需拷贝防御。

## RowBorder 详解

`RowBorder` 以"边"为单位描述一行（或多行）单元格的边框，自动区分左右边缘与内部竖线，无需手动判断首尾列。

### 字段说明

| 字段 | 类型 | 缺省 | 作用范围 |
| --- | --- | --- | --- |
| `top` | `openpyxl.styles.Side \| None` | `None` | 区域第一行的上边 |
| `bottom` | `openpyxl.styles.Side \| None` | `None` | 区域最后一行的下边 |
| `left_edge` | `openpyxl.styles.Side \| None` | `None` | 每一行的最左列左侧 |
| `right_edge` | `openpyxl.styles.Side \| None` | `None` | 每一行的最右列右侧 |
| `inner_vertical` | `openpyxl.styles.Side \| None` | `None` | 列与列之间的竖向分隔线 |

`Side` 由 openpyxl 提供，构造方式：

```python
from openpyxl.styles import Side

thin = Side(border_style="thin", color="000000")
thick = Side(border_style="thick", color="000000")
double = Side(border_style="double", color="000000")
medium = Side(border_style="medium", color="000000")
```

`border_style` 取 openpyxl 支持的任意值（`"thin"`、`"thick"`、`"double"`、`"medium"`、`"dashed"` 等），`color` 为十六进制 RGB 字符串。

### `apply_to_range` 语义

`RowBorder.apply_to_range(ws, start_col, start_row, end_col, end_row)` 对矩形区域逐格计算边框：

- `top` 只施加到 `start_row` 那一行的上边；
- `bottom` 只施加到 `end_row` 那一行的下边；
- `left_edge` 施加到每一行的最左列（`start_col`）左侧；
- `right_edge` 施加到每一行的最右列（`end_col`）右侧；
- `inner_vertical` 施加到非边缘列的左右两侧，形成列间分隔。

**单行区域**（`start_row == end_row`）：该行同时是第一行和最后一行，因此 `top` 与 `bottom` 都会施加到这一行。`write_data` 的表头边框与每一条数据行的边框都是按单行区域施加的，所以 `top`/`bottom` 会在每一行都画出横线。

**多行区域**（`start_row < end_row`）：`top` 只在首行、`bottom` 只在末行，中间行不画上下边。`write_title` 在 `crossline > 0` 时会跨多行，此时 `top`/`bottom` 只作用于整个标题块的外缘。

这一行为取代了旧版需要手写嵌套 border 字典、逐列判断首尾的繁琐写法。

### 示例 (a)：表头粗顶边 + 双下边

```python
from openpyxl.styles import Side

from datraxlsx import RowBorder

header_border = RowBorder(
    top=Side(border_style="thick", color="000000"),
    bottom=Side(border_style="double", color="000000"),
)
```

把它传给 `write_data(header_border=header_border)`，表头那一行（单行区域）会同时画出粗顶边和双下边，列间无竖线。

### 示例 (b)：带左右边缘的盒装行

```python
box_border = RowBorder(
    top=Side(border_style="thin", color="000000"),
    bottom=Side(border_style="thin", color="000000"),
    left_edge=Side(border_style="medium", color="000000"),
    right_edge=Side(border_style="medium", color="000000"),
    inner_vertical=Side(border_style="thin", color="BFBFBF"),
)
```

应用到数据行时，每一行都被中等粗细的左右边框"封口"，列间有浅灰细线分隔，整体呈盒装表格效果。`left_edge` 只作用于最左列、`right_edge` 只作用于最右列，`inner_vertical` 填充中间，无需手动定位列号。

## TableTheme 详解

`TableTheme` 把一张表格所需的全部样式打包成一个对象：四套 `CellStyle`、四条可选 `RowBorder`、三个尺寸参数。

### 字段说明

| 字段 | 类型 | 缺省 | 含义 |
| --- | --- | --- | --- |
| `title` | `CellStyle` | 必填 | 标题单元格样式 |
| `header` | `CellStyle` | 必填 | 表头单元格样式 |
| `body` | `CellStyle` | 必填 | 数据行单元格样式 |
| `summary` | `CellStyle` | 必填 | 合计行单元格样式 |
| `title_border` | `RowBorder \| None` | `None` | 标题区域边框 |
| `header_border` | `RowBorder \| None` | `None` | 表头行边框 |
| `body_border` | `RowBorder \| None` | `None` | 数据行边框（逐行施加） |
| `summary_border` | `RowBorder \| None` | `None` | 合计行边框 |
| `title_height` | `int` | `75` | 标题行高（磅） |
| `row_height` | `int` | `33` | 数据/表头/合计行行高 |
| `column_width` | `float` | `17.5` | 列宽（注意：`TableTheme` 只存放该值，列宽需通过 `Sheet.set_column_width` 写入） |

### `TableTheme.default()`

开箱即用的中文主题，字体统一为微软雅黑：

- `title`：23 号、粗体、居中；
- `header`：11.5 号、粗体、居中、自动换行（`wrapText=True`）；
- `body`：11.5 号、居中；
- `summary`：11.5 号、粗体、居中；
- 四条 `RowBorder` 均为 `None`（默认不画边框）；
- `title_height=75`、`row_height=33`、`column_width=17.5`。

直接 `ExcelWriter("f.xlsx")` 不传 `theme` 时使用的就是这个默认主题。

### `replace(**fields)` —— 不可变定制

`replace` 返回一个新的 `TableTheme`，只覆盖传入的字段，其余字段沿用原值，原对象保持不变。这来自 `dataclasses.replace`。

典型用法：只改表头的填充与边框，其余沿用默认。

```python
from openpyxl.styles import Font, PatternFill, Side

from datraxlsx import CellStyle, RowBorder, TableTheme

theme = TableTheme.default().replace(
    header=CellStyle(
        font=Font(name="微软雅黑", size=12, bold=True, color="FFFFFF"),
        fill=PatternFill(patternType="solid", fgColor="1F4E78"),
    ),
    header_border=RowBorder(
        top=Side(border_style="thick", color="000000"),
        bottom=Side(border_style="double", color="000000"),
    ),
)
# theme 与 TableTheme.default() 互不影响
```

### 跨文件 / 跨 sheet 复用

这是样式复用的核心场景：定义一次主题，传给多个 `ExcelWriter`，每个 writer 内的每个 sheet 都继承同一主题。

```python
import pandas as pd

from datraxlsx import CellStyle, ExcelWriter, RowBorder, TableTheme
from openpyxl.styles import Font, PatternFill, Side

# 模块级定义一次
THEME = TableTheme.default().replace(
    header=CellStyle(
        font=Font(name="微软雅黑", size=12, bold=True, color="FFFFFF"),
        fill=PatternFill(patternType="solid", fgColor="0066CC"),
    ),
    header_border=RowBorder(
        top=Side(border_style="thick"),
        bottom=Side(border_style="double"),
    ),
    column_width=20,
)

months = {
    "2025-01": pd.DataFrame({"产品": ["A", "B"], "金额": [100.0, 200.0]}),
    "2025-02": pd.DataFrame({"产品": ["A", "B"], "金额": [150.0, 250.0]}),
}

# 跨文件复用：每个月一个文件，共用同一主题
for name, df in months.items():
    with ExcelWriter(f"report_{name}.xlsx", theme=THEME) as wb:
        ws = wb.sheet(name)
        ws.use(df)
        ws.write_title(f"{name} 销售明细")
        ws.write_data()

# 跨 sheet 复用：一个文件里多张表，共用同一主题
with ExcelWriter("report_all.xlsx", theme=THEME) as wb:
    for name, df in months.items():
        ws = wb.sheet(name)
        ws.use(df)
        ws.write_title(f"{name} 销售明细")
        ws.write_data()
```

## 复用模式总结

- **模式一：CellStyle 单点复用**。定义一个 `CellStyle`，作为 `style=` 参数传给多次 `write_summary` / `write_title`，或作为 `header_style=` / `body_style=` 传给 `write_data`。
- **模式二：TableTheme 整体复用**。定义一个 `TableTheme`，传给 `ExcelWriter(theme=...)`，该 writer 创建的所有 sheet 自动继承主题中的全部样式与边框。
- **模式三：单次覆盖，不污染主题**。任意写入方法都接受 `style` / `border` / `height` 等关键字参数，传入即覆盖该次调用的主题字段，不修改主题对象本身；不传则回退到主题。

## 完整示例

下面的例子把 `CellStyle`、`RowBorder`、`TableTheme` 串起来：定义一个自定义主题，跨两张 sheet 写入带边框、带数字格式、带合计行的报表。

```python
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill, Side

from datraxlsx import CellStyle, ExcelWriter, RowBorder, TableTheme

# 1) 定义可复用的"边"
heavy_top = Side(border_style="thick", color="000000")
double_bottom = Side(border_style="double", color="000000")
thin = Side(border_style="thin", color="BFBFBF")
box_edge = Side(border_style="medium", color="000000")

# 2) 定义可复用的样式片段
header_fill = PatternFill(patternType="solid", fgColor="1F4E78")
white_bold = Font(name="微软雅黑", size=12, bold=True, color="FFFFFF")
center_wrap = Alignment(horizontal="center", vertical="center", wrapText=True)

# 3) 组装主题：只覆盖关心的字段，其余沿用 default()
theme = TableTheme.default().replace(
    header=CellStyle(font=white_bold, fill=header_fill, alignment=center_wrap),
    header_border=RowBorder(top=heavy_top, bottom=double_bottom),
    body_border=RowBorder(
        top=thin,
        bottom=thin,
        left_edge=box_edge,
        right_edge=box_edge,
        inner_vertical=thin,
    ),
    summary_border=RowBorder(
        top=heavy_top,
        bottom=heavy_top,
        left_edge=box_edge,
        right_edge=box_edge,
    ),
    column_width=20,
)

# 4) 数据
sheets = {
    "销售": pd.DataFrame(
        {"产品": ["A", "B", "C"], "数量": [10, 20, 30], "金额": [120.5, 230.0, 310.75]}
    ),
    "库存": pd.DataFrame(
        {"产品": ["A", "B", "C"], "数量": [5, 8, 12], "金额": [60.0, 96.0, 144.0]}
    ),
}

# 5) 同一主题跨 sheet 复用
with ExcelWriter("report.xlsx", theme=theme) as wb:
    for name, df in sheets.items():
        ws = wb.sheet(name)
        ws.use(df)
        ws.write_title(f"{name}明细")
        ws.write_data(number_format={"金额": "#,##0.00"})
        ws.write_summary(
            agg_cols=["数量", "金额"],
            merge_cols=["产品"],
            row_name="合计",
        )
```

要点回顾：`Side` / `Font` / `PatternFill` / `Alignment` 等基础对象在 openpyxl 层面构造；`CellStyle` 聚合单元格属性；`RowBorder` 描述行级边框；`TableTheme.default().replace(...)` 只覆盖关心的字段；最终把同一个 `theme` 传给 `ExcelWriter`，所有 sheet 共享。
