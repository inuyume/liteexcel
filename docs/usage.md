# liteexcel 中文使用手册

使用 Python 标准库创建、读取、编辑和转换 **CSV、XLS 与 XLSX**。把 `liteexcel/` 整个目录复制到应用入口脚本旁或 `PYTHONPATH` 下即可使用，无需安装依赖。`tests/` 只用于验收。

支持普通文本 CSV、Excel 97–2003 的 OLE2 / BIFF8 工作簿和常见的 OOXML Transitional 工作簿。Excel 文件须无宏且未加密。实测环境、样本和限制见[验收记录](verification.md)。

## 快速开始

在项目根目录检查本机能力：

```sh
python -c "import liteexcel; print(liteexcel.capabilities())"
```

新建、修改并另存一份 CSV：

```python
# -*- coding: utf-8 -*-
from __future__ import print_function, unicode_literals
from liteexcel import Workbook, load

with Workbook() as wb:
    ws = wb.active
    ws.append(['编号', '组别', '数量', '备注'])
    ws.append(['00123', '一组', 120, '含逗号,和换行\n第二行'])
    ws.append(['00124', '二组', 80, ''])
    report = wb.save('明细.csv', encoding='utf-8-sig')
    print(report.row_count, report.byte_count)

with load('明细.csv') as wb:
    ws = wb.active
    assert ws['A2'].value == '00123'
    assert ws.cell(3, 3).value == '80'  # CSV 导入一律是文本
    ws['C3'] = 90
    wb.save('更新.csv')
```

示例使用新路径。`save()` 默认拒绝已有目标；需要覆盖时显式传入 `overwrite=True`。退出 `with` 只释放资源，不触发保存。

## XLS 工作簿

`.xls` 通过同一个 `Workbook`、`load()`、`save()` 和 `convert()` 接口读写。载入时先校验 OLE2 扇区、目录和 `Workbook` 或 `Book` 流，再确认 BIFF8 版本。可从没有文件名的二进制流识别 XLS。写出使用 v3 复合文档，小于 4,096 字节的流通过 MiniFAT 存储。XLS 读写不需要 `zlib`。

```python
# -*- coding: utf-8 -*-
from __future__ import unicode_literals
from liteexcel import Workbook, Font, PatternFill, load, convert

with Workbook() as wb:
    ws = wb.active
    ws.title = '库存'
    ws.merge_cells('A1:B1')
    ws['A1'] = '库存清单'
    ws['A1'].font = Font(name='宋体', bold=True, size=14, color='285572')
    ws['A1'].fill = PatternFill('solid', 'DCEFE9')
    ws.row_dimensions[1].height = 24
    ws.column_dimensions['A'].width = 18
    ws.append(['00123', 120])
    ws.append(['00124', 80])
    wb.create_sheet('说明')['A1'] = '编号按文本保存'
    wb.save('库存.xls')

with load('库存.xls') as wb:
    wb['库存']['B3'] = 90
    wb.save('更新库存.xls')
    wb.save('库存.csv', sheet='库存', projection='values')

convert('更新库存.xls', '库存.xlsx')
convert('库存.xlsx', '兼容版.xls')
```

### 兼容范围

- **数据和布局**：支持数值、布尔、错误值、文本、样式空白、日期和时间。支持字体、颜色、填充、四边及对角边框、对齐、数字格式、行高、列宽、隐藏行列和合并区域。日期系统和样式接口同下方 XLSX 示例。字符串 `'=2+3'` 始终按文本保存。
- **保留保存**：未修改的文件可原样另存。编辑后会重排 OLE2 扇区、保留常见文档属性流、保留原有样式索引，并修正工作表与共享字符串偏移。未替换的富文本保留原有分段和附加数据。修改富文本的 `.value` 会将该格改为普通文本。含未知依赖的记录可能只允许原样复制；检查 `plan.errors[0].part`、`.offset` 和 `.sheet` 可定位原因。
- **格式转换**：从 Excel 导出 CSV 使用 `projection='values'`，多表还要指定 `sheet`。从 CSV 转 XLS 时按原生文本写入。跨格式重建时，来源特有的富文本、图表或扩展可能触发 `E_LOSS`。可解析的无色调主题色按来源主题转为固定 RGB，并在报告中记录 `theme_to_rgb`。缺少主题、颜色超出调色板或无法准确映射时，预检会报错。
- **能力边界**：XLS 公式令牌及图片对象暂不支持。打开含此类对象的 XLS，或将含公式、图片的工作簿保存为 XLS，会返回 `E_UNSUPPORTED`。旧于 BIFF8 的文件、嵌套存储、加密、宏表、嵌入对象也不在支持范围内。

### 保存前检查

XLS 每表最多 **65,536 行、256 列**，最后一格为 `IV65536`。每格文本最多 32,767 个 UTF-16 码元，非 BMP 字符占两个码元。最多 56 个可分配调色板色位、4,050 个 XF 记录（含内置格式），缩进最多 15。数值型长编号建议预先转为文本。超限时库不会自动截断、拆表或近似替色。行高和字号按 1/20 磅、列宽按 1/256 字符宽度写出，必要的取整记在 `plan.changes` 中。

```python
# -*- coding: utf-8 -*-
from __future__ import print_function, unicode_literals
from liteexcel import load

with load('库存.xlsx') as wb:
    plan = wb.plan_save('旧系统.xls')
    if plan.ok:
        wb.save('旧系统.xls')
    else:
        error = plan.errors[0]
        print(error.code, error.sheet, error.cell)
```

## XLSX 工作簿

### 创建一份月度汇总表

```python
# -*- coding: utf-8 -*-
from __future__ import unicode_literals
from liteexcel import Workbook, Font, PatternFill, Alignment, Border, Side

with Workbook() as wb:
    ws = wb.active
    ws.title = '明细'
    ws.merge_cells('A1:B1')
    title = ws['A1']
    title.value = '月度汇总'
    title.font = Font(name='宋体', size=14, bold=True, color='285572')
    title.fill = PatternFill(pattern_type='solid', fg_color='DCEFE9')
    title.alignment = Alignment(horizontal='center', vertical='center')
    edge = Side(style='thin', color='285572')
    title.border = Border(left=edge, top=edge, bottom=edge)
    ws['B1'].border = Border(right=edge, top=edge, bottom=edge)
    ws.row_dimensions[1].height = 24
    ws.column_dimensions['A'].width = 16
    ws.append(['一组', 120])
    ws.append(['二组', 80])
    ws['A4'] = '合计'
    ws['B4'].formula = '=SUM(B2:B3)'
    ws['B4'].number_format = '#,##0.00'
    wb.create_sheet('说明')['A1'] = '仅供测试'
    wb.save('汇总.xlsx')
```

`load('汇总.xlsx')` 默认以可编辑模式打开。也可用 `load(stream)` 从 ZIP 签名、内容类型和关系图识别 XLSX。XLSX 依赖标准库 `zipfile`、`zlib` 和 XML 模块；缺少这些模块时可继续使用 CSV 和 XLS。

### 样式、布局和日期

| 对象 | 用法 |
| --- | --- |
| 字体 | `Font(name='宋体', size=14, bold=True, italic=True, underline='single', strike=False, color='285572')`。样式按值共享，给某格重新赋值不影响其他格。 |
| 颜色 | 6 位 RGB 或 8 位 ARGB；也可指定 `Color(theme=4, tint=0.25)`、`Color(indexed=10)` 或 `Color(auto=True)`。 |
| 填充和边框 | `PatternFill` 支持模式、前景和背景色。`Border` 支持四边、对角线和方向，每条边由 `Side` 表示。合并区边缘格可独立设置样式。 |
| 对齐 | `Alignment(horizontal='center', vertical='center', wrap_text=True, text_rotation=0, indent=0)`。 |
| 行列 | 行高单位为磅，列宽为字符宽度；`ws.column_dimensions['B'].hidden = True` 隐藏列，尺寸设为 `None` 继承默认值。 |
| 合并 | `ws.merged_cells` 返回 A1 范围快照。只允许给左上角赋值。拒绝重叠、覆盖已有值及直接删除主格；`ws.unmerge_cells('A1:B1')` 按完整范围取消合并。 |
| 日期 | `wb.date_system` 取 `1900`（默认）或 `1904`。支持无时区的日期、时间、日期时间和常用 Excel 日期格式。虚构闰日 `1900-02-29` 用 `ExcelLeapDay(60)` 表示，`60.5` 表示当日中午。 |

工作表上限 1,048,576 行 × 16,384 列，每格文本最多 32,767 个 UTF-16 码元。新输入超过 15 位的整数默认阻止保存，应将编号作为文本。公式长度上限为 8,192 个 UTF-16 码元。

### 公式和缓存

`ws['B4'] = '=SUM(B2:B3)'` 保存普通字符串；设置 `ws['B4'].formula` 才会创建公式。库检查表达式前缀、括号、引号等基本结构，不执行公式。`cell.value` 对公式返回以 `=` 开头的表达式，`cell.cached_value` 单独返回原缓存。`cell.cache_state` 的含义：

- `absent`：新建公式，或源文件没有缓存。
- `source`：源文件提供了缓存，未验证其是否为最新结果。只改字体或图片不会使缓存失效。
- `stale`：工作簿的值、公式或结构已经改变。写 XLSX 时清除过期缓存和计算链，请求表格软件重算。需最新结果时用表格软件重算、保存并重新 `load()`。

插删行列会更新普通 A1 引用、范围、跨表引用和可解析的定义名称，结构移动时 `$` 也随被引用位置更新。引用全部被删除时产生 `#REF!` 和 `W_REF`。`wb.defined_names` 是 `(名称, 局部表名或 None, 表达式)` 的快照。共享公式从格按相对位置展开供读取。对共享或数组公式区域的单格改写、无法判断依赖的结构编辑均报 `E_UNSUPPORTED`。

### PNG 和 JPEG

以下示例假设已有 `logo.png` 和上例的 `汇总.xlsx`：

```python
# -*- coding: utf-8 -*-
from __future__ import unicode_literals
from liteexcel import Image, load

with load('汇总.xlsx') as wb:
    ws = wb['明细']
    picture = ws.add_image(Image('logo.png'), 'D2')
    picture.width, picture.height = 160, 90
    picture.x_offset, picture.y_offset = 4, 2
    wb.save('带图汇总.xlsx')

with load('带图汇总.xlsx') as wb:
    ws = wb['明细']
    picture = ws.images[0]
    picture.save('提取.' + picture.format)
    picture.anchor = 'F3'
    wb.save('移动后.xlsx')
```

`Image` 可接收路径、二进制流或 PNG/JPEG 原始字节。`ws.images` 以实例为单位；`ws.remove_image(picture)` 仅删除该实例，`wb.media` 返回仍有引用的去重资源。改变显示尺寸不会重编码原图。新增图片用单格锚点，偏移与尺寸使用像素，按 96 dpi 换算。读取时还支持双格及绝对锚点，绝对锚点的坐标以 A1 为原点。双格锚点的像素换算依赖字体、列宽和行高，应用间可能有差异。

### 模板保留与转换

同格式保存默认 `mode='preserve'`。未修改的 XLSX 可整体复制；编辑时保留未触及的部件和原有样式、共享字符串索引。原始富文本可以取纯文本值，未替换内容的单元格保留分段。图表、条件格式和复杂绘图仅支持有条件保留。不能安全重写的命名空间或引用会阻止保存或结构编辑。`mode='rebuild'` 从公共对象重新生成，预检发现不可表示的模板资源时默认报 `E_LOSS`。`strict=False` 可确认这类重建损失，并在报告中记录。宏、加密、严格 OOXML、嵌入活动对象和危险 XML 会被拒绝，不访问外链。

```python
# -*- coding: utf-8 -*-
from __future__ import unicode_literals
from liteexcel import convert, load

convert('明细.csv', '导入.xlsx')  # 保持前导零和等号文本
with load('汇总.xlsx') as wb:
    wb['明细']['B3'] = 90
    wb.save('更正.xlsx')
    wb.save('公式文本.csv', sheet='明细', projection='values', formula_mode='text')
```

从 XLSX 导出 CSV 必须明确指定 `projection='values'`，多表还需选表。合并区只导出主格，其他格为空字段。`formula_mode='cached'` 仅接受 `source`；`absent` 和 `stale` 均报 `E_CACHE_MISSING`。从 CSV 转 XLSX 再投影为 CSV 时，以工作表有效矩形为准，短行可能补空字段。

## CSV 的行与字段

- 用 `load(path)` 打开 `.csv`，或 `load(binary_stream, format='csv')` 从二进制流的当前位置读取。有文件名的输入流可通过扩展名指定格式。路径使用 Unicode；直接传给单元格的字节按 UTF-8 解码。
- 不猜首行、不推断数字、日期和公式、不删除空格。原生 CSV `=2+3` 是文本。空记录、单个空字段、两个空字段分别是 `()`、`('',)`、`('', '')`。尾部空列、引号内的 CR、LF 和 CRLF 均保留。
- 按字段与记录结构往返。写出时按所选方言重新生成引号和行结束符，输出只有普通 CSV 文件。工作表名不写入 CSV，重新载入时使用 `Sheet1`。

### 编码、方言与投影

| 参数 | 约定 |
| --- | --- |
| `encoding` | 读默认 `utf-8-sig`（可有或无 BOM）；写默认 `utf-8`。可明确使用 `utf-8-sig`、`gb18030`、`gbk`、`utf-16` 等，按整个输出流编码。 |
| `errors` | 默认 `strict`，解码或编码失败报 `E_ENCODING`。可选 `replace`、`ignore`；写出发生变化的字段记入 `report.changes`。 |
| `delimiter` / `quotechar` | 默认逗号和双引号。方言字符必须是互不冲突的单个 ASCII 字符，排除 NUL、CR、LF。 |
| `quoting` | `csv.QUOTE_MINIMAL`（默认）、`csv.QUOTE_ALL` 或 `csv.QUOTE_NONE`。不启用数值推断。禁止引用时无法表达单个空字段，预检报 `E_LOSS`。 |
| `doublequote` / `escapechar` | 默认 `True` / `None`。`doublequote=False` 或 `QUOTE_NONE` 时必须指定 `escapechar`。 |
| `lineterminator` | 写默认 `'\r\n'`，可选 `'\n'`；读时识别原生 CR、LF 和 CRLF。 |
| `sheet` / `projection` | 单表默认选中；多表必须用名称或本簿工作表对象选一张。支持 `projection='values'`，报告列出省略的表数。 |
| `safe_text` | 默认 `False`。启用后，文本起始为制表符、回车、换行，或去掉前置空白后以 `= + - @` 开头时加单引号。只改导出结果，数字负数不变。 |
| `formula_mode` | 默认 `error`；`text` 写出含等号的表达式；`cached` 写出尚未失效的源缓存。原生 CSV 中以等号开头的文本不受此参数影响。 |

`None` 映射为空字段；`bool` 为 `TRUE` / `FALSE`；整数、有限浮点数为数字文本；无时区的 `date`、`datetime`、`time` 用 ISO 文本；`ErrorValue('#N/A')` 写为错误码。导入 CSV 时这些都是字符串。非文本到文本的映射会出现在预检和报告里。

例如，把 GB18030 分号分隔的文件转成 UTF-8 BOM 逗号分隔文件：

```python
from liteexcel import convert

report = convert('old.csv', 'new.csv',
                 read_options={'encoding': 'gb18030', 'delimiter': ';', 'read_only': True},
                 encoding='utf-8-sig', delimiter=',')
```

`convert()` 将 `read_options` 传给 `load()`，其余参数传给 `save()`。输入输出流必须是不同的对象，二进制输出流需要 `format='csv'`、`format='xls'` 或 `format='xlsx'`。调用方的流默认不关闭，读写会推进流位置。

## 工作簿与稀疏网格

| 接口 | 行为 |
| --- | --- |
| `Workbook(write_only=False, limits=None)` | 新建一个含 `Sheet1` 的工作簿。`active` 可按名称或表对象切换，`active_id` 为稳定 ID。 |
| `wb.sheet_names` / `wb.sheets` / `wb[name]` | 按文件顺序返回名称、工作表快照或指定表。`wb.create_sheet(title)` 返回新表；名称不区分大小写，最多 31 个 UTF-16 码元。 |
| `ws['B2']` / `ws.cell(2, 2)` | 坐标从 1 开始；返回按坐标访问的 `Cell`。查询空格不会扩展表。`ws['A1:B3']` 返回闭区间的单元格元组。`Range.from_a1('A1:B3')` 解析为 `(1, 1, 3, 2)`。 |
| `cell.kind` / `cell.value` | 区分 `blank`、`text`、`number`、`boolean`、`date`、`error`、`formula`；`ws['B2'] = value` 等价于设置 `.value`。 |
| `cell.formula` | 设置以 `=` 开头的非空表达式。赋普通值可移除公式及缓存。 |
| `ws.append(iterable)` | 在最后一行后追加，空列表生成空记录。`max_row`、`max_column` 是网格范围；只读 CSV 模式下未知，返回 `None`。 |
| `ws.iter_rows(min_row=1, min_col=1, max_row=None, max_col=None, values_only=False)` | CSV 保留原生行宽，载入的 XLS 和 XLSX 默认按有效区域宽度迭代。指定边界为闭区间，缺失位置对应 `None`。传 `values_only=True` 取得值元组。迭代中发生结构变化时报 `E_CONFLICT`。 |
| `ws.insert_rows(idx, amount=1)` / `delete_rows` / `insert_cols` / `delete_cols` | 在 `idx` 前插入或从 `idx` 起删除；先检查坐标、限额和引用，再整体提交。失败不改变网格和 `wb.revision`。 |
| `wb.close()` | 可重复调用。关闭后再读取单元格、继续迭代或保存报 `E_CLOSED`。同一个工作簿不支持并发写。 |

### 大文件

```python
from liteexcel import Workbook, load

with load('input.csv', read_only=True) as src, Workbook(write_only=True) as dst:
    for row in src.active.iter_rows(values_only=True):
        if row and row[0]:
            dst.active.append(row)
    dst.save('filtered.csv')
```

`read_only=True` 不建立可编辑网格，单元格是快照。CSV 按需解析；XLS 和 XLSX 先暂存容器并扫描工作表，再按需逐行读取。较大的共享字符串表转入临时文件，索引仍占用内存。`write_only=True` 只接受按行追加，已提交行不能回改，合并和行列尺寸应预先声明。XLS 分阶段暂存行块和工作簿流，最后封装为 OLE2。预检、写出和回读校验可多次顺序扫描。使用上下文管理器可在中途退出时释放资源。

## 保存预检、诊断和文件保护

```python
from __future__ import print_function
from liteexcel import load, LiteExcelError

with load('input.csv') as wb:
    options = dict(safe_text=True, encoding='utf-8-sig')
    plan = wb.plan_save('export.csv', **options)
    if plan.errors:
        print(plan.errors[0].code, plan.errors[0].cell)
    else:
        try:
            report = wb.save('export.csv', **options)
            print(report.row_count, report.changes, report.samples)
        except LiteExcelError as exc:
            print(exc.code, exc.sheet, exc.cell)
```

- `plan_save()` 不写目标。`SavePlan` 提供 `ok`、`format`、`mode`、`revision`、`capabilities`、`sheet`、`sheet_count`、`row_count`、`byte_count`、`actions`、`changes`、`samples`、`warnings`、`errors`。遇到阻断错误时停止，计数可能不完整。每类变更最多列出 5 个示例坐标。
- `save()` 重新预检，返回 `SaveReport`，包含本次 `.plan`、格式、表数、行数、字节数和变更诊断。新建默认 `mode='rebuild'`；从 CSV 加载且 `preserve=True` 时默认 `mode='preserve'`，继承分隔符、引号与转义设置，输出编码和换行仍采用写入默认值，或由调用方明确指定。`preserve=False` 的簿只能重建。
- 路径输出先写同目录受限临时文件，刷新、同步、重新解析。CSV 逐行核对；XLS 核对容器、BIFF 子流、记录索引和工作表清单；XLSX 核对包内容、关系、工作表和资源清单。提交前检查修订号与文件版本。已有普通文件须明确允许覆盖且平台具备原子替换能力。新路径在 POSIX 用硬链接防止并发覆盖，在 Windows 用不覆盖已有目标的重命名。不支持所需操作的文件系统会报错。调用方提供的输出流无法保证回滚。
- 版本检查结合文件标识、大小、时间戳和内容摘要。它能发现同大小、相同修改时间的改写，不提供跨进程文件锁。`strict=False` 不能绕过格式、选表、缓存、限额或冲突检查。
- `LiteExcelError` 提供 `code`、`message`、`format`、`sheet`、`cell`、`part`、`offset`，未知位置为 `None`。保存失败时可查看 `.plan`。按 `code` 分支，例如 `E_FORMAT`、`E_ENCODING`、`E_CORRUPT`、`E_LIMIT`、`E_UNSUPPORTED`、`E_SHEET_REQUIRED`、`E_LOSS`、`E_CACHE_MISSING`、`E_CONFLICT`、`E_IO`、`E_READ_ONLY`、`E_WRITE_ONLY`、`E_CLOSED`。

## 资源限额

`Workbook()`、`load()` 均接受 `limits=Limits(...)` 或只覆盖部分默认值的字典。例如 `load('input.csv', limits={'max_columns': 50}, read_only=True)`。

| 键 | 默认值 | 计量 |
| --- | ---: | --- |
| `max_input_bytes` | 512 MiB | 原始输入或单张只写工作表的内部暂存字节数 |
| `max_output_bytes` | 512 MiB | 按目标编码计算，包含 BOM |
| `max_field_bytes` | 1 MiB | 单字段 UTF-8 字节数 |
| `max_row_bytes` | 8 MiB | CSV 记录含引号、分隔符、换行；XLS 计行内文本；XLSX 读取时计行内文本，新建写出时计行 XML，均按 UTF-8 计算 |
| `max_rows` / `max_columns` | 1,048,576 / 16,384 | 每表行数、每行字段数及最大坐标 |
| `max_cells` | 10,000,000 | 单表行宽之和，或单次迭代请求的单元格数 |
| `max_parts` / `max_xml_depth` | 4,096 / 128 | ZIP 条目数、OLE2 流数或 XLS 工作表数；XML 嵌套深度 |
| `max_part_bytes` / `max_uncompressed_bytes` | 128 MiB / 512 MiB | 单个 ZIP 部件或 OLE2 流及总展开大小；XLS 还检查字符串按引用次数展开后的总量 |
| `max_image_bytes` / `max_media_bytes` | 16 MiB / 64 MiB | 单图及累计图片字节数 |
| `max_shared_strings` | 2,000,000 | 共享字符串表条目数 |
| `max_biff_records` | 12,000,000 | XLS 工作簿流内的记录数（含 CONTINUE） |

所有配额是正整数。标准库 `csv.field_size_limit()` 是进程级设置，2.7 按字节、3.x 按字符计。首次加载 CSV 引擎时若仍为 CPython 默认 131,072，统一调至 1,048,576；已有其他自定义值则沿用。实际字段同时受解析器与工作簿配额限制。输入拒绝 NUL、常见二进制签名和明显的二进制控制字节序列。

## 离线测试

```sh
python -B -S -m unittest discover -s tests -p "test_*.py"
python -B -S -m tests.cross_version /path/to/other/python
```

第二条命令需要另一版本的解释器。大文件测试及样本来源见[验收记录](verification.md)和[样本清单](../tests/fixtures/README.md)。
