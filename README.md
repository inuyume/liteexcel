# liteexcel 0.1.0 · M0–M1

使用 Python 标准库创建、读取、编辑和转换 **CSV**。把 `liteexcel/` 整个目录复制到应用入口脚本旁或 `PYTHONPATH` 下即可使用，无需安装依赖。`tests/` 只用于验收。

本次交付对应《liteexcel 表格处理库详细设计说明书 v1.0》的兼容基座和 CSV 阶段。已实测 Linux x86-64 上的 CPython 2.7.18、3.6.9、3.9.2、3.12.3。[验收记录](docs/verification.md)列有版本、样本和限制。XLSX、XLS 属于 M2–M4，当前请求这两种格式会得到 `E_UNSUPPORTED`。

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
| `formula_mode` | 仅对显式 `.formula` 生效。默认 `error`；`text` 写出含等号的表达式；`cached` 要求有可信的源缓存，本阶段新建公式返回 `E_CACHE_MISSING`。 |

`None` 映射为空字段；`bool` 为 `TRUE` / `FALSE`；整数、有限浮点数为数字文本；无时区的 `date`、`datetime`、`time` 用 ISO 文本；`ErrorValue('#N/A')` 写为错误码。导入 CSV 时这些都是字符串。非文本到文本的映射会出现在预检和报告里。

例如，把 GB18030 分号分隔的文件转成 UTF-8 BOM 逗号分隔文件：

```python
from liteexcel import convert

report = convert('old.csv', 'new.csv',
                 read_options={'encoding': 'gb18030', 'delimiter': ';', 'read_only': True},
                 encoding='utf-8-sig', delimiter=',')
```

`convert()` 将 `read_options` 传给 `load()`，其余参数传给 `save()`。输入输出流必须是不同的对象，二进制输出流始终需要 `format='csv'`。调用方的流默认不关闭，读写会推进流位置。

## 工作簿与稀疏网格

| 接口 | 行为 |
| --- | --- |
| `Workbook(write_only=False, limits=None)` | 新建一个含 `Sheet1` 的工作簿。`active` 可按名称或表对象切换，`active_id` 为稳定 ID。 |
| `wb.sheet_names` / `wb.sheets` / `wb[name]` | 按文件顺序返回名称、工作表快照或指定表。`wb.create_sheet(title)` 返回新表；名称不区分大小写，最多 31 个 UTF-16 码元。 |
| `ws['B2']` / `ws.cell(2, 2)` | 坐标从 1 开始；返回按坐标访问的 `Cell`。查询空格不会扩展表。`ws['A1:B3']` 返回闭区间的单元格元组。`Range.from_a1('A1:B3')` 解析为 `(1, 1, 3, 2)`。 |
| `cell.kind` / `cell.value` | 区分 `blank`、`text`、`number`、`boolean`、`date`、`error`、`formula`；`ws['B2'] = value` 等价于设置 `.value`。 |
| `cell.formula` | 显式标记以 `=` 开头的非空表达式。当前只校验前缀和非空，保存为文本时不计算。含显式公式的簿会拒绝可能改变引用的结构编辑。赋普通值可移除公式。 |
| `ws.append(iterable)` | 在最后一行后追加，空列表生成空记录。`max_row`、`max_column` 是网格范围；只读流式模式下未知，返回 `None`。 |
| `ws.iter_rows(min_row=1, min_col=1, max_row=None, max_col=None, values_only=False)` | 默认每行按自身宽度返回单元格元组；指定边界为闭区间，缺失位置对应 `None`。传 `values_only=True` 取得值元组。迭代中发生结构变化时报 `E_CONFLICT`。 |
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

`read_only=True` 按需解析，错误可能在迭代时出现；只读单元格是快照。可定位源支持重复遍历；不可定位输入先在限额内暂存。`write_only=True` 只接受按行追加，已提交行不能回改，行数据暂存于私有临时文件。预检、写出和回读校验可多次顺序扫描。使用上下文管理器可在中途退出时释放资源。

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
- 路径输出先写同目录受限临时文件，刷新、同步、重新解析并逐行核对，再检查修订号与文件版本。已有普通文件须明确允许覆盖且平台具备原子替换能力。新路径在 POSIX 用硬链接防止并发覆盖，在 Windows 用不覆盖已有目标的重命名。不支持所需操作的文件系统会报错。调用方提供的输出流无法保证回滚。
- 版本检查结合文件标识、大小、时间戳和内容摘要。它能发现同大小、相同修改时间的改写，不提供跨进程文件锁。`strict=False` 不能绕过格式、选表、缓存、限额或冲突检查。
- `LiteExcelError` 提供 `code`、`message`、`format`、`sheet`、`cell`、`part`、`offset`，未知位置为 `None`。保存失败时可查看 `.plan`。按 `code` 分支，例如 `E_FORMAT`、`E_ENCODING`、`E_CORRUPT`、`E_LIMIT`、`E_UNSUPPORTED`、`E_SHEET_REQUIRED`、`E_LOSS`、`E_CACHE_MISSING`、`E_CONFLICT`、`E_IO`、`E_READ_ONLY`、`E_WRITE_ONLY`、`E_CLOSED`。

## 资源限额

`Workbook()`、`load()` 均接受 `limits=Limits(...)` 或只覆盖部分默认值的字典。例如 `load('input.csv', limits={'max_columns': 50}, read_only=True)`。

| 键 | 默认值 | 计量 |
| --- | ---: | --- |
| `max_input_bytes` | 512 MiB | 原始输入或单张只写工作表的内部暂存字节数 |
| `max_output_bytes` | 512 MiB | 按目标编码计算，包含 BOM |
| `max_field_bytes` | 1 MiB | 单字段 UTF-8 字节数 |
| `max_row_bytes` | 8 MiB | 整条 CSV 记录按 UTF-8 计算，含引号、分隔符和换行 |
| `max_rows` / `max_columns` | 1,048,576 / 16,384 | 每表行数、每行字段数及最大坐标 |
| `max_cells` | 10,000,000 | 单表行宽之和，或单次迭代请求的单元格数 |

所有配额是正整数。标准库 `csv.field_size_limit()` 是进程级设置，2.7 按字节、3.x 按字符计。首次加载 CSV 引擎时若仍为 CPython 默认 131,072，统一调至 1,048,576；已有其他自定义值则沿用。实际字段同时受解析器与工作簿配额限制。输入拒绝 NUL、常见二进制签名和明显的二进制控制字节序列。

## 离线测试

```sh
python -B -S -m unittest discover -s tests -p "test_*.py"
python -B -S -m tests.cross_version /path/to/other/python
```

第二条命令需要另一版本的解释器。大文件测试及样本来源见[验收记录](docs/verification.md)和[样本清单](tests/fixtures/README.md)。
