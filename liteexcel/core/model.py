# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

from ..compat import as_text, binary_type, range_iter, text_type, utf16_length
from ..errors import LiteExcelError, check
from ..limits import Limits
from .coordinates import Range, coordinate, parse_cell, positive
from .values import Formula, display_value, field_text, kind, normalize


class Workbook(object):
    def __init__(self, write_only=False, limits=None):
        check(isinstance(write_only, bool), 'E_FORMAT', 'write_only 必须是布尔值。')
        self.limits = Limits.resolve(limits)
        self._write_only = write_only
        self._read_only = False
        self._closed = False
        self._sheets = [Worksheet(self, 'Sheet1', 1)]
        self._active_id = 1
        self._revision = self._structure = 0
        self._source = None
        self._source_format = None
        self._preserve = False
        self._dialect = {}

    @property
    def write_only(self):
        return self._write_only

    @property
    def read_only(self):
        return self._read_only

    @property
    def revision(self):
        return self._revision

    @property
    def closed(self):
        return self._closed

    def _check_open(self):
        check(not self.closed, 'E_CLOSED', '工作簿已关闭。')

    def _check_edit(self):
        self._check_open()
        check(not self.read_only, 'E_READ_ONLY', '只读工作簿不可修改。')

    def _changed(self, structural=True):
        self._revision += 1
        if structural:
            self._structure += 1

    @property
    def sheets(self):
        self._check_open()
        return tuple(self._sheets)

    @property
    def sheet_names(self):
        return [ws.title for ws in self.sheets]

    @property
    def active_id(self):
        return self._active_id

    @property
    def active(self):
        return next(ws for ws in self.sheets if ws.id == self.active_id)

    @active.setter
    def active(self, sheet):
        self._check_edit()
        sheet = self._select(sheet)
        if self.active_id != sheet.id:
            self._active_id = sheet.id
            self._changed(False)

    def __getitem__(self, title):
        name = as_text(title).lower()
        for ws in self.sheets:
            if ws.title.lower() == name:
                return ws
        raise LiteExcelError('E_SHEET', '未找到指定的工作表。')

    def _select(self, sheet):
        if isinstance(sheet, Worksheet):
            check(sheet in self.sheets, 'E_SHEET', '工作表不属于当前工作簿。')
            return sheet
        return self[sheet]

    def _validated_title(self, title, owner=None):
        title = as_text(title)
        check(title.strip() and utf16_length(title) <= 31 and
              not any(ch in '[]:*?/\\' or ord(ch) < 32 for ch in title)
              and not title.startswith("'") and not title.endswith("'"),
              'E_FORMAT', '工作表名为空、含非法字符或超过 31 个 UTF-16 码元。')
        check(all(ws is owner or ws.title.lower() != title.lower() for ws in self.sheets),
              'E_CONFLICT', '工作表名称重复。')
        return title

    def create_sheet(self, title):
        self._check_edit()
        ws = Worksheet(self, self._validated_title(title), len(self._sheets) + 1)
        self._sheets.append(ws)
        self._changed()
        return ws

    def _check_references(self):
        check(not any(ws._formulas for ws in self.sheets), 'E_UNSUPPORTED',
              '当前版本无法安全更新公式引用，已取消结构编辑。')

    def plan_save(self, target, **opts):
        from ..api import plan_save
        self._check_open()
        return plan_save(self, target, **opts)

    def save(self, target, **opts):
        from ..api import save
        self._check_open()
        return save(self, target, **opts)

    def close(self):
        if self.closed:
            return
        self._closed = True
        resources = [self._source]
        self._source = None
        for ws in self._sheets:
            resources.append(ws._spool)
            ws._spool = ws._stream_rows = None
        failed = False
        for resource in resources:
            if resource is not None:
                try:
                    resource.close()
                except (IOError, OSError):
                    failed = True
        check(not failed, 'E_IO', '关闭工作簿资源失败。')

    def __enter__(self):
        self._check_open()
        return self

    def __exit__(self, *exc):
        self.close()


class Worksheet(object):
    def __init__(self, book, title, identifier):
        self._book = book
        self._title = title
        self._id = identifier
        self._rows = {}
        # Row shape is independent of presence of values: [], [''], [None].
        self._widths = {}
        self._height = self._count = self._formulas = 0
        self._stream_rows = self._spool = None
        self._stream_width = 0

    @property
    def id(self):
        return self._id

    @property
    def title(self):
        return self._title

    @title.setter
    def title(self, value):
        self._book._check_edit()
        value = self._book._validated_title(value, self)
        if self._title != value:
            self._book._check_references()
            self._title = value
            self._book._changed()

    @property
    def max_row(self):
        self._book._check_open()
        return None if self._book.read_only else self._height

    @property
    def max_column(self):
        self._book._check_open()
        if self._book.read_only:
            return None
        return max(self._widths.values()) if self._widths else self._stream_width

    def _bounds(self, row, column):
        limits = self._book.limits
        positive(row)
        positive(column)
        if row > limits.max_rows or column > limits.max_columns:
            raise LiteExcelError('E_LIMIT', '坐标超出行列限额。', sheet=self.title,
                                 cell=coordinate(row, column) if max(row, column) < 10 ** 20 else None)

    def _check_count(self, count):
        check(count <= self._book.limits.max_cells, 'E_LIMIT',
              '工作表超出单元格限额。', sheet=self.title)

    def _random_access(self):
        self._book._check_edit()
        check(not self._book.write_only, 'E_WRITE_ONLY', '只写模式只允许按行追加。')

    def cell(self, row, column):
        self._random_access()
        self._bounds(row, column)
        return Cell(self, row, column)

    def __getitem__(self, ref):
        ref = as_text(ref)
        if ':' in ref:
            region = Range.from_a1(ref)
            return tuple(self.iter_rows(region.r1, region.c1, region.r2, region.c2))
        return self.cell(*parse_cell(ref))

    def __setitem__(self, ref, value):
        self.cell(*parse_cell(ref)).value = value

    def _assign(self, row, col, value):
        self._random_access()
        self._bounds(row, col)
        value = normalize(value, self._book.limits)
        width = self._widths.get(row, 0)
        growth = max(0, col - width)
        self._check_count(self._count + growth)
        old = self._rows.get(row, {}).get(col)
        if value is not None:
            self._rows.setdefault(row, {})[col] = value
        elif old is not None:
            del self._rows[row][col]
            if not self._rows[row]:
                del self._rows[row]
        self._formulas += int(isinstance(value, Formula)) - int(isinstance(old, Formula))
        if growth:
            self._widths[row] = col
            self._height = max(row, self._height)
            self._count += growth
        self._book._changed(bool(growth))

    def append(self, row):
        self._book._check_edit()
        check(not isinstance(row, (binary_type, text_type, dict)), 'E_FORMAT',
              '请传入按列排列的行，而非单段文本或字典。')
        try:
            iterator = iter(row)
        except TypeError:
            raise LiteExcelError('E_FORMAT', '行必须是可迭代对象。')
        self._bounds(self._height + 1, 1)
        values = []
        for col, value in enumerate(iterator, 1):
            self._bounds(self._height + 1, col)
            values.append(normalize(value, self._book.limits))
        self._check_count(self._count + len(values))
        if self._book.write_only:
            from ..storage import RowSpool
            if self._spool is None:
                self._spool = RowSpool(self._book.limits)
            self._spool.append(_fields(values))
            self._stream_width = max(self._stream_width, len(values))
            self._height += 1
            self._count += len(values)
        else:
            self._store_row(values)
        self._formulas += sum(isinstance(v, Formula) for v in values)
        self._book._changed()

    def _store_row(self, values):
        """Append an already validated record, also used on import."""
        self._height += 1
        self._count += len(values)
        self._widths[self._height] = len(values)
        cells = {c: v for c, v in enumerate(values, 1) if v is not None}
        if cells:
            self._rows[self._height] = cells

    def _records(self, first=1, last=None):
        if self._stream_rows is not None:
            from itertools import islice
            next_index = first
            for row in islice(self._stream_rows(), first - 1, last):
                yield row
                next_index += 1
            if last is not None:
                for _ in range_iter(next_index, last + 1):
                    yield []
        else:
            end = self._height if last is None else last
            for r in range_iter(first, end + 1):
                cells = self._rows.get(r, {})
                yield [cells.get(c) for c in range_iter(1, self._widths.get(r, 0) + 1)]

    def _export_rows(self):
        if self._spool is not None:
            return iter(self._spool)
        return (_fields(row) for row in self._records())

    def iter_rows(self, min_row=1, min_col=1, max_row=None, max_col=None, values_only=False):
        self._book._check_open()
        check(not self._book.write_only, 'E_WRITE_ONLY', '只写模式不支持读取。')
        self._bounds(min_row, min_col)
        end_row = min_row if max_row is None else max_row
        end_col = min_col if max_col is None else max_col
        self._bounds(end_row, end_col)
        check(end_row >= min_row and end_col >= min_col, 'E_FORMAT', '范围起点不能晚于终点。')
        if max_col is not None and max_row is not None:
            self._check_count((end_row - min_row + 1) * (end_col - min_col + 1))
        version = self._book._structure

        def current():
            self._book._check_open()
            check(version == self._book._structure, 'E_CONFLICT', '迭代期间表结构已改变。')

        def iterate():
            current()
            count = 0
            for r, row in enumerate(self._records(min_row, max_row), min_row):
                last = len(row) if max_col is None else max_col
                count += max(0, last - min_col + 1)
                self._check_count(count)
                cols = range_iter(min_col, last + 1)
                if values_only:
                    yield tuple(display_value(row[c - 1]) if c <= len(row) else None for c in cols)
                elif self._book.read_only:
                    yield tuple(Cell(self, r, c, row[c - 1] if c <= len(row) else None) for c in cols)
                else:
                    yield tuple(Cell(self, r, c) for c in cols)
                current()
        return iterate()

    def _shift(self, rows, idx, amount, delete):
        self._random_access()
        positive(amount)
        self._bounds(idx if rows else 1, 1 if rows else idx)
        self._bounds(amount if rows else 1, 1 if rows else amount)
        self._book._check_references()

        def moved(n):
            if n < idx:
                return n
            if not delete:
                return n + amount
            return None if n < idx + amount else n - amount

        # Prepare replacement maps before touching the current grid or revision.
        height = self._height
        if rows and idx <= height:
            height = max(idx - 1, height - amount) if delete else height + amount
            self._bounds(height or 1, 1)
        widths, grid = {}, {}
        for row, width in self._widths.items():
            cells = self._rows.get(row)
            if rows:
                row = moved(row)
                if row is None:
                    continue
            elif width >= idx:
                width = (max(idx - 1, width - amount) if delete else width + amount)
                if cells:
                    cells = {moved(c): v for c, v in cells.items() if moved(c) is not None}
            self._bounds(row, max(1, width))
            widths[row] = width
            if cells:
                grid[row] = cells
        count = sum(widths.values())
        self._check_count(count)
        self._widths, self._rows, self._count = widths, grid, count
        self._height = height
        self._book._changed()

    def insert_rows(self, idx, amount=1):
        self._shift(True, idx, amount, False)

    def delete_rows(self, idx, amount=1):
        self._shift(True, idx, amount, True)

    def insert_cols(self, idx, amount=1):
        self._shift(False, idx, amount, False)

    def delete_cols(self, idx, amount=1):
        self._shift(False, idx, amount, True)


def _fields(row):
    return [(kind(v), field_text(v)) for v in row]


class Cell(object):
    """A coordinate view, or an immutable snapshot in a read-only iterator."""
    __slots__ = ('_sheet', '_row', '_column', '_snapshot')

    def __init__(self, sheet, row, column, snapshot=None):
        self._sheet = sheet
        self._row = row
        self._column = column
        self._snapshot = snapshot

    @property
    def row(self):
        return self._row

    @property
    def column(self):
        return self._column

    @property
    def coordinate(self):
        return coordinate(self.row, self.column)

    @property
    def _raw(self):
        self._sheet._book._check_open()
        if self._sheet._book.read_only:
            return self._snapshot
        return self._sheet._rows.get(self.row, {}).get(self.column)

    @property
    def kind(self):
        return kind(self._raw)

    @property
    def value(self):
        return display_value(self._raw)

    @value.setter
    def value(self, value):
        self._sheet._assign(self.row, self.column, value)

    @property
    def formula(self):
        value = self._raw
        return value.text if isinstance(value, Formula) else None

    @formula.setter
    def formula(self, text):
        self.value = None if text is None else Formula(text)

    @property
    def cached_value(self):
        return None

    @property
    def cache_state(self):
        return 'absent'
