# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

from ..compat import as_text, binary_type, range_iter, text_type, utf16_length
from ..errors import LiteExcelError, check
from ..limits import Limits
from ..styles import StylePool
from ..drawings import Image, Picture
from ..formulas import edit_references
from .coordinates import Range, coordinate, parse_cell, positive
from .layout import Dimensions, contains, overlaps, shifted_region, shifted_index
from .values import Formula, display_value, field_text, kind, normalize, new_formula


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
        self.styles = StylePool()
        self._date_system = 1900
        self._theme_colors = {}
        self._package = None
        self._names = []
        self._structural_risks = set()
        self._invalidate = False
        self._book_dirty = False
        self._ref_errors = 0

    @property
    def date_system(self):
        return self._date_system

    @date_system.setter
    def date_system(self, value):
        self._check_edit()
        check(value in (1900, 1904), 'E_FORMAT', '日期系统应为 1900 或 1904。')
        if self._date_system != value:
            self._date_system = value
            self._book_dirty = self._invalidate = True
            for ws in self.sheets:
                ws._dirty.add('dates')
                ws._serials.clear()
            self._changed(False)

    @property
    def defined_names(self):
        return tuple(self._names)

    @property
    def media(self):
        unique = {}
        for ws in self.sheets:
            for picture in ws.images:
                unique[picture.data] = picture._image
        return tuple(unique.values())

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
            check(sheet._state == 'visible', 'E_FORMAT', '活动表必须可见。')
            self._active_id = sheet.id
            self._book_dirty = True
            for ws in self.sheets:
                ws._dirty.add('active')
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
        ws = Worksheet(self, self._validated_title(title), max(s.id for s in self.sheets) + 1)
        self._sheets.append(ws)
        self._book_dirty = self._invalidate = True
        self._changed()
        return ws

    def _apply_references(self, edits):
        updates, names = edits
        for ws, row, col, formula in updates:
            if '#REF!' in formula.text and '#REF!' not in ws._rows[row][col].text:
                self._ref_errors += 1
            ws._rows[row][col] = formula
            ws._dirty.add('values')
            ws._edited.add((row, col))
        self._book_dirty = True
        self._invalidate = True
        self._names = names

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
        resources = [self._source, self._package]
        self._source = self._package = None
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
        self._state = 'visible'
        self._styles = {}
        self._serials = {}
        self._merges = []
        self._groups = []
        self._arrays = []
        self._explicit_formats = set()
        self._pictures = []
        self._dirty = set()
        self._edited = set()
        self._restyled = set()
        self._shifts = []
        self._styled_count = 0
        self.row_dimensions = Dimensions(self, True)
        self.column_dimensions = Dimensions(self, False)

    def _touch(self, feature, structure=False):
        self._dirty.add(feature)
        if feature in ('values', 'structure', 'merges'):
            self._book._invalidate = True
        self._book._changed(structure)

    @property
    def merged_cells(self):
        return tuple(region.ref for region in self._merges)

    def _check_value_target(self, row, col):
        for region in self._merges:
            if contains(region, row, col) and (row, col) != region[:2]:
                raise LiteExcelError('E_CONFLICT', '合并区仅允许写入左上角。', sheet=self.title,
                                     cell=coordinate(row, col))
        for region in self._groups:
            if contains(region, row, col):
                raise LiteExcelError('E_UNSUPPORTED', '不能单独修改共享或数组公式区域。',
                                     sheet=self.title, cell=coordinate(row, col))

    def _stale_array_result(self, row, col):
        return self._book._invalidate and any(
            region[:2] != (row, col) and contains(region, row, col) for region in self._arrays)

    def merge_cells(self, ref):
        self._book._check_edit()
        region = Range.from_a1(ref)
        self._bounds(region.r2, region.c2)
        check(region[:2] != region[2:], 'E_FORMAT', '合并区域至少需要两个单元格。')
        check(not self._book.write_only or region.r1 > self._height, 'E_WRITE_ONLY', '不能回改已提交行。')
        check(not any(overlaps(region, other) for other in self._merges + self._groups),
              'E_CONFLICT', '合并区域重叠或覆盖公式组。', sheet=self.title, cell=region.ref)
        for row, cells in self._rows.items():
            if region.r1 <= row <= region.r2:
                check(not any(region.c1 <= c <= region.c2 and (row, c) != region[:2] for c in cells),
                      'E_CONFLICT', '合并会覆盖已有值。', sheet=self.title, cell=region.ref)
        self._merges.append(region)
        self._touch('merges', True)

    def unmerge_cells(self, ref):
        self._random_access()
        region = Range.from_a1(ref)
        check(region in self._merges, 'E_CONFLICT', '需要完整匹配已有合并区。')
        self._merges.remove(region)
        self._touch('merges', True)

    @property
    def images(self):
        return tuple(self._pictures)

    def _attach(self, image, anchor):
        check(isinstance(image, Image), 'E_FORMAT', '需要 Image 图片对象。')
        limits = self._book.limits
        check(len(image.data) <= limits.max_image_bytes, 'E_LIMIT', '单图超过限额。')
        total = 0
        for existing in self._book.media:
            if existing.digest == image.digest and existing.data == image.data:
                image = existing
                break
            total += len(existing.data)
        else:
            check(total + len(image.data) <= limits.max_media_bytes, 'E_LIMIT', '图片总量超过限额。')
        picture = Picture(self, image, anchor)
        self._pictures.append(picture)
        return picture

    def add_image(self, image, anchor):
        self._book._check_edit()
        picture = self._attach(image, anchor)
        self._touch('images')
        return picture

    def remove_image(self, picture):
        self._book._check_edit()
        check(picture in self._pictures, 'E_CONFLICT', '图片实例不属于此工作表。')
        self._pictures.remove(picture)
        self._touch('images')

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
            edits = edit_references(self._book, self, rename=value)
            self._book._apply_references(edits)
            self._title = value
            self._book._changed()

    @property
    def max_row(self):
        self._book._check_open()
        if self._book.read_only and self._book._source_format == 'csv':
            return None
        return max([self._height] + [region.r2 for region in self._merges])

    @property
    def max_column(self):
        self._book._check_open()
        if self._book.read_only and self._book._source_format == 'csv':
            return None
        width = max(self._widths.values()) if self._widths else self._stream_width
        return max([width] + [region.c2 for region in self._merges])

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
        self._check_value_target(row, col)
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
        self._serials.pop((row, col), None)
        self._edited.add((row, col))
        self._touch('values', bool(growth))

    def _style(self, row, col, field, value):
        self._random_access()
        self._bounds(row, col)
        point = (row, col)
        growth = max(0, col - self._widths.get(row, 0))
        self._check_count(self._count + growth)
        index = self._book.styles.derive(self._styles.get(point, 0), field, value)
        self._styles[point] = index
        if field == 'number_format':
            self._explicit_formats.add(point)
        if growth:
            self._widths[row] = col
            self._height = max(row, self._height)
            self._count += growth
        self._restyled.add(point)
        self._touch('styles', bool(growth))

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
            if value is not None and (self._merges or self._groups):
                self._check_value_target(self._height + 1, col)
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
            if self._book._source_format == 'xlsx':
                self._edited.update((self._height, c) for c in range_iter(1, len(values) + 1))
        self._formulas += sum(isinstance(v, Formula) for v in values)
        self._touch('values', True)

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
            end = self.max_row if last is None else last
            for r in range_iter(first, end + 1):
                cells = self._rows.get(r, {})
                values = [cells.get(c) for c in range_iter(1, self._widths.get(r, 0) + 1)]
                if self._arrays and self._book._invalidate:
                    for c in cells:
                        if self._stale_array_result(r, c):
                            values[c - 1] = None
                yield values

    def _export_rows(self):
        if self._spool is not None:
            return iter(self._spool)
        def rows():
            width = self.max_column if self._book._source_format in ('xls', 'xlsx') or self._merges else None
            if width:
                self._check_count(width * self.max_row)
            for r, row in enumerate(self._records(), 1):
                if width and len(row) < width:
                    row = list(row) + [None] * (width - len(row))
                for region in self._merges:
                    if region.r1 <= r <= region.r2:
                        start = region.c1 if r == region.r1 else region.c1 - 1
                        row[start:region.c2] = [None] * (region.c2 - start)
                yield [(kind(v), v if isinstance(v, Formula) else field_text(v)) for v in row]
        return rows()

    def iter_rows(self, min_row=1, min_col=1, max_row=None, max_col=None, values_only=False):
        self._book._check_open()
        check(not self._book.write_only, 'E_WRITE_ONLY', '只写模式不支持读取。')
        self._bounds(min_row, min_col)
        if max_col is None and self._book._source_format in ('xls', 'xlsx') and self.max_column >= min_col:
            max_col = self.max_column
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
                    styles = getattr(row, 'styles', {})
                    yield tuple(Cell(self, r, c, row[c - 1] if c <= len(row) else None,
                                     styles.get(c, 0)) for c in cols)
                else:
                    yield tuple(Cell(self, r, c) for c in cols)
                current()
        return iterate()

    def _shift(self, rows, idx, amount, delete):
        self._random_access()
        positive(amount)
        self._bounds(idx if rows else 1, 1 if rows else idx)
        self._bounds(amount if rows else 1, 1 if rows else amount)
        shift = (rows, idx, amount, delete)
        edits = edit_references(self._book, self, shift=shift)

        def moved(n):
            return shifted_index(n, idx, amount, delete)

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
        merges = []
        for region in self._merges:
            check(moved(region.r1 if rows else region.c1) is not None, 'E_CONFLICT',
                  '删除合并区主格前请先取消合并。', sheet=self.title, cell=region.ref)
            new = shifted_region(region, *shift)
            self._bounds(new.r2, new.c2)
            if new[:2] != new[2:]:
                merges.append(new)
        dimensions = self.row_dimensions if rows else self.column_dimensions
        dims = {moved(k): v for k, v in dimensions.data.items() if moved(k) is not None}
        if dims:
            self._bounds(max(dims) if rows else 1, 1 if rows else max(dims))

        def move_point(point):
            r, c = point
            return (moved(r), c) if rows else (r, moved(c))

        pictures = []
        for pic in self.images:
            if pic.anchor_type == 'absoluteAnchor' or pic._edit_as == 'absolute':
                continue
            start = move_point(pic._point)
            end = move_point(pic._end) if pic._end and pic._edit_as == 'twoCell' else pic._end
            check(None not in start and (not end or None not in end), 'E_CONFLICT', '删除范围覆盖图片锚点。')
            self._bounds(*start)
            if end:
                self._bounds(*end)
            pictures.append((pic, start, end))
        styles = {move_point(p): v for p, v in self._styles.items() if None not in move_point(p)}
        serials = {move_point(p): v for p, v in self._serials.items() if None not in move_point(p)}
        self._book._apply_references(edits)
        if self._book._source_format in ('xls', 'xlsx'):
            self._shifts.append(shift)
            self._edited = {move_point(p) for p in self._edited if None not in move_point(p)}
            self._restyled = {move_point(p) for p in self._restyled if None not in move_point(p)}
        if not rows:
            for ws, r, c, formula in edits[0]:
                if ws is self and moved(c) is not None:
                    grid[r][moved(c)] = formula
        self._styles, self._serials = styles, serials
        self._explicit_formats = {move_point(p) for p in self._explicit_formats if None not in move_point(p)}
        self._merges, dimensions.data = merges, dims
        for pic, point, end in pictures:
            pic._point, pic._end = point, end
            pic._updates.add('structure')
            self._dirty.add('images')
        self._widths, self._rows, self._count = widths, grid, count
        self._stream_width = 0
        self._height = height
        self._formulas = sum(isinstance(v, Formula) for row in grid.values() for v in row.values())
        self._touch('structure', True)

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


def _style_property(name):
    def get(cell):
        return getattr(cell._sheet._book.styles[cell.style_id], name)

    def set_value(cell, value):
        cell._sheet._style(cell.row, cell.column, name, value)
    return property(get, set_value)


class Cell(object):
    """A coordinate view, or an immutable snapshot in a read-only iterator."""
    __slots__ = ('_sheet', '_row', '_column', '_snapshot', '_style_snapshot')

    def __init__(self, sheet, row, column, snapshot=None, style_id=0):
        self._sheet = sheet
        self._row = row
        self._column = column
        self._snapshot = snapshot
        self._style_snapshot = style_id

    @property
    def style_id(self):
        self._sheet._book._check_open()
        if self._sheet._book.read_only:
            return self._style_snapshot
        return self._sheet._styles.get((self.row, self.column), 0)

    font = _style_property('font')
    fill = _style_property('fill')
    border = _style_property('border')
    alignment = _style_property('alignment')
    number_format = _style_property('number_format')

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
        if self._sheet._arrays and self._sheet._stale_array_result(self.row, self.column):
            return None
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
        self.value = None if text is None else new_formula(text)

    @property
    def cached_value(self):
        value = self._raw
        return value.cached if isinstance(value, Formula) else None

    @property
    def cache_state(self):
        value = self._raw
        if not isinstance(value, Formula) or value.state == 'absent':
            return 'absent'
        return 'stale' if self._sheet._book._invalidate else value.state
