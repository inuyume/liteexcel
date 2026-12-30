# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import codecs
import csv
import io

from ..compat import PY2, as_text, is_integer, utf8
from ..core.coordinates import coordinate
from ..core.values import Formula, field_text, kind as value_kind
from ..detector import check_header
from ..errors import LiteExcelError, check
from ..limits import MIB
from ..storage import Source
from ..storage.transaction import write_all

# CPython's parser limit is process-wide (bytes on 2.7, characters on 3.x).
# Lift the stock 128 KiB ceiling once; never toggle it around individual reads.
if csv.field_size_limit() == 131072:
    csv.field_size_limit(MIB)


def capabilities():
    return dict(max_sheets=1, field_type='text', read_only=True, write_only=True,
                parser_limit=csv.field_size_limit())


def _csv_text(value):
    return value.encode('utf-8') if PY2 else value


def _symbol(value):
    value = as_text(value)
    check(len(value) == 1 and 0 < ord(value) < 128 and value not in '\r\n',
          'E_FORMAT', 'CSV 分隔符、引号和转义符须为单个非换行 ASCII 字符。')
    return value


class Options(object):
    def __init__(self, opts, reading=False):
        opts = dict(opts)
        self.encoding = as_text(opts.pop('encoding', 'utf-8-sig' if reading else 'utf-8'))
        self.errors = as_text(opts.pop('errors', 'strict'))
        check(self.errors in ('strict', 'replace', 'ignore'), 'E_FORMAT', '不支持的编码错误策略。')
        try:
            codec = codecs.lookup(self.encoding)
            self.encoding = as_text(codec.name)
            check(self.encoding in ('utf-8', 'utf-8-sig', 'utf-16', 'utf-16-le', 'utf-16-be',
                                    'utf-32', 'utf-32-le', 'utf-32-be', 'ascii', 'gb18030',
                                    'gbk', 'gb2312', 'big5', 'big5hkscs', 'shift_jis',
                                    'euc_jp', 'euc_kr') or self.encoding.startswith(('cp', 'iso8859-')),
                  'E_ENCODING', '此编码不在 CSV 支持的文本编码范围内。')
        except (LookupError, TypeError, ValueError):
            raise LiteExcelError('E_ENCODING', '未知或不支持的文本编码。')

        delimiter = _symbol(opts.pop('delimiter', ','))
        quote = _symbol(opts.pop('quotechar', '"'))
        escape = opts.pop('escapechar', None)
        if escape is not None:
            escape = _symbol(escape)
        check(len(set((delimiter, quote, escape))) == 3, 'E_FORMAT', 'CSV 方言字符不能冲突。')
        quoting = opts.pop('quoting', csv.QUOTE_MINIMAL)
        check(is_integer(quoting) and quoting in (csv.QUOTE_MINIMAL, csv.QUOTE_ALL, csv.QUOTE_NONE),
              'E_FORMAT', '仅支持 QUOTE_MINIMAL、QUOTE_ALL 和 QUOTE_NONE。')
        double = opts.pop('doublequote', True)
        check(isinstance(double, bool) and (escape or (double and quoting != csv.QUOTE_NONE)),
              'E_FORMAT', '关闭引号或双引号转义时需要 escapechar。')
        self.dialect = dict(delimiter=delimiter, quotechar=quote, escapechar=escape,
                            doublequote=double, quoting=quoting)
        self.params = self.dialect.copy()
        for key in ('delimiter', 'quotechar', 'escapechar'):
            if self.params[key]:
                self.params[key] = _csv_text(self.params[key])
        self.terminator = as_text(opts.pop('lineterminator', '\r\n'))
        check(self.terminator in ('\r\n', '\n'), 'E_FORMAT', '行结束符只能是 CRLF 或 LF。')
        if not reading:
            self.safe_text = opts.pop('safe_text', False)
            self.formula_mode = as_text(opts.pop('formula_mode', 'error'))
            check(isinstance(self.safe_text, bool), 'E_FORMAT', 'safe_text 必须为布尔值。')
            check(self.formula_mode in ('error', 'text', 'cached'), 'E_FORMAT', '公式导出策略无效。')
        check(not opts, 'E_FORMAT', '存在未知的 CSV 参数。')


def probe(source, options):
    with source.open() as raw:
        header = raw.read(8)
    check_header(header, options.encoding, options.dialect)
    # The incremental utf-8-sig decoder otherwise silently eats a partial BOM at EOF.
    if options.encoding == 'utf-8-sig' and header in (b'\xef', b'\xef\xbb'):
        options.encoding = 'utf-8'


class _Lines(object):
    """Bound the *logical* record while csv.reader consumes physical lines."""

    def __init__(self, stream, maximum, escape):
        self.stream = stream
        self.maximum = self.remaining = maximum
        self.escape = escape

    def __iter__(self):
        return self

    def __next__(self):
        parts = []
        while True:
            line = self.stream.readline(self.remaining + 1)
            if not line:
                if parts:
                    break
                raise StopIteration
            self.remaining -= len(utf8(line))
            check(self.remaining >= 0, 'E_LIMIT', 'CSV 记录超过字节限额。')
            check('\x00' not in line, 'E_FORMAT', 'CSV 不能包含 NUL。')
            parts.append(line)
            # 2.7 treats end-of-buffer as end-of-record even after an escaped
            # newline outside quotes. Feed such continuations in one buffer.
            if not PY2 or not self.escape or not line.endswith(('\r', '\n')):
                break
            before = line[:-1]
            if (len(before) - len(before.rstrip(self.escape))) % 2 == 0:
                break
        return _csv_text(''.join(parts))

    next = __next__


def iter_rows(source, options, limits, sheet):
    count = 0
    try:
        with source.open() as raw:
            with io.TextIOWrapper(raw, encoding=options.encoding, errors=options.errors,
                                  newline='') as text:
                lines = _Lines(text, limits.max_row_bytes, options.dialect['escapechar'])
                reader = csv.reader(lines, strict=True, **options.params)
                for r, row in enumerate(reader, 1):
                    lines.remaining = lines.maximum
                    count += len(row)
                    check(r <= limits.max_rows and len(row) <= limits.max_columns and
                          count <= limits.max_cells, 'E_LIMIT', 'CSV 超过行列或单元格限额。',
                          format='csv', sheet=sheet, cell=coordinate(r, max(1, len(row))))
                    if PY2:
                        row = [value.decode('utf-8') for value in row]
                    for c, value in enumerate(row, 1):
                        if len(utf8(value)) > limits.max_field_bytes:
                            raise LiteExcelError('E_LIMIT', 'CSV 字段超过字节限额。',
                                                 format='csv', sheet=sheet, cell=coordinate(r, c))
                    yield row
        source.check_version()
    except LiteExcelError as exc:
        exc.format = 'csv'
        exc.sheet = sheet
        raise
    except csv.Error as exc:
        if 'field larger' in str(exc):
            raise LiteExcelError('E_LIMIT', '字段超过 CSV 解析器限额。', format='csv', sheet=sheet)
        raise LiteExcelError('E_CORRUPT', 'CSV 引号或记录结构无效。', format='csv', sheet=sheet)
    except UnicodeError:
        raise LiteExcelError('E_ENCODING', '无法按指定编码解码 CSV。', format='csv', sheet=sheet)
    except (IOError, OSError, ValueError, TypeError):
        raise LiteExcelError('E_IO', 'CSV 读取失败。', format='csv', sheet=sheet)


def read(book, source, options, read_only):
    probe(source, options)
    book._dialect = options.dialect
    sheet = book.active

    def rows():
        return iter_rows(source, options, book.limits, sheet.title)

    if read_only:
        sheet._stream_rows = rows
    else:
        for values in rows():
            sheet._store_row(values)
        source.close()


def _project(sheet, options, plan=None):
    limits = sheet._book.limits
    parser_limit = csv.field_size_limit()
    for r, fields in enumerate(sheet._export_rows(), 1):
        row = []
        row_bytes = max(0, len(fields) - 1) + len(options.terminator)
        for c, (kind, text) in enumerate(fields, 1):
            if kind == 'formula':
                if options.formula_mode == 'error':
                    raise LiteExcelError('E_LOSS', '导出公式需要明确选择 formula_mode。',
                                         format='csv', sheet=sheet.title, cell=coordinate(r, c))
                if options.formula_mode == 'cached':
                    if not isinstance(text, Formula) or text.state != 'source' or sheet._book._invalidate:
                        raise LiteExcelError('E_CACHE_MISSING', '公式没有可用的源缓存或缓存已过期。',
                                             format='csv', sheet=sheet.title, cell=coordinate(r, c))
                    kind, text = value_kind(text.cached), field_text(text.cached)
                    if plan is not None:
                        if 'source_cache' not in plan.changes:
                            plan.warn('W_SOURCE_CACHE', '导出的是源文件缓存，未重新计算。')
                        plan.record('source_cache', cell=coordinate(r, c))
                elif isinstance(text, Formula):
                    text = text.text
            if plan is not None and kind != 'text':
                plan.record(kind + '_to_text', cell=coordinate(r, c))
            if options.encoding not in ('utf-8', 'utf-8-sig', 'gb18030'):
                try:
                    encoded = text.encode(options.encoding, options.errors)
                    projected = encoded.decode(options.encoding)
                except UnicodeError:
                    raise LiteExcelError('E_ENCODING', '目标编码无法表示该字段。', format='csv',
                                         sheet=sheet.title, cell=coordinate(r, c))
                if projected != text:
                    check(options.errors != 'strict', 'E_ENCODING', '编码转换无法无损往返。',
                          format='csv', sheet=sheet.title, cell=coordinate(r, c))
                    text = projected
                    if plan is not None:
                        plan.record('encoding_' + options.errors, cell=coordinate(r, c))
            if options.safe_text and kind in ('text', 'formula') and (
                    text.startswith(('\t', '\r', '\n')) or text.lstrip().startswith(('=', '+', '-', '@'))):
                text = "'" + text
                if plan is not None:
                    plan.record('safe_text', cell=coordinate(r, c))
            check('\x00' not in text, 'E_FORMAT', 'CSV 不能包含 NUL。', format='csv', sheet=sheet.title)
            size = len(utf8(text))
            if size > limits.max_field_bytes or (size if PY2 else len(text)) > parser_limit:
                raise LiteExcelError('E_LIMIT', '导出字段超过字节限额。', format='csv',
                                     sheet=sheet.title, cell=coordinate(r, c))
            row_bytes += size
            if row_bytes > limits.max_row_bytes:
                raise LiteExcelError('E_LIMIT', '导出记录超过字节限额。', format='csv',
                                     sheet=sheet.title, cell=coordinate(r, c))
            row.append(text)
        yield row


class _Encoder(object):
    def __init__(self, options):
        self.options = options
        self.buffer = io.BytesIO() if PY2 else io.StringIO(newline='')
        # Always quote both CR and LF, even if the requested terminator is LF.
        self.writer = csv.writer(self.buffer, lineterminator=_csv_text('\r\n'), **options.params)
        self.encoder = codecs.getincrementalencoder(options.encoding)('strict')
        self.first = True
        self.fix_escape = None
        esc = options.dialect['escapechar']
        if esc and options.dialect['quoting'] != csv.QUOTE_NONE:
            # Older writers quote an escape character but fail to double it.
            self.writer.writerow([_csv_text(esc)])
            if _csv_text(esc * 2) not in self.buffer.getvalue():
                self.fix_escape = esc

    def record(self, row, maximum):
        self.buffer.seek(0)
        self.buffer.truncate(0)
        writer = self.writer
        if (self.first and row and (row[0].startswith('%PDF-') or
                                   (row[0].startswith('\ufeff') and self.options.encoding == 'utf-8'))):
            check(self.options.dialect['quoting'] != csv.QUOTE_NONE, 'E_LOSS',
                  '首字段可能被误作文件签名，需允许引用。', format='csv')
            params = dict(self.options.params, quoting=csv.QUOTE_ALL)
            writer = csv.writer(self.buffer, lineterminator=_csv_text('\r\n'), **params)
        self.first = False
        if self.fix_escape:
            esc = self.fix_escape
            row = [field.replace(esc, esc * 2) for field in row]
        if PY2:
            row = [field.encode('utf-8') for field in row]
        writer.writerow(row)
        text = self.buffer.getvalue()
        if PY2:
            text = text.decode('utf-8')
        if self.options.terminator == '\n':
            text = text[:-2] + '\n'
        check(len(utf8(text)) <= maximum, 'E_LIMIT', '导出记录超过字节限额。', format='csv')
        return self.encoder.encode(text)


def write(sheet, options, handle=None, plan=None):
    """The dry run and the actual writer share all projection and encoding checks."""
    limits = sheet._book.limits
    total = rows = 0
    header = b''
    try:
        encoder = _Encoder(options)
        for row in _project(sheet, options, plan):
            data = encoder.record(row, limits.max_row_bytes)
            rows += 1
            total += len(data)
            check(total <= limits.max_output_bytes, 'E_LIMIT', '输出超过字节限额。', format='csv')
            if len(header) < 8:
                header += data[:8 - len(header)]
                check_header(header, options.encoding, options.dialect)
            if handle is not None:
                write_all(handle, data)
        tail = encoder.encoder.encode('', final=True)
        total += len(tail)
        check(total <= limits.max_output_bytes, 'E_LIMIT', '输出超过字节限额。', format='csv')
        if tail and handle is not None:
            write_all(handle, tail)
    except csv.Error:
        raise LiteExcelError('E_LOSS', '当前 CSV 方言无法表达此记录。', format='csv', sheet=sheet.title)
    except UnicodeError:
        raise LiteExcelError('E_ENCODING', '无法按指定编码写入 CSV。', format='csv', sheet=sheet.title)
    if plan is not None:
        plan.row_count, plan.byte_count = rows, total
        if 'safe_text' in plan.changes:
            plan.warn('W_SAFE_TEXT', '已按 safe_text 策略添加前导单引号。')
        if 'encoding_' + options.errors in plan.changes:
            plan.warn('W_ENCODING', '已按指定策略处理无法编码的字符。')
    return rows, total


def validate(path, sheet, options):
    limits = sheet._book.limits
    source = Source(path, path, limits.max_output_bytes)
    try:
        actual = iter_rows(source, options, limits, sheet.title)
        for expected in _project(sheet, options):
            check(next(actual, None) == expected, 'E_CORRUPT', '临时 CSV 回读内容不一致。', format='csv')
        check(next(actual, None) is None, 'E_CORRUPT', '临时 CSV 行数不一致。', format='csv')
        return source.version, source.digest
    finally:
        source.close()
