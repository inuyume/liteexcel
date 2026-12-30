# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import os
import sys

from .compat import as_text, path_of
from .core import Workbook
from .detector import resolve_format
from .engines.base import SavePlan, SaveReport
from .errors import LiteExcelError, check
from .storage import Destination, Source


def capabilities():
    missing = []
    for name in ('csv', 'zlib'):
        try:
            __import__(name)
        except ImportError:
            missing.append(name)
    return dict(python=sys.version.split()[0], engines=[] if 'csv' in missing else ['csv'],
                missing_modules=missing)


def _csv():
    try:
        from .engines import csv_engine
    except ImportError:
        raise LiteExcelError('E_UNSUPPORTED', '当前环境缺少 CSV 引擎所需的标准库模块。', format='csv')
    return csv_engine


def _boolean_flags(*flags):
    check(all(isinstance(x, bool) for x in flags), 'E_FORMAT', '开关参数必须为布尔值。')


def load(source, format=None, read_only=False, preserve=True, limits=None, **opts):
    """Open an editable CSV or a lazy, read-only row source."""
    _boolean_flags(read_only, preserve)
    path = path_of(source)
    hint = path
    if path is None and format is None:
        hint = path_of(getattr(source, 'name', None))
    fmt = resolve_format(hint, format)
    engine = _csv()
    options = engine.Options(opts, reading=True)
    book = Workbook(limits=limits)
    book._source_format = fmt
    book._preserve = preserve
    book._read_only = read_only
    try:
        book._source = Source(source, path, book.limits.max_input_bytes)
        engine.read(book, book._source, options, read_only)
    except LiteExcelError as exc:
        book.close()
        exc.format = exc.format or fmt
        raise
    except (IOError, OSError, ValueError, TypeError):
        book.close()
        raise LiteExcelError('E_IO', '打开 CSV 失败。', format=fmt)
    except BaseException:
        book.close()
        raise
    return book


def _current(book, revision, verify_content=True):
    book._check_open()
    check(revision == book.revision, 'E_CONFLICT', '保存期间工作簿已改变。')
    if book._source is not None:
        book._source.check_version(verify_content)


def _prepare(book, target, format=None, mode=None, strict=True, overwrite=False,
             sheet=None, projection=None, **opts):
    plan = SavePlan(book.revision, None, mode)
    try:
        _boolean_flags(strict, overwrite)
        path = path_of(target)
        plan.format = resolve_format(path, format, writing=True)
        can_preserve = book._preserve and book._source_format == plan.format
        if mode is None:
            mode = 'preserve' if can_preserve else 'rebuild'
        plan.mode = as_text(mode)
        check(plan.mode in ('preserve', 'rebuild'), 'E_FORMAT', '未知的保存模式。')
        check(plan.mode != 'preserve' or can_preserve, 'E_UNSUPPORTED', '当前工作簿不能使用保留模式。')
        _current(book, plan.revision)
        if book._source is not None:
            if book._source.caller_stream is not None:
                check(book._source.caller_stream is not target, 'E_CONFLICT', '不能将输入流同时用作输出流。')
            if book.read_only and path is not None and book._source.path is not None:
                check(os.path.normcase(path) != os.path.normcase(book._source.path),
                      'E_CONFLICT', '只读模式需要另存到不同的目标。')
        dest = Destination(target, path, overwrite, max(book.limits.max_input_bytes,
                                                       book.limits.max_output_bytes))
        check(projection in (None, 'values'), 'E_FORMAT', 'CSV 仅支持 values 投影。')
        if sheet is None:
            check(len(book.sheets) == 1, 'E_SHEET_REQUIRED', '多工作表导出 CSV 必须指定 sheet。')
            ws = book.active
        else:
            ws = book._select(sheet)
        plan.sheet = ws.title
        plan.sheet_count = 1
        if len(book.sheets) > 1:
            plan.record('omitted_sheets', len(book.sheets) - 1)
            plan.actions.append('drop')
            plan.warn('W_SHEET_SELECTION', 'CSV 只导出选中的工作表。')
        defaults = dict(book._dialect) if plan.mode == 'preserve' else {}
        defaults.update(opts)
        engine = _csv()
        plan.capabilities = engine.capabilities()
        options = engine.Options(defaults)
        engine.write(ws, options, plan=plan)
        _current(book, plan.revision, verify_content=False)
        plan.actions.append('rewrite')
        return plan, (dest, ws, options)
    except LiteExcelError as exc:
        plan.format = plan.format or exc.format
        exc.format = exc.format or plan.format
        plan.errors.append(exc)
    except (IOError, OSError, TypeError, ValueError):
        plan.errors.append(LiteExcelError('E_IO', '无法完成保存预检。', format=plan.format))
    plan.actions.append('reject')
    return plan, None


def plan_save(book, target, **opts):
    return _prepare(book, target, **opts)[0]


def save(book, target, **opts):
    plan, prepared = _prepare(book, target, **opts)
    if plan.errors:
        error = plan.errors[0]
        error.plan = plan
        raise error
    dest, ws, options = prepared
    engine = _csv()

    def write(handle):
        actual = engine.write(ws, options, handle=handle)
        check(actual == (plan.row_count, plan.byte_count), 'E_CONFLICT', '写入结果与预检不一致。')

    def validate(path):
        check(os.path.getsize(path) == plan.byte_count, 'E_CORRUPT', '临时文件长度与计划不一致。')
        return engine.validate(path, ws, options)

    def check_current():
        _current(book, plan.revision)

    try:
        verified = dest.commit(write, validate, check_current)
        if dest.path is not None and book._source is not None and book._source.path is not None:
            if os.path.normcase(dest.path) == os.path.normcase(book._source.path):
                book._source.version, book._source.digest = verified
                book._source.maximum = book.limits.max_output_bytes
    except LiteExcelError as exc:
        exc.format = exc.format or plan.format
        exc.plan = plan
        raise
    except (IOError, OSError, ValueError, TypeError):
        error = LiteExcelError('E_IO', '写入、校验或提交 CSV 失败。', format=plan.format)
        error.plan = plan
        raise error
    return SaveReport(plan)


def convert(src, dst, read_options=None, **opts):
    """Read options apply to the source; all other options apply to save()."""
    check(read_options is None or isinstance(read_options, dict), 'E_FORMAT', 'read_options 必须是字典。')
    with load(src, **(read_options or {})) as book:
        return book.save(dst, **opts)
