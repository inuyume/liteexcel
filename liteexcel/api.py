# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import os
import sys

from .compat import as_text, path_of
from .core import Workbook
from .detector import resolve_format, detect
from .engines.base import SavePlan, SaveReport
from .errors import LiteExcelError, check
from .storage import Destination, Source


def capabilities():
    missing = []
    for name in ('csv', 'zlib', 'zipfile', 'xml.parsers.expat', 'xml.etree.ElementTree'):
        try:
            __import__(name)
        except ImportError:
            missing.append(name)
    engines = [] if 'csv' in missing else ['csv']
    engines.append('xls')
    if not set(missing) - {'csv'}:
        engines.append('xlsx')
    return dict(python=sys.version.split()[0], engines=engines, missing_modules=missing)


def _engine(fmt):
    try:
        if fmt == 'xls':
            from .engines import xls
            return xls
        if fmt == 'xlsx':
            from .engines import xlsx
            return xlsx
        from .engines import csv_engine
    except ImportError:
        raise LiteExcelError('E_UNSUPPORTED', '当前环境缺少该引擎所需的标准库模块。', format=fmt)
    return csv_engine


def _boolean_flags(*flags):
    check(all(isinstance(x, bool) for x in flags), 'E_FORMAT', '开关参数必须为布尔值。')


def load(source, format=None, read_only=False, preserve=True, limits=None, **opts):
    """Open a workbook from a path or from the current position in a binary stream."""
    _boolean_flags(read_only, preserve)
    path = path_of(source)
    hint = path
    if path is None and format is None:
        hint = path_of(getattr(source, 'name', None))
    fmt = None
    book = Workbook(limits=limits)
    book._preserve = preserve
    book._read_only = read_only
    try:
        book._source = Source(source, path, book.limits.max_input_bytes)
        fmt = detect(book._source, hint, format)
        book._source_format = fmt
        engine = _engine(fmt)
        if fmt != 'csv':
            check(not opts, 'E_FORMAT', '存在未知的 Excel 读取参数。')
            options = None
        else:
            options = engine.Options(opts, reading=True)
        engine.read(book, book._source, options, read_only)
    except LiteExcelError as exc:
        book.close()
        exc.format = exc.format or fmt
        raise
    except (IOError, OSError, ValueError, TypeError):
        book.close()
        raise LiteExcelError('E_IO', '打开工作簿失败。', format=fmt)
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
        engine = _engine(plan.format)
        plan.capabilities = engine.capabilities()
        if plan.format != 'csv':
            check(sheet is None and projection is None and not opts, 'E_FORMAT', '存在未知的 Excel 保存参数。')
            archive = engine.prepare(book, plan, strict)
            try:
                _current(book, plan.revision, verify_content=False)
                return plan, (dest, book, archive)
            except BaseException:
                archive.close()
                raise
        check(projection in (None, 'values'), 'E_FORMAT', 'CSV 仅支持 values 投影。')
        if sheet is None:
            check(len(book.sheets) == 1, 'E_SHEET_REQUIRED', '多工作表导出 CSV 必须指定 sheet。')
            ws = book.active
        else:
            ws = book._select(sheet)
        plan.sheet = ws.title
        plan.sheet_count = 1
        resources = {'styles': ws._styled_count if book.read_only else len(ws._styles),
                     'images': len(ws.images), 'merges': len(ws.merged_cells),
                     'dimensions': len(ws.row_dimensions.data) + len(ws.column_dimensions.data)}
        if book._package and book._package.protected:
            resources['template_parts'] = len(book._package.protected)
        if book._source_format in ('xls', 'xlsx') or any(resources.values()):
            check(projection == 'values', 'E_LOSS', '导出 CSV 需要 projection="values" 授权文本投影。')
            for name, count in resources.items():
                if count:
                    plan.record('dropped_' + name, count)
            plan.actions.append('drop')
            plan.warn('W_VALUES_ONLY', 'CSV 仅保留所选表的字段值。')
        if len(book.sheets) > 1:
            plan.record('omitted_sheets', len(book.sheets) - 1)
            plan.actions.append('drop')
            plan.warn('W_SHEET_SELECTION', 'CSV 只导出选中的工作表。')
        defaults = dict(book._dialect) if plan.mode == 'preserve' else {}
        defaults.update(opts)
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
    plan, prepared = _prepare(book, target, **opts)
    if prepared and plan.format != 'csv':
        prepared[2].close()
    return plan


def save(book, target, **opts):
    plan, prepared = _prepare(book, target, **opts)
    if plan.errors:
        error = plan.errors[0]
        error.plan = plan
        raise error
    dest, ws, options = prepared
    engine = _engine(plan.format)

    def write(handle):
        if plan.format != 'csv':
            if dest.path is None:
                # A caller-owned stream cannot roll back after the first write.
                engine.validate(None, book, options)
            actual = engine.write(options, handle, plan)
        else:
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
        error = LiteExcelError('E_IO', '写入、校验或提交工作簿失败。', format=plan.format)
        error.plan = plan
        raise error
    finally:
        if plan.format != 'csv':
            options.close()
    return SaveReport(plan)


def convert(src, dst, read_options=None, **opts):
    """Read options apply to the source; all other options apply to save()."""
    check(read_options is None or isinstance(read_options, dict), 'E_FORMAT', 'read_options 必须是字典。')
    with load(src, **(read_options or {})) as book:
        return book.save(dst, **opts)
