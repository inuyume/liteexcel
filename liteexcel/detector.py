# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import os

from .compat import as_text
from .errors import LiteExcelError, check

OLE_SIGNATURE = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'


def resolve_format(path, requested, writing=False):
    ext = os.path.splitext(path)[1][1:].lower() if path else ''
    if requested is None:
        check(ext in ('csv', 'xls', 'xlsx'), 'E_FORMAT',
              '请通过文件扩展名或 format 指定格式。')
        requested = ext
    else:
        requested = as_text(requested).lower()
        check(not ext or ext == requested or
              (not writing and ext not in ('csv', 'xls', 'xlsx', 'xlsb', 'xlsm')),
              'E_FORMAT', '指定格式与扩展名冲突。', format=requested)
    check(requested in ('csv', 'xls', 'xlsx'), 'E_UNSUPPORTED', '当前版本支持 CSV、XLS 和 XLSX。',
          format=requested)
    return requested


def detect(source, path, requested):
    with source.open() as raw:
        signature = raw.read(8)
    suffix = os.path.splitext(path)[1].lower() if path else ''
    if signature.startswith((b'PK\x03\x04', b'PK\x05\x06')):
        if requested is None and suffix not in ('.csv', '.xls', '.xlsm', '.xlsb'):
            return 'xlsx'
    if signature == OLE_SIGNATURE and not requested and suffix not in ('.csv', '.xlsx', '.xlsm', '.xlsb'):
        return 'xls'  # The engine still checks directory entries and the BIFF BOF.
    return resolve_format(path, requested)


def check_header(header, encoding, dialect):
    # Signatures only identify containers. They are not proof of an Excel file.
    if header.startswith((OLE_SIGNATURE, b'PK\x03\x04',
                          b'PK\x05\x06', b'PK\x07\x08', b'\x89PNG\r\n\x1a\n',
                          b'\xff\xd8\xff', b'\x1f\x8b', b'%PDF-', b'\x7fELF')):
        raise LiteExcelError('E_FORMAT', '二进制容器不能作为 CSV 读取。', format='csv')
    if not encoding.startswith(('utf-16', 'utf-32')):
        extra = ''.join(dialect[k] or '' for k in ('delimiter', 'quotechar', 'escapechar'))
        allowed = bytearray(('\t\r\n' + extra).encode('ascii'))
        controls = sum(b < 32 and b not in allowed for b in bytearray(header))
        check(b'\x00' not in header and controls < 3,
              'E_FORMAT', '文件头含二进制控制字符。', format='csv')
