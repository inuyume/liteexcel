# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import errno
import io
import os
import tempfile

from ..errors import LiteExcelError, check
from ..compat import is_integer
from .source import file_version, fingerprint


def write_all(handle, data):
    offset, chunk = 0, len(data)
    while offset < len(data):
        part = data[offset:offset + chunk]
        size = handle.write(part)
        if size is None:
            # Python 2 file.write and some user sinks return None on success.
            check(not isinstance(handle, io.RawIOBase), 'E_IO', '输出流暂时不可写。')
            size = len(part)
        check(is_integer(size) and 0 < size <= len(part), 'E_IO', '输出流未写入完整数据。')
        offset += size
        chunk = size


class Destination(object):
    def __init__(self, target, path, overwrite, maximum):
        self.path = path
        self.maximum = maximum
        self.stream = target if path is None else None
        self.version = None
        if path is None:
            check(hasattr(target, 'write') and not isinstance(target, io.TextIOBase),
                  'E_FORMAT', '需要二进制输出流。')
            check(not getattr(target, 'closed', False), 'E_IO', '输出流已关闭。')
            if hasattr(target, 'writable'):
                check(target.writable(), 'E_IO', '输出流不可写。')
            return
        directory = os.path.dirname(path)
        check(os.path.isdir(directory) and os.access(directory, os.W_OK), 'E_IO',
              '目标目录不存在或不可写。')
        self.version = file_version(path)
        if os.path.lexists(path):
            check(overwrite, 'E_CONFLICT', '目标已存在，需要明确指定 overwrite=True。')
            check(self.version is not None and not os.path.islink(path), 'E_CONFLICT',
                  '只允许覆盖普通文件。')
            check(os.access(path, os.W_OK), 'E_IO', '目标文件不可写。')
            check(hasattr(os, 'replace') or os.name == 'posix', 'E_UNSUPPORTED',
                  '此平台不支持原子替换，请另存。')
            check(self.version[2] <= maximum, 'E_LIMIT', '覆盖目标超过校验字节限额。')
            self.digest = fingerprint(path, maximum)

    def commit(self, write, validate, check_current):
        if self.path is None:
            write(self.stream)
            check_current()
            return
        fd, temporary = tempfile.mkstemp(prefix='.liteexcel-', suffix='.tmp',
                                         dir=os.path.dirname(self.path))
        try:
            with io.open(fd, 'wb', closefd=False) as handle:
                write(handle)
                handle.flush()
                os.fsync(fd)
            os.close(fd)
            fd = None
            verified = validate(temporary)
            check_current()
            check(file_version(self.path) == self.version, 'E_CONFLICT',
                  '保存过程中目标已更改。')
            if self.version is not None:
                check(fingerprint(self.path, self.maximum) == self.digest, 'E_CONFLICT',
                      '保存过程中目标内容已更改。')
                getattr(os, 'replace', os.rename)(temporary, self.path)
                temporary = None
            else:
                self._publish_new(temporary)
                if os.name == 'nt':
                    temporary = None
            return verified
        finally:
            if fd is not None:
                os.close(fd)
            if temporary is not None:
                os.unlink(temporary)

    def _publish_new(self, temporary):
        # A check followed by POSIX rename could silently overwrite a racing creator.
        try:
            if os.name == 'nt':
                os.rename(temporary, self.path)
            else:
                os.link(temporary, self.path)
        except OSError as exc:
            if exc.errno == errno.EEXIST or os.path.lexists(self.path):
                raise LiteExcelError('E_CONFLICT', '目标已由其他程序创建。')
            raise
