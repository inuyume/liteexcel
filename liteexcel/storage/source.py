# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import errno
import hashlib
import io
import os
import stat
import tempfile

from ..compat import binary_type
from ..errors import LiteExcelError, check


def file_version(path):
    try:
        info = os.stat(path)
    except OSError as exc:
        if exc.errno == errno.ENOENT:
            return None
        raise
    check(stat.S_ISREG(info.st_mode), 'E_IO', '路径必须指向普通文件。')
    # ctime can change on the atomic rename of a successfully validated file.
    return (info.st_dev, info.st_ino, info.st_size, getattr(info, 'st_mtime_ns', info.st_mtime))


def fingerprint(path, maximum):
    """Detect same-size rewrites even within one filesystem clock tick."""
    digest = hashlib.sha256()
    with io.open(path, 'rb') as handle:
        while True:
            block = handle.read(min(65536, maximum + 1))
            if not block:
                return digest.digest()
            maximum -= len(block)
            check(maximum >= 0, 'E_LIMIT', '文件校验超过字节限额。')
            digest.update(block)


def _read(handle, size):
    data = handle.read(size)
    check(isinstance(data, binary_type) and len(data) <= size, 'E_FORMAT',
          '输入流必须按指定长度返回二进制数据。')
    return data


class _View(io.RawIOBase):
    """Independent cursor per iterator. Closing a view never closes its source."""

    def __init__(self, source):
        self.source = source
        self.offset = 0
        self.digest = hashlib.sha256() if source.path is not None else None

    def readable(self):
        return True

    def readinto(self, buffer):
        source = self.source
        handle = source.handle
        check(handle is not None, 'E_CLOSED', '输入已关闭。')
        size = min(len(buffer), source.maximum - self.offset + 1)
        handle.seek(source.start + self.offset)
        data = _read(handle, size)
        self.offset += len(data)
        check(self.offset <= source.maximum, 'E_LIMIT', '输入超过字节限额。')
        if self.digest is not None:
            self.digest.update(data)
            if self.offset == source.version[2]:
                source._check_digest(self.digest.digest())
        buffer[:len(data)] = data
        return len(data)


class Source(object):
    def __init__(self, source, path, maximum):
        self.path = path
        self.maximum = maximum
        self.start = 0
        self.handle = None
        self.version = None
        self.digest = None
        self.caller_stream = source if path is None else None
        self.owned = False
        try:
            if path is not None:
                self.version = file_version(path)
                check(self.version is not None, 'E_IO', '输入文件不存在。')
                check(self.version[2] <= maximum, 'E_LIMIT', '输入超过字节限额。')
                self.handle = io.open(path, 'rb')
                self.owned = True
            else:
                check(hasattr(source, 'read'), 'E_FORMAT', '需要路径或二进制输入流。')
                try:
                    self.start = source.tell()
                    source.seek(self.start)
                except (AttributeError, IOError, OSError, ValueError):
                    self._stage(source)
                else:
                    self.handle = source
        except (IOError, OSError, ValueError, TypeError):
            self.close()
            raise LiteExcelError('E_IO', '无法打开或暂存输入。')
        except BaseException:
            self.close()
            raise

    def _stage(self, source):
        self.start = 0
        self.handle = tempfile.TemporaryFile(mode='w+b')
        self.owned = True
        remaining = self.maximum
        while True:
            data = _read(source, min(65536, remaining + 1))
            if not data:
                break
            remaining -= len(data)
            check(remaining >= 0, 'E_LIMIT', '输入暂存超过字节限额。')
            self.handle.write(data)
        self.handle.flush()

    def _check_digest(self, digest):
        if self.digest is None:
            self.digest = digest
        check(self.digest == digest, 'E_CONFLICT', '源文件内容已被更改。')

    def check_version(self, verify_content=False):
        if self.path is not None:
            check(file_version(self.path) == self.version, 'E_CONFLICT', '源文件已被更改。')
            if verify_content:
                self._check_digest(fingerprint(self.path, self.maximum))

    def open(self):
        self.check_version()
        return io.BufferedReader(_View(self))

    def close(self):
        handle, self.handle = self.handle, None
        if handle is not None and self.owned:
            handle.close()
