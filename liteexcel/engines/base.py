# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

from ..errors import LiteExcelError


class SavePlan(object):
    """Result of a dry run; never used as authority to overwrite a file."""

    def __init__(self, revision, format, mode):
        self.revision = revision
        self.format = format
        self.mode = mode
        self.sheet = None
        self.capabilities = {}
        self.sheet_count = self.row_count = self.byte_count = 0
        self.changes = {}
        self.samples = {}
        self.warnings = []
        self.errors = []
        self.actions = []

    @property
    def ok(self):
        return not self.errors

    def record(self, code, count=1, cell=None):
        self.changes[code] = self.changes.get(code, 0) + count
        if cell:
            samples = self.samples.setdefault(code, [])
            if len(samples) < 5:
                samples.append(cell)

    def warn(self, code, message):
        self.warnings.append(LiteExcelError(code, message, format=self.format, sheet=self.sheet))


class SaveReport(object):
    def __init__(self, plan):
        self.plan = plan
        self.format = plan.format
        self.sheet_count = plan.sheet_count
        self.row_count = plan.row_count
        self.byte_count = plan.byte_count
        self.changes = plan.changes
        self.samples = plan.samples
        self.warnings = plan.warnings
