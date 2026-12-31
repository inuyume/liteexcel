# -*- coding: utf-8 -*-
"""BIFF8 FONT, FORMAT, XF and PALETTE. Keep the native IDs at this boundary."""
from __future__ import absolute_import, division, print_function, unicode_literals

import binascii
import struct

from ...compat import range_iter, utf16_length
from ...core.dates import BUILTIN, date_kind
from ...errors import check
from ...styles import Font, Color, Side, Border, PatternFill, Alignment, Style, StylePool
from .records import FONT, FORMAT, XF, STYLE, PALETTE, u16, parse_string, string, record

DEFAULT_PALETTE = (
    '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF '
    '800000 008000 000080 808000 800080 008080 C0C0C0 808080 '
    '9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF '
    '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF '
    '00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 '
    '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 '
    '003366 339966 003300 333300 993300 993366 333399 333333').split()

LINES = (None, 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed',
         'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot')
FILLS = ('none', 'solid', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical',
         'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical',
         'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625')
HORIZ = ('general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed')
VERT = ('top', 'center', 'bottom', 'justify', 'distributed')
UNDERLINE = {0: None, 1: 'single', 2: 'double', 0x21: 'singleAccounting', 0x22: 'doubleAccounting'}
_FONT = struct.Struct('<5H4B')
_XF = struct.Struct('<3H4BIIH')

# The legacy file format stores these locale-dependent built-ins as FORMAT records.
_MONEY = {
    5: '"$"#,##0_);("$"#,##0)', 6: '"$"#,##0_);[Red]("$"#,##0)',
    7: '"$"#,##0.00_);("$"#,##0.00)', 8: '"$"#,##0.00_);[Red]("$"#,##0.00)',
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
}


def _font_id(index):
    return index if index < 4 else index + 1


class StyleTable(object):
    def __init__(self):
        self.palette = list(DEFAULT_PALETTE)
        self.used = set()
        self.fonts, self.xfs, self.styles = [], [], []
        self.formats = {}
        self.lookup, self.native = {}, {}

    def add(self, code, data):
        if code == FONT:
            check(len(self.fonts) < 1022, 'E_LIMIT', 'BIFF8 字体数过多。')
            self.fonts.append(data)
        elif code == FORMAT:
            index = u16(data)
            check(index not in self.formats and index <= 392, 'E_CORRUPT', '数字格式编号重复或无效。')
            check(0 < u16(data, 2) <= 255, 'E_CORRUPT', '数字格式文本长度无效。')
            self.formats[index] = parse_string(data, 2)
        elif code == XF:
            check(len(self.xfs) < 4050, 'E_LIMIT', 'BIFF8 XF 数量超过限额。')
            self.xfs.append(data)
        elif code == STYLE:
            check(len(self.styles) < 4050, 'E_LIMIT', '样式记录过多。')
            self.styles.append(data)
        elif code == PALETTE:
            check(len(data) == 226 and u16(data) == 56, 'E_CORRUPT', '调色板长度无效。')
            self.palette = [binascii.hexlify(data[i:i + 3]).decode('ascii').upper()
                            for i in range_iter(2, 226, 4)]

    def _color(self, index):
        if index in (64, 65, 72, 81, 0x7fff):
            return None
        check(0 <= index <= 63, 'E_CORRUPT', '调色板引用无效。')
        if index < 8:
            return Color(rgb=DEFAULT_PALETTE[index])
        self.used.add(index - 8)
        return Color(rgb=self.palette[index - 8])

    def _font(self, data):
        height, flags, icv, weight, _, line, _, _, _ = _FONT.unpack_from(data)
        name = parse_string(data, 14, True)
        check(0 < utf16_length(name) <= 31 and '\x00' not in name and (not height or 20 <= height <= 8191),
              'E_CORRUPT', '字体名称或字号无效。')
        return Font(name=name, size=height / 20 if height else 10,
                    bold=True if weight >= 600 else None, italic=True if flags & 2 else None,
                    strike=True if flags & 8 else None, underline=UNDERLINE[line], color=self._color(icv))

    def _style(self, data, fonts, codes):
        font, fmt, flags, align, rot, indent, _, sides, extra, fill = _XF.unpack(data)
        check(font in fonts and (fmt < 164 or fmt in codes), 'E_CORRUPT', 'XF 的字体或格式编号越界。')
        if not flags & 4:
            parent = flags >> 4
            check(parent < len(self.xfs) and u16(self.xfs[parent], 4) & 4,
                  'E_CORRUPT', 'XF 父样式无效。')
        def edge(line, color):
            style = LINES[line & 15]
            return Side(style, self._color(color & 127) if color & 127 else None)
        border = Border(edge(sides, sides >> 16), edge(sides >> 4, sides >> 23),
                        edge(sides >> 8, extra), edge(sides >> 12, extra >> 7),
                        edge(extra >> 21, extra >> 14), bool(sides & (1 << 31)), bool(sides & (1 << 30)))
        pattern = PatternFill(FILLS[extra >> 26], self._color(fill & 127), self._color((fill >> 7) & 127))
        horizontal = HORIZ[align & 7]
        vertical = VERT[(align >> 4) & 7]
        alignment = Alignment(None if horizontal == 'general' else horizontal,
                              None if vertical == 'bottom' else vertical,
                              True if align & 8 else None, rot, indent & 15)
        return Style(fonts[font], pattern, border, alignment, codes.get(fmt, 'General'))

    def decode(self, book):
        check(len(self.xfs) >= 16 and self.fonts, 'E_CORRUPT', '缺少默认单元格格式。')
        # Some BIFF8 producers emit an extra copy of Normal at 15, followed by
        # the real default cell XF at 16. Normalize only this identifiable layout.
        if u16(self.xfs[15], 4) & 4:
            check(len(self.xfs) > 16 and self.xfs[15] == self.xfs[0] and not u16(self.xfs[16], 4) & 4,
                  'E_CORRUPT', '默认单元格 XF 无效。')
            self.xfs[15] = self.xfs[16]
        codes = BUILTIN.copy()
        codes.update(_MONEY)
        for key in list(range(27, 37)) + list(range(50, 59)):
            codes[key] = 'yyyy-mm-dd'
        codes.update(self.formats)
        self.decoded_fonts = {_font_id(i): self._font(data) for i, data in enumerate(self.fonts)}
        values = []
        # XF 15, not 0, supplies the public default. Do not expose style XFs as cell XFs.
        for index in [15] + [i for i in range_iter(len(self.xfs)) if i != 15]:
            data = self.xfs[index]
            style = self._style(data, self.decoded_fonts, codes)
            if u16(data, 4) & 4:
                continue
            self.lookup[index] = len(values)
            self.native[len(values)] = index
            values.append(style)
        for data in self.styles:
            idx = u16(data) & 0xfff
            check(idx < len(self.xfs) and idx not in self.lookup, 'E_CORRUPT', 'STYLE 引用无效。')
        self.lookup[0] = 0  # MS-XLS IXFCell: zero means ignore/use default.
        self.dates = [date_kind(style.number_format) for style in values]
        book.styles = StylePool(values)


class StyleWriter(object):
    def __init__(self, book, source, plan):
        self.book, self.plan, self.source = book, plan, source
        self.palette = list(source.palette if source else DEFAULT_PALETTE)
        self.used = set(source.used if source else ())
        self.ids, self.font_ids = {}, {}
        self.formats = _MONEY.copy()
        self.format_ids = {value: key for key, value in BUILTIN.items()}
        if source:
            self.fonts = list(source.fonts)
            self.xfs = list(source.xfs)
            self.styles = list(source.styles)
            self.formats.update(source.formats)
            self.font_ids.update((v, k) for k, v in source.decoded_fonts.items())
            self.ids.update(source.native)
        else:
            self.fonts, self.xfs = [], []
            default = book.styles[0].font
            for bold, italic in ((default.bold, default.italic), (True, None), (None, True), (True, True)):
                self._font(default._replace(bold=bold, italic=italic), force=True)
            for i in range_iter(15):
                self.xfs.append(_XF.pack(0, 0, 0xfff5, 32, 0, 0, 0xf4 if i else 0, 0, 0, 0x20c0))
            self.styles = [struct.pack('<HBB', 0x8000, 0, 255)]
        self.format_ids.update((code, key) for key, code in self.formats.items())
        self._by_style = {}
        if not source:
            self.index(0)

    def _color(self, color, default):
        if color is None or color.auto:
            return default
        if color.indexed in (64, 65):
            return default
        if color.theme in self.book._theme_colors and not color.tint:
            rgb = self.book._theme_colors[color.theme]
            if 'theme_to_rgb' not in self.plan.changes:
                self.plan.warn('W_THEME', '已将主题色转换为源工作簿中的固定 RGB 色值。')
            self.plan.record('theme_to_rgb')
        elif color.indexed is not None and 0 <= color.indexed < 64 and not color.tint:
            rgb = DEFAULT_PALETTE[color.indexed - 8 if color.indexed >= 8 else color.indexed]
        else:
            check(color.rgb and not color.tint and color.rgb[:2] in ('00', 'FF'), 'E_LOSS',
                  'XLS 不能直接表示主题色、色调或透明度，请指定 RGB。')
            rgb = color.rgb[-6:]
        if rgb in self.palette:
            index = self.palette.index(rgb)
        else:
            index = next((n for n in range_iter(55, -1, -1) if n not in self.used), None)
            check(index is not None, 'E_LIMIT', 'XLS 调色板没有可分配的色位。')
            self.palette[index] = rgb
        self.used.add(index)
        return index + 8

    def _font(self, font, force=False):
        if not force and font in self.font_ids:
            return self.font_ids[font]
        check('\x00' not in font.name, 'E_FORMAT', 'XLS 字体名称不能含 NUL。')
        check(len(self.fonts) < 510 and 0 < utf16_length(font.name) <= 31,
              'E_LIMIT', 'XLS 字体数量或字体名称长度超限。')
        line = next((n for n, value in UNDERLINE.items() if value == font.underline), 0)
        flags = (1 if font.bold else 0) | (2 if font.italic else 0) | (8 if font.strike else 0) | (4 if line else 0)
        height = int(round(font.size * 20))
        if height / 20 != font.size:
            self.plan.record('rounded_font_size')
        raw = _FONT.pack(height, flags, self._color(font.color, 0x7fff),
                         700 if font.bold else 400, 0, line, 0, 1, 0)
        index = _font_id(len(self.fonts))
        self.fonts.append(raw + struct.pack('<BB', utf16_length(font.name), 1) + font.name.encode('utf-16-le'))
        self.font_ids.setdefault(font, index)
        return index

    def _format(self, text):
        if text not in self.format_ids:
            check(0 < utf16_length(text) <= 255 and len(self.formats) < 218, 'E_LIMIT', '数字格式超限。')
            key = next((n for n in range_iter(164, 383) if n not in self.formats), None)
            check(key is not None, 'E_LIMIT', 'XLS 自定义数字格式过多。')
            self.formats[key] = text
            self.format_ids[text] = key
        return self.format_ids[text]

    def index(self, style_id, date_code=None):
        if not date_code and style_id in self.ids:
            return self.ids[style_id]
        style = self.book.styles[style_id]
        if date_code:
            style = style._replace(number_format=date_code)
        base = self.book.styles._base[style_id] if self.source else None
        key = (style, base)
        if key not in self._by_style:
            check(len(self.xfs) < 4050, 'E_LIMIT', 'XLS 单元格格式数超过限额。')
            self._by_style[key] = len(self.xfs)
            self.xfs.append(self._encode(style, base))
        result = self._by_style[key]
        if not date_code:
            self.ids[style_id] = result
        return result

    def _encode(self, style, base):
        a, b, f = style.alignment, style.border, style.fill
        check(a.indent <= 15, 'E_LIMIT', 'XLS 缩进不能超过 15。')
        flags = HORIZ.index(a.horizontal or 'general') | (VERT.index(a.vertical or 'bottom') << 4)
        if a.wrap_text:
            flags |= 8
        lines, colors = [], []
        for side in (b.left, b.right, b.top, b.bottom, b.diagonal):
            line = 0 if side.style in (None, 'none') else LINES.index(side.style)
            lines.append(line)
            colors.append(self._color(side.color, 64) if line or side.color else 0)
        sides = sum(lines[i] << (4 * i) for i in range_iter(4))
        sides |= colors[0] << 16 | colors[1] << 23 | int(b.diagonal_down) << 30 | int(b.diagonal_up) << 31
        extra = colors[2] | colors[3] << 7 | colors[4] << 14 | lines[4] << 21 | FILLS.index(f.pattern_type) << 26
        fill = self._color(f.fg_color, 64) | self._color(f.bg_color, 65) << 7
        fields = [self._font(style.font), self._format(style.number_format), 1, flags,
                  a.text_rotation, a.indent, 0xfc, sides, extra, fill]
        if base is not None:
            original = self.book.styles[base]
            old = _XF.unpack(self.source.xfs[self.source.native[base]])
            fields[2] = old[2]  # retain parent XF, protection and prefix bits
            fields[6] = old[6]
            if style.font == original.font:
                fields[0] = old[0]
            else:
                fields[6] |= 8
            if style.number_format == original.number_format:
                fields[1] = old[1]
            else:
                fields[6] |= 4
            if a == original.alignment:
                fields[3:6] = old[3:6]
            else:
                fields[6] |= 16
            if b == original.border:
                fields[7] = old[7]
                fields[8] = (fields[8] & 0xfc000000) | (old[8] & 0x03ffffff)
            else:
                fields[6] |= 32
            if f == original.fill:
                fields[8] = (fields[8] & 0x03ffffff) | (old[8] & 0xfc000000)
                fields[9] = old[9]
            else:
                fields[6] |= 64
        return _XF.pack(*fields)

    def write(self, target):
        for raw in self.fonts:
            target.write(record(FONT, raw))
        for key, code in sorted(self.formats.items()):
            target.write(record(FORMAT, struct.pack('<H', key) + string(code)))
        for raw in self.xfs:
            target.write(record(XF, raw))
        for raw in self.styles:
            target.write(record(STYLE, raw))
        colors = b''.join(binascii.unhexlify(rgb.encode('ascii')) + b'\x00' for rgb in self.palette)
        target.write(record(PALETTE, struct.pack('<H', 56) + colors))
