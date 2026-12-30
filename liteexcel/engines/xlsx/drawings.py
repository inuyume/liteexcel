# -*- coding: utf-8 -*-
from __future__ import absolute_import, division, print_function, unicode_literals

import io
from xml.etree import ElementTree as ET

from ...compat import text_type, range_iter
from ...core.coordinates import coordinate
from ...drawings import Image, EMU
from ...errors import check
from .xmlio import X, A, R, ART, DRAW, REL, serialize


def _point(marker):
    r, c, x, y = (int(marker.findtext(X + k)) for k in ('row', 'col', 'colOff', 'rowOff'))
    check(0 <= r < 1048576 and 0 <= c < 16384, 'E_CORRUPT', '图片锚点越界。')
    return (r + 1, c + 1), x, y


def _length(table, n):
    props = table.data.get(n, {})
    if props.get('hidden'):
        return 0
    if table.rows:
        return int(round(props.get('height', 15) * 4 / 3)) * EMU
    return int(round(props.get('width', 64 / 7) * 7)) * EMU


def _distance(table, start, end):
    check(end >= start, 'E_CORRUPT', '图片锚点方向错误。')
    default = (20 if table.rows else 64) * EMU
    distance = (end - start) * default
    for n in table.data:
        if start <= n < end:
            distance += _length(table, n) - default
    return distance


def load_images(sheet, pkg, path):
    root, _ = pkg.xml(path)
    check(root.tag == X + 'wsDr', 'E_CORRUPT', '无效的绘图部件。', part=path)
    pkg.pictures[sheet.id] = {}
    for index, node in enumerate(root):
        pic = node.find(X + 'pic')
        if pic is None or node.tag not in (X + 'oneCellAnchor', X + 'twoCellAnchor', X + 'absoluteAnchor'):
            pkg.protected.add(path)
            continue
        blip = pic.find(X + 'blipFill/' + A + 'blip')
        if blip is None or blip.get(R + 'embed') is None:
            pkg.protected.add(path)
            continue
        rid = blip.attrib[R + 'embed']
        media = pkg.target(path, rid, 'image')
        if pkg.types[media] not in ('image/png', 'image/jpeg', 'image/jpg'):
            pkg.protected.add(path)
            continue
        check(pkg.parts[media].file_size <= pkg.limits.max_image_bytes, 'E_LIMIT', '图片过大。', part=media)
        if media not in pkg.images:
            pkg.images[media] = Image(io.BytesIO(pkg.data(media)), pkg.limits)
        image = pkg.images[media]
        check((image.format == 'png') == (pkg.types[media] == 'image/png'),
              'E_CORRUPT', '图片格式与声明不匹配。', part=media)
        if node.tag == X + 'absoluteAnchor':
            pos = node.find(X + 'pos')
            point = (1, 1)
            x, y = int(pos.attrib['x']), int(pos.attrib['y'])
        else:
            point, x, y = _point(node.find(X + 'from'))
        picture = sheet._attach(image, coordinate(*point))
        picture._mode = node.tag[len(X):]
        picture._edit_as = node.get('editAs', 'twoCell')
        picture._index = index
        if node.tag == X + 'twoCellAnchor':
            end, dx, dy = _point(node.find(X + 'to'))
            sheet._bounds(*end)
            picture._end = end
            picture._end_offsets = dx, dy
            width = _distance(sheet.column_dimensions, point[1], end[1]) + dx - x
            height = _distance(sheet.row_dimensions, point[0], end[0]) + dy - y
            extent = pic.find(X + 'spPr/' + A + 'xfrm/' + A + 'ext')
            if extent is not None and picture._edit_as == 'oneCell':
                width = int(extent.attrib['cx']) or width
                height = int(extent.attrib['cy']) or height
        else:
            ext = node.find(X + 'ext')
            width, height = int(ext.attrib['cx']), int(ext.attrib['cy'])
        check(width > 0 and height > 0, 'E_CORRUPT', '无效的图片显示尺寸。', part=path)
        picture._metrics.update(width=width, height=height, x_offset=x, y_offset=y)
        pkg.pictures[sheet.id][index] = (rid, media)


def _marker(node, name, point, dx, dy):
    marker = node.find(X + name)
    if marker is None:
        marker = ET.SubElement(node, X + name)
    for tag, val in [('col', point[1] - 1), ('colOff', dx), ('row', point[0] - 1), ('rowOff', dy)]:
        child = marker.find(X + tag)
        if child is None:
            child = ET.SubElement(marker, X + tag)
        child.text = text_type(val)


def _new(root, ident, rid, picture):
    node = ET.SubElement(root, X + picture.anchor_type)
    if picture.anchor_type == 'absoluteAnchor':
        ET.SubElement(node, X + 'pos')
    else:
        _marker(node, 'from', picture._point, 0, 0)
    if picture.anchor_type == 'twoCellAnchor':
        node.set('editAs', picture._edit_as)
        _marker(node, 'to', picture._end, *picture._end_offsets)
    else:
        ET.SubElement(node, X + 'ext')
    pic = ET.SubElement(node, X + 'pic')
    nv = ET.SubElement(pic, X + 'nvPicPr')
    ET.SubElement(nv, X + 'cNvPr', id=text_type(ident), name='Picture ' + text_type(ident))
    ET.SubElement(nv, X + 'cNvPicPr')
    fill = ET.SubElement(pic, X + 'blipFill')
    ET.SubElement(fill, A + 'blip', {R + 'embed': rid})
    ET.SubElement(ET.SubElement(fill, A + 'stretch'), A + 'fillRect')
    props = ET.SubElement(pic, X + 'spPr')
    ET.SubElement(ET.SubElement(props, A + 'prstGeom', prst='rect'), A + 'avLst')
    ET.SubElement(node, X + 'clientData')
    return node


def _endpoint(table, start, extent):
    for n in range_iter(start, 1048577 if table.rows else 16385):
        length = _length(table, n)
        if extent < length:
            return n, extent
        extent -= length
    check(False, 'E_LIMIT', '调整后的图片超出表格范围。')


def _position(node, pic):
    metrics = pic._metrics
    x, y = metrics['x_offset'], metrics['y_offset']
    w, h = metrics['width'], metrics['height']
    if node.tag == X + 'absoluteAnchor' and 'anchor' not in pic._updates:
        node.find(X + 'pos').attrib.update(x=text_type(x), y=text_type(y))
    else:
        if node.tag == X + 'absoluteAnchor':
            node.tag = X + 'oneCellAnchor'
            node.remove(node.find(X + 'pos'))
            node.insert(0, ET.Element(X + 'from'))
        _marker(node, 'from', pic._point, x, y)
    if node.tag == X + 'twoCellAnchor':
        if not pic._updates or (pic._updates == {'structure'} and pic._edit_as == 'twoCell'):
            dx, dy = pic._end_offsets
            end = pic._end
        else:
            col, dx = _endpoint(pic._sheet.column_dimensions, pic._point[1], x + w)
            row, dy = _endpoint(pic._sheet.row_dimensions, pic._point[0], y + h)
            end = (row, col)
        _marker(node, 'to', end, dx, dy)
    else:
        node.find(X + 'ext').attrib.update(cx=text_type(w), cy=text_type(h))
    extent = node.find(X + 'pic/' + X + 'spPr/' + A + 'xfrm/' + A + 'ext')
    if extent is not None:
        extent.attrib.update(cx=text_type(w), cy=text_type(h))
    offset = node.find(X + 'pic/' + X + 'spPr/' + A + 'xfrm/' + A + 'off')
    if offset is not None:
        left = _distance(pic._sheet.column_dimensions, 1, pic._point[1])
        top = _distance(pic._sheet.row_dimensions, 1, pic._point[0])
        offset.attrib.update(x=text_type(left + x), y=text_type(top + y))


def write_images(output, sheet, drawing):
    pkg = output.source
    existing = pkg and sheet.id in pkg.drawings
    if existing:
        root, ns = pkg.xml(drawing)
        previous = list(root)
        check(drawing not in pkg.protected, 'E_UNSUPPORTED', '复杂图形和图片共用绘图部件，无法安全修改。',
              part=drawing)
        used = {p._index for p in sheet.images}
        for index, (rid, media) in pkg.pictures[sheet.id].items():
            if index not in used:
                root.remove(previous[index])
                if not any(info[0] == rid and i in used for i, info in pkg.pictures[sheet.id].items()):
                    output.remove_rel(drawing, rid)
                    output.unused_media.add(media)
    else:
        root, ns = ET.Element(X + 'wsDr'), {'xdr': DRAW, 'a': ART, 'r': REL}
    ident = max([0] + [int(n.get('id')) for n in root.iter(X + 'cNvPr')])
    for pic in sheet.images:
        if existing and pic._index is not None:
            if pic._updates:
                _position(previous[pic._index], pic)
        else:
            ident += 1
            media = output.media_path(pic)
            rid = output.relate(drawing, 'image', media)
            _position(_new(root, ident, rid, pic), pic)
    if sheet.images:
        output.put(drawing, serialize(root, ns, drawing))
