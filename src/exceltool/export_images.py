"""Locate embedded drawings independently of Calc's used cell rectangle."""

import posixpath
import re
from dataclasses import dataclass
from functools import cached_property
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import BadZipFile

from .engine import file_url, property_value
from .errors import TargetError
from .markdown import address, escape, link
from .ranges import cell_ref


@dataclass
class Drawing:
    position: tuple  # row, column, vertical offset, horizontal offset
    source: object = None  # package part or UNO shape
    description: str = ""
    warning: str = ""
    in_cell: bool = False


def _xml(package, part):
    try:
        return ET.fromstring(package.read(part))
    except (KeyError, ET.ParseError, BadZipFile) as exc:
        raise TargetError("无法读取 %s 中的 %s: %s" % (package.filename, part, exc)) from exc


def _relationships(package, part):
    directory, name = posixpath.split(part)
    rels = posixpath.join(directory, "_rels", name + ".rels")
    result = {}
    if rels in package.NameToInfo:
        for rel in _xml(package, rels):
            target = rel.get("Target", "")
            if rel.get("TargetMode") == "External":
                result[rel.get("Id")] = None
            else:
                path = posixpath.join("/", directory, unquote(target))
                result[rel.get("Id")] = posixpath.normpath(path).lstrip("/")
    return result


def _related(relationships, element, part, attribute="id"):
    key = next((v for k, v in element.items() if k.endswith("}" + attribute)), None)
    if key not in relationships:
        raise TargetError("缺少引用目标: %s (%s)" % (part, key))
    return relationships[key]


def sheet_parts(package):
    # Sheet order, sheetId, worksheet filename and drawing number can all differ.
    part = "xl/workbook.xml"
    rels = _relationships(package, part)
    return {
        sheet.get("name"): _related(rels, sheet, part)
        for sheet in _xml(package, part).findall("{*}sheets/{*}sheet")
    }


def _absolute_position(sheet, x, y):
    """Map page coordinates (1/100 mm) using actual row heights and column widths."""
    def locate(limit, offset, vertical):
        lo, hi = 0, limit
        while lo + 1 < hi:
            mid = (lo + hi) // 2
            cell = sheet.getCellByPosition(0, mid) if vertical else sheet.getCellByPosition(mid, 0)
            if (cell.Position.Y if vertical else cell.Position.X) <= offset:
                lo = mid
            else:
                hi = mid
        return lo

    return locate(sheet.Rows.Count, y, True), locate(sheet.Columns.Count, x, False), y, x


def _position(sheet, anchor):
    start = anchor.find("{*}from")
    if start is not None:
        if start.findtext("{*}row") is None or start.findtext("{*}col") is None:
            return None
        return tuple(int(start.findtext("{*}" + tag, "0")) for tag in ("row", "col", "rowOff", "colOff"))
    pos = anchor.find("{*}pos")
    if pos is not None:
        # DrawingML uses 360 EMU per 1/100 mm.
        return _absolute_position(sheet, int(pos.get("x")) // 360, int(pos.get("y")) // 360)
    return None


def _drawing_parts(package, part, sheet):
    rels = _relationships(package, part)
    for anchor in _xml(package, part):
        position = _position(sheet, anchor)
        if position is None:
            yield Drawing(None, warning="绘图对象无法定位")
            continue
        picture = anchor.find("{*}pic")
        if picture is None:
            kinds = {"sp": "形状或文本框", "cxnSp": "箭头或连接线", "grpSp": "组合图形",
                     "graphicFrame": "图表或嵌入对象"}
            kind = next((kinds[tag] for tag in kinds if anchor.find("{*}" + tag) is not None), "绘图对象")
            yield Drawing(position, warning="不支持导出" + kind)
            continue
        blip = picture.find("{*}blipFill/{*}blip")
        if blip is None or not any(k.endswith("}embed") for k in blip.keys()):
            yield Drawing(position, warning="图片未嵌入或仅有外部链接")
            continue
        source = _related(rels, blip, part, "embed")
        info = picture.find("{*}nvPicPr/{*}cNvPr")
        desc = (info.get("descr") or info.get("title") or "") if info is not None else ""
        yield Drawing(position, source, desc, "" if source else "不读取外部图片")


def _at(sequence, raw, label, base=0):
    """Resolve an OOXML index without accepting negative Python subscripts."""
    raw = (raw or "").strip()
    if not raw.isdecimal() or not base <= int(raw) < len(sequence) + base:
        raise ValueError("%s 引用无效" % label)
    return sequence[int(raw) - base]


def _ends_with_call(formula, start):
    """The closing parenthesis of the initial call must end the expression."""
    depth = 1
    quote = None
    for index in range(start, len(formula)):
        char = formula[index]
        if quote:
            if char == quote:
                quote = None
        elif char in ('"', "'"):
            quote = char
        elif char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
            if depth == 0:
                return not formula[index + 1:].strip()
    return False


class CellImages:
    """Resolve package-local pictures lazily, sharing indexes across sheets."""

    def __init__(self, package):
        self.package = package

    @cached_property
    def parts(self):
        path = "xl/_rels/workbook.xml.rels"
        if path not in self.package.NameToInfo:
            return {}
        targets = _relationships(self.package, "xl/workbook.xml")
        return {rel.get("Type", "").rsplit("/", 1)[-1].lower(): targets[rel.get("Id")]
                for rel in _xml(self.package, path)}

    def _part(self, kind, default):
        path = self.parts.get(kind, "xl/" + default)
        if not path or path not in self.package.NameToInfo:
            raise ValueError("缺少本地图片数据 %s" % default)
        return path

    @cached_property
    def wps(self):
        path = self._part("cellimage", "cellimages.xml")
        pictures = {}
        for pic in _xml(self.package, path).findall(".//{*}pic"):
            info = pic.find("{*}nvPicPr/{*}cNvPr")
            if info is not None and info.get("name"):
                key = info.get("name")
                pictures[key] = pic if key not in pictures else None
        return pictures, _relationships(self.package, path)

    @cached_property
    def metadata(self):
        path = self._part("sheetmetadata", "metadata.xml")
        root = _xml(self.package, path)
        types = root.findall("{*}metadataTypes/{*}metadataType")
        blocks = root.findall("{*}valueMetadata/{*}bk")
        future = root.findall("{*}futureMetadata[@name='XLRICHVALUE']/{*}bk")
        return types, blocks, future

    @cached_property
    def records(self):
        values = self._part("rdrichvalue", "richData/rdrichvalue.xml")
        structures = self._part("rdrichvaluestructure", "richData/rdrichvaluestructure.xml")
        return _xml(self.package, values).findall("{*}rv"), _xml(self.package, structures).findall("{*}s")

    @cached_property
    def rich_images(self):
        path = self._part("richvaluerel", "richData/richValueRel.xml")
        return _xml(self.package, path).findall("{*}rel"), _relationships(self.package, path)

    def _media(self, position, rels, element, attribute, description=""):
        if element is None or not any(k.endswith("}" + attribute) for k in element.keys()):
            raise ValueError("缺少图片关系")
        target = _related(rels, element, "图片", attribute)
        if not target:
            raise ValueError("不读取外部图片")
        if target not in self.package.NameToInfo:
            raise ValueError("缺少图片媒体 %s" % target)
        return Drawing(position, target, description, in_cell=True)

    def formula(self, position, formula):
        match = re.match(r'^\s*=?\s*@?(?:_xlfn\.)?(?:_xlws\.)?(DISPIMG|IMAGE)\s*\(', formula, re.I)
        if not match or not _ends_with_call(formula, match.end()):
            return None
        if match[1].upper() != "DISPIMG":
            return Drawing(position, warning="不支持导出 IMAGE 图片公式", in_cell=True)
        try:
            arg = re.match(r'\s*"((?:[^"]|"")+)"\s*[,;)]', formula[match.end():])
            if not arg:
                raise ValueError("图片 ID 不是字符串常量")
            pictures, rels = self.wps
            pic = pictures.get(arg[1].replace('""', '"'))
            if pic is None:
                raise ValueError("图片 ID 不存在或重复")
            info = pic.find("{*}nvPicPr/{*}cNvPr")
            blip = pic.find("{*}blipFill/{*}blip")
            return self._media(position, rels, blip, "embed", info.get("descr") or info.get("title"))
        except (TargetError, ValueError) as exc:
            return Drawing(position, warning="DISPIMG 图片公式无法解析: %s" % exc, in_cell=True)

    def rich(self, position, vm):
        # vm and metadata type are 1-based. Future blocks, rv, structure
        # and image relation indices are all 0-based and need not coincide.
        confirmed = False
        try:
            types, blocks, future = self.metadata
            block = _at(blocks, vm, "vm", 1)
            records = block.findall("{*}rc")
            if not records:
                raise ValueError("缺少 valueMetadata 记录")
            for rc in records:
                kind = _at(types, rc.get("t"), "metadataType", 1)
                if kind.get("name") != "XLRICHVALUE":
                    continue
                entry = _at(future, rc.get("v"), "futureMetadata")
                binding = entry.find(".//{*}rvb")
                if binding is None:
                    raise ValueError("缺少富数据记录索引")
                values, structures = self.records
                value = _at(values, binding.get("i"), "richValue")
                structure = _at(structures, value.get("s"), "richValueStructure")
                if structure.get("t") != "_localImage":
                    continue
                confirmed = True
                fields = {k.get("n"): v.text for k, v in
                          zip(structure.findall("{*}k"), value.findall("{*}v"))}
                refs, rels = self.rich_images
                ref = _at(refs, fields.get("_rvRel:LocalImageIdentifier"), "LocalImageIdentifier")
                return self._media(position, rels, ref, "id", fields.get("Text"))
        except (TargetError, ValueError) as exc:
            return Drawing(position, warning="单元格富数据无法解析: %s" % exc, in_cell=confirmed)
        return None

    def resolve(self, ref, formula, vm):
        pos = cell_ref(ref) + (0, 0) if ref else None
        obj = self.formula(pos, formula) if formula else None
        if obj is None and vm is not None:
            obj = self.rich(pos, vm)
        return obj


def xlsx_drawings(package, part, sheet, cell_images=None):
    if not part:
        raise TargetError("缺少工作表引用目标: %s" % sheet.Name)
    cells = cell_images or CellImages(package)
    # Inspect the cell XML independently of the cached error that Calc displays.
    try:
        with package.open(part) as source:
            refs = []
            formula = ""
            shared = {}
            pending = []
            group = None
            for _, element in ET.iterparse(source):
                if element.tag.endswith("}drawing"):
                    refs.append(dict(element.items()))
                elif element.tag.endswith("}f"):
                    formula = element.text or ""
                    if element.get("t") == "shared":
                        group = element.get("si")
                        if group is not None and formula:
                            shared[group] = formula
                elif element.tag.endswith("}c"):
                    vm = element.get("vm")
                    # Shared groups are sheet-local. A constant picture ID is
                    # invariant under the relative translation of a formula.
                    if group is not None and group not in shared:
                        pending.append((element.get("r"), group, vm))
                    elif formula or group is not None or vm is not None:
                        obj = cells.resolve(element.get("r"), formula or shared.get(group), vm)
                        if obj is not None:
                            yield obj
                    formula = ""
                    group = None
                element.clear()
            for ref, group, vm in pending:
                obj = cells.resolve(ref, shared.get(group), vm)
                if obj is not None:
                    yield obj
    except (KeyError, ET.ParseError, BadZipFile) as exc:
        raise TargetError("无法读取工作表 %s (%s): %s" % (sheet.Name, part, exc)) from exc
    if not refs:
        # Legacy VML drawings may be visible only through Calc's drawing layer.
        yield from uno_drawings(sheet)
        return
    rels = _relationships(package, part)
    for ref in refs:
        drawing = _related(rels, ref, part)
        if drawing:
            yield from _drawing_parts(package, drawing, sheet)
        else:
            yield Drawing(None, warning="不读取外部绘图")


def uno_drawings(sheet):
    page = sheet.DrawPage
    for index in range(page.Count):
        shape = page.getByIndex(index)
        pos = shape.Position
        cell = getattr(shape.Anchor, "CellAddress", None)
        if cell is not None:
            position = (cell.Row, cell.Column, pos.Y, pos.X)
        else:
            position = _absolute_position(sheet, pos.X, pos.Y)
        kind = shape.ShapeType.rsplit(".", 1)[-1]
        if kind != "GraphicObjectShape":
            yield Drawing(position, warning="不支持导出绘图对象 " + kind)
        else:
            yield Drawing(position, shape, shape.Description or shape.Title)


def _picture_bytes(source):
    graphic = source.Graphic
    if graphic is None or graphic.Linked:
        raise ValueError("无嵌入数据或仅有外部链接")
    stream = source.GraphicStream
    if stream is None:
        return graphic.getDIB().value
    data = bytearray()
    try:
        while True:
            count, chunk = stream.readBytes(None, 65536)
            if not count:
                return data
            data.extend(chunk.value)
    finally:
        stream.closeInput()


def _extension(data):
    if data.startswith(b"\x89PNG\r\n\x1a\n") and data[12:16] == b"IHDR" and b"IEND" in data[-16:]:
        return "png"
    if data.startswith(b"\xff\xd8\xff") and b"\xff\xd9" in data[-64:]:
        return "jpg"
    if data.startswith((b"GIF87a", b"GIF89a")) and len(data) > 13:
        return "gif"
    if data.startswith(b"BM") and len(data) >= 54:
        return "bmp"
    if data.startswith(b"RIFF") and data[8:12] == b"WEBP":
        return "webp"
    if data.startswith((b"II*\0", b"MM\0*")):
        return "tiff"
    return None


def _read_picture(source, package, label):
    if isinstance(source, str):
        try:
            return package.read(source), ""
        except (KeyError, BadZipFile) as exc:
            raise TargetError("%s 图片引用目标不可读: %s" % (label, source)) from exc
    try:
        return _picture_bytes(source), ""
    except Exception as exc:  # UNO reports filter-specific failures.
        return None, "无法提取嵌入图片: %s" % exc


def _decodable(provider, path):
    graphic = provider.queryGraphic((property_value("URL", file_url(path)),))
    if graphic is None:
        return False
    size = graphic.getSize()
    return size.Width > 0 and size.Height > 0


def export_drawings(directory, stem, name, drawings, package, session):
    objects = {}
    paths = []
    warnings = []
    provider = None
    for obj in sorted(drawings, key=lambda d: d.position or (-1, -1, 0, 0)):
        row, col = obj.position[:2] if obj.position else (-1, 0)
        location = address(row, col) if obj.position else "位置未知"
        label = "%s %s" % (name, location)
        reason = obj.warning
        if not reason:
            data, reason = _read_picture(obj.source, package, label)
        if not reason:
            ext = _extension(data)
            if not ext:
                reason = "图片数据损坏或格式不支持"
            else:
                path = "images/%s/%03d.%s" % (stem, len(paths) + 1, ext)
                target = directory / path
                target.parent.mkdir(exist_ok=True)
                target.write_bytes(data)
                if provider is None:
                    provider = session.graphic_provider()
                if not _decodable(provider, target):
                    target.unlink()
                    reason = "图片无法解码"
        if reason:
            warnings.append({"sheet": name, "cell": location, "reason": reason})
            reference = "**未导出** %s，请回看原表。" % escape(label + " " + reason)
        else:
            paths.append(path)
            if obj.description:
                label += " " + obj.description
            reference = "!" + link(label, path)
        objects.setdefault(row, {}).setdefault(col, []).append(reference)
    return objects, paths, warnings
