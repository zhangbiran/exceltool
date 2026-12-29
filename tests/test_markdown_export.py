import hashlib
import json
import os
import re
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
import zlib
from io import BytesIO
from pathlib import Path
from unittest import mock
from urllib.parse import unquote

from exceltool.engine import LibreOfficeSession, file_url, uno
from exceltool.errors import TargetError, VerificationError
from exceltool.export_images import export_drawings, xlsx_drawings
from exceltool.exporting import _write_document, export_markdown
from exceltool.markdown import Cell, render_sheet, sheet_stems


ROOT = Path(__file__).resolve().parents[1]
TITLE = "奖品 (每日)"
EXTRA = "插图（补签）"


def png(rgb):
    """A small, valid RGB image with no external test dependencies."""
    def chunk(tag, payload):
        return (struct.pack(">I", len(payload)) + tag + payload
                + struct.pack(">I", zlib.crc32(tag + payload)))

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">2I5B", 32, 32, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress((b"\x00" + bytes(rgb) * 32) * 32)) + chunk(b"IEND", b""))


def create_book(path, multi=False, unsupported=False):
    blue = path.with_name("blue.png")
    gold = path.with_name("gold.png")
    blue.write_bytes(png((18, 98, 175)))
    gold.write_bytes(png((245, 188, 55)))

    with LibreOfficeSession() as session:
        book = session.create()
        try:
            def drawing(sheet, ref, image=None):
                kind = "GraphicObjectShape" if image else "TextShape"
                obj = book.document.createInstance("com.sun.star.drawing." + kind)
                cell = sheet.getCellRangeByName(ref)
                pos = cell.Position
                obj.Position = uno.createUnoStruct("com.sun.star.awt.Point", pos.X + 25, pos.Y + 35)
                obj.Size = uno.createUnoStruct("com.sun.star.awt.Size", 320, 320)
                sheet.DrawPage.add(obj)
                if image:
                    obj.GraphicURL = file_url(image)
                else:
                    obj.String = "文本框内容"
                obj.Anchor = cell

            sheet = book.sheet(book.sheet_names()[0])
            sheet.Name = TITLE
            sheet.getCellRangeByName("A1:E1").merge(True)
            sheet.getCellRangeByName("A1").String = "一、每日领取"
            sheet.getCellRangeByName("A2").String = "1. 每日一次\n仅限本人领取。"
            sheet.getCellRangeByName("A4:E4").setDataArray((("组别", "编号", "概率", "说明", "示例"),))
            sheet.getCellRangeByName("A4:E4").CharWeight = 150.0
            sheet.getCellRangeByName("A5:A6").merge(True)
            sheet.getCellRangeByName("A5").String = "七日组"
            sheet.getCellRangeByName("D5").String = "金币|道具\n任选其一"
            sheet.getCellRangeByName("B6").Value = 0
            sheet.getCellRangeByName("D6").Formula = "=1/0"
            sheet.getCellRangeByName("A7").String = "例外：节假日可补签。"
            sheet.getCellRangeByName("A8:C8").setDataArray((("日期", "数量", "合计"),))
            sheet.getCellRangeByName("B9").Value = 2
            sheet.getCellRangeByName("C9").Formula = "=B9*3"
            sheet.getCellRangeByName("A10").String = "二、补签"
            sheet.getCellRangeByName("A11").String = "消耗钻石后补签。"
            formats = book.document.NumberFormats
            locale = uno.createUnoStruct("com.sun.star.lang.Locale", "en", "US", "")
            for ref, value, code in (("B5", 1, "000"), ("C5", .05, "0%"), ("A9", 45292, "YYYY-MM-DD")):
                cell = sheet.getCellRangeByName(ref)
                cell.Value = value
                key = formats.queryKey(code, locale, True)
                cell.NumberFormat = key if key != -1 else formats.addNew(code, locale)
            # Draw order deliberately differs from reading order.
            drawing(sheet, "C12", gold)
            drawing(sheet, "E5", blue)
            drawing(sheet, "A12", blue)
            if unsupported:
                drawing(sheet, "B3")
            if multi:
                book.document.Sheets.insertNewByName(EXTRA, 1)
                extra = book.sheet(EXTRA)
                extra.getCellRangeByName("A1").String = "补签标记"
                drawing(extra, "B4", gold)
            book.save_as(path)
        finally:
            book.close()


def create_image_cells(path, formula=True, broken=False, shared=False):
    """Use different indices at each level. No ordinary drawing is present."""
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    pkg = "http://schemas.openxmlformats.org/package/2006/relationships"

    def relationships(*items):
        tags = ['<Relationship Id="%s" Target="%s" Type="%s/%s"/>' % (key, target, rel, kind)
                for key, target, kind in items]
        return '<Relationships xmlns="%s">%s</Relationships>' % (pkg, "".join(tags))

    def disp(ref, key):
        return ('<c r="%s" t="str"><f>_xlfn.DISPIMG("%s",1)</f><v>placeholder</v></c>'
                % (ref, key))

    cells = ['<c r="A1" t="e"><v>#VALUE!</v></c>',
             '<c r="B1" t="e" vm="2"><v>#VALUE!</v></c>',
             '<c r="C1" t="e" vm="1"><v>#DIV/0!</v></c>']
    if shared:
        cells.extend([disp("D1", "stamp").replace("<f>", '<f t="shared" si="0" ref="D1:E1">'),
                      '<c r="E1" t="str"><f t="shared" si="0"/><v>placeholder</v></c>'])
    elif formula:
        cells.extend([disp("D1", "stamp"), disp("E1", "stamp")])
    if broken:
        cells.extend(['<c r="F1" t="e" vm="9"><v>#VALUE!</v></c>',
                      '<c r="G1" t="e" vm="3"><v>#VALUE!</v></c>'])
        if formula:
            cells.append(disp("H1", "unknown"))
        cells.append('<c r="I1" t="e" vm="4"><v>#VALUE!</v></c>')
    if shared:
        cells.extend(['<c r="J1"><f t="shared" si="1" ref="J1:K1">2+3</f><v>5</v></c>',
                      '<c r="K1"><f t="shared" si="1"/><v>5</v></c>',
                      '<c r="L1" t="e"><f>_xlfn.DISPIMG("stamp",1)=A1</f><v>#VALUE!</v></c>'])
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", """
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="xml" ContentType="application/xml"/>
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="png" ContentType="image/png"/>
            <Override PartName="/xl/workbook.xml"
                ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
            <Override PartName="/xl/worksheets/table.xml"
                ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            </Types>""")
        z.writestr("_rels/.rels", relationships(("doc", "xl/workbook.xml", "officeDocument")))
        z.writestr("xl/workbook.xml", '<workbook xmlns="%s" xmlns:r="%s"><sheets>'
                   '<sheet name="index" sheetId="1" r:id="main"/></sheets></workbook>' % (ns, rel))
        z.writestr("xl/_rels/workbook.xml.rels", relationships(
            ("main", "worksheets/table.xml", "worksheet"), ("meta", "custom.xml", "sheetMetadata")))
        z.writestr("xl/worksheets/table.xml", '<worksheet xmlns="%s"><sheetData><row r="1">%s'
                   '</row></sheetData></worksheet>' % (ns, "".join(cells)))
        z.writestr("xl/custom.xml", """
            <metadata xmlns="urn:test"><metadataTypes><metadataType name="other"/>
            <metadataType name="XLRICHVALUE"/></metadataTypes>
            <futureMetadata name="XLRICHVALUE">
              <bk><extLst><ext><rvb i="1"/></ext></extLst></bk>
              <bk><extLst><ext><rvb i="0"/></ext></extLst></bk>
              <bk><extLst><ext><rvb i="2"/></ext></extLst></bk>
            </futureMetadata><valueMetadata>
              <bk><rc t="2" v="1"/></bk><bk><rc t="1" v="0"/><rc t="2" v="0"/></bk>
              <bk><rc t="2" v="2"/></bk><bk/></valueMetadata></metadata>""")
        z.writestr("xl/richData/rdrichvaluestructure.xml", """
            <rvStructures xmlns="urn:rich"><s t="other"/><s t="_localImage">
            <k n="CalcOrigin"/><k n="_rvRel:LocalImageIdentifier"/></s></rvStructures>""")
        z.writestr("xl/richData/rdrichvalue.xml", """
            <rvData xmlns="urn:rich"><rv s="0"><v>1</v></rv><rv s="1"><v>0</v><v>1</v></rv>
            <rv s="1"><v>0</v><v>-1</v></rv></rvData>""")
        z.writestr("xl/richData/richValueRel.xml", '<richValueRels xmlns="urn:r" xmlns:r="%s">'
                   '<rel r:id="other"/><rel r:id="main"/></richValueRels>' % rel)
        z.writestr("xl/richData/_rels/richValueRel.xml.rels", relationships(
            ("main", "../media/photo.png", "image"), ("other", "../media/unused.png", "image")))
        if formula:
            z.writestr("xl/cellimages.xml", '<cellImages xmlns="urn:draw" xmlns:r="%s">'
                       '<cellImage><pic><nvPicPr><cNvPr name="stamp"/></nvPicPr>'
                       '<blipFill><blip r:embed="stampRef"/></blipFill></pic></cellImage></cellImages>' % rel)
            z.writestr("xl/_rels/cellimages.xml.rels", relationships(("stampRef", "media/icon.png", "image")))
        if not broken:
            z.writestr("xl/media/photo.png", png((20, 200, 50)))
            if formula:
                z.writestr("xl/media/icon.png", png((25, 30, 250)))


class MarkdownTests(unittest.TestCase):
    def test_ambiguous_alignment_and_sparse_table_body(self):
        rows = {0: {0: Cell("甲"), 1: Cell("A")},
                1: {0: Cell("乙"), 1: Cell("B")},
                2: {0: Cell("丙"), 1: Cell("C")}}
        self.assertNotIn("| ---", render_sheet("说明", rows, {}))
        rows[0] = {0: Cell("姓名", marked=True), 1: Cell("金额", marked=True)}
        rows[1] = {0: Cell("甲"), 1: Cell("1", False)}
        rows[2] = {0: Cell("乙")}
        rows[3] = {0: Cell("丙"), 1: Cell("5", False)}
        body = render_sheet("示例", rows, {})
        self.assertIn("| 甲 | 1 |\n| 乙 |  |\n| 丙 | 5 |", body)

    def test_image_formula_without_drawing_reports_location(self):
        with zipfile.ZipFile(BytesIO(), "w") as package:
            package.writestr("sheet.xml", '<worksheet xmlns="urn:test"><sheetData><row>'
                             '<c r="C5"><f>_xlfn.DISPIMG("x",1)</f></c><c r="D5"><v>2</v></c>'
                             '</row></sheetData><drawing xmlns:r="urn:rel" r:id="external"/></worksheet>')
            package.writestr("_rels/sheet.xml.rels", '<Relationships><Relationship Id="external" '
                             'TargetMode="External" Target="other.xml"/></Relationships>')
            drawings = list(xlsx_drawings(package, "sheet.xml", None))
        self.assertEqual(len(drawings), 2)
        self.assertEqual(drawings[0].position[:2], (4, 2))
        self.assertIn("图片公式", drawings[0].warning)
        self.assertIn("外部", drawings[1].warning)
        objects, paths, warnings = export_drawings(None, "图", "图", drawings, None, None)
        self.assertEqual(paths, [])
        self.assertEqual(len(warnings), 2)
        body = render_sheet("图", {0: {0: Cell("正文")}}, objects)
        self.assertLess(body.index("位置未知"), body.index("正文"))
        self.assertIn("图 C5 DISPIMG 图片公式无法解析", body)

    def test_multiline_header_sparse_tail_and_literal_hashes(self):
        rows = {0: {0: Cell("物品\n编号", marked=True), 1: Cell("名称", marked=True),
                    2: Cell("说明", marked=True)},
                1: {0: Cell("1", False), 1: Cell("金币"), 2: Cell("活动期间")},
                2: {2: Cell("限一次")}, 3: {0: Cell("二、附录 ##")}}
        body = render_sheet("活动 #", rows, {2: {1: ["![B3](b.png)"]}})
        self.assertTrue(body.startswith("# 活动 &#35;\n"))
        self.assertIn("| 物品<br>编号 | 名称 | 说明 |", body)
        self.assertIn("|  | ![B3](b.png) | 限一次 |", body)
        self.assertIn("## 二、附录 &#35;&#35;", body)
        rows[3] = {1: Cell("二、补签", marked=True)}
        rows[4] = {1: Cell("消耗钻石。")}
        body = render_sheet("活动", rows, {})
        self.assertIn("|  |  | 限一次 |\n\n## 二、补签\n\n消耗钻石。", body)

    def test_escape_coordinates_and_safe_names(self):
        names = ['名称<|>"', "A|B", "A<B", "A_B", "A_B-2", "index", "index-2",
                 "CON", "NUL.txt", "尾. ", "é", "e\u0301"]
        stems = sheet_stems(names)
        self.assertEqual(stems, sheet_stems(names[::-1]))
        self.assertEqual(len(set(stems.values())), len(names))
        self.assertEqual(stems['名称<|>"'], "名称____")
        self.assertEqual(stems["A_B"], "A_B")
        self.assertEqual(stems["A_B-2"], "A_B-2")
        self.assertEqual(stems["index"], "index-3")
        self.assertEqual(stems["NUL.txt"], "_NUL.txt")
        self.assertEqual(stems["尾. "], "尾")
        self.assertNotIn("index", sheet_stems(["INDEX"]).values())
        body = render_sheet("说明", {
            0: {0: Cell("一、说明")},
            1: {1: Cell("1. 子项")},
            2: {2: Cell("限制：不能遗漏", marked=True)},
            3: {0: Cell("<script>"), 2: Cell("[原文](file)")},
            4: {0: Cell("甲"), 2: Cell("乙")},
        }, {})
        self.assertIn("## 一、说明", body)
        self.assertIn("### 1\\. 子项", body)
        self.assertNotIn("## 限制", body)
        self.assertIn("`A4` &lt;script&gt;", body)
        self.assertIn("`C4` \\[原文\\](file)", body)
        self.assertNotIn("| ---", body)

    def test_literal_ranges_and_strikethrough_in_export(self):
        rows = {0: {0: Cell("时段"), 1: Cell("奖励")},
                1: {0: Cell("1~3天，4~7天"), 1: Cell("10~20 或 30~40")},
                3: {0: Cell("~待确认~ 和 ~~已确认~~")}}
        body = render_sheet("1~3月与4~6月", rows, {})
        self.assertIn("# 1&#126;3月与4&#126;6月\n", body)
        self.assertIn("| 1&#126;3天，4&#126;7天 | 10&#126;20 或 30&#126;40 |", body)
        self.assertIn("&#126;待确认&#126; 和 &#126;&#126;已确认&#126;&#126;", body)

    def test_blank_and_adjacent_image_columns(self):
        rows = {0: {0: Cell("序号"), 2: Cell("名称")},
                1: {0: Cell("0", False), 2: Cell("a|b\n![]()")}}
        images = {1: {3: ["![D2](a.png)", "![D2](b.png)"]}}
        result = render_sheet("示例", rows, images)
        self.assertIn("| 序号 |  | 名称 |  |", result)
        self.assertIn("| 0 |  | a\\|b<br>!\\[\\]() | ![D2](a.png)<br>![D2](b.png) |", result)

    def test_missing_generated_target(self):
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaisesRegex(VerificationError, "missing.png"):
                _write_document(Path(tmp), "sheet.md", "![x](missing.png)", ["missing.png"])


class ExportTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory(prefix="exceltool-markdown-")
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)

    def run_export(self, source, dest, *options, expected=0, standalone=False):
        args = [sys.executable, "-m", "exceltool"]
        if standalone:
            args.append("--no-daemon")
        args.extend(["export", "--format", "markdown", "--file", str(source), "--out", str(dest)])
        result = subprocess.run(args + list(options), capture_output=True, text=True,
                                env=dict(os.environ, PYTHONPATH=str(ROOT / "src")))
        self.assertEqual(result.returncode, expected, result.stderr + result.stdout)
        self.assertNotIn("Traceback", result.stderr)
        if "--json" in options:
            return json.loads(result.stderr.strip().splitlines()[-1] if expected else result.stdout)
        return result.stdout

    def test_rich_and_dispimg_with_plain_errors(self):
        for formula in (False, True):
            with self.subTest(formula=formula):
                source = self.root / ("cells-%s.xlsx" % formula)
                create_image_cells(source, formula=formula)
                dest = self.root / source.stem
                result = self.run_export(source, dest, "--json")
                self.assertEqual(result["status"], "complete", result)
                self.assertEqual(result["image_count"], 3 if formula else 1)
                self.assertIn("[index](index-2.md)", (dest / "index.md").read_text(encoding="utf-8"))
                body = (dest / "index-2.md").read_text(encoding="utf-8")
                self.assertIn("![index B1](images/index-2/001.png)", body)
                self.assertEqual(body.count("#VALUE!"), 1, body)
                self.assertIn("#DIV/0!", body)
                self.assertNotIn("placeholder", body)
                directory = dest / "images/index-2"
                self.assertEqual((directory / "001.png").read_bytes(), png((20, 200, 50)))
                if formula:
                    for name, coord in (("002.png", "D1"), ("003.png", "E1")):
                        self.assertIn("![index %s](images/index-2/%s)" % (coord, name), body)
                        self.assertEqual((directory / name).read_bytes(), png((25, 30, 250)))

    def test_shared_dispimg_and_numeric_formulas(self):
        for broken in (False, True):
            source = self.root / ("shared-%s.xlsx" % broken)
            create_image_cells(source, broken=broken, shared=True)
            dest = self.root / source.stem
            result = self.run_export(source, dest, "--json")
            body = (dest / "index-2.md").read_text(encoding="utf-8")
            self.assertIn("`J1` 5", body)
            self.assertIn("`K1` 5", body)
            self.assertIn("`L1` ", body)
            self.assertFalse(any(w["cell"] == "L1" for w in result["warnings"]))
            if broken:
                self.assertEqual(result["status"], "partial")
                self.assertEqual([w["cell"] for w in result["warnings"] if w["cell"] in ("D1", "E1")],
                                 ["D1", "E1"])
            else:
                self.assertEqual(result["image_count"], 3)
                self.assertIn("![index D1](images/index-2/002.png)", body)
                self.assertIn("![index E1](images/index-2/003.png)", body)

    def test_bad_cell_images_warn_at_each_reference(self):
        for formula in (False, True):
            with self.subTest(formula=formula):
                source = self.root / ("missing-%s.xlsx" % formula)
                create_image_cells(source, formula=formula, broken=True)
                dest = self.root / source.stem
                result = self.run_export(source, dest, "--json")
                self.assertEqual(result["status"], "partial")
                self.assertEqual(result["image_count"], 0)
                body = (dest / "index-2.md").read_text(encoding="utf-8")
                cells = ["B1", "D1", "E1", "F1", "G1", "H1"] if formula else ["B1", "F1", "G1"]
                self.assertEqual([w["cell"] for w in result["warnings"]], cells + ["I1"])
                for warning in result["warnings"]:
                    self.assertEqual(warning["sheet"], "index")
                    self.assertIn("index %(cell)s %(reason)s" % warning, body)
                self.assertNotIn("![", body)
                self.assertIn("#DIV/0!", body)

    def test_reordering_only_changes_index(self):
        source = self.root / "book.xlsx"
        create_book(source, multi=True)
        first = self.root / "first"
        self.run_export(source, first, "--json")
        with LibreOfficeSession() as session:
            book = session.load(source)
            try:
                book.document.Sheets.moveByName(EXTRA, 0)
                book.save()
            finally:
                book.close()
        second = self.root / "second"
        self.run_export(source, second, "--json")
        for folder, ordered in ((first, [TITLE, EXTRA]), (second, [EXTRA, TITLE])):
            index = (folder / "index.md").read_text(encoding="utf-8")
            self.assertEqual(re.findall(r"\[(.*?)\]\(", index), ordered)

        def files(parent):
            return {f.relative_to(parent): f.read_bytes() for f in parent.rglob("*")
                    if f.is_file() and f.name != "index.md"}

        self.assertEqual(files(first), files(second))

    def test_complete_for_both_formats_and_moved_directory(self):
        for ext in ("xls", "xlsx"):
            for multi in (False, True):
                with self.subTest(ext=ext, multi=multi):
                    source = self.root / ("活动_测试 %d.%s" % (multi, ext))
                    dest = self.root / source.stem
                    create_book(source, multi=multi)
                    digest = hashlib.sha256(source.read_bytes()).digest()
                    dest.mkdir()
                    result = self.run_export(source, dest, "--json", standalone=not multi)
                    self.assertEqual(hashlib.sha256(source.read_bytes()).digest(), digest)
                    self.assertEqual(result["index"], str(dest / "index.md"))
                    self.assertEqual(result["status"], "complete", result)
                    self.assertEqual(result["warnings"], [])
                    self.assertEqual(result["sheet_count"], 2 if multi else 1)
                    self.assertEqual(result["image_count"], 4 if multi else 3)
                    dest = dest.rename(self.root / ("已移动 " + source.name))
                    index = (dest / "index.md").read_text(encoding="utf-8")
                    self.assertIn(source.name, index)
                    self.assertNotIn("每日一次", index)
                    links = re.findall(r"\[(.*?)\]\((.*?)\)", index)
                    self.assertEqual([label for label, _ in links], [TITLE, EXTRA] if multi else [TITLE])
                    for number, (label, link) in enumerate(links, 1):
                        self.assertEqual(unquote(link), label + ".md")
                        body = (dest / unquote(link)).read_text(encoding="utf-8")
                        self.assertTrue(body.startswith("# " + label + "\n"))
                        refs = re.findall(r"!\[(.*?)\]\((.*?)\)", body)
                        coords = ["E5", "A12", "C12"] if number == 1 else ["B4"]
                        self.assertEqual(len(refs), len(coords))
                        for i, (alt, img) in enumerate(refs, 1):
                            self.assertTrue(alt.startswith(label + " " + coords[i - 1]), alt)
                            img = unquote(img)
                            self.assertEqual(img, "images/%s/%03d.png" % (label, i))
                            data = (dest / img).read_bytes()
                            self.assertTrue(data.startswith(b"\x89PNG"))
                        if number == 1:
                            self.check_body(unquote(body))
                            self.assertEqual((dest / unquote(refs[0][1])).read_bytes(), (dest / unquote(refs[1][1])).read_bytes())
                            self.assertNotEqual((dest / unquote(refs[1][1])).read_bytes(), (dest / unquote(refs[2][1])).read_bytes())

    def check_body(self, body):
        self.assertEqual(body.count("一、每日领取"), 1)
        self.assertEqual(body.count("七日组"), 1)
        parts = ["## 一、每日领取", "每日一次<br>仅限本人领取。", "| 组别 | 编号 | 概率 |",
                 "七日组", "A5:A6", "001 | 5% | 金币\\|道具<br>任选其一", "images/" + TITLE + "/001.png",
                 "|  | 0 |  | #DIV/0! |", "例外：节假日可补签。", "| 日期 | 数量 | 合计 |",
                 "| 2024-01-01 | 2 | 6 |", "## 二、补签", "消耗钻石后补签。", "images/" + TITLE + "/002.png"]
        pos = -1
        for text in parts:
            self.assertGreater(body.find(text), pos, body)
            pos = body.index(text)
        self.assertNotIn("=B9*3", body)

    def test_partial_and_conflicts(self):
        for ext in ("xls", "xlsx"):
            source = self.root / ("partial." + ext)
            create_book(source, unsupported=True)
            dest = self.root / ext
            result = self.run_export(source, dest, "--json")
            self.assertEqual(result["status"], "partial")
            self.assertEqual(len(result["warnings"]), 1)
            warning = result["warnings"][0]
            self.assertEqual((warning["sheet"], warning["cell"]), (TITLE, "B3"))
            body = (dest / (TITLE + ".md")).read_text(encoding="utf-8")
            self.assertIn(warning["reason"], body)
            self.assertLess(body.index("B3"), body.index("| 组别"))
            index = dest / "index.md"
            index.write_text("保留", encoding="utf-8")
            failure = self.run_export(source, dest, "--json", expected=3)
            self.assertEqual(failure["status"], "failed")
            self.assertIn(str(dest), failure["error"])
            self.assertEqual(index.read_text(encoding="utf-8"), "保留")
            summary = self.run_export(source, self.root / ("摘要" + ext))
            self.assertIn("部分内容未导出", summary)
            self.assertIn("B3", summary)
            self.assertNotIn("每日领取", summary)

    def test_errors_leave_no_partial_directory(self):
        source = self.root / "input.xlsx"
        dest = self.root / "out"
        self.run_export(source, dest, "--json", expected=3)
        self.run_export(source, dest, "--file", str(source), "--json", expected=2)
        source.write_bytes(b"bad")
        self.run_export(source, dest, "--json", expected=3)
        fake = self.root / "fake.xls"
        fake.write_text("not a workbook", encoding="utf-8")
        self.assertIn(str(fake), self.run_export(fake, dest, "--json", expected=3)["error"])
        original = self.root / "original.xlsx"
        create_book(original)
        self.run_export(original, source / "out", "--json", expected=3)
        self.assertEqual(source.read_bytes(), b"bad")
        with zipfile.ZipFile(original) as src, zipfile.ZipFile(source, "w") as bad:
            for info in src.infolist():
                if not info.filename.startswith("xl/media/"):
                    bad.writestr(info, src.read(info))
        result = self.run_export(source, dest, "--json", expected=3)
        self.assertIn("xl/media/", result["error"])
        self.assertFalse(dest.exists())
        self.assertFalse(list(self.root.glob(".exceltool-export-*")))

    def test_write_failure_and_late_conflict(self):
        source = self.root / "source.xlsx"
        create_book(source)
        digest = hashlib.sha256(source.read_bytes()).digest()
        target = self.root / "output"
        write = Path.write_text

        def run_interruption(path, *args, **kwargs):
            if path.name == "index.md":
                if fail_write:
                    raise OSError(28, "No space left on device", str(path))
                target.mkdir()
                (target / "keep.txt").write_bytes(b"keep")
            return write(path, *args, **kwargs)

        for fail_write in (True, False):
            with self.subTest(fail_write=fail_write):
                with mock.patch.object(Path, "write_text", run_interruption):
                    with self.assertRaisesRegex(TargetError, "index.md" if fail_write else "keep.txt"):
                        export_markdown(source, target)
                if fail_write:
                    self.assertFalse(target.exists())
                else:
                    self.assertEqual(list(target.iterdir()), [target / "keep.txt"])
                    self.assertEqual((target / "keep.txt").read_bytes(), b"keep")
                self.assertEqual(hashlib.sha256(source.read_bytes()).digest(), digest)
                self.assertFalse(list(self.root.glob(".exceltool-export-*")))

    def test_existing_but_undecodable_pictures_are_partial(self):
        original = self.root / "original.xlsx"
        create_book(original)
        source = self.root / "truncated.xlsx"
        dest = self.root / "images-test"
        with zipfile.ZipFile(original) as src, zipfile.ZipFile(source, "w") as damaged:
            for info in src.infolist():
                data = src.read(info)
                if info.filename.startswith("xl/media/"):
                    data = b"\xff\xd8\xff\xd9" if "1." in info.filename else b"II*\0"
                damaged.writestr(info, data)
        result = self.run_export(source, dest, "--json")
        self.assertEqual(result["status"], "partial")
        self.assertEqual(result["image_count"], 0)
        self.assertEqual([w["cell"] for w in result["warnings"]], ["E5", "A12", "C12"])
        self.assertFalse(list((dest / "images").rglob("*.*")))
        body = (dest / (TITLE + ".md")).read_text(encoding="utf-8")
        self.assertEqual(body.count("图片无法解码"), 3)
        self.assertNotIn("![", body)
