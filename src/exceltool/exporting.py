"""Read-only, single-workbook export to a portable Markdown directory."""

import os
import re
import tempfile
from contextlib import nullcontext
from pathlib import Path
from urllib.parse import quote
from zipfile import BadZipFile, ZipFile

from .editing import validate_input
from .engine import LibreOfficeSession
from .errors import ExcelToolError, TargetError, VerificationError
from .export_images import CellImages, export_drawings, sheet_parts, uno_drawings, xlsx_drawings
from .markdown import Cell, render_index, render_sheet, sheet_stems
from .safety import sha256_file


# VALUE | DATETIME | STRING | FORMULA. Do not scan formatting-only tail rows.
CONTENT = 1 | 2 | 4 | 16
STYLE = ("CharWeight", "CharWeightAsian", "CharWeightComplex",
         "CharHeight", "CharHeightAsian", "CharHeightComplex", "CellBackColor")


def _read_rows(workbook, sheet):
    rows = {}
    for area in sheet.queryContentCells(CONTENT).getRangeAddresses():
        for row in range(area.StartRow, area.EndRow + 1):
            for col in range(area.StartColumn, area.EndColumn + 1):
                cell = sheet.getCellByPosition(col, row)
                text = workbook.display_value(cell)
                if not text:
                    continue
                height = width = 1
                if cell.IsMerged:
                    cursor = sheet.createCursorByRange(cell)
                    cursor.collapseToMergedArea()
                    merged = cursor.RangeAddress
                    if (row, col) != (merged.StartRow, merged.StartColumn):
                        continue
                    height = merged.EndRow - row + 1
                    width = merged.EndColumn - col + 1
                is_text = cell.Type.value == "TEXT"
                marked = False
                size = 0
                if is_text:
                    props = cell.getPropertyValues(STYLE)
                    marked = any((v or 0) >= 150 for v in props[:3]) or props[-1] not in (-1, None)
                    size = max(v or 0 for v in props[3:6])
                rows.setdefault(row, {})[col] = Cell(text, is_text, marked, size, height, width)
    return rows


def _write_document(directory, filename, body, targets):
    path = directory / filename
    path.write_text(body, encoding="utf-8")
    written = path.read_text(encoding="utf-8")
    if written != body:
        raise VerificationError("Markdown 写入不完整: %s" % path)
    links = re.findall(r"(?<!\\)(?:\\\\)*\]\(([^)]+)\)", written)
    expected = [quote(item) for item in targets]
    if links != expected:
        raise VerificationError("Markdown 引用与导出清单不符: %s" % path)
    for target in targets:
        if not (directory / target).is_file() or not (directory / target).stat().st_size:
            raise VerificationError("%s 引用目标不存在或为空: %s" % (path, target))


def _write_workbook(directory, workbook, package, source, session):
    if package is None:
        # Calc also accepts plain text renamed to .xls via its CSV import filter.
        args = workbook.document.getArgs()
        imported_as = next((p.Value for p in args if p.Name == "FilterName"), "")
        if not imported_as.startswith("MS Excel "):
            raise TargetError("无法按 XLS 读取工作簿: %s" % source)
    parts = sheet_parts(package) if package else {}
    documents = []
    warnings = []
    images = 0
    names = workbook.sheet_names()
    if not names:
        raise TargetError("工作簿没有可读取的工作表: %s" % source)
    if package and names != list(parts):
        raise VerificationError("%s 的工作表顺序或名称与源文件不一致" % source)
    stems = sheet_stems(names)
    cell_images = CellImages(package) if package else None
    for name in names:
        sheet = workbook.sheet(name)
        try:
            rows = _read_rows(workbook, sheet)
            drawings = (xlsx_drawings(package, parts[name], sheet, cell_images)
                        if package else uno_drawings(sheet))
            drawings = list(drawings)
            for obj in drawings:
                if obj.in_cell and obj.position:
                    row, col = obj.position[:2]
                    rows.setdefault(row, {})[col] = Cell("", is_text=False)
            objects, paths, issues = export_drawings(directory, stems[name], name, drawings, package, session)
            warnings.extend(issues)
            images += len(paths)
            filename = stems[name] + ".md"
            _write_document(directory, filename, render_sheet(name, rows, objects), paths)
            documents.append((name, filename))
        except (ExcelToolError, OSError):
            raise
        except Exception as exc:
            raise ExcelToolError("导出 %s 工作表 %s 失败: %s" % (source, name, exc)) from exc
    _write_document(directory, "index.md", render_index(source.name, documents),
                    [path for _, path in documents])
    return {
        "ok": True, "operation": "export", "status": "partial" if warnings else "complete",
        "sheet_count": len(documents), "image_count": images, "warnings": warnings,
    }


def _check_destination(destination):
    if destination.is_symlink() or (destination.exists() and not destination.is_dir()):
        raise TargetError("输出目标已存在，拒绝覆盖: %s" % destination)
    if destination.is_dir():
        conflict = next(destination.iterdir(), None)
        if conflict is not None:
            raise TargetError("输出目录非空，拒绝覆盖: %s" % conflict)


def export_markdown(input_path, output_path, session=None):
    source = validate_input(input_path)
    if not output_path:
        raise TargetError("--out 必须是输出目录")
    destination = Path(output_path).absolute()
    try:
        _check_destination(destination)
        original = sha256_file(source)
        destination.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(prefix=".exceltool-export-", dir=str(destination.parent)) as tmp:
            stage = Path(tmp)
            (stage / "images").mkdir()
            package = ZipFile(source) if source.suffix.lower() == ".xlsx" else nullcontext()
            context = LibreOfficeSession() if session is None else nullcontext(session)
            with package as archive, context as active:
                workbook = active.load(source, read_only=True)
                try:
                    result = _write_workbook(stage, workbook, archive, source, active)
                finally:
                    workbook.close()
            if sha256_file(source) != original:
                raise VerificationError("导出期间源文件发生变化，未发布: %s" % source)
            _check_destination(destination)
            # Windows rename refuses even an empty destination directory.
            if os.name == "nt" and destination.is_dir():
                destination.rmdir()
            stage.rename(destination)
    except BadZipFile as exc:
        raise TargetError("无法读取工作簿 %s: %s" % (source, exc)) from exc
    except OSError as exc:
        raise TargetError("导出 %s 到 %s 失败: %s" % (source, destination, exc)) from exc
    result.update({"input": str(source), "index": str(destination / "index.md"), "output": str(destination)})
    return result
