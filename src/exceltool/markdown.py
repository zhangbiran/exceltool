"""Render sparse, zero-based sheet coordinates without inferring missing values."""

import html
import re
import unicodedata
from dataclasses import dataclass
from urllib.parse import quote

from .ranges import column_name


@dataclass(frozen=True)
class Cell:
    text: str
    is_text: bool = True
    marked: bool = False
    height: float = 0
    rows: int = 1
    cols: int = 1


def address(row, col):
    return "%s%d" % (column_name(col + 1), row + 1)


def sheet_stems(names):
    """Allocate both document and image paths independently of workbook order."""
    def key(value):
        return unicodedata.normalize("NFC", value).casefold()

    bases = {}
    for name in names:
        base = re.sub(r'[\x00-\x1f<>:"/\\|?*]', "_", name).rstrip(" .") or "_"
        if re.fullmatch(r"CON|PRN|AUX|NUL|(?:COM|LPT)[1-9¹²³]", base.split(".")[0].rstrip(), re.I):
            base = "_" + base
        bases[name] = base

    # Reserve literal names first, including names such as "index-2" that
    # could otherwise be taken by a generated suffix.
    occupied = {"index"}
    result = {}
    for name in sorted(names, key=lambda n: (bases[n] != n, n)):
        if key(bases[name]) not in occupied:
            result[name] = bases[name]
            occupied.add(key(bases[name]))
    for name in sorted(set(names) - result.keys()):
        suffix = 2
        while key("%s-%d" % (bases[name], suffix)) in occupied:
            suffix += 1
        result[name] = "%s-%d" % (bases[name], suffix)
        occupied.add(key(result[name]))
    return result


def escape(text):
    """Keep source Markdown, HTML and list markers literal, including in GFM rows."""
    text = html.escape(text, quote=False).replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"([\\`*\[\]|])", r"\\\1", text)
    text = re.sub(r"(?<!\w)_|_(?!\w)", r"\\_", text)
    # GFM also pairs single tildes, including those in two numeric ranges.
    text = text.replace("~", "&#126;")
    text = re.sub(r"#+$", lambda m: "&#35;" * len(m[0]), text)
    text = re.sub(r"^(\s*(?:\d{1,9})?)([.)#+-])(?=\s|$|[-#])", r"\1\\\2", text)
    text = re.sub(r"^ +| +$| {2,}", lambda m: "&#160;" * len(m[0]), text, flags=re.M)
    return text.replace("\n", "<br>")


def link(label, path):
    return "[%s](%s)" % (escape(label), quote(path))


def render_index(filename, sheets):
    return "# %s\n\n%s\n" % (
        escape(filename), "\n".join("- " + link(name, path) for name, path in sheets)
    )


def _value(row, col, cell):
    text = escape(cell.text)
    if cell.rows > 1:
        end = address(row + cell.rows - 1, col + cell.cols - 1)
        text += " (`%s:%s`)" % (address(row, col), end)
    return text


def _heading(cell, col, following):
    text = cell.text.strip()
    if (not cell.is_text or len(text) > 60 or "\n" in text
            or text.endswith(("。", "；", "！", "？")) or re.search(r"[:：]\s*\S", text)):
        return 0
    if re.match(r"^(?:[一二三四五六七八九十百]+[、.．]|第\S{1,6}[章节篇])", text):
        return 2
    # A numbered sentence in a list alone is insufficient evidence for a heading.
    indented_body = bool(following) and min(following) > col
    body_height = max((c.height for c in following.values() if c.height), default=cell.height)
    if not (cell.cols > 1 or cell.marked or cell.height > body_height or indented_body):
        return 0
    if re.match(r"^[（(][一二三四五六七八九十\d]+[）)]", text):
        return 3
    number = re.match(r"^(\d+(?:\.\d+)*)(?:[、.．)）]|\s)", text)
    if number:
        return min(6, 3 + number[1].count("."))
    if cell.cols > 1 or cell.marked or cell.height > body_height:
        return 2
    return 0


def _is_header(rows, start):
    header = rows[start]
    if len(header) < 2 or any(
        not c.is_text or c.rows > 1 or c.cols > 1 or len(c.text) > 64
        for c in header.values()
    ):
        return False
    left, right = min(header), max(header)
    following = rows.get(start + 1)
    if not following or any(c.text and not left <= col <= right for col, c in following.items()):
        return False
    # Alignment alone does not make the first row a header. Look for a
    # style change, typed data, or labels followed by formatted identifiers.
    distinct = any(c.marked for c in header.values()) and not all(c.marked for c in following.values())
    data = any(not c.is_text or c.rows > 1 or "\n" in c.text
               or (col in header and re.search(r"\d", c.text) and not re.search(r"\d", header[col].text))
               for col, c in following.items())
    return distinct or data


def _table_end(rows, start):
    if not _is_header(rows, start):
        return None
    left, right = min(rows[start]), max(rows[start])
    end = grouped_until = start
    while end + 1 in rows:
        row = rows[end + 1]
        # In-cell images occupy a real row even when their column has no
        # header. The table renderer adds adjacent image-only columns.
        if any(c.text and (col < left or col + c.cols - 1 > right) for col, c in row.items()):
            break
        if len(row) == 1 and end + 1 > grouped_until:
            col, cell = next(iter(row.items()))
            following = rows.get(end + 2, {})
            if cell.cols > 1 or (cell.rows == 1 and _heading(cell, col, following)):
                break
            continues = (len(following) > 1 and left <= min(following) and max(following) <= right
                         and not _is_header(rows, end + 2))
            if col == left and cell.is_text and cell.rows == 1 and not continues:
                break
        if (end > start and len(row) >= 2 and all(c.marked for c in row.values())
                and not any(c.marked for c in rows[end].values())):
            break
        end += 1
        grouped_until = max(grouped_until, end + max(c.rows for c in row.values()) - 1)
    return end if end > start else None


def _table(rows, objects, start, end):
    left, right = min(rows[start]), max(rows[start])
    # Adjacent image-only columns have blank headers. For detached drawings
    # avoid spanning an arbitrary number of empty columns.
    columns = {col for r in range(start, end + 1) for col in objects.get(r, {})}
    while right + 1 in columns:
        right += 1
    while left - 1 in columns:
        left -= 1
    inline = all(left <= col <= right for col in columns)
    lines = []
    attached = []
    for r in range(start, end + 1):
        cells = []
        drawings = objects.get(r, {})
        for col in range(left, right + 1):
            parts = []
            if col in rows[r] and rows[r][col].text:
                parts.append(_value(r, col, rows[r][col]))
            if inline:
                parts.extend(drawings.get(col, ()))
            cells.append("<br>".join(parts))
        lines.append("| " + " | ".join(cells) + " |")
        if r == start:
            lines.append("| " + " | ".join(["---"] * len(cells)) + " |")
        if not inline:
            for col in sorted(drawings):
                attached.extend(drawings[col])
    return "\n\n".join(["\n".join(lines)] + attached)


def render_sheet(name, rows, objects):
    """Rows contain Cell values. Objects contain ordered, preformatted references."""
    blocks = ["# " + escape(name)]
    consumed = None
    for r in sorted(rows.keys() | objects.keys()):
        if consumed is not None and r <= consumed:
            continue
        row = rows.get(r, {})
        drawings = objects.get(r, {})
        if len(row) > 1:
            end = _table_end(rows, r)
            if end is not None:
                blocks.append(_table(rows, objects, r, end))
                consumed = end
                continue
        for col in sorted(row.keys() | drawings.keys()):
            if col in row and row[col].text:
                cell = row[col]
                text = _value(r, col, cell)
                if len(row) == 1:
                    level = _heading(cell, col, rows.get(r + 1, {}))
                    if level:
                        text = "#" * level + " " + text
                else:
                    text = "`%s` %s" % (address(r, col), text)
                blocks.append(text)
            blocks.extend(drawings.get(col, ()))
    return "\n\n".join(blocks) + "\n"
