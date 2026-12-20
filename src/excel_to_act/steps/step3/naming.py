"""Deterministic business names from the verified workbook, independent of Codex."""

from collections import defaultdict
from contextlib import closing
import re

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.utils.exceptions import CellCoordinatesException


def _column_names(book, groups, headers):
    columns = defaultdict(dict)
    for sources in groups:
        if len(sources) != 1 or ":" not in sources[0]:
            continue
        sheet, _, ref = sources[0].rpartition("!")
        if sheet not in book.sheetnames:
            continue
        left, top, right, bottom = range_boundaries(ref)
        if left == right and top and bottom and 1 < top <= 38 and top < bottom:
            columns[sheet][left, top] = sources[0]
    for sheet, ranges in columns.items():
        # shortcut: scan only the first 32 rows for an explicit names row, not arbitrary nearby text.
        end = min(32, max(top for _, top in ranges) - 1)
        for row in book[sheet].iter_rows(max_row=end, max_col=max(col for col, _ in ranges)):
            marker = None
            for cell in row:
                text = cell.value.strip() if cell.data_type == "s" and isinstance(cell.value, str) else ""
                if not text:
                    continue
                if text.casefold().rstrip(":：") in {"names", "名称", "业务名称"}:
                    marker = cell.column
                    continue
                if marker:
                    marker = cell.column if cell.column - marker <= 3 else None
                for top in range(cell.row + 1, cell.row + 7):
                    if address := ranges.get((cell.column, top)):
                        origin = f"{sheet}!{cell.coordinate}"
                        if marker:
                            yield address, text, origin
                        elif headers is not None and len(text) <= 100:
                            headers[address] = {"source": origin, "text": text}
                        break


def _member_name(name, area, member):
    left, top, right, bottom = area
    x, y, end_x, end_y = member
    col, row = x - left + 1, y - top + 1
    if left == right:
        suffix = str(row) if y == end_y else f"{row}_{end_y - top + 1}"
    elif top == bottom:
        suffix = str(col) if x == end_x else f"{col}_{end_x - left + 1}"
    elif x == end_x and y != end_y:
        suffix = str(col)
    elif x == end_x and y == end_y:
        suffix = f"{row}_{col}"
    else:
        suffix = f"{row}_{col}_{end_y - top + 1}_{end_x - left + 1}"
    return f"{name}_{suffix}"


def workbook_names(source, groups, headers=None):
    """Map source extents to (name, evidence). None denotes an address-based name."""
    groups = [refs for refs in groups if refs]
    names = defaultdict(set)
    regions = defaultdict(list)
    with closing(load_workbook(source, read_only=True, keep_links=False)) as book:
        sheets = {s.casefold(): s for s in book.sheetnames}
        for scope in (book, *book.worksheets):
            for name, definition in scope.defined_names.items():
                try:
                    locations = list(definition.destinations) if definition.type == "RANGE" else []
                    if len(locations) != 1 or definition.hidden:
                        continue
                    sheet, local = locations[0]
                    sheet = sheets[sheet.replace("''", "'").casefold()]
                    area = range_boundaries(local)
                    left, top, right, bottom = area
                    if None in area:
                        continue
                    address = f"{sheet}!{get_column_letter(left)}{top}"
                    if (left, top) != (right, bottom):
                        address += f":{get_column_letter(right)}{bottom}"
                        regions[sheet].append(((right - left + 1) * (bottom - top + 1), address, area))
                    names[address].add((name, ""))
                except (KeyError, ValueError, TypeError, AttributeError, CellCoordinatesException):
                    continue
        defined = set(names)
        for address, label, origin in _column_names(book, groups, headers):
            if address not in defined:
                names[address].add((label, origin))
    result = {addr: next(iter(rows)) for addr, rows in names.items() if len(rows) == 1}
    for ranges in regions.values():
        ranges.sort()
    columns = defaultdict(list)
    for refs in groups:
        key = "|".join(refs)
        if key in result:
            continue
        sheet, _, local = refs[0].rpartition("!")
        if sheet.casefold() not in sheets:
            continue
        if len(refs) == 1 and key not in names:
            member = range_boundaries(local)
            x, y, end_x, end_y = member
            if None not in member:
                for _, address, area in regions[sheet]:
                    left, top, right, bottom = area
                    if left <= x and top <= y and right >= end_x and bottom >= end_y and len(names[address]) == 1:
                        name = _member_name(result[address][0], area, member)
                        result[key] = (name, address)
                        if x == end_x and y != end_y and left != right:
                            columns[address, name].append((key, y - top + 1, end_y - top + 1))
                        break
        if key not in result:
            result[key] = (re.sub(r"[^\w]+", "_", key).strip("_"), None)
    # Distinguish disjoint series in the same column without renumbering by discovery order.
    for (address, name), series in columns.items():
        if len(series) > 1:
            for key, start, end in series:
                result[key] = (f"{name}_{start}_{end}", address)
    return result


def apply_workbook_names(source, objects):
    """Replace generated IDs and raw addresses, preserving authored logical names."""
    defaults = workbook_names(source, (row["sources"] for row in objects.values()))
    for key, row in objects.items():
        if row["name"] == key or row["name"] in row["sources"]:
            if match := defaults.get("|".join(row["sources"])):
                row["name"] = match[0]
