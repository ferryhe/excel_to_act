"""Resolve worksheet-local shared formula groups before consuming their formulas."""

from collections import defaultdict
from dataclasses import dataclass
from io import BytesIO
import re
from xml.etree import ElementTree as ET
from xml.parsers.expat import ExpatError, ParserCreate
from xml.sax.saxutils import escape

from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import TranslatorError
from openpyxl.reader.excel import ExcelReader
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries

from excel_to_act.references import A1Translator


_SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_TEXT_VERSION_NS = "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion"
_TEXT_VERSION_EXTENSION = "{D14903EA-33C4-47F7-8F05-3474C54BE107}"
_ESCAPED_TYPE = re.compile(rb"""\bt\s*=\s*(?:"[^"]*&#|'[^']*&#)""")


class SharedFormulaError(ValueError):
    """The source does not identify a usable master for a shared formula."""


@dataclass
class _Master:
    address: str
    span: str | None
    bounds: tuple[int, int, int, int] | None
    formula: str
    translator: A1Translator


def expand_shared_formulas(records, sheet, *, only_overrides=False, origins=None):
    """Match followers to their effective formula and master in this worksheet."""
    masters = defaultdict(list)
    followers = []
    rewrite = set()
    for address, attributes, text in records:
        raw_index = attributes.get("si")
        try:
            index = int(raw_index)
            if not 0 <= index <= 2**32 - 1:
                raise ValueError
        except (TypeError, ValueError) as exc:
            raise SharedFormulaError(f"{sheet}!{address}: invalid shared formula index {raw_index!r}") from exc
        location = f"{sheet}!{address}: shared formula index {index}"
        try:
            row, col = coordinate_to_tuple(address.upper())
            if not 1 <= row <= 1_048_576 or not 1 <= col <= 16_384:
                raise ValueError
        except (ValueError, IndexError) as exc:
            raise SharedFormulaError(f"{location} has an invalid cell coordinate") from exc
        group = masters[index]
        if only_overrides and raw_index != str(index):
            rewrite.add(index)
        if not text:
            if only_overrides and (not group or row < group[0].translator.row or col < group[0].translator.col):
                rewrite.add(index)
            followers.append((address, index, row, col))
            continue
        span = attributes.get("ref")
        try:
            bounds = range_boundaries(span.upper()) if span else None
            if bounds:
                left, top, right, bottom = bounds
                if not (1 <= left <= col <= right <= 16_384 and 1 <= top <= row <= bottom <= 1_048_576):
                    raise ValueError
            formula = text if text.startswith("=") else f"={text}"
            translator = A1Translator(formula, address.upper())
        except (TypeError, ValueError, TokenizerError, IndexError) as exc:
            raise SharedFormulaError(f"{location} has invalid master range or formula {span!r}") from exc
        if only_overrides and (group or text.startswith("=") or text.count("!") > 1):
            rewrite.add(index)
        group.append(_Master(address, span, bounds, formula, translator))

    result = {}
    for address, index, row, col in followers:
        location = f"{sheet}!{address}: shared formula index {index}"
        candidates = masters[index]
        # Some producers understate the range. A sole master can still be identified.
        if len(candidates) == 1:
            master = candidates[0]
        else:
            matches = [master for master in candidates if master.bounds and
                       master.bounds[0] <= col <= master.bounds[2] and master.bounds[1] <= row <= master.bounds[3]]
            if len(matches) != 1:
                descriptions = ", ".join(f"{item.address} ({item.span or 'no range'})" for item in candidates)
                reason = "overlaps master ranges" if matches else "has no matching master range"
                raise SharedFormulaError(f"{location} {reason}; candidates: {descriptions or 'none'}")
            master = matches[0]
        if origins is not None:
            origins[(sheet, address)] = f"{sheet}!{master.address}"
        if only_overrides and index not in rewrite:
            continue
        try:
            formula = master.translator.translate_formula(address.upper())
        except (ValueError, IndexError, TranslatorError) as exc:
            raise SharedFormulaError(f"{location} cannot translate master {master.address}: {exc}") from exc
        result[address] = formula, master.address
    if origins is not None:
        for group in masters.values():
            for master in group:
                origins[(sheet, master.address)] = f"{sheet}!{master.address}"
    for index in rewrite:
        for master in masters[index]:
            result[master.address] = master.formula, master.address
    return result


def _expanded_sheet(xml: bytes, sheet: str, *, recover_invalid_shared=False, origins=None) -> bytes | None:
    # Keep unrelated XML exactly as stored, including namespace declarations and ignorable markup.
    if (b'"shared"' not in xml and b"'shared'" not in xml and b"\0" not in xml
            and (b"&#" not in xml or not _ESCAPED_TYPE.search(xml))):
        return None
    cell_tag, formula_tag = f"{_SHEET_NS}|c", f"{_SHEET_NS}|f"
    prefixed_cell, prefixed_formula = f"{cell_tag}|", f"{formula_tag}|"
    parser = ParserCreate(namespace_separator="|")
    parser.namespace_prefixes = True
    if xml.startswith((b"\xff\xfe", b"<\0")):
        encoding = "utf-16-le"
    elif xml.startswith((b"\xfe\xff", b"\0<")):
        encoding = "utf-16-be"
    else:
        encoding = "utf-8"
    address = None
    active = None
    records = []
    spans = []

    def declaration(_version, declared, _standalone):
        nonlocal encoding
        if declared and not encoding.startswith("utf-16"):
            encoding = declared

    def start(qualified, attributes):
        nonlocal address, active
        if qualified == cell_tag or qualified.startswith(prefixed_cell):
            address = attributes.get("r", "")
        elif (address is not None and attributes.get("t") == "shared"
              and (qualified == formula_tag or qualified.startswith(prefixed_formula))):
            name = "f" if qualified == formula_tag else f"{qualified.rsplit('|', 1)[1]}:f"
            active = (parser.CurrentByteIndex, name, attributes, [])
            parser.CharacterDataHandler = characters

    def characters(text):
        if active is not None:
            active[3].append(text)

    def end(qualified):
        nonlocal address, active
        if active is not None:
            first, name, attributes, chunks = active
            last = parser.CurrentByteIndex
            close = f"</{name}".encode(encoding)
            if xml.startswith(close, last):
                terminator = ">".encode(encoding)
                last = xml.index(terminator, last) + len(terminator)
            records.append((address, attributes, "".join(chunks)))
            spans.append((first, last, name))
            active = None
            parser.CharacterDataHandler = None
        elif qualified == cell_tag or qualified.startswith(prefixed_cell):
            address = None

    parser.XmlDeclHandler = declaration
    parser.StartElementHandler = start
    parser.EndElementHandler = end
    try:
        parser.Parse(xml, True)
    except ExpatError as exc:
        raise ValueError(f"{sheet}: cannot read worksheet XML for shared formulas: {exc}") from exc
    try:
        formulas = expand_shared_formulas(records, sheet, only_overrides=True, origins=origins)
    except SharedFormulaError:
        if not recover_invalid_shared:
            raise
        groups = defaultdict(list)
        for record in records:
            try:
                index = int(record[1].get("si"))
            except (TypeError, ValueError):
                index = None
            groups[index].append(record)
        formulas = {}
        for group in groups.values():
            try:
                formulas.update(expand_shared_formulas(group, sheet, only_overrides=True))
            except SharedFormulaError:
                # Keep explicit expressions. An empty formula marks an ambiguous follower without using its cache.
                formulas.update({address: (text, address) for address, _, text in group})
    if not formulas:
        return None
    result = []
    offset = 0
    for (address, _, _), (first, last, name) in zip(records, spans, strict=True):
        if address not in formulas:
            continue
        formula = formulas[address][0]
        result.append(xml[offset:first])
        result.append(f"<{name}>{escape(formula.removeprefix('='))}</{name}>".encode(encoding, "xmlcharrefreplace"))
        offset = last
    result.append(xml[offset:])
    return b"".join(result)


class _ViewportScanned(Exception):
    pass


def _xml_needs_expansion(stream, row_limit=None):
    row_tag, formula_tag = f"{_SHEET_NS}|row", f"{_SHEET_NS}|f"
    row = 0
    shared = False

    def start(tag, attributes):
        nonlocal row, shared
        if row_limit is not None and tag == row_tag:
            row = int(attributes["r"]) if "r" in attributes else row + 1
            if row > row_limit:
                raise _ViewportScanned
        elif tag == formula_tag and attributes.get("t") == "shared":
            shared = True
            raise _ViewportScanned

    parser = ParserCreate(namespace_separator="|")
    parser.StartElementHandler = start
    try:
        parser.ParseFile(stream)
    except _ViewportScanned:
        pass
    except (ValueError, ExpatError):
        return True
    return shared


def _part_needs_expansion(stream):
    tail = b""
    while chunk := stream.read(65536):
        window = tail + chunk
        if b'"shared"' in window or b"'shared'" in window or b"\0" in window or b"&#" in window:
            stream.seek(0)
            return _xml_needs_expansion(stream)
        tail = window[-7:]  # A quoted shared marker can cross the ZIP read boundary.
    return False


class _FormulaArchive:
    def __init__(self, archive, sheets, read_only, row_limit, recover_invalid_shared, keep_origins):
        self.archive = archive
        self.sheets = sheets
        self.read_only = read_only
        self.row_limit = row_limit
        self.recover_invalid_shared = recover_invalid_shared
        self.expanded = {}
        self.origins = {} if not read_only and keep_origins else None

    def __getattr__(self, name):
        return getattr(self.archive, name)

    def open(self, name, mode="r", pwd=None, *, force_zip64=False):
        if mode != "r" or name not in self.sheets:
            return self.archive.open(name, mode, pwd, force_zip64=force_zip64)
        if name in self.expanded:
            expanded = self.expanded[name]
            if expanded is not None:
                return BytesIO(expanded)
            return self.archive.open(name, mode, pwd)
        with self.archive.open(name, mode, pwd) as stream:
            needs_expansion = (_part_needs_expansion(stream) if self.row_limit is None
                               else _xml_needs_expansion(stream, self.row_limit))
            if not needs_expansion:
                if self.read_only:
                    self.expanded[name] = None
                return self.archive.open(name, mode, pwd)
            stream.seek(0)
            xml = stream.read()
        expanded = _expanded_sheet(xml, self.sheets[name], recover_invalid_shared=self.recover_invalid_shared,
                                   origins=self.origins)
        if self.read_only:
            self.expanded[name] = expanded
        return BytesIO(expanded) if expanded is not None else self.archive.open(name, mode, pwd)


class _FormulaReader(ExcelReader):
    def read_workbook(self):
        super().read_workbook()
        source = ET.fromstring(self.archive.read(self.parser.workbook_part_name))
        version = source.find(
            f"m:extLst/m:ext[@uri='{_TEXT_VERSION_EXTENSION}']/v:version",
            {"m": _SHEET_NS, "v": _TEXT_VERSION_NS},
        )
        try:
            self.wb.text_compatibility_version = 1 if version is None else int(version.get("setVersion"))
        except (TypeError, ValueError):
            self.wb.text_compatibility_version = None

    def read_worksheets(self):
        if self.date_serials:
            # openpyxl folds serials 59 and 60 into the same date and rounds fractional days.
            self.wb._date_formats = set()
        sheets = {rel.target: sheet.name for sheet, rel in self.parser.find_sheets()
                  if rel.Type.endswith("/worksheet")}
        archive = _FormulaArchive(self.archive, sheets, self.read_only, self.row_limit,
                                  self.recover_invalid_shared, self.keep_origins)
        self.wb.shared_formula_origins = archive.origins
        if not self.read_only:
            self.archive = archive
        super().read_worksheets()
        if self.read_only:
            # Read only dimensions from the original stream; expand when cells are requested.
            self.wb._archive = archive


def load_formula_workbook(filename, *, read_only=False, keep_vba=False, keep_links=True, row_limit=None,
                          date_serials=False, recover_invalid_shared=False, keep_origins=False):
    """Open corrected formulas; row_limit bounds a read-only caller's requested viewport."""
    reader = _FormulaReader(filename, read_only, keep_vba, False, keep_links)
    reader.row_limit = row_limit if read_only else None
    reader.date_serials = date_serials
    reader.recover_invalid_shared = recover_invalid_shared
    reader.keep_origins = keep_origins
    try:
        reader.read()
    except Exception as exc:
        reader.archive.close()
        if isinstance(exc.__cause__, SharedFormulaError):
            raise exc.__cause__
        raise
    return reader.wb
