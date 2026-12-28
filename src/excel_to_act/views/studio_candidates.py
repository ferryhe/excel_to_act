"""Read-only discovery from static formula references in the sealed workbook."""

from collections import Counter, defaultdict
from contextlib import closing
from functools import lru_cache
from pathlib import Path
import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils import get_column_letter, range_boundaries

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.references import a1_reference
from excel_to_act.steps import conversion_workflow as wf


def _resolver(book):
    sheets = {ws.title.casefold(): ws for ws in book.worksheets}
    names = {(ws.title if ws is not book else "", name.casefold()): definition.attr_text
             for ws in [book, *book.worksheets] for name, definition in ws.defined_names.items()}

    @lru_cache(maxsize=16384)
    def resolve(sheet, operand):
        key = operand.casefold()
        text = names.get((sheet, key), names.get(("", key), operand))
        if not text:
            return None
        parsed = a1_reference(text, sheet)
        if parsed:
            area, _ = parsed
            ws = sheets.get(area.sheet.casefold())
            if ws is not None:
                return ws.title, area.min_col, area.min_row, area.max_col, area.max_row
            return None
        prefix, sep, local = text.rpartition("!")
        ws = sheets.get((prefix.strip("'").replace("''", "'") if sep else sheet).casefold())
        if ws is None or (":" not in local and not local[-1:].isdigit()):
            return None
        try:
            left, top, right, bottom = range_boundaries(local)
        except ValueError:
            return None
        if left is None or top is None:
            if ":" not in local:
                return None
            left, top, right, bottom = left or 1, top or 1, right or ws.max_column, bottom or ws.max_row
        return ws.title, left, top, right, bottom

    return resolve


def _references(book):
    sheets = {ws.title.casefold(): ws for ws in book.worksheets}
    resolve = _resolver(book)
    counts, examples, unresolved = Counter(), {}, 0
    consumers, copies = defaultdict(list), {}
    for ws in book.worksheets:
        for cell in ws._cells.values():
            if cell.data_type != "f":
                continue
            formula = getattr(cell.value, "text", cell.value)
            try:
                tokens = Tokenizer(formula).items if isinstance(formula, str) else []
            except (TokenizerError, IndexError, ValueError):
                tokens = []
            refs = dict.fromkeys(resolve(ws.title, t.value) for t in tokens if t.subtype == "RANGE")
            if not tokens or None in refs or any(t.value.upper() in ("INDIRECT(", "OFFSET(") for t in tokens):
                unresolved += 1
            refs.pop(None, None)
            counts.update(refs.keys())
            for ref in refs:
                examples.setdefault(ref, f"{ws.title}!{cell.coordinate}")
                sheet, left, top, right, bottom = ref
                if left == right and top == bottom:
                    source = sheets[sheet.casefold()]._cells.get((top, left))
                    if source is not None:
                        if source.data_type == "f":
                            consumers[source].append(cell)
                        if len(refs) == 1 and sum(t.type != "WHITE-SPACE" for t in tokens) == 1:
                            copies[cell] = source
    labels = defaultdict(list)
    for name in book.defined_names:
        if ref := resolve("", name):
            labels[ref].append(name)
    resolve.cache_clear()
    return counts, examples, labels, unresolved, consumers, copies


def _members(ws, left, top, right, bottom):
    # Sparse whole columns must not allocate a million empty cells.
    if (right - left + 1) * (bottom - top + 1) > len(ws._cells):
        return [c for (r, k), c in ws._cells.items() if top <= r <= bottom and left <= k <= right]
    return [c for r in range(top, bottom + 1) for k in range(left, right + 1)
            if (c := ws._cells.get((r, k))) is not None]


def _labels(ws, cell):
    return [neighbor.value[:100] for key in ((cell.row, cell.column - 1), (cell.row - 1, cell.column))
            if (neighbor := ws._cells.get(key)) and neighbor.data_type == "s" and isinstance(neighbor.value, str)]


def _raw(c):
    return c.data_type not in ("f", "e") and c.value is not None and (
        not isinstance(c.value, str) or bool(c.value.strip()))


def _address(cell):
    return f"{cell.parent.title}!{cell.coordinate}"


def _outputs(book, names, ranges, consumers, copies):
    components = defaultdict(list)
    candidates = {}
    for ws in book.worksheets:
        for cell in ws._cells.values():
            if cell.data_type != "f":
                continue
            formula = getattr(cell.value, "text", cell.value)
            if not isinstance(formula, str):
                continue
            aliases = names.get((ws.title, cell.column, cell.row, cell.column, cell.row))
            users = consumers.get(cell, ())
            labels = _labels(ws, cell)
            terminal = not users and cell not in ranges
            forwarded = [u for u in users if u in copies]
            other = Counter(u.parent.title for u in users if u not in copies and u.parent is not ws)
            if not (terminal or aliases or labels or forwarded or other):
                continue
            address = _address(cell)
            row = {"address": address, "formula": formula[:600], "labels": labels, "terminal": terminal}
            if users:
                row["usedBy"] = _address(users[0])
                row["sameSheetCalculations"] = len(users) - len(forwarded) - sum(other.values())
                if other:
                    row["otherSheetCalculations"] = dict(other)
                if forwarded:
                    row.update(directCopies=len(forwarded), copyExample=_address(forwarded[0]))
                for user in users:
                    if user not in copies:
                        components[user].append(address)
            if cell in ranges:
                row["referencedRangeUsedBy"] = ranges[cell]
            if cell in copies:
                row["copyOf"] = _address(copies[cell])
            candidates[cell] = (row, aliases)
    outputs = []
    for cell, (row, aliases) in candidates.items():
        if cell in components:
            row["components"] = components[cell][:8]
        outputs.extend({**row, "name": name} for name in aliases or [""])
    return outputs


@lru_cache(maxsize=2)
def scan(source, digest):
    with closing(load_formula_workbook(source, keep_links=False)) as book:
        counts, examples, names, unresolved, consumers, copies = _references(book)
        ranges, inputs, vectors = {}, [], []
        indirect = {}
        sheets = {ws.title: ws for ws in book.worksheets}
        for ref, count in counts.most_common():
            sheet, left, top, right, bottom = ref
            ws = sheets[sheet]
            cells = _members(ws, left, top, right, bottom)
            length = (right - left + 1) * (bottom - top + 1)
            if length > 1:
                for c in cells:
                    if c.data_type == "f":
                        ranges.setdefault(c, examples[ref])
            if (left != right and top != bottom or not cells or len(cells) != length
                    or not all(_raw(c) for c in cells)):
                for c in cells:
                    if _raw(c):
                        indirect.setdefault(c, examples[ref])
                continue
            address = f"{sheet}!{cells[0].coordinate}"
            if length > 1:
                address += f":{get_column_letter(right)}{bottom}"
            (vectors if length > 1 else inputs).append({
                "address": address, "name": names.get(ref, [""])[0], "length": length,
                "labels": _labels(ws, cells[0]), "formulaCount": count, "usedBy": examples[ref],
            })
        direct = {i["address"] for i in inputs}
        for c, consumer in indirect.items():
            sheet = c.parent.title
            address = f"{sheet}!{c.coordinate}"
            if address not in direct:
                aliases = names.get((sheet, c.column, c.row, c.column, c.row))
                inputs.append({"address": address, "name": aliases[0] if aliases else "", "length": 1,
                               "labels": _labels(c.parent, c), "referencedRangeUsedBy": consumer})
        outputs = _outputs(book, names, ranges, consumers, copies)
    if wf.hash_file(source) != digest:
        raise ValueError("工作簿已变化，请重新提取。")
    for rows in (inputs, vectors):
        rows.sort(key=lambda row: ("usedBy" not in row, not row["name"], not row["labels"]))
    return {"inputs": inputs, "vectors": vectors, "outputs": outputs, "unresolvedFormulas": unresolved}


def output_candidates(outputs, message, limit, *, active=None, sheet=None):
    goal = message.casefold()
    words = set(re.findall(r"[a-z0-9_.]+", goal))
    asks_inputs = "输入" in goal or "input" in goal

    def priority(row):
        name, address = row["name"], row["address"]
        title = address.rsplit("!", 1)[0]
        cross = row.get("otherSheetCalculations", {})
        upstream = asks_inputs and any(target.casefold() in goal for target in cross)
        result = row["terminal"] or row.get("directCopies") or cross
        mentioned = name.casefold() in words if name.isascii() else name.casefold() in goal
        return (address != active, not (mentioned or address.casefold() in goal),
                not upstream, title.casefold() not in words, bool(row.get("copyOf")), not result, not name,
                not row.get("labels"), -len(cross), title != sheet, not row.get("directCopies"), not row["terminal"])

    chosen = {}
    for row in sorted(outputs, key=priority):
        chosen.setdefault(row["address"], row)
        if len(chosen) == limit:
            break
    return list(chosen.values())


def discover(root, message):
    source = wf.load_workflow(root)[1]["source"]
    path, digest = Path(source["step1_source_copy_path"]), source["workbook_sha256"]
    if wf.hash_file(path) != digest:
        raise ValueError("工作簿已变化，请重新提取。")
    facts = scan(path, digest)
    return {"outputs": output_candidates(facts["outputs"], message, 32),
            "unresolvedFormulas": facts["unresolvedFormulas"]}
