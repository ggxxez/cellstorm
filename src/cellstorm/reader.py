"""Read what a calculation needs from an .xlsx file: formulas, constants and the values Excel saved beside them."""
from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from xml.etree import ElementTree

from .formula import Unsupported, column_number, parse

_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_ESCAPE = re.compile(r"_x([0-9A-Fa-f]{4})_")


class ExcelError(str):
    """An Excel error value such as #DIV/0!."""


@dataclass(slots=True)
class Cell:
    value: object = None  # float, bool, str, ExcelError or None; for a formula, what Excel last computed
    formula: object = None  # syntax tree, or None for a constant
    problem: str | None = None  # why the formula could not be read


@dataclass
class Sheet:
    title: str
    cells: dict = field(default_factory=dict)  # (row, col) -> Cell
    rows: int = 0
    cols: int = 0
    filtered: bool = False  # rows are hidden, so SUBTOTAL may leave some out


@dataclass
class Workbook:
    sheets: dict = field(default_factory=dict)  # casefolded title -> Sheet
    names: dict = field(default_factory=dict)  # (casefolded sheet or None, casefolded name) -> tree
    application: str = ""
    problem: str | None = None  # a setting that changes how every formula is computed
    from_1904: bool = False  # days are counted from 1904, as old versions of Excel for Mac did


def _local(tag: str) -> str:
    return tag.rpartition("}")[2]


def _text(si) -> str:
    # Phonetic guides (rPh) are not part of the text.
    out = [t.text or "" for c in si if _local(c.tag) != "rPh" for t in ([c] if _local(c.tag) == "t" else c) if _local(t.tag) == "t"]
    return _ESCAPE.sub(lambda m: chr(int(m[1], 16)), "".join(out))


def _on(value) -> bool:
    return value in ("1", "true")


def read(path) -> Workbook:
    with zipfile.ZipFile(path) as z:
        files = {n.lower().lstrip("/"): n for n in z.namelist()}

        def xml(name):
            return ElementTree.fromstring(z.read(files[name.lower()]))

        def rels(name):
            folder, _, base = name.rpartition("/")
            out = {}
            for r in xml(f"{folder}/_rels/{base}.rels" if folder else f"_rels/{base}.rels"):
                target = r.get("Target")
                parts = [] if target.startswith("/") else folder.split("/") if folder else []
                for p in target.strip("/").split("/"):
                    if p == "..":
                        parts = parts[:-1]
                    elif p != ".":
                        parts = [*parts, p]
                out[r.get("Id")] = (r.get("Type").rpartition("/")[2], "/".join(parts))
            return out

        book_file = next(t for kind, t in rels("").values() if kind == "officeDocument") if "_rels/.rels" in files else "xl/workbook.xml"
        root, links, book = xml(book_file), rels(book_file), Workbook()
        if "docprops/app.xml" in files:
            app = {_local(e.tag): e.text or "" for e in xml("docProps/app.xml")}
            book.application = f"{app.get('Application', '')} {app.get('AppVersion', '')}".strip()
        shared = next((t for kind, t in links.values() if kind == "sharedStrings"), None)
        strings = [_text(si) for si in xml(shared) if _local(si.tag) == "si"] if shared and shared.lower() in files else []
        order = []
        for e in root:
            tag = _local(e.tag)
            if tag == "calcPr" and e.get("fullPrecision") in ("0", "false"):
                book.problem = "the workbook calculates with precision as displayed"
            elif tag == "workbookPr":
                book.from_1904 = _on(e.get("date1904"))
            elif tag == "sheets":
                for s in e:
                    kind, target = links.get(s.get(_REL), (None, None))
                    order.append(s.get("name").casefold())
                    if kind == "worksheet" and target.lower() in files:
                        with z.open(files[target.lower()]) as f:
                            book.sheets[order[-1]] = _sheet(f, s.get("name"), strings, book)
            elif tag == "definedNames":
                for n in e:
                    scope = n.get("localSheetId")
                    try:
                        tree = parse((n.text or "").strip(), 1, 1)
                    except Unsupported:
                        tree = None
                    book.names[order[int(scope)] if scope else None, n.get("name").casefold()] = tree
        return book


def _sheet(stream, title, strings, book) -> Sheet:
    sheet, shared, trees = Sheet(title), {}, {}
    row = col = 0
    for _, e in ElementTree.iterparse(stream):
        tag = _local(e.tag)
        if tag == "sheetPr" and _on(e.get("transitionEvaluation")):
            book.problem = "a sheet uses Lotus 1-2-3 formula rules"
        if tag != "row":
            continue
        row, col = int(e.get("r") or row + 1), 0
        sheet.filtered = sheet.filtered or _on(e.get("hidden"))
        for c in e:
            ref = c.get("r")
            col = column_number(ref.rstrip("0123456789")) if ref else col + 1
            kind, raw, f, inline = c.get("t", "n"), None, None, None
            for part in c:
                p = _local(part.tag)
                if p == "v":
                    raw = part.text
                elif p == "f":
                    f = part
                elif p == "is":
                    inline = part
            cell = Cell(_value(kind, raw, inline, strings))
            if f is not None:
                _formula(cell, f, row, col, shared, trees)
            if cell.value is not None or f is not None:
                sheet.cells[row, col] = cell
                sheet.cols = max(sheet.cols, col)
        if len(e):
            sheet.rows = max(sheet.rows, row)
        e.clear()
    return sheet


def _value(kind, raw, inline, strings):
    if kind == "inlineStr":
        return _text(inline) if inline is not None else None
    if raw is None:
        return "" if kind == "str" else None
    if kind == "s":
        return strings[int(raw)]
    if kind == "str":
        return _ESCAPE.sub(lambda m: chr(int(m[1], 16)), raw)
    if kind == "b":
        return _on(raw)
    if kind == "e":
        return ExcelError(raw)
    if kind == "d":
        return raw
    return float(raw)


def _formula(cell, f, row, col, shared, trees):
    kind, text = f.get("t"), f.text
    if kind in ("array", "dataTable"):
        cell.formula, cell.problem = ("err", "#VALUE!"), "an array formula" if kind == "array" else "a data table"
        return
    try:
        if kind == "shared":
            if text:
                shared[f.get("si")] = parse(text, row, col)
            if f.get("si") not in shared:
                raise Unsupported("a shared formula with no source")
            cell.formula = shared[f.get("si")]
        else:
            tree = parse(text or "", row, col)
            try:
                cell.formula = trees.setdefault(tree, tree)
            except RecursionError:  # comparing two very deep trees
                cell.formula = tree
    except Unsupported as e:
        cell.formula, cell.problem = ("err", "#VALUE!"), str(e)
