"""Excel (.xlsx / .xlsm) snapshot extraction.

A snapshot is a plain dict of everything TemplateGate compares:
values, formulas, formats, merges, conditional formatting, data validation,
sheet structure, images, headers/footers, print settings, defined names and
the VBA project hash.  Extraction is read-only.
"""

from __future__ import annotations

import datetime
import hashlib
import posixpath
import re
import zipfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.cell import column_index_from_string
from openpyxl.utils.datetime import from_excel
from openpyxl.worksheet._reader import WorkSheetParser
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.worksheet.worksheet import Worksheet

from ..core.package import list_part_names, take_package_snapshot

_DEFAULT_CELL = {"value": None, "formula": None, "format": None}


# Number-format ids 27-36 and 50-58 are reserved by the spec for East Asian
# locales, and openpyxl cannot resolve any of them — it hands back "General",
# which is also what a cell with no format at all reports.  That made a
# Japanese quotation's 「2026年7月1日」 indistinguishable from an unformatted
# number, so switching it to the imperial era or to a time format passed
# silently.  The id is compared instead, with the documented Japanese meaning
# attached for the reader; the id is what makes the comparison exact, the
# hint is a pure function of it and can never cause a difference of its own.
_LOCALE_BUILTIN_HINTS = {
    27: 'ge.m.d', 28: 'ggge"年"m"月"d"日"', 29: 'ggge"年"m"月"d"日"',
    30: 'm/d/yy', 31: 'yyyy"年"m"月"d"日"', 32: 'h"時"mm"分"',
    33: 'h"時"mm"分"ss"秒"', 34: 'yyyy"年"m"月"', 35: 'm"月"d"日"',
    36: 'ge.m.d',
}
# Every id in these ranges is a date or a time.  openpyxl decides whether to
# convert a serial number to a datetime by reading the format string, so for
# a format it cannot read it leaves the raw serial — which means changing
# only the *format* flipped the *value* between 46204 and an ISO datetime.
_LOCALE_BUILTIN_DATE_IDS = frozenset(range(27, 37)) | frozenset(range(50, 59))

GENERAL_FORMAT = "General"


def number_format_of(cell) -> str:
    """The cell's number format, by id when the code cannot be resolved."""
    format_id = getattr(getattr(cell, "_style", None), "numFmtId", None)
    resolved = _plain(cell.number_format)
    if resolved and resolved != GENERAL_FORMAT:
        return resolved
    if not format_id:  # id 0 really is General
        return GENERAL_FORMAT
    documented = _LOCALE_BUILTIN_HINTS.get(format_id)
    if documented:
        # Return the format code itself rather than the id.  A file may carry
        # 「2026年7月1日」 as builtin 31 or as that same code written out — one
        # is Excel's shorthand for the other, and openpyxl converts between
        # them on save.  Comparing the code makes the two spellings equal
        # while still telling 31 (西暦) apart from 27 (元号).
        return documented
    return f"builtin:{format_id} (unresolved)"


def _scalar(value):
    """A colour component only if it is a real value.

    openpyxl leaves unset descriptors on the object, and stringifying one
    produces noise like "Integer[('name', 'theme')]" that then shows up in
    every colour diff.  Anything that is not a plain value is simply not set.
    """
    if isinstance(value, bool) or isinstance(value, (str, int, float)):
        return value
    return None


def _rgb(value) -> str | None:
    """An ARGB string with its alpha canonicalised.

    openpyxl writes opaque colours as 00RRGGBB and Excel writes the same
    colour as FFRRGGBB.  Both mean fully opaque, so comparing the raw string
    reports a colour change every time a library-authored file is opened and
    saved in Excel.  Only the two opaque spellings are folded together; a
    genuinely translucent colour keeps its alpha.
    """
    text = _scalar(value)
    if text is None:
        return None
    text = str(text)
    if len(text) == 8 and text[:2].upper() in ("00", "FF"):
        return "FF" + text[2:].upper()
    return text


def _color(c) -> str | None:
    """A colour as one readable token, so a diff reads FF000000 -> FFFFFFFF."""
    if c is None:
        return None
    rgb = _rgb(getattr(c, "rgb", None))
    if rgb is not None:
        return rgb
    theme = _scalar(getattr(c, "theme", None))
    if theme is not None:
        tint = _scalar(getattr(c, "tint", None)) or 0
        return f"theme{theme}" if not tint else f"theme{theme}/tint{tint}"
    indexed = _scalar(getattr(c, "indexed", None))
    if indexed is not None:
        return f"indexed{indexed}"
    return None


def _side(s) -> tuple | None:
    if s is None or s.style is None:
        return None
    return (s.style, _color(s.color))


def _default_font(workbook) -> tuple:
    """The font a cell gets when it does not ask for one.

    Excel materialises this onto every cell on save, and it is
    locale-dependent — a Japanese Excel writes ＭＳ Ｐゴシック where a library
    wrote nothing at all.  Resolving each cell against its own workbook's
    default makes the comparison say the same thing on any machine.
    """
    fonts = getattr(workbook, "_fonts", None)
    if not fonts:
        return (None, None)
    first = fonts[0]
    return (_plain(getattr(first, "name", None)), _plain(getattr(first, "sz", None)))


def _format_key(cell, default_font: tuple = (None, None)) -> tuple | None:
    """A cell's style as named fields.  None == no style at all.

    Named rather than positional so a difference can be reported as
    "numfmt '#,##0' -> '#,##0,'" instead of an unreadable tuple.  Kept as a
    tuple of pairs so it stays hashable and stable in JSON.
    """
    if not cell.has_style:
        return None
    f, fill, b, a = cell.font, cell.fill, cell.border, cell.alignment
    fields: dict[str, object] = {}

    def record(name, value, *, default=None) -> None:
        # Only what this cell actually says.  A style carries a value for
        # every property whether or not it means anything, and listing all of
        # them turns "this cell went bold" into twenty rows of noise.
        if value is not None and value != default:
            fields[name] = value

    # A cell that merely inherits the workbook default is not styled, however
    # explicitly the file happens to spell that out.
    record("font.name", _plain(f.name), default=default_font[0])
    record("font.size", _plain(f.size), default=default_font[1])
    record("font.bold", bool(f.bold), default=False)
    record("font.italic", bool(f.italic), default=False)
    record("font.underline", _plain(f.underline))
    record("font.strike", bool(f.strike), default=False)
    record("font.color", _color(f.color))

    pattern = _plain(fill.patternType)
    record("fill.pattern", pattern)
    if pattern:  # a fill with no pattern paints nothing, whatever its colours
        record("fill.foreground", _color(getattr(fill, "fgColor", None)))
        record("fill.background", _color(getattr(fill, "bgColor", None)))

    for edge in ("left", "right", "top", "bottom", "diagonal"):
        record(f"border.{edge}", _side(getattr(b, edge, None)))

    record("align.horizontal", _plain(a.horizontal))
    record("align.vertical", _plain(a.vertical))
    record("align.wrap_text", bool(a.wrap_text), default=False)
    record("align.rotation", _plain(a.text_rotation), default=0)
    record("align.indent", _plain(a.indent), default=0)
    record("numfmt", number_format_of(cell), default=GENERAL_FORMAT)
    # Locked is the default and only bites once the sheet is protected, which
    # is compared separately; an *unlocked* cell is the notable one.
    record("protect.locked", _plain(cell.protection.locked), default=True)
    record("protect.hidden", _plain(cell.protection.hidden), default=False)
    # A style that sets nothing beyond the workbook defaults is not a style.
    # Excel materialises the default font onto every cell on save, which makes
    # `has_style` true for cells that still say exactly nothing.
    return tuple(sorted(fields.items())) if fields else None


def _plain(value):
    """Reduce a cell value to something comparable and JSON-safe.

    An openpyxl object must never reach the snapshot.  ArrayFormula and
    DataTableFormula define no __eq__, so two loads of the same untouched file
    compare unequal and every round-trip reports a phantom change; worse, they
    are not str, so a formula wearing one would be filed under the `value`
    attribute and slip past a policy that protects `formula`.
    """
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        return value.isoformat()
    if isinstance(value, datetime.timedelta):
        return value.total_seconds()
    # Anything unforeseen: describe it by its public attributes, never by
    # repr(), which would bake in a memory address.
    fields = getattr(value, "__dict__", None)
    if fields:
        return f"{type(value).__name__}" + repr(
            sorted((k, str(v)) for k, v in fields.items() if not k.startswith("_"))
        )
    return f"{type(value).__name__}:{value}"


def _rich_runs(value) -> tuple | None:
    """Per-run formatting of a rich-text cell, or None for a plain one.

    A cell can hold several differently formatted runs; the cell-level style
    describes none of them, so turning one run white leaves every other
    fingerprint untouched.
    """
    if not isinstance(value, CellRichText):
        return None
    runs = []
    for item in value:
        if isinstance(item, TextBlock):
            f = item.font
            runs.append((
                item.text, _plain(f.b), _plain(f.i), _plain(f.u), _plain(f.sz),
                _plain(f.rFont), _rgb(getattr(f.color, "rgb", None)
                                      if f.color is not None else None),
            ))
        else:
            runs.append((str(item), None, None, None, None, None, None))
    return tuple(runs)


def _formula_of(value):
    """The canonical formula carried by a cell value, or None."""
    if isinstance(value, ArrayFormula):
        return ("array", value.ref, value.text)
    if isinstance(value, DataTableFormula):
        return ("data_table",) + tuple(sorted(dict(value).items()))
    if isinstance(value, str) and value.startswith("="):
        return value
    return None


def _populated(ws):
    """The cells a sheet actually has, in a stable order.

    ``iter_rows`` walks the sheet's *declared* dimension, so a single value
    parked in XFD100000 makes it materialize a billion empty cells and the
    gate appears to hang.  openpyxl already keeps only the cells that exist,
    keyed by (row, column); reading that directly makes the cost track the
    content instead of the geometry.
    """
    grid = getattr(ws, "_cells", None)
    if grid is None:  # pragma: no cover - every Worksheet has one
        return [cell for row in ws.iter_rows() for cell in row]
    return [grid[key] for key in sorted(grid)]


def _as_date_if_serial(cell, value, epoch):
    """Convert a serial number when the cell's format says it is a date.

    Two reasons this lives here rather than in the reader.  Cached formula
    results now come straight from the sheet XML as bare numbers, so the
    conversion openpyxl's data_only load used to perform has to happen
    somewhere; and the locale-reserved builtin ids (27-36, 50-58) are dates
    that openpyxl cannot resolve at all, so without this a change of *format*
    would show up as a change of *value*.
    """
    if not isinstance(value, (int, float)) or isinstance(value, bool):
        return value
    format_id = getattr(getattr(cell, "_style", None), "numFmtId", None)
    if format_id not in _LOCALE_BUILTIN_DATE_IDS and not _formats_as_date(cell):
        return value
    try:
        return from_excel(value, epoch)
    except (ValueError, OverflowError):
        return value


def _formats_as_date(cell) -> bool:
    """A cell with a dangling style index has no format to read, and that is
    a damaged file's problem, not a reason to fail the snapshot."""
    try:
        return bool(is_date_format(cell.number_format))
    except Exception:
        return False


def _cells(ws_formula, cached_values, default_font: tuple = (None, None),
           epoch=None) -> dict:
    cells: dict[str, dict] = {}
    value_grid = cached_values or {}
    for cell in _populated(ws_formula):
        formula = _formula_of(cell.value)
        runs = _rich_runs(cell.value)
        fmt = _format_key(cell, default_font)
        if runs is not None:
            fmt = (fmt or ()) + (("runs", runs),)
        if formula:
            cached = value_grid.get((cell.row, cell.column))
        else:
            cached = cell.value
        cached = _plain(_as_date_if_serial(cell, cached, epoch))
        if cached is None and formula is None and fmt is None:
            continue
        cells[cell.coordinate] = {
            "value": cached,
            "formula": formula,
            "format": fmt,
        }
    return cells


def _dxf_key(dxf) -> tuple | None:
    """The styling a conditional-format rule applies when it fires.

    Without this a rule keeps its condition and loses its highlight — the
    warning still 'works', it just no longer shows.
    """
    if dxf is None:
        return None
    font, fill, border = dxf.font, dxf.fill, dxf.border
    return (
        ("font", getattr(font, "b", None), getattr(font, "i", None),
         _color(getattr(font, "color", None))) if font is not None else None,
        ("fill", getattr(fill, "patternType", None),
         _color(getattr(fill, "fgColor", None)),
         _color(getattr(fill, "bgColor", None))) if fill is not None else None,
        ("border", _side(getattr(border, "left", None)),
         _side(getattr(border, "right", None)),
         _side(getattr(border, "top", None)),
         _side(getattr(border, "bottom", None))) if border is not None else None,
        ("numfmt", getattr(dxf.numFmt, "formatCode", None)
         if dxf.numFmt is not None else None),
    )


def _conditional_formatting(ws) -> dict:
    out: dict[str, list] = {}
    for cf in ws.conditional_formatting:
        rules = []
        for rule in cf.rules:
            rules.append((
                rule.type,
                getattr(rule, "operator", None),
                tuple(getattr(rule, "formula", None) or []),
                getattr(rule, "text", None),
                bool(getattr(rule, "stopIfTrue", False)),
                _dxf_key(getattr(rule, "dxf", None)),
            ))
        out[str(cf.sqref)] = sorted(map(repr, rules))
    return out


def _or_default(value, default):
    """An attribute Excel omitted still means what the schema says it means.

    Excel drops attributes that hold their default value, so a rule written
    by a library with errorStyle="stop" comes back with no errorStyle at all.
    Filling the documented default makes the two spellings equal — while a
    real downgrade to "information" is an explicit value and stays visible.
    """
    return default if value is None else value


def _data_validation(ws) -> dict:
    out: dict[str, tuple] = {}
    for dv in ws.data_validations.dataValidation:
        out[str(dv.sqref)] = (
            dv.type, _or_default(dv.operator, "between"),
            dv.formula1, dv.formula2,
            bool(dv.allowBlank), bool(dv.showDropDown),
            # How hard the rule pushes back.  Turning errorStyle from "stop"
            # to "information" leaves the rule in place but lets anything through.
            _or_default(dv.errorStyle, "stop"),
            bool(dv.showErrorMessage), bool(dv.showInputMessage),
            dv.errorTitle, dv.error, dv.promptTitle, dv.prompt,
        )
    return out


def _protection(ws) -> tuple:
    p = ws.protection
    return tuple(
        _plain(getattr(p, name, None))
        for name in ("sheet", "objects", "scenarios", "formatCells",
                     "formatColumns", "formatRows", "insertColumns",
                     "insertRows", "deleteColumns", "deleteRows",
                     "selectLockedCells", "selectUnlockedCells", "sort",
                     "autoFilter", "pivotTables")
    ) + (bool(getattr(p, "password", None)),)


def _sheet_settings(ws) -> tuple:
    """Sheet-level view state that changes what a reader can see or do."""
    return (
        ("freeze_panes", _plain(ws.freeze_panes)),
        ("auto_filter", _plain(ws.auto_filter.ref)),
        ("tab_color", _color(ws.sheet_properties.tabColor)),
        ("gridlines", _plain(getattr(ws.sheet_view, "showGridLines", None))),
        # An absent zoom is 100%; writers disagree about spelling it out.
        ("zoom", _plain(getattr(ws.sheet_view, "zoomScale", None)) or 100),
        ("right_to_left", _plain(getattr(ws.sheet_view, "rightToLeft", None))),
    )


def _layout(ws) -> dict:
    """Row heights and column widths, and which of them are hidden.

    A hidden row is not a deleted row: the numbers are still in the file and
    still feed every formula, they just stop being on the page.
    """
    out: dict[str, tuple] = {}
    for index, dim in ws.row_dimensions.items():
        if dim.hidden or dim.height is not None:
            out[f"{index}:{index}"] = (("hidden", bool(dim.hidden)),
                                       ("row height", _plain(dim.height)))
    for letter, dim in ws.column_dimensions.items():
        if dim.hidden or dim.width is not None:
            out[f"{letter}:{letter}"] = (("hidden", bool(dim.hidden)),
                                         ("column width", _plain(dim.width)))
    return out


def _images(ws, displayed: dict | None = None) -> list[dict]:
    images = []
    displayed = displayed or {}
    for img in getattr(ws, "_images", []):
        try:
            data = img._data()
        except Exception:
            data = b""
        anchor = getattr(img.anchor, "_from", None)
        at = (anchor.col, anchor.row) if anchor is not None else None
        # The size a reader sees, falling back to the file's own dimensions
        # only when the drawing does not say.
        size = displayed.get(at) or (round(img.width or 0), round(img.height or 0))
        images.append({
            "sha256": hashlib.sha256(data).hexdigest(),
            "anchor": at,
            "size": size,
        })
    return sorted(images, key=lambda d: (d["sha256"], d["anchor"] or (-1, -1)))


def _header_footer(ws) -> dict:
    out = {}
    for name in ("oddHeader", "oddFooter", "evenHeader", "evenFooter",
                 "firstHeader", "firstFooter"):
        hf = getattr(ws, name, None)
        if hf is None:
            continue
        parts = {side: getattr(hf, side).text for side in ("left", "center", "right")
                 if getattr(hf, side).text}
        if parts:
            out[name] = parts
    return out


def _print_settings(ws) -> dict:
    ps, pm = ws.page_setup, ws.page_margins
    # The switch between "scale to N%" and "fit to N pages" is stored apart
    # from both numbers; a file that never set it means "off".
    page = ws.sheet_properties.pageSetUpPr
    return {
        "fit_to_page": bool(page is not None and page.fitToPage),
        "orientation": ps.orientation,
        "paper_size": ps.paperSize,
        "scale": ps.scale,
        # Left out of the file means one page; 0 means "as many as needed".
        "fit_to_width": 1 if ps.fitToWidth is None else ps.fitToWidth,
        "fit_to_height": 1 if ps.fitToHeight is None else ps.fitToHeight,
        "print_area": str(ws.print_area) if ws.print_area else None,
        "print_title_rows": ws.print_title_rows,
        "print_title_cols": ws.print_title_cols,
        "margins": (pm.left, pm.right, pm.top, pm.bottom, pm.header, pm.footer),
    }


_EMPTY_SHEET = {
    "cells": {},
    "merges": [],
    "conditional_formatting": {},
    "data_validation": {},
    "images": [],
    "header_footer": {},
    "print": {},
    "protection": (),
    "settings": (),
    "layout": {},
    "defined_names": {},
}


def _sheet_snapshot(ws, index: int, cached_values, *,
                    ignored_errors: str | None = None,
                    default_font: tuple = (None, None),
                    epoch=None,
                    displayed_sizes: dict | None = None) -> dict:
    """One sheet's contents.

    A workbook may also contain chartsheets, which carry no cell grid at all —
    asking one for its rows raises AttributeError, so they are recorded by
    presence and kind only.  A worksheet swapped for a chartsheet still shows
    up, as a change of kind.
    """
    common = {
        "index": index,
        "visibility": ws.sheet_state,
        "kind": "worksheet" if isinstance(ws, Worksheet) else "chartsheet",
    }
    if not isinstance(ws, Worksheet):
        return {**common, **_EMPTY_SHEET}
    return {
        **common,
        "cells": _cells(ws, cached_values, default_font, epoch),
        "merges": sorted(str(m) for m in ws.merged_cells.ranges),
        "conditional_formatting": _conditional_formatting(ws),
        "data_validation": _data_validation(ws),
        "images": _images(ws, displayed_sizes),
        "header_footer": _header_footer(ws),
        "print": _print_settings(ws),
        "protection": _protection(ws),
        "settings": _sheet_settings(ws) + (("ignored_errors", ignored_errors),),
        "layout": _layout(ws),
        # Sheet-scoped names are a separate namespace from the workbook's:
        # two sheets may each define "Rates" pointing somewhere different.
        "defined_names": {name: dn.value
                          for name, dn in ws.defined_names.items()},
    }


_MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_DOC_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_PKG_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


_DRAWING_NS = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_IMAGE_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"


def _relationship_targets(zf, part: str) -> dict[str, str]:
    """The relationships a part declares, as id -> package-absolute name."""
    import xml.etree.ElementTree as ElementTree

    folder, _, name = part.rpartition("/")
    rels_part = f"{folder}/_rels/{name}.rels"
    if rels_part not in zf.namelist():
        return {}
    root = ElementTree.fromstring(zf.read(rels_part))
    targets = {}
    for relationship in root.iter(_PKG_REL_NS + "Relationship"):
        target = relationship.get("Target", "")
        if not target:
            continue
        if target.startswith("/"):
            resolved = target.lstrip("/")
        else:
            # Relative to the part's own folder, and Excel writes plenty of
            # "../drawings/drawing1.xml" — the parent segments have to be
            # resolved or the lookup silently finds nothing.
            resolved = posixpath.normpath(posixpath.join(folder, target))
        targets[relationship.get("Id")] = resolved
    return targets


def _sheet_parts(zf) -> dict[str, str]:
    """Sheet name -> the worksheet part that holds it."""
    import xml.etree.ElementTree as ElementTree

    names = set(zf.namelist())
    if "xl/workbook.xml" not in names:
        return {}
    workbook = ElementTree.fromstring(zf.read("xl/workbook.xml"))
    targets = _relationship_targets(zf, "xl/workbook.xml")
    found = {}
    for sheet in workbook.iter(_MAIN_NS + "sheet"):
        part = targets.get(sheet.get(_DOC_REL_NS + "id"), "")
        if part and part in names:
            found[sheet.get("name", "")] = part
    return found


def _shared_strings(zf) -> list[str]:
    import xml.etree.ElementTree as ElementTree

    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ElementTree.fromstring(zf.read("xl/sharedStrings.xml"))
    return ["".join(node.text or "" for node in si.iter(_MAIN_NS + "t"))
            for si in root.iter(_MAIN_NS + "si")]


def _cached_scalar(cell, text: str | None, shared: list[str]):
    """One stored value, typed the way the ``t`` attribute says it is."""
    if text is None:
        return None
    kind = cell.get("t") or "n"
    if kind == "n":
        try:
            number = float(text)
        except ValueError:
            return None
        return int(number) if number.is_integer() else number
    if kind == "b":
        return text == "1"
    if kind == "s":
        try:
            return shared[int(text)]
        except (ValueError, IndexError):
            return None
    # "str" (a formula's text result), "e" (an error) and "d" (an ISO date)
    # are already the string they claim to be.
    return text


def _cached_values(path: Path) -> dict[str, dict[tuple[int, int], object]]:
    return _worksheet_values(path)[0]


def _worksheet_values(path: Path, workbook=None):
    """Cached formula results and hidden contents, read straight from each worksheet part.

    openpyxl's ``data_only`` load is the only reader in the pipeline that
    trips over whitespace between tags, and it used to be load-or-nothing:
    one pretty-printed worksheet — from a hand-rolled writer, an XSLT step,
    or somebody's unzip/format/rezip debugging round trip — made the whole
    file un-comparable at cell level.  These values are simple enough to read
    directly, so the gate no longer needs that load at all and a
    pretty-printed workbook is compared like any other.

    Merging replaces all but the anchor with empty MergedCell objects.
    Recover any actual contents in the same pass, preserving the placeholder's
    formatting and leaving ordinary empty merges alone.
    """
    import xml.etree.ElementTree as ElementTree

    grids: dict[str, dict[tuple[int, int], object]] = {}
    hidden = {}
    with zipfile.ZipFile(path) as zf:
        shared = _shared_strings(zf)
        for name, part in _sheet_parts(zf).items():
            grid: dict[tuple[int, int], object] = {}
            covered = set()
            if workbook is not None and name in workbook.sheetnames:
                ws = workbook[name]
                if isinstance(ws, Worksheet) and ws.merged_cells.ranges:
                    covered = {c.coordinate for c in ws._cells.values()
                               if isinstance(c, MergedCell)}
            # Decode shared, array and data table formulas just as openpyxl
            # does. A shared master can be outside the merge on this sheet.
            masters = {}
            parser = None
            root = ElementTree.fromstring(zf.read(part))
            for cell in root.iter(_MAIN_NS + "c"):
                reference = cell.get("r")
                formula = cell.find(_MAIN_NS + "f")
                under_merge = bool(covered) and reference in covered
                if not reference or (formula is None and not under_merge):
                    continue
                position = _cell_position(reference)
                if position is None:
                    continue
                expression = None
                if covered and formula is not None:
                    shared_id = formula.get("si") if formula.get("t") == "shared" else None
                    if shared_id is not None and formula.text:
                        masters[shared_id] = cell
                    if under_merge:
                        if parser is None:
                            parser = WorkSheetParser(None, shared)
                        if shared_id is not None and not formula.text:
                            if shared_id not in masters:
                                raise ValueError(f"Missing shared formula master at {reference}")
                            if shared_id not in parser.shared_formulae:
                                parser.parse_formula(masters[shared_id])
                        expression = _formula_of(parser.parse_formula(cell))
                stored = cell.find(_MAIN_NS + "v")
                if stored is not None:
                    value = _cached_scalar(cell, stored.text, shared)
                else:
                    inline = cell.find(_MAIN_NS + "is")
                    value = ("".join(node.text or "" for node in inline.iter(_MAIN_NS + "t"))
                             if inline is not None else None)
                if under_merge:
                    if expression is not None or value is not None:
                        hidden.setdefault(name, {})[reference] = (value, expression)
                else:
                    grid[position] = value
            grids[name] = grid
    return grids, hidden


_CELL_REFERENCE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$")


def _cell_position(reference: str) -> tuple[int, int] | None:
    match = _CELL_REFERENCE.match(reference)
    if match is None:
        return None
    return int(match.group(2)), column_index_from_string(match.group(1))


def _marker(anchor, tag: str):
    node = anchor.find(_DRAWING_NS + tag)
    if node is None:
        return None
    return tuple(
        (node.find(_DRAWING_NS + field).text or "0")
        for field in ("col", "colOff", "row", "rowOff")
        if node.find(_DRAWING_NS + field) is not None
    )


def _displayed_sizes(path: Path) -> dict[str, dict[tuple, tuple]]:
    """Per sheet, the size each anchored picture occupies on the page.

    openpyxl reports an image's *intrinsic* pixel size — it re-derives width
    and height from the image file on load — so a picture stretched across
    the page or shrunk to a dot looked untouched.  What the reader sees is
    the anchor's extent, and that only exists in the drawing XML.
    """
    import xml.etree.ElementTree as ElementTree

    sizes: dict[str, dict[tuple, tuple]] = {}
    try:
        with zipfile.ZipFile(path) as zf:
            names = set(zf.namelist())
            for sheet_name, sheet_part in _sheet_parts(zf).items():
                for target in _relationship_targets(zf, sheet_part).values():
                    if not target.startswith("xl/drawings/") or target not in names:
                        continue
                    root = ElementTree.fromstring(zf.read(target))
                    per_sheet = sizes.setdefault(sheet_name, {})
                    for anchor in root:
                        if anchor.find(f".//{_DRAWING_NS}pic") is None:
                            continue
                        start = _marker(anchor, "from")
                        if start is None:
                            continue
                        extent = anchor.find(_DRAWING_NS + "ext")
                        if extent is not None:
                            size = ("emu", extent.get("cx"), extent.get("cy"))
                        else:
                            size = ("to",) + (_marker(anchor, "to") or ())
                        per_sheet[(int(start[0]), int(start[2]))] = size
    except Exception:
        return {}
    return sizes


def _ignored_errors(path: Path) -> dict[str, str]:
    """Per sheet, the cell errors Excel has been told not to flag.

    Suppressing the warning triangles is how a broken formula or a number
    stored as text stops looking broken, and openpyxl does not model the
    element at all — so it is read from the sheet part directly.
    """
    import xml.etree.ElementTree as ElementTree
    import zipfile

    try:
        with zipfile.ZipFile(path) as zf:
            names = set(zf.namelist())
            if "xl/workbook.xml" not in names:
                return {}
            workbook = ElementTree.fromstring(zf.read("xl/workbook.xml"))
            targets = {}
            if "xl/_rels/workbook.xml.rels" in names:
                rels = ElementTree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
                for relationship in rels.iter(_PKG_REL_NS + "Relationship"):
                    targets[relationship.get("Id")] = relationship.get("Target", "")

            found: dict[str, str] = {}
            for sheet in workbook.iter(_MAIN_NS + "sheet"):
                target = targets.get(sheet.get(_DOC_REL_NS + "id"), "")
                if not target:
                    continue
                # Targets come both absolute ("/xl/worksheets/sheet1.xml")
                # and relative to the workbook part ("worksheets/sheet1.xml").
                part = target.lstrip("/")
                if not part.startswith("xl/"):
                    part = "xl/" + part
                if part not in names:
                    continue
                root = ElementTree.fromstring(zf.read(part))
                blocks = [ElementTree.tostring(element, encoding="unicode")
                          for element in root.iter(_MAIN_NS + "ignoredErrors")]
                if blocks:
                    found[sheet.get("name", "")] = hashlib.sha256(
                        "".join(blocks).encode("utf-8")).hexdigest()[:12]
            return found
    except Exception:
        # Never let an optional extra stop the rest of the snapshot.
        return {}


def _calc_mode(workbook) -> str:
    """How the workbook recalculates, defaulting the way the schema does.

    <calcPr/> is optional and its calcMode attribute is optional within it;
    writers that leave either out mean "auto".  Reading the attribute off a
    workbook that has no calcPr at all raises, which used to sink the whole
    snapshot — every cell, formula and format in a file written by such a
    tool became invisible because of one missing element.
    """
    calculation = getattr(workbook, "calculation", None)
    if calculation is None:
        return "auto"
    return _plain(calculation.calcMode) or "auto"


def take_snapshot(path: str | Path) -> dict:
    path = Path(path)
    wb_formula = load_workbook(path, data_only=False, rich_text=True)
    cached, hidden = _worksheet_values(path, wb_formula)

    suppressed = _ignored_errors(path)
    default_font = _default_font(wb_formula)
    on_page = _displayed_sizes(path)
    sheets: dict[str, dict] = {}
    for index, name in enumerate(wb_formula.sheetnames):
        ws = wb_formula[name]
        sheets[name] = _sheet_snapshot(ws, index, cached.get(name),
                                       ignored_errors=suppressed.get(name),
                                       default_font=default_font,
                                       epoch=wb_formula.epoch,
                                       displayed_sizes=on_page.get(name))

        for ref, (value, formula) in hidden.get(name, {}).items():
            cell = sheets[name]["cells"].setdefault(ref, {"format": None})
            cell.update(value=value, formula=formula)

    defined_names = {}
    for name, dn in wb_formula.defined_names.items():
        defined_names[name] = dn.value

    return {
        "target": "excel",
        "format": path.suffix.lstrip(".").lower(),
        "sheets": sheets,
        "defined_names": defined_names,
        # fullCalcOnLoad is deliberately absent: it asks Excel to recalculate
        # when opening and says nothing about what the file contains.  openpyxl
        # always writes it, SheetJS never does, and neither is an edit.  Manual
        # calculation mode stays, because that one lets formulas show stale
        # answers to a reader.
        "settings": (("calc_mode", _calc_mode(wb_formula)),
                     # Cells resolve their font against this, so a cell that
                     # sets nothing reports nothing — which would leave a
                     # workbook-wide switch to 4pt white invisible if the
                     # default itself were not compared here.
                     ("default_font.name", default_font[0]),
                     ("default_font.size", default_font[1])),
        "package": take_package_snapshot(path),
        "part_names": list_part_names(path),
    }
