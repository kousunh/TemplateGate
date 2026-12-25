"""Legacy Excel (.xls, BIFF8) snapshot extraction.

openpyxl only reads the Office Open XML formats, so a workbook saved as
Excel 97-2003 (.xls) never got past the file-type check.  This module reads
the binary format with xlrd and produces a snapshot with the *same shape* as
``excel.snapshot.take_snapshot``, so the diff, the policy evaluator and every
reporter work on it unchanged.

xlrd gives us values, cell formatting, merges, row and column layout, sheet
visibility, names, notes and hyperlinks.  What it does not give us is read
straight from the BIFF record stream, the same way the .xlsx path reads the
zip directly for what openpyxl does not model:

* Formulas.  xlrd only keeps a formula's cached *result*, which would make
  the archetypal damage — ``=B2*C2`` replaced by the number it showed —
  invisible.  The FORMULA records are walked here and their token streams
  decompiled with xlrd's own formula decompiler.
* Sheet protection, page setup, margins and headers/footers.
* Everything else is default-deny, exactly like the package layer for
  .xlsx: records nobody models are fingerprinted by family (drawings,
  charts, pivot tables, data validation, conditional formatting) and any
  record that is not recognised at all is still hashed, so a part of the
  workbook that goes missing is reported rather than silently accepted.

Extraction is read-only and deterministic: the file is read into memory once
and never written.
"""

from __future__ import annotations

import hashlib
import io
import re
import struct
from pathlib import Path

from openpyxl.utils import get_column_letter

from ..core.package import CATEGORIES, FALLBACK_CATEGORY, LINKS_CATEGORY
from .snapshot import (
    GENERAL_FORMAT,
    _LOCALE_BUILTIN_DATE_IDS,
    _LOCALE_BUILTIN_HINTS,
)

INSTALL_HINT = ("reading .xls files needs the optional xlrd package: "
                "pip install 'templategate[xls]'")

# --------------------------------------------------------------------------
# BIFF8 record ids.  Names follow [MS-XLS].
# --------------------------------------------------------------------------
BOF, EOF, CONTINUE = 0x0809, 0x000A, 0x003C
BOUNDSHEET = 0x0085
FORMULA, ARRAY, SHRFMLA, TABLE = 0x0006, 0x0221, 0x04BC, 0x0236
PROTECT, PASSWORD, OBJPROTECT, SCENPROTECT = 0x0012, 0x0013, 0x0063, 0x00DD
HEADER, FOOTER, SETUP, WSBOOL = 0x0014, 0x0015, 0x00A1, 0x0081
LEFTMARGIN, RIGHTMARGIN, TOPMARGIN, BOTTOMMARGIN = 0x0026, 0x0027, 0x0028, 0x0029
CALCMODE = 0x000D
PLS = 0x004D
SUPBOOK = 0x01AE
DV, DVAL = 0x01BE, 0x01B2
CONDFMT, CF, CONDFMT12, CF12, CFEX = 0x01B0, 0x01B1, 0x0879, 0x087A, 0x087B

# Substream types in a BOF record.
_BOF_GLOBALS, _BOF_WORKSHEET, _BOF_CHART, _BOF_MACRO = 0x0005, 0x0010, 0x0020, 0x0040

# Records whose content this module, or xlrd underneath it, already compares
# — or that carry nothing a reader of the document could notice: cell
# storage, indexes and offsets, window position, selection, caches rebuilt
# on every save.  Anything *not* listed here and not claimed by a family
# below is hashed as an unmodelled record, which is what keeps the reader
# default-deny.
_MODELLED = frozenset({
    # Stream structure and storage bookkeeping.
    BOF, EOF, 0x0200, 0x020B, 0x00D7, 0x00FC, 0x00FF, 0x0085, 0x00E1,
    0x00C1, 0x00E2, 0x0042, 0x0161, 0x013D, 0x009C, 0x00DA, 0x0160,
    0x008C, 0x0017, 0x0023, 0x005A, 0x0059, 0x01C1, 0x088C, 0x01C0,
    0x0863, 0x00DE, 0x0897,
    # EntExU2: Excel's own cache, there "for performance reasons only" and to
    # be ignored by readers ([MS-XLS] 2.4.102).  Rewritten on save.
    0x01C2,
    # Who last saved the file, and the window it was saved from.
    0x005C, 0x003D, 0x023E, 0x0041, 0x001D, 0x00A0, 0x088B, 0x01BA,
    # Cell records, formulas and their caches (compared cell by cell).
    0x0203, 0x0204, 0x00FD, 0x027E, 0x00BD, 0x0201, 0x00BE, 0x0205,
    FORMULA, 0x0207, ARRAY, SHRFMLA, TABLE, 0x00D6,
    # Formatting tables: compared through the cells that use them.  An
    # unused style changing is not a change to the document.
    0x0031, 0x041E, 0x00E0, 0x087D, 0x087C, 0x0293, 0x0892, 0x0092, 0x088E,
    0x0022, 0x0018,
    # Rows, columns, merges and the sheet's view switches.
    0x0208, 0x007D, 0x0055, 0x0225, 0x0099, 0x00E5, 0x0080,
    # Page setup and protection (compared as print settings / protection).
    HEADER, FOOTER, SETUP, WSBOOL, LEFTMARGIN, RIGHTMARGIN, TOPMARGIN, BOTTOMMARGIN,
    0x0083, 0x0084, 0x002A, 0x002B, 0x0082, 0x001B, 0x001A,
    PROTECT, PASSWORD, OBJPROTECT, SCENPROTECT,
    # Calculation settings; the calc mode is compared as a workbook setting.
    0x000C, CALCMODE, 0x000F, 0x0011, 0x0010, 0x005F, 0x000E, 0x005E,
    # Notes and hyperlinks are compared semantically (comments / links).
    0x001C, 0x01B8, 0x0800,
    # Default phonetic (furigana) settings, rewritten by Japanese Excel.
    0x00EF,
})

# Record families that cannot be compared semantically but must not go
# unnoticed.  Each family is fingerprinted as a whole, per sheet.
_DRAWING_RECORDS = frozenset({0x00EC, 0x005D, 0x01B6, 0x00EB, 0x00ED})
_PIVOT_RECORDS = frozenset({0x00B0, 0x00B1, 0x00B2, 0x00B4, 0x00B5, 0x00B6,
                            0x00C5, 0x0100, 0x0802, 0x0810, 0x00F1, 0x0122})
_CF_RECORDS = frozenset({CONDFMT, CF, CONDFMT12, CF12, CFEX})
# In the globals substream PROTECT and PASSWORD guard the workbook's
# structure rather than a sheet, and nothing else models them there.
_MODELLED_IN_GLOBALS = _MODELLED - {PROTECT, PASSWORD}
_DV_RECORDS = frozenset({DV, DVAL})

_VISIBILITY = {0: "visible", 1: "hidden", 2: "veryHidden"}
_SHEET_KIND = {0x00: "worksheet", 0x01: "macrosheet", 0x02: "chartsheet",
               0x06: "vbamodule"}

# xlrd's index -> the names openpyxl uses, so a .xls and its .xlsx copy
# describe the same formatting in the same words.
_UNDERLINE = {1: "single", 2: "double", 0x21: "singleAccounting",
              0x22: "doubleAccounting"}
_PATTERN = (None, "solid", "mediumGray", "darkGray", "lightGray",
            "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid",
            "darkTrellis", "lightHorizontal", "lightVertical", "lightDown",
            "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625")
_LINE_STYLE = (None, "thin", "medium", "dashed", "dotted", "thick", "double",
               "hair", "mediumDashed", "dashDot", "mediumDashDot",
               "dashDotDot", "mediumDashDotDot", "slantDashDot")
_HORIZONTAL = (None, "left", "center", "right", "fill", "justify",
               "centerContinuous", "distributed")
# Bottom is the default vertical alignment and openpyxl reports it as unset.
_VERTICAL = ("top", "center", None, "justify", "distributed")
_DV_TYPES = ("any", "whole", "decimal", "list", "date", "time", "textLength",
             "custom")
_DV_OPERATORS = ("between", "notBetween", "equal", "notEqual", "greaterThan",
                 "lessThan", "greaterThanOrEqual", "lessThanOrEqual")
_DV_ERROR_STYLES = ("stop", "warning", "information")

# The summary streams hold timestamps and the last author: they change on
# every save and say nothing about the workbook's content.
_EXCLUDED_STREAMS = ("\x05SummaryInformation", "\x05DocumentSummaryInformation")
# Compared record by record below rather than as one opaque blob.
_WORKBOOK_STREAMS = ("Workbook", "Book")
_STREAM_CATEGORIES = (
    ("vba", ("_VBA_PROJECT_CUR",)),
    ("pivot_tables", ("_SX_DB_CUR",)),
    ("embedded", ("MBD",)),
)


def _sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _printable(name: str) -> str:
    """A stream name a person can read: OLE names start with control bytes."""
    return "".join(f"\\x{ord(ch):02x}" if ord(ch) < 0x20 else ch for ch in name)


# --------------------------------------------------------------------------
# Record stream
# --------------------------------------------------------------------------

def _records(stream: bytes, start: int = 0):
    """(id, offset, body) for every record from ``start`` to the stream's end.

    The Workbook stream is padded to the storage's sector size, so a run of
    zero bytes after the last EOF is padding rather than a record.
    """
    pos, size = start, len(stream)
    while pos + 4 <= size:
        rid, length = struct.unpack_from("<HH", stream, pos)
        if rid == 0 and length == 0:
            if any(stream[pos:]):
                raise ValueError(f"unexpected zero record at {pos}")
            return
        if pos + 4 + length > size:
            raise ValueError(f"truncated BIFF record at {pos}")
        yield rid, pos, stream[pos + 4:pos + 4 + length]
        pos += 4 + length
    if any(stream[pos:]):
        raise ValueError(f"truncated BIFF header at {pos}")


def _substream(stream: bytes, start: int):
    """The records of one BOF..EOF substream, nested substreams tagged.

    Yields (id, body, depth): depth 0 is the substream itself, 1+ is an
    embedded chart (or other) substream inside it.  The opening BOF and the
    closing EOF are not yielded.
    """
    depth = -1
    for rid, _offset, body in _records(stream, start):
        if rid == BOF:
            depth += 1
            if depth == 0:
                continue
        elif rid == EOF:
            if depth == 0:
                return
            depth -= 1
            yield rid, body, depth + 1
            continue
        yield rid, body, depth


def _bof_type(body: bytes) -> int | None:
    return struct.unpack_from("<H", body, 2)[0] if len(body) >= 4 else None


def _unicode_string(data: bytes, pos: int, length_bytes: int = 2) -> tuple[str, int]:
    """An XLUnicodeString at ``pos``; returns (text, position after it)."""
    if length_bytes == 2:
        (count,) = struct.unpack_from("<H", data, pos)
    else:
        count = data[pos]
    pos += length_bytes
    flags = data[pos]
    pos += 1
    if flags & 0x08:  # rich text: run count follows
        pos += 2
    if flags & 0x04:  # phonetic block size follows
        pos += 4
    if flags & 0x01:
        raw = data[pos:pos + 2 * count]
        return raw.decode("utf-16-le", "replace"), pos + 2 * count
    raw = data[pos:pos + count]
    return raw.decode("latin-1"), pos + count


def _sqref(data: bytes, pos: int) -> str:
    """A SqRefU (count + Ref8U ranges) as "A1:B2 D4" — openpyxl's spelling."""
    (count,) = struct.unpack_from("<H", data, pos)
    pos += 2
    ranges = []
    for _ in range(count):
        first_row, last_row, first_col, last_col = struct.unpack_from("<HHHH", data, pos)
        pos += 8
        start = f"{get_column_letter(first_col + 1)}{first_row + 1}"
        end = f"{get_column_letter(last_col + 1)}{last_row + 1}"
        ranges.append(start if start == end else f"{start}:{end}")
    return " ".join(ranges)


# --------------------------------------------------------------------------
# Formulas
# --------------------------------------------------------------------------

_QUOTED = re.compile(r"(\"[^\"]*\"|'[^']*')")
_WHOLE_FLOAT = re.compile(r"(?<![\w.$])(\d+)\.0(?![\w.])")


def _tidy(text: str) -> str:
    """Write number literals the way Excel shows them: ``2``, not ``2.0``.

    xlrd's decompiler renders every integer constant as a Python float.  Left
    alone, ``=A2*2`` in an .xls would compare unequal to the same formula in
    its .xlsx copy.  Quoted strings and quoted sheet names are left untouched.
    """
    pieces = _QUOTED.split(text)
    return "".join(piece if index % 2 else _WHOLE_FLOAT.sub(r"\1", piece)
                   for index, piece in enumerate(pieces))


def _formula_parts(body: bytes, start: int) -> tuple[bytes, bytes]:
    """Separate the token stream from trailing data such as array constants."""
    end = start + struct.unpack_from("<H", body, start - 2)[0]
    if end > len(body):
        raise ValueError("truncated BIFF formula")
    return body[start:end], body[end:]


class _FormulaReader:
    """Decompiles the formulas of one worksheet substream.

    A cell that shares its formula with its neighbours (Excel's SHRFMLA, the
    way a fill-down is stored) or belongs to an array formula holds only a
    pointer (``tExp``) to the anchor cell; the formula itself lives in the
    record after the anchor.  Those are collected first so every cell can be
    resolved to its own text.
    """

    def __init__(self, book, records):
        from xlrd import formula as xlformula

        self._book = book
        self._xl = xlformula
        self.cells: dict[tuple[int, int], object] = {}
        shared, arrays, tables = {}, {}, {}
        pending = []
        for index, (rid, body, depth) in enumerate(records):
            if depth or rid not in (FORMULA, SHRFMLA, ARRAY, TABLE):
                continue
            # Array constants can extend into one or more CONTINUE records.
            end = index + 1
            while end < len(records) and records[end][0] == CONTINUE and not records[end][2]:
                end += 1
            if end > index + 1:
                body = b"".join(chunk for _, chunk, _ in records[index:end])
            if rid == FORMULA and len(body) >= 22:
                row, col = struct.unpack_from("<HH", body, 0)
                pending.append((row, col, _formula_parts(body, 22)))
            elif rid == SHRFMLA and len(body) >= 10:
                r1, r2, c1, c2 = struct.unpack_from("<HHBB", body, 0)
                # SHRFMLA follows the first FORMULA in the shared group.
                if not pending:
                    raise ValueError("shared formula without an anchor")
                shared[pending[-1][:2]] = ((r1, r2, c1, c2), _formula_parts(body, 10))
            elif rid == ARRAY and len(body) >= 14:
                r1, r2, c1, c2 = struct.unpack_from("<HHBB", body, 0)
                arrays[(r1, c1)] = ((r1, r2, c1, c2), _formula_parts(body, 14))
            elif rid == TABLE and len(body) >= 6:
                r1, r2, c1, c2 = struct.unpack_from("<HHBB", body, 0)
                tables[(r1, c1)] = body
        for row, col, parts in pending:
            self.cells[(row, col)] = self._resolve(row, col, parts, shared, arrays, tables)

    def _text(self, parts: tuple[bytes, bytes], kind, row: int, col: int) -> str:
        """``=`` + the decompiled formula, or a fingerprint if it will not."""
        tokens, extra = parts
        if extra:
            # xlrd only decompiles rgce. Include rgcb in the fingerprint.
            return f"=<formula {_sha(struct.pack('<H', len(tokens)) + tokens + extra)[:12]}>"
        try:
            text = self._xl.decompile_formula(self._book, tokens, len(tokens),
                                              kind, browx=row, bcolx=col)
        except Exception:
            text = None
        if text:
            return "=" + _tidy(text)
        # Deterministic and still change-sensitive: an unreadable formula is
        # compared by its tokens, and says so.
        return f"=<unreadable formula {_sha(tokens)[:12]}>"

    def _resolve(self, row, col, parts, shared, arrays, tables):
        tokens, extra = parts
        if extra or len(tokens) != 5 or tokens[0] not in (1, 2):  # tExp or tTbl
            return self._text(parts, self._xl.FMLA_TYPE_CELL, row, col)
        anchor = struct.unpack_from("<HH", tokens, 1)
        if tokens[0] == 2:
            if anchor not in tables:
                return f"=<unresolved table {_sha(tokens)[:12]}>"
            return ("data_table", _sha(tables[anchor])[:12])
        if anchor in arrays:
            (r1, r2, c1, c2), body = arrays[anchor]
            if (row, col) != anchor:
                # openpyxl reports an array formula on its anchor only.
                return None
            ref = (f"{get_column_letter(c1 + 1)}{r1 + 1}:"
                   f"{get_column_letter(c2 + 1)}{r2 + 1}")
            return ("array", ref, self._text(body, self._xl.FMLA_TYPE_ARRAY, r1, c1))
        if anchor in shared:
            (r1, r2, c1, c2), body = shared[anchor]
            if r1 <= row <= r2 and c1 <= col <= c2:
                return self._text(body, self._xl.FMLA_TYPE_SHARED, row, col)
        raise ValueError(f"inconsistent shared formula pointer at {(row, col)}")


# --------------------------------------------------------------------------
# Cell formatting
# --------------------------------------------------------------------------

def _colour(book, index) -> str | None:
    """A palette index as the ARGB string openpyxl would report."""
    rgb = book.colour_map.get(index)
    if not rgb:
        # 0x7FFF / 64 / 65 are "automatic" and system colours: not a choice.
        return None
    return "FF" + "".join(f"{component:02X}" for component in rgb)


def _number_format(book, xf) -> str:
    key = xf.format_key
    if key in _LOCALE_BUILTIN_HINTS:
        return _LOCALE_BUILTIN_HINTS[key]
    fmt = book.format_map.get(key)
    text = getattr(fmt, "format_str", None)
    if text:
        return text
    return GENERAL_FORMAT if key == 0 else f"builtin:{key} (unresolved)"


def _border(book, style, colour):
    name = _LINE_STYLE[style] if 0 <= style < len(_LINE_STYLE) else f"style{style}"
    return None if name is None else (name, _colour(book, colour))


def _format_key(book, xf, default_font: tuple) -> tuple | None:
    """The cell's style with the same field names as the .xlsx reader."""
    font = book.font_list[xf.font_index]
    fields: dict[str, object] = {}

    def record(name, value, *, default=None) -> None:
        if value is not None and value != default:
            fields[name] = value

    record("font.name", font.name, default=default_font[0])
    record("font.size", font.height / 20, default=default_font[1])
    record("font.bold", bool(font.bold), default=False)
    record("font.italic", bool(font.italic), default=False)
    record("font.underline", _UNDERLINE.get(font.underline_type))
    record("font.strike", bool(font.struck_out), default=False)
    record("font.color", _colour(book, font.colour_index))

    background = xf.background
    pattern = (_PATTERN[background.fill_pattern]
               if 0 <= background.fill_pattern < len(_PATTERN) else None)
    record("fill.pattern", pattern)
    if pattern:
        record("fill.foreground", _colour(book, background.pattern_colour_index))
        record("fill.background", _colour(book, background.background_colour_index))

    border = xf.border
    record("border.left", _border(book, border.left_line_style, border.left_colour_index))
    record("border.right", _border(book, border.right_line_style, border.right_colour_index))
    record("border.top", _border(book, border.top_line_style, border.top_colour_index))
    record("border.bottom", _border(book, border.bottom_line_style,
                                    border.bottom_colour_index))
    if border.diag_up or border.diag_down:
        record("border.diagonal", _border(book, border.diag_line_style,
                                          border.diag_colour_index))

    alignment = xf.alignment
    record("align.horizontal", _HORIZONTAL[alignment.hor_align]
           if 0 <= alignment.hor_align < len(_HORIZONTAL) else alignment.hor_align)
    record("align.vertical", _VERTICAL[alignment.vert_align]
           if 0 <= alignment.vert_align < len(_VERTICAL) else alignment.vert_align)
    record("align.wrap_text", bool(alignment.text_wrapped), default=False)
    record("align.rotation", alignment.rotation, default=0)
    record("align.indent", alignment.indent_level, default=0)
    record("numfmt", _number_format(book, xf), default=GENERAL_FORMAT)
    record("protect.locked", bool(xf.protection.cell_locked), default=True)
    record("protect.hidden", bool(xf.protection.formula_hidden), default=False)
    return tuple(sorted(fields.items())) if fields else None


def _rich_runs(book, text: str, runlist) -> tuple | None:
    """Per-run formatting of a rich-text cell, in the .xlsx reader's shape."""
    if not runlist:
        return None
    runs = []
    bounds = list(runlist) + [(len(text), None)]
    if bounds[0][0] > 0:
        bounds.insert(0, (0, 0))
    for (start, font_index), (end, _next) in zip(bounds, bounds[1:]):
        if start >= end:
            continue
        font = book.font_list[font_index]
        runs.append((text[start:end], bool(font.bold) or None,
                     bool(font.italic) or None,
                     _UNDERLINE.get(font.underline_type), font.height / 20,
                     font.name, _colour(book, font.colour_index)))
    return tuple(runs)


# --------------------------------------------------------------------------
# Values
# --------------------------------------------------------------------------

def _value(book, cell, xf):
    import xlrd

    kind, value = cell.ctype, cell.value
    if kind in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return None
    if kind == xlrd.XL_CELL_BOOLEAN:
        return bool(value)
    if kind == xlrd.XL_CELL_ERROR:
        return ("error", xlrd.error_text_from_code.get(value, f"#ERR{value}"))
    is_date = kind == xlrd.XL_CELL_DATE or (
        kind == xlrd.XL_CELL_NUMBER and xf is not None
        and xf.format_key in _LOCALE_BUILTIN_DATE_IDS)
    if is_date:
        try:
            moment = xlrd.xldate_as_datetime(value, book.datemode)
        except Exception:
            return value
        # openpyxl reads a pure time of day as a time, not as 1899-12-30.
        if 0 <= value < 1:
            return moment.time().isoformat()
        return moment.isoformat()
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


# --------------------------------------------------------------------------
# Sheet-level records
# --------------------------------------------------------------------------

def _header_footer_text(body: bytes) -> str | None:
    if not body:
        return None
    try:
        return _unicode_string(body, 0)[0] or None
    except (struct.error, IndexError):
        return None


_SECTION = re.compile(r"&([LCR])")


def _split_sections(text: str) -> dict:
    """"&LDraft&CPage &P" -> {"left": "Draft", "center": "Page &P"}.

    Text before the first section code belongs to the centre section, the
    way Excel lays it out.
    """
    parts: dict[str, str] = {}
    side = "center"
    position = 0
    for match in _SECTION.finditer(text):
        if match.start() > 0 and text[match.start() - 1] == "&":
            continue  # "&&L" is a literal ampersand followed by L
        chunk = text[position:match.start()]
        if chunk:
            parts[side] = parts.get(side, "") + chunk
        side = {"L": "left", "C": "center", "R": "right"}[match.group(1)]
        position = match.end()
    chunk = text[position:]
    if chunk:
        parts[side] = parts.get(side, "") + chunk
    return parts


def _empty_families() -> dict[str, list[bytes]]:
    return {"drawings": [], "charts": [], "pivot_tables": [], "records": []}


def _family_digest(chunks: list[bytes]) -> str | None:
    return _sha(b"".join(chunks)) if chunks else None


class _SheetRecords:
    """What a worksheet's record stream says beyond what xlrd exposes."""

    def __init__(self, book, records):
        self.formulas = _FormulaReader(book, records).cells
        self.protection = {"sheet": False, "objects": False,
                           "scenarios": False, "password": False}
        self.header_footer: dict[str, dict] = {}
        self.setup: dict[str, object] = {}
        self.fit_to_page = False
        self.margins = {"left": 0.75, "right": 0.75, "top": 1.0, "bottom": 1.0,
                        "header": 0.5, "footer": 0.5}
        self.calc_mode: str | None = None
        self.data_validation: dict[str, tuple] = {}
        self.conditional_formatting: dict[str, tuple] = {}
        self.families = _empty_families()
        self._conditional: list[tuple[str, list[bytes]]] = []
        self._book = book
        self._read(records)

    def _read(self, records) -> None:
        last_family = None  # where a CONTINUE record belongs
        rules: list[bytes] | None = None  # the CF records of the open CONDFMT
        for rid, body, depth in records:
            tagged = struct.pack("<H", rid) + body
            if depth:
                # An embedded chart: compared as one opaque unit.
                self.families["charts"].append(tagged)
                continue
            if rid == CONTINUE:
                if rules:
                    rules[-1] += tagged
                elif rules is not None:
                    # A continuation of CONDFMT itself precedes the first rule.
                    self.families["records"].append(tagged)
                elif last_family is not None:
                    self.families[last_family].append(tagged)
                continue
            if rid == CF and rules is not None:
                rules.append(tagged)
                continue
            last_family, rules = None, None
            if rid in (PROTECT, OBJPROTECT, SCENPROTECT, PASSWORD) and len(body) >= 2:
                (flag,) = struct.unpack_from("<H", body, 0)
                key = {PROTECT: "sheet", OBJPROTECT: "objects",
                       SCENPROTECT: "scenarios", PASSWORD: "password"}[rid]
                self.protection[key] = (
                    _sha(body)[:12] if rid == PASSWORD and flag else bool(flag))
            elif rid in (HEADER, FOOTER):
                text = _header_footer_text(body)
                sections = _split_sections(text) if text else {}
                if sections:
                    self.header_footer["oddHeader" if rid == HEADER
                                       else "oddFooter"] = sections
            elif rid == WSBOOL and len(body) >= 2:
                (flags,) = struct.unpack_from("<H", body, 0)
                self.fit_to_page = bool(flags & 0x0100)  # fFitToPage
            elif rid == SETUP and len(body) >= 34:
                self._read_setup(body)
            elif rid in (LEFTMARGIN, RIGHTMARGIN, TOPMARGIN, BOTTOMMARGIN) and len(body) >= 8:
                side = {LEFTMARGIN: "left", RIGHTMARGIN: "right",
                        TOPMARGIN: "top", BOTTOMMARGIN: "bottom"}[rid]
                self.margins[side] = struct.unpack_from("<d", body, 0)[0]
            elif rid == CALCMODE and len(body) >= 2:
                (mode,) = struct.unpack_from("<h", body, 0)
                self.calc_mode = {0: "manual", 1: "auto", -1: "autoNoTable"}.get(mode)
            elif rid == DV:
                self._read_validation(body)
                last_family = "records"
            elif rid == CONDFMT:
                rules = []
                self._conditional.append((self._condfmt_range(body), rules))
            elif rid in _CF_RECORDS:
                # Excel 2007+ rule extensions (CONDFMT12 and friends) carry
                # their ranges inside a future-record header; they are kept
                # under one key rather than parsed.
                self._conditional.append(("(Excel 2007+ rules)", [tagged]))
                last_family = "records"
            elif rid in _DRAWING_RECORDS:
                self.families["drawings"].append(tagged)
                last_family = "drawings"
            elif rid in _PIVOT_RECORDS:
                self.families["pivot_tables"].append(tagged)
                last_family = "pivot_tables"
            elif rid not in _MODELLED:
                # DVAL lands here too: the validation header holds the
                # input-message box position and the "no dropdown" switch
                # that applies to the whole sheet.
                self.families["records"].append(tagged)
                last_family = "records"
        for ref, rule_records in self._conditional:
            # The rules are compared as a fingerprint: their formulas and the
            # highlight they apply are both in there.
            previous = self.conditional_formatting.get(ref, ())
            self.conditional_formatting[ref] = previous + (
                f"{len(rule_records)} rule(s)", _sha(b"".join(rule_records))[:12])

    # -- page setup ------------------------------------------------------
    def _read_setup(self, body: bytes) -> None:
        paper, scale, _start, fit_w, fit_h, flags = struct.unpack_from("<HHHHHH", body, 0)
        header, footer = struct.unpack_from("<dd", body, 16)
        self.margins["header"], self.margins["footer"] = header, footer
        self.setup = {"fit_to_width": fit_w, "fit_to_height": fit_h}
        if flags & 0x04:  # fNoPls: the printer fields were never set
            return
        self.setup.update({
            "orientation": "portrait" if flags & 0x02 else "landscape",
            "paper_size": paper,
            "scale": scale,
        })

    # -- data validation -------------------------------------------------
    def _read_validation(self, body: bytes) -> None:
        try:
            (flags,) = struct.unpack_from("<I", body, 0)
            pos = 4
            prompt_title, pos = _unicode_string(body, pos)
            error_title, pos = _unicode_string(body, pos)
            prompt, pos = _unicode_string(body, pos)
            error, pos = _unicode_string(body, pos)
            formulas = []
            for _ in range(2):
                (cce,) = struct.unpack_from("<H", body, pos)
                tokens = body[pos + 4:pos + 4 + cce]
                pos += 4 + cce
                formulas.append(self._validation_formula(tokens))
            ref = _sqref(body, pos)
        except (struct.error, IndexError):
            self.families["records"].append(struct.pack("<H", DV) + body)
            return

        def text(value: str) -> str | None:
            # BIFF writes an absent string as a single NUL character.
            return None if value in ("", "\x00") else value

        kind = flags & 0x0F
        style = (flags >> 4) & 0x07
        operator = (flags >> 20) & 0x0F
        self.data_validation[ref] = (
            _DV_TYPES[kind] if kind < len(_DV_TYPES) else kind,
            _DV_OPERATORS[operator] if operator < len(_DV_OPERATORS) else operator,
            formulas[0], formulas[1],
            # fSuppressCombo is what .xlsx calls showDropDown (which, despite
            # the name, hides the in-cell arrow).
            bool(flags & 0x100), bool(flags & 0x200),
            _DV_ERROR_STYLES[style] if style < len(_DV_ERROR_STYLES) else style,
            bool(flags & 0x80000), bool(flags & 0x40000),
            text(error_title), text(error), text(prompt_title), text(prompt),
        )

    def _validation_formula(self, tokens: bytes) -> str | None:
        if not tokens:
            return None
        from xlrd import formula as xlformula

        try:
            text = xlformula.decompile_formula(self._book, tokens, len(tokens),
                                               xlformula.FMLA_TYPE_DATA_VAL,
                                               browx=0, bcolx=0)
        except Exception:
            text = None
        return _tidy(text) if text else f"<formula {_sha(tokens)[:12]}>"

    # -- conditional formatting -----------------------------------------
    @staticmethod
    def _condfmt_range(body: bytes) -> str:
        try:
            return _sqref(body, 12)
        except (struct.error, IndexError):
            return f"(unreadable range {_sha(body)[:12]})"


# --------------------------------------------------------------------------
# Workbook
# --------------------------------------------------------------------------

def _sheet_offsets(stream: bytes) -> list[tuple[str, int, str, str]]:
    """(name, offset, visibility, kind) for every sheet, in tab order."""
    sheets = []
    for rid, _offset, body in _substream_globals(stream):
        if rid != BOUNDSHEET or len(body) < 8:
            continue
        offset, visibility, kind = struct.unpack_from("<IBB", body, 0)
        name, _ = _unicode_string(body, 6, length_bytes=1)
        sheets.append((name, offset, _VISIBILITY.get(visibility & 0x03, "visible"),
                       _SHEET_KIND.get(kind, f"sheet type {kind}")))
    return sheets


def _substream_globals(stream: bytes):
    for rid, offset, body in _records(stream, 0):
        yield rid, offset, body
        if rid == EOF:
            return


def _external_links(stream: bytes) -> list[str]:
    """Paths of the external workbooks this one pulls values from."""
    links = []
    for rid, _offset, body in _substream_globals(stream):
        if rid != SUPBOOK or len(body) < 4:
            continue
        (_tabs, marker) = struct.unpack_from("<HH", body, 0)
        if marker in (0x0401, 0x3A01):  # this workbook itself / add-in functions
            continue
        try:
            path, _ = _unicode_string(body, 2)
        except (struct.error, IndexError):
            continue
        # The path is stored with control characters standing for the
        # separators; strip them to something a reader recognises.
        links.append("".join(ch if ord(ch) >= 0x20 else "/" for ch in path).strip("/"))
    return links


def _without_printer_data(records):
    """The records minus the printer driver's own settings (PLS).

    Excel rewrites them from whichever printer is at hand when it lays the
    pages out.  An .xlsx keeps the same data in xl/printerSettings/, which is
    not compared either.  Paper, orientation, scale and margins have records
    of their own and stay in.
    """
    in_printer_data = False
    for record in records:
        rid = record[0]
        in_printer_data = rid == PLS or (in_printer_data and rid == CONTINUE)
        if not in_printer_data:
            yield record


def _globals_records(stream: bytes) -> dict[str, list[bytes]]:
    families: dict[str, list[bytes]] = {"drawings": [], "records": []}
    last = None
    for rid, _offset, body in _substream_globals(stream):
        tagged = struct.pack("<H", rid) + body
        if rid == CONTINUE:
            if last:
                families[last].append(tagged)
            continue
        last = None
        if rid in _DRAWING_RECORDS:
            families["drawings"].append(tagged)
            last = "drawings"
        elif rid not in _MODELLED_IN_GLOBALS and rid != SUPBOOK:
            families["records"].append(tagged)
            last = "records"
    return families


def _ole_streams(compound) -> list[tuple[str, int]]:
    """(path, directory index) for every stream in the compound file."""
    found = []

    def walk(index: int, prefix: str) -> None:
        node = compound.dirlist[index]
        for child in node.children:
            entry = compound.dirlist[child]
            path = f"{prefix}{entry.name}"
            if entry.etype == 1:  # storage
                walk(child, path + "/")
            elif entry.etype == 2:  # stream
                found.append((path, child))

    walk(0, "")
    return sorted(found)


def _stream_bytes(compound, path: str) -> bytes:
    data, base, size = compound.locate_named_stream(path)
    return bytes(data[base:base + size]) if data is not None else b""


def _package(compound, stream: bytes, sheet_families: dict,
             sheets: list, hyperlinks: dict, notes: dict) -> tuple[dict, list]:
    """The .xls counterpart of core.package.take_package_snapshot."""
    package: dict[str, dict] = {name: {} for name in CATEGORIES}
    part_names = []
    grouped: dict[str, list[bytes]] = {}
    for path, _index in _ole_streams(compound):
        shown = _printable(path)
        part_names.append(shown)
        top = path.split("/", 1)[0]
        if top in _EXCLUDED_STREAMS:
            continue
        if top in _WORKBOOK_STREAMS:
            package[FALLBACK_CATEGORY][shown] = "present"
            continue
        category = next((cat for cat, prefixes in _STREAM_CATEGORIES
                         if top.startswith(prefixes)), FALLBACK_CATEGORY)
        data = _stream_bytes(compound, path)
        if category == "vba":
            # One fingerprint for the whole project, reported as "vba" like
            # an .xlsm's vbaProject.bin.
            grouped.setdefault(top, []).append(shown.encode() + b"\0" + data)
            continue
        package[category][shown] = _sha(data)
    for top, chunks in grouped.items():
        package["vba"][top] = _sha(b"".join(sorted(chunks)))

    globals_families = _globals_records(stream)
    for family, category in (("drawings", "drawings"), ("records", FALLBACK_CATEGORY)):
        digest = _family_digest(globals_families[family])
        if digest:
            package[category][f"Workbook#{family}"] = digest

    for name, _offset, _visibility, _kind in sheets:
        families = sheet_families.get(name)
        if families is None:
            continue
        for family, category in (("drawings", "drawings"), ("charts", "charts"),
                                 ("pivot_tables", "pivot_tables"),
                                 ("records", FALLBACK_CATEGORY)):
            digest = _family_digest(families[family])
            if digest:
                package[category][f"Workbook#{name}/{family}"] = digest

    for location, digest in notes.items():
        package["comments"][location] = digest

    links: dict[str, list[str]] = {}
    for target in _external_links(stream):
        links.setdefault(target, []).append("Workbook#external")
    for target, owners in hyperlinks.items():
        links.setdefault(target, []).extend(owners)
    package[LINKS_CATEGORY] = {url: sorted(set(owners))
                               for url, owners in sorted(links.items())}
    return package, part_names


def _open(path: Path):
    """(book, compound document, Workbook stream) — or a DocumentError."""
    from ..api import DocumentError

    try:
        import xlrd
        from xlrd import compdoc
    except ImportError:
        raise DocumentError(f"cannot read {path}: {INSTALL_HINT}") from None

    data = path.read_bytes()
    if data[:4] == b"PK\x03\x04":
        raise DocumentError(
            f"cannot read {path}: the file is an .xlsx/.xlsm (a zip) with an .xls "
            "extension; rename it to match its real format")
    if data[:8] != compdoc.SIGNATURE:
        raise DocumentError(
            f"cannot read {path}: not an Excel 97-2003 workbook "
            "(no OLE2 compound-file signature)")
    try:
        book = xlrd.open_workbook(file_contents=data, formatting_info=True,
                                  logfile=io.StringIO(), on_demand=False)
        compound = compdoc.CompDoc(data, logfile=io.StringIO())
    except Exception as exc:  # xlrd.XLRDError, CompDocError, struct.error ...
        raise DocumentError(f"cannot read {path}: {exc}") from exc
    if book.biff_version < 80:
        raise DocumentError(
            f"cannot read {path}: only Excel 97-2003 (BIFF8) .xls files are "
            f"supported, this one is BIFF{book.biff_version // 10}")
    stream = b""
    for name in _WORKBOOK_STREAMS:
        stream = _stream_bytes(compound, name)
        if stream:
            break
    if not stream:
        raise DocumentError(f"cannot read {path}: no Workbook stream")
    return book, compound, stream


def _name_formula(book, name) -> str:
    """What a defined name refers to, as text (e.g. ``Sheet1!$A$1:$B$4``)."""
    from xlrd import formula as xlformula

    tokens = bytes(name.raw_formula or b"")[:getattr(name, "basic_formula_len", None)]
    if not tokens:
        return ""
    try:
        text = xlformula.decompile_formula(book, tokens, len(tokens),
                                           xlformula.FMLA_TYPE_NAME)
    except Exception:
        text = None
    return _tidy(text) if text else f"<unreadable name {_sha(tokens)[:12]}>"


def _names(book) -> tuple[dict, dict[int, dict], dict[int, dict]]:
    """Workbook names, sheet-scoped names, and per-sheet built-in names."""
    workbook: dict[str, object] = {}
    scoped: dict[int, dict] = {}
    builtin: dict[int, dict] = {}
    for name in book.name_obj_list:
        value = _name_formula(book, name)
        if name.builtin and name.scope >= 0:
            builtin.setdefault(name.scope, {})[name.name] = value
            continue
        if name.scope == -1:
            workbook[name.name] = value
        elif name.scope >= 0:
            scoped.setdefault(name.scope, {})[name.name] = value
        else:  # a macro-sheet scope xlrd cannot place: keep it visible
            workbook[f"{name.name} (scope {name.scope})"] = value
    return workbook, scoped, builtin


def _print_settings(records: _SheetRecords, builtin: dict) -> dict:
    margins = records.margins
    setup = records.setup
    titles = builtin.get("Print_Titles")
    return {
        "fit_to_page": records.fit_to_page,
        "orientation": setup.get("orientation"),
        "paper_size": setup.get("paper_size"),
        "scale": setup.get("scale"),
        "fit_to_width": setup.get("fit_to_width", 1),
        "fit_to_height": setup.get("fit_to_height", 1),
        "print_area": builtin.get("Print_Area"),
        # Rows and columns share one built-in name in .xls; compared together.
        "print_title_rows": titles,
        "print_title_cols": None,
        "margins": (margins["left"], margins["right"], margins["top"],
                    margins["bottom"], margins["header"], margins["footer"]),
    }


def _sheet_settings(sheet, builtin: dict) -> tuple:
    freeze = None
    if sheet.panes_are_frozen and (sheet.horz_split_pos or sheet.vert_split_pos):
        freeze = (f"{get_column_letter((sheet.vert_split_pos or 0) + 1)}"
                  f"{(sheet.horz_split_pos or 0) + 1}")
    return (
        ("freeze_panes", freeze),
        ("auto_filter", builtin.get("_FilterDatabase")),
        # Tab colours live in a SHEETEXT record, which is fingerprinted
        # with the sheet's other unmodelled records instead.
        ("tab_color", None),
        ("gridlines", bool(sheet.show_grid_lines)),
        ("zoom", sheet.cooked_normal_view_mag_factor or 100),
        ("right_to_left", bool(sheet.columns_from_right_to_left) or None),
        ("ignored_errors", None),
    )


def _layout(sheet) -> dict:
    out: dict[str, tuple] = {}
    for index, info in sorted(sheet.rowinfo_map.items()):
        # fUnsynced: the row was given its own height.  Writers emit a ROW
        # record for every row that holds cells, so the record alone means
        # nothing.
        custom = bool(info.height_mismatch)
        if info.hidden or custom:
            out[f"{index + 1}:{index + 1}"] = (
                ("hidden", bool(info.hidden)),
                ("row height", info.height / 20 if custom else None))
    for index, info in sorted(sheet.colinfo_map.items()):
        letter = get_column_letter(index + 1)
        out[f"{letter}:{letter}"] = (("hidden", bool(info.hidden)),
                                     ("column width", round(info.width / 256, 4)))
    return out


def _cells(book, sheet, formulas: dict, default_font: tuple) -> dict:
    cells: dict[str, dict] = {}
    runlists = getattr(sheet, "rich_text_runlist_map", {}) or {}
    for row in range(sheet.nrows):
        for col in range(sheet.row_len(row)):
            cell = sheet.cell(row, col)
            xf = book.xf_list[cell.xf_index] if cell.xf_index is not None else None
            value = _value(book, cell, xf)
            formula = formulas.get((row, col))
            fmt = _format_key(book, xf, default_font) if xf is not None else None
            runs = (_rich_runs(book, cell.value, runlists.get((row, col)))
                    if isinstance(cell.value, str) else None)
            if runs is not None:
                fmt = (fmt or ()) + (("runs", runs),)
            if formula is not None and value == "":
                # xlwt and some other writers store no result for a formula;
                # an empty cached string is "not calculated", not a value.
                value = None
            if value is None and formula is None and fmt is None:
                continue
            cells[f"{get_column_letter(col + 1)}{row + 1}"] = {
                "value": value, "formula": formula, "format": fmt}
    return cells


def _notes(sheet, name: str) -> dict[str, str]:
    from ..core.selector import quote_sheet

    out = {}
    for (row, col), note in sorted(getattr(sheet, "cell_note_map", {}).items()):
        where = f"{quote_sheet(name)}!{get_column_letter(col + 1)}{row + 1}"
        out[where] = _sha(f"{note.author}\0{note.text}".encode("utf-8"))
    return out


def _hyperlinks(sheet, name: str) -> dict[str, list[str]]:
    out: dict[str, list[str]] = {}
    for link in getattr(sheet, "hyperlink_list", []) or []:
        target = link.url_or_path or ""
        if link.textmark:
            target += f"#{link.textmark}"
        if target:
            start = f"{get_column_letter(link.fcolx + 1)}{link.frowx + 1}"
            end = f"{get_column_letter(link.lcolx + 1)}{link.lrowx + 1}"
            out.setdefault(target, []).append(f"{name}!{start}:{end}")
    return out


_EMPTY_SHEET = {
    "cells": {}, "merges": [], "conditional_formatting": {},
    "data_validation": {}, "images": [], "header_footer": {}, "print": {},
    "protection": (), "settings": (), "layout": {}, "defined_names": {},
}


def take_snapshot(path: str | Path) -> dict:
    path = Path(path)
    book, compound, stream = _open(path)

    font0 = book.font_list[0] if book.font_list else None
    default_font = ((font0.name, font0.height / 20) if font0 is not None
                    else (None, None))
    workbook_names, scoped_names, builtin_names = _names(book)
    xlrd_index = {name: index for index, name in enumerate(book.sheet_names())}

    sheets_out: dict[str, dict] = {}
    sheet_families: dict[str, dict[str, list[bytes]]] = {}
    notes: dict[str, str] = {}
    hyperlinks: dict[str, list[str]] = {}
    calc_mode = None
    boundsheets = _sheet_offsets(stream)
    for index, (name, offset, visibility, kind) in enumerate(boundsheets):
        common = {"index": index, "visibility": visibility, "kind": kind}
        records = list(_without_printer_data(_substream(stream, offset)))
        if kind != "worksheet" or name not in xlrd_index:
            # Chart, macro and VBA-module sheets carry no cell grid; their
            # records are fingerprinted so a change still shows up.
            sheets_out[name] = {**common, **_EMPTY_SHEET}
            families = _empty_families()
            raw = [struct.pack("<H", rid) + body for rid, body, _depth in records]
            families["charts" if kind == "chartsheet" else "records"] = raw
            sheet_families[name] = families
            continue

        sheet = book.sheet_by_index(xlrd_index[name])
        parsed = _SheetRecords(book, records)
        sheet_families[name] = parsed.families
        if calc_mode is None:
            calc_mode = parsed.calc_mode
        builtin = builtin_names.get(xlrd_index[name], {})
        notes.update(_notes(sheet, name))
        for target, owners in _hyperlinks(sheet, name).items():
            hyperlinks.setdefault(target, []).extend(owners)
        sheets_out[name] = {
            **common,
            "cells": _cells(book, sheet, parsed.formulas, default_font),
            "merges": sorted(
                f"{get_column_letter(c1 + 1)}{r1 + 1}:{get_column_letter(c2)}{r2}"
                for r1, r2, c1, c2 in sheet.merged_cells),
            "conditional_formatting": parsed.conditional_formatting,
            "data_validation": parsed.data_validation,
            # Pictures in .xls live in the drawing records, which are
            # fingerprinted per sheet in the package inventory instead.
            "images": [],
            "header_footer": parsed.header_footer,
            "print": _print_settings(parsed, builtin),
            "protection": tuple(sorted(parsed.protection.items())),
            "settings": _sheet_settings(sheet, builtin),
            "layout": _layout(sheet),
            "defined_names": scoped_names.get(xlrd_index[name], {}),
        }

    package, part_names = _package(compound, stream, sheet_families, boundsheets,
                                   hyperlinks, notes)
    return {
        "target": "excel",
        "format": "xls",
        "sheets": sheets_out,
        "defined_names": workbook_names,
        "settings": (("calc_mode", calc_mode or "auto"),
                     ("default_font.name", default_font[0]),
                     ("default_font.size", default_font[1])),
        "package": package,
        "part_names": part_names,
    }


__all__ = ["take_snapshot", "INSTALL_HINT"]
