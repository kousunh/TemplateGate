"""Review copy of an edited workbook: changed cells marked, plus a list sheet.

The copy is rebuilt with openpyxl from the *candidate*, so it looks like the
edited file and not like the template.  openpyxl cannot write back every part
of a workbook (charts and slicers are the usual casualties), which is fine
for a reading aid and is said so on the list sheet; the files being compared
are only ever read.
"""

from __future__ import annotations

import re
from collections import defaultdict
from copy import copy
from math import ceil
from pathlib import Path
from unicodedata import east_asian_width

from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, MergedCell
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.hyperlink import Hyperlink

from ..core.messages import Translator
from ..core.model import (
    ATTR_FORMAT,
    ATTR_FORMULA,
    ATTR_MERGE,
    ATTR_SHEET_STRUCTURE,
    ATTR_VALUE,
    Change,
)
from ..core.selector import normalize
from . import common, summary
from .labels import SheetLabels

# Attributes that belong to the cells they name.  Conditional formatting and
# data validation also name ranges, but those are often whole columns, and
# shading a million cells would bury the edit instead of showing it.
_CELL_ATTRIBUTES = (ATTR_VALUE, ATTR_FORMULA, ATTR_FORMAT, ATTR_MERGE)

# Light, print-friendly shades, the warning tone first.  The first one the
# workbook does not already use is taken, so a template that is full of pink
# cells gets a mark that still stands out.
FILL_COLOURS = ("FFC7CE", "FFEB9C", "C6EFCE", "BDD7EE", "E4DFEC", "F8CBAD")
# Strong colours for text and borders, red first for the same reason.
LINE_COLOURS = ("FF0000", "0070C0", "7030A0", "00B050", "FF00FF", "C65911")
# First choice for cells that only recalculated, whose mark must not compete
# with the edits.
_CALM = {"fill": "BDD7EE", "font": "0070C0", "border": "0070C0"}

# Cells whose marks cost more than they tell: past this many in one range
# (a merge across a whole block, say) only the top-left cell is marked.
_MAX_RANGE_CELLS = 400

# Note boxes, in pixels.  Excel shows a note in the workbook's Normal font, so
# the rest is in ems of that.  The ratios were measured in Excel to be enough
# for Calibri, MS PGothic, Yu Gothic and Meiryo; the file's font name cannot
# pick between them, since Excel replaces a theme font by the reader's locale.
_NOTE_WIDTHS = (300, 450, 600)
_NOTE_TALL = 400
_NOTE_PADDING = 10
_NOTE_LINE_HEIGHT = 1.7
_NOTE_WIDE = frozenset("WMmw%@")
_NOTE_BROAD = frozenset("#&+=<>~^")


def write_review(baseline: Path, candidate: Path, output: Path, *,
                 changes: list[Change], mark: str, t: Translator, overwrite: bool = False,
                 report: dict | None = None) -> str | None:
    keep_vba = candidate.suffix.lower() == ".xlsm"
    wb = load_workbook(candidate, keep_vba=keep_vba, rich_text=True)

    # Edits first: one changed quantity can move dozens of totals, and in
    # sheet order those bury the cell somebody actually touched.
    changes = sorted(changes, key=lambda change: change.recalculated)
    colour, quiet = _pick_colours(wb, mark)
    sheets = {normalize(ws.title): ws for ws in wb.worksheets}
    renamed = _renames(changes)
    per_cell: dict[tuple[str, str], list[Change]] = defaultdict(list)
    links: dict[int, tuple[str, str]] = {}

    for index, change in enumerate(changes):
        target = _cell_target(change, sheets, renamed)
        if target is None:
            continue
        ws, cells = target
        # Only the anchor of a merged range can carry a comment.
        cells = list(dict.fromkeys(_anchor(ws, coord) for coord in cells))
        links[index] = (ws.title, cells[0])
        if change.attribute not in _CELL_ATTRIBUTES:
            continue
        for coord in cells:
            per_cell[(ws.title, coord)].append(change)

    for (title, coord), cell_changes in per_cell.items():
        cell = wb[title][coord]
        recalculated = all(change.recalculated for change in cell_changes)
        _mark(cell, mark, quiet if recalculated else colour)
        _annotate(cell, cell_changes, t)
    _fit_comments(wb)

    _add_list_sheet(wb, baseline, candidate, changes, links, mark, colour, quiet, t)
    from tempfile import TemporaryDirectory
    from .fidelity import compare, inventory, restore_external_links

    def save_checked(temp: str) -> None:
        nonlocal result
        expected = None
        if inventory(candidate):
            # Saving consumes image streams and reloading resets note sizes.
            # Measure losses on a separate workbook before saving the marked one.
            with TemporaryDirectory(dir=output.parent) as folder:
                probe = Path(folder) / candidate.name
                load_workbook(candidate, keep_vba=keep_vba, rich_text=True).save(probe)
                expected = compare(candidate, probe)
            if expected:
                _add_fidelity_section(wb, expected, t)

        wb.save(temp)
        restore_external_links(candidate, Path(temp))
        result = compare(candidate, Path(temp))
        if expected is not None and result != expected:
            raise ValueError(t("review.fidelity.changed"))

    result = None
    common.save_atomically(output, save_checked, overwrite=overwrite)
    if report is not None:
        report["fidelity"] = result
    return colour


def _add_fidelity_section(wb, report, t):
    ws = wb.worksheets[0]
    start = max(10, ws.max_row + 2)
    title = t("review.fidelity.title")
    pointer = ws["G2"]
    pointer.value = title
    quoted = "'" + ws.title.replace("'", "''") + "'"
    pointer.hyperlink = Hyperlink(ref="G2", location=f"{quoted}!A{start}")
    pointer.font = Font(name=common.LIST_FONTS[t.lang], bold=True, color="0563C1",
                        underline="single")

    for row, text in enumerate([title, *report.lines(t)], start):
        ws.merge_cells(start_row=row, end_row=row, start_column=1, end_column=6)
        cell = ws.cell(row, 1, text)
        cell.font = Font(name=common.LIST_FONTS[t.lang], bold=row == start)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[row].height = 42


# --- where a change lives --------------------------------------------------

def _anchor(ws, coord: str) -> str:
    if isinstance(ws[coord], MergedCell):
        for merged in ws.merged_cells.ranges:
            if coord in merged:
                return merged.start_cell.coordinate
    return coord


def _renames(changes: list[Change]) -> dict[str, str]:
    """Baseline sheet name -> candidate sheet name, for renamed sheets.

    Cell changes on a renamed sheet are reported under the baseline name, so
    that a policy written against the template still applies; the copy is the
    candidate, where the sheet carries its new name.
    """
    out: dict[str, str] = {}
    for change in changes:
        if (change.attribute == ATTR_SHEET_STRUCTURE
                and change.location.startswith("sheet:")
                and change.old == "present" and isinstance(change.new, str)
                and change.new != "present"):
            out[normalize(change.location[len("sheet:"):])] = normalize(change.new)
    return out


def split_location(location: str) -> tuple[str, str] | None:
    """``'My Sheet'!B4`` -> ("My Sheet", "B4"); None for non-cell locations."""
    if "!" not in location or location.startswith(("name:", "sheet:")):
        return None
    if location.startswith("'"):
        end = 1
        while True:
            end = location.find("'", end)
            if end < 0:
                return None
            if location[end + 1:end + 2] == "'":
                end += 2
                continue
            break
        sheet = location[1:end].replace("''", "'")
        rest = location[end + 1:]
        if not rest.startswith("!"):
            return None
        return sheet, rest[1:]
    sheet, _, ref = location.partition("!")
    return sheet, ref


def _cell_target(change, sheets, renamed):
    parts = split_location(change.location)
    if parts is None:
        return None
    sheet, ref = parts
    name = normalize(sheet)
    ws = sheets.get(renamed.get(name, name)) or sheets.get(name)
    if ws is None:
        return None
    try:
        min_col, min_row, max_col, max_row = range_boundaries(ref.replace("$", ""))
    except (TypeError, ValueError):
        return None
    if None in (min_col, min_row, max_col, max_row):
        return None
    if (max_col - min_col + 1) * (max_row - min_row + 1) > _MAX_RANGE_CELLS:
        return ws, [f"{get_column_letter(min_col)}{min_row}"]
    return ws, [f"{get_column_letter(col)}{row}"
                for row in range(min_row, max_row + 1)
                for col in range(min_col, max_col + 1)]


# --- how a change is shown -------------------------------------------------

def _rgb(colour) -> str | None:
    if colour is None or getattr(colour, "type", None) != "rgb":
        return None
    value = colour.rgb
    return value[-6:].upper() if isinstance(value, str) else None


def _pick_colours(wb, mark: str) -> tuple[str | None, str | None]:
    """The colour for edits, and a calmer one for recalculated results."""
    if mark == "fill":
        palette, used = FILL_COLOURS, _used(wb, lambda c: (
            _rgb(c.fill.fgColor) if c.fill is not None and c.fill.fill_type else None,))
    elif mark == "font":
        palette, used = LINE_COLOURS, _used(wb, lambda c: (
            _rgb(c.font.color) if c.font is not None else None,))
    elif mark == "border":
        palette, used = LINE_COLOURS, _used(wb, lambda c: tuple(
            _rgb(side.color) for side in (c.border.left, c.border.right,
                                          c.border.top, c.border.bottom)
            if c.border is not None and side is not None and side.style))
    else:
        return None, None
    colour = common.first_unused(palette, used)
    # Blue reads as information next to the warning tones edits get.
    calm = [c for c in (_CALM[mark], *palette) if c != colour]
    return colour, common.first_unused(calm, used)


def _used(wb, colours_of) -> set[str]:
    used: set[str] = set()
    for ws in wb.worksheets:
        for cell in ws._cells.values():
            if cell.has_style:
                used.update(c for c in colours_of(cell) if c)
    return used


def _mark(cell, mark: str, colour: str | None) -> None:
    if mark == "fill":
        cell.fill = PatternFill("solid", fgColor=colour, bgColor=colour)
    elif mark == "font":
        font = copy(cell.font) if cell.font else Font()
        font.color = colour
        font.bold = True
        cell.font = font
    elif mark == "border":
        side = Side(style="medium", color=colour)
        cell.border = Border(left=side, right=side, top=side, bottom=side)


def _note_font_px(wb) -> int:
    """Size of the Normal font, which Excel shows notes in, in pixels."""
    fonts = [style.font for style in wb._named_styles if style.builtinId == 0]
    size = next((font.size for font in [*fonts, *wb._fonts] if font and (font.size or 0) >= 1), 11)
    return ceil(size * 96 / 72)


def _char_width(ch: str) -> float:
    """Width in ems, on the generous side."""
    if ch in _NOTE_WIDE or east_asian_width(ch) in "WFA":
        return 1.05
    return 0.8 if ch.isupper() or ch in _NOTE_BROAD else 0.62


def _wrapped_lines(text: str, columns: float) -> int:
    """How many lines ``text`` takes in a box ``columns`` ems wide.

    Excel breaks after spaces and hyphens.  A word that does not fit starts on
    the next line, and is split there if it is wider than a line itself (a
    formula without spaces).
    """
    count = 0
    for line in text.splitlines() or [""]:
        count += 1
        used = 0.0
        for word in re.findall(r"\s+|[^\s-]*-|[^\s-]+", line.expandtabs(8)):
            widths = [_char_width(ch) for ch in word]
            if used and used + sum(widths) > columns and not word.isspace():
                count += 1
                used = 0.0
            for width in widths:
                if used and used + width > columns:
                    count += 1
                    used = 0.0
                used += width
    return count


def _comment_size(text: str, font_px: int) -> tuple[int, int]:
    """Width and height in pixels of a note box that shows all of ``text``.

    Excel does not grow a note to fit when the file is opened, so the size is
    estimated here, on the generous side.  A long note gets a wider box first;
    past the widest one only the height grows, without a limit, because a cut
    note hides the change it is there to show.
    """
    for width in _NOTE_WIDTHS:
        lines = _wrapped_lines(text, (width - _NOTE_PADDING) / font_px)
        height = _NOTE_PADDING + lines * ceil(_NOTE_LINE_HEIGHT * font_px)
        if height <= _NOTE_TALL:
            break
    return width, height


def _annotate(cell, changes: list[Change], t: Translator) -> None:
    recalculated = all(change.recalculated for change in changes)
    lines = [t("review.recalculated.note" if recalculated else "review.note.title")]
    for change in changes:
        row = common.describe(change, t)
        if row.before or row.after:
            lines.append(t("review.note.line", kind=row.kind,
                           old=row.before, new=row.after))
        elif row.note:
            lines.append(f"{row.kind}: {row.note}")
    text = "\n".join(lines)
    existing = cell.comment
    if existing is not None and existing.text:
        text = existing.text.rstrip() + "\n\n" + text
    cell.comment = Comment(ILLEGAL_CHARACTERS_RE.sub("", text), "TemplateGate")


def _fit_comments(wb) -> None:
    """Size every note, the workbook's own too: loading drops their sizes."""
    font_px = _note_font_px(wb)
    for ws in wb.worksheets:
        for cell in ws._cells.values():
            comment = cell.comment
            if comment is not None:
                comment.width, comment.height = _comment_size(comment.text, font_px)


# --- the list sheet ----------------------------------------------------------

_HEADER_FILL = PatternFill("solid", fgColor="D9D9D9", bgColor="D9D9D9")
_THIN = Side(style="thin", color="A6A6A6")
_GRID = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
# Paler than any mark, so a row worth a look is not taken for a marked cell.
_ATTENTION_FILL = PatternFill("solid", fgColor="FFF2CC", bgColor="FFF2CC")


def _unique_title(wb, title: str) -> str:
    taken = {ws.title for ws in wb.worksheets}
    candidate, n = title[:31], 2
    while candidate in taken:
        suffix = f" ({n})"
        candidate = title[:31 - len(suffix)] + suffix
        n += 1
    return candidate


def _add_list_sheet(wb, baseline, candidate, changes, links, mark, colour, quiet, t):
    """The list, edits first; ``changes`` arrives in that order."""
    ws = wb.create_sheet(_unique_title(wb, t("review.sheet_name")), 0)
    for other in wb.worksheets:
        other.sheet_view.tabSelected = False
    ws.sheet_view.tabSelected = True
    wb.active = 0

    ws.sheet_view.showGridLines = False
    edited = sum(not change.recalculated for change in changes)
    recalculated = len(changes) - edited
    count = (t("review.count_split", edited=edited, recalculated=recalculated,
               count=len(changes)) if recalculated
             else t("review.count_value", count=len(changes)))
    _add_summary(ws, baseline, candidate, count, mark, colour, t)
    _add_facts(ws, changes, t)
    names = _cell_names(wb, changes, links)

    font = common.LIST_FONTS[t.lang]
    header_row = 9
    headers = ("review.col.no", "review.col.location", "review.col.kind",
               "review.col.before", "review.col.after", "review.col.detail")
    for col, key in enumerate(headers, 1):
        cell = ws.cell(row=header_row, column=col, value=t(key))
        cell.font = Font(name=font, size=11, bold=True)
        cell.fill = _HEADER_FILL
        cell.border = _GRID

    if not changes:
        cell = ws.cell(row=header_row + 1, column=1, value=t("review.no_changes"))
        cell.font = Font(name=font, size=11)

    for number, change in enumerate(changes, 1):
        row = header_row + number
        if change.recalculated:
            if number == edited + 1:
                _add_band(ws, row, mark, quiet, font, t)
            row += 1
        described = common.describe(change, t)
        location = change.location
        if number - 1 in names:
            item, column = names[number - 1]
            location += "\n" + t("review.cell_label", item=item, column=column)
        values = (number, location, described.kind, described.before,
                  described.after, described.note)
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=row, column=col)
            _put_text(cell, value)
            cell.font = Font(name=font, size=11)
            cell.border = _GRID
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        if summary.attention(change):
            kind = ws.cell(row=row, column=3)
            kind.fill = _ATTENTION_FILL
            kind.font = Font(name=font, size=11, bold=True)
        link = links.get(number - 1)
        if link is not None:
            title, coord = link
            target = ws.cell(row=row, column=2)
            quoted = "'" + title.replace("'", "''") + "'"
            target.hyperlink = Hyperlink(ref=target.coordinate,
                                         location=f"{quoted}!{coord}")
            target.font = Font(name=font, size=11, color="0563C1",
                               underline="single")

    for col, width in zip("ABCDEF", (5, 26, 14, 22, 22, 40)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def _cell_names(wb, changes, links) -> dict[int, tuple[str, str]]:
    """Change index -> (item, column heading), where the sheet is clear."""
    changed: dict[str, set[str]] = defaultdict(set)
    for index, change in enumerate(changes):
        if index in links and change.attribute in (ATTR_VALUE, ATTR_FORMULA):
            title, coord = links[index]
            changed[title].add(coord)
    sheets: dict[str, SheetLabels] = {}
    names = {}
    for index, (title, coord) in links.items():
        if changes[index].attribute not in summary.SINGLE_CELL:
            continue
        if title not in sheets:
            sheets[title] = SheetLabels(wb[title], changed[title])
        name = sheets[title].label(coord)
        if name is not None:
            names[index] = name
    return names


def _add_facts(ws, changes, t) -> None:
    """Counts by cell on row 8, and what to look at first beside the summary.

    Both sit in cells the summary leaves empty and merge nothing, so the
    fixed layout around them stays as it is.
    """
    font = common.LIST_FONTS[t.lang]
    line = summary.cell_line(changes, t)
    if line:
        ws["A8"] = line
        ws["A8"].font = Font(name=font, size=11, bold=True)
        ws["A8"].alignment = Alignment(vertical="center")
        ws.row_dimensions[8].height = 21
    facts = summary.attention_lines(changes, t)
    if not facts:
        return
    for row, text in enumerate([t("review.attention.title"), *facts], 2):
        cell = ws.cell(row=row, column=6, value=text)
        cell.font = Font(name=font, size=11, bold=row == 2)
        cell.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
        cell.border = _GRID
        if row == 2:
            cell.fill = _ATTENTION_FILL


def _add_band(ws, row, mark, quiet, font, t) -> None:
    """The line that opens the recalculated half, and doubles as its legend."""
    ws.merge_cells(start_row=row, end_row=row, start_column=1, end_column=6)
    for col in range(1, 7):
        cell = ws.cell(row=row, column=col)
        cell.border = _GRID
        if mark == "none":
            cell.fill = _HEADER_FILL
    band = ws.cell(row=row, column=1)
    band.value = t("review.recalculated.band" if mark == "none"
                   else "review.recalculated.band_marked")
    band.font = Font(name=font, size=11, bold=True)
    band.alignment = Alignment(vertical="center", wrap_text=True)
    for col in range(1, 7):
        _mark(ws.cell(row=row, column=col), mark, quiet)
    ws.row_dimensions[row].height = 36


def _add_summary(ws, baseline, candidate, count, mark, colour, t) -> None:
    """The block above the list: title, a small label/value table, a notice.

    Its layout is fixed, whatever the workbook or the number of changes:
    rows 1-7, columns A-F, with the list header always on row 9.  Column F
    beside the table and row 8 below it belong to ``_add_facts``.
    """
    font = common.LIST_FONTS[t.lang]
    ws["A1"] = t("review.title")
    ws.merge_cells("A1:F1")
    ws["A1"].font = Font(name=font, size=16, bold=True)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 36

    before, after = common.describe_files(baseline, candidate, t)
    rows = (("review.label.baseline", before),
            ("review.label.candidate", after),
            ("review.label.count", count),
            ("review.label.compared", common.timestamp()),
            ("review.label.mark", t(f"review.legend.{mark}")))
    for row, (label, value) in enumerate(rows, 2):
        for col in range(1, 6):
            cell = ws.cell(row=row, column=col)
            cell.border = _GRID
            cell.font = Font(name=font, size=11, bold=col <= 2)
            cell.alignment = Alignment(vertical="center", indent=1)
            if col <= 2:
                cell.fill = _HEADER_FILL
        ws.cell(row=row, column=1, value=t(label))
        ws.merge_cells(start_row=row, end_row=row, start_column=1, end_column=2)
        # The mark is shown on one whole cell of its own, next to the words
        # explaining it, so the sample looks like a marked cell in the sheet.
        sampled = label == "review.label.mark" and mark != "none"
        first = 4 if sampled else 3
        shown = ws.cell(row=row, column=first)
        _put_text(shown, value)
        shown.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
        ws.merge_cells(start_row=row, end_row=row, start_column=first, end_column=5)
        if sampled:
            sample = ws.cell(row=row, column=3, value=t("review.legend.sample"))
            sample.alignment = Alignment(horizontal="center", vertical="center")
            _mark(sample, mark, colour)
        # Excel does not fit the height of merged cells by itself, so a file
        # name too long for columns C-E gets the lines it needs.
        wide = sum(2 if east_asian_width(ch) in "WFA" else 1 for ch in value)
        ws.row_dimensions[row].height = 21 * (1 + wide // 44)

    ws["A7"] = t("review.notice.excel")
    ws.merge_cells("A7:F7")
    ws["A7"].font = Font(name=font, size=10, color="595959")
    ws["A7"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[7].height = 36


def _put_text(cell, value) -> None:
    """Write a value that Excel shows as written, never runs as a formula.

    The list quotes formulas ("=SUM(B4:B6)"); openpyxl would store any string
    starting with "=" as a live formula, so those are forced back to text.
    """
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
    cell.value = value
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"
