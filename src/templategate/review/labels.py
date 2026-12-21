"""What a sheet itself calls a cell: "管路A / 数量" for B4.

A wrong name is worse than none, because the reader would check the wrong
line of the estimate.  So a cell is named only when the sheet leaves one
reading: a single heading row, one heading above the cell, one item to its
left, neither repeated.  Everything else keeps its bare address.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass

from openpyxl.cell.rich_text import CellRichText
from openpyxl.utils.cell import coordinate_to_tuple

# Longer text is a sentence, not a name.
_MAX_LABEL = 40

# Headings that can only stand over a column of figures.  A form ("品名 |
# ポンプ" above "数量 | 3") has the same shape as a two-column list; what tells
# them apart is that no form gives "数量" as the answer to "品名".
_FIGURE_HEADINGS = frozenset({
    "数量", "単価", "金額", "合計", "小計", "延長", "個数", "本数", "人数",
    "qty", "quantity", "amount", "price", "unit price", "total", "subtotal",
})


@dataclass(frozen=True)
class _Cell:
    text: str | None  # None for numbers, dates, formulas and errors


@dataclass
class _Table:
    header: int
    left: int
    right: int
    end: int           # first row past the part this heading row is sure about
    headings: Counter
    items: dict[int, Counter]
    figures: bool      # two rows with figures side by side: a table, not a form


class SheetLabels:
    """Names for the cells of one worksheet, reading the sheet only once.

    ``changed`` holds the coordinates whose content was edited.  Those are
    never used as names: before the edit the same cell said something else.
    """

    def __init__(self, ws, changed: set[str]) -> None:
        self._merged = list(ws.merged_cells.ranges)
        self._changed = {coordinate_to_tuple(coord) for coord in changed}
        self._rows: dict[int, dict[int, _Cell]] = defaultdict(dict)
        for cell in ws._cells.values():
            read = _read(cell)
            if read is not None:
                self._rows[cell.row][cell.column] = read
        self._blocks: dict[int, range] = {}
        start = previous = None
        for row in sorted(self._rows):
            if previous is None or row != previous + 1:
                self._close(start, previous)
                start = row
            previous = row
        self._close(start, previous)
        self._tables: dict[tuple[int, int, int], _Table] = {}

    def _close(self, start, last) -> None:
        if start is not None:
            block = range(start, last + 1)
            self._blocks.update((row, block) for row in block)

    def label(self, coord: str) -> tuple[str, str] | None:
        """(item, column heading), or None when the sheet is not clear."""
        row, col = coordinate_to_tuple(coord)
        block = self._blocks.get(row)
        table = self._table(block, col) if block else None
        if table is None or not table.header < row < table.end:
            return None
        heading = self._text(table.header, col)
        item_col = self._item_column(table, row)
        if heading is None or item_col is None or item_col >= col:
            return None
        item = self._text(row, item_col)
        if (table.headings[heading] != 1 or table.items[item_col][item] != 1
                or not (table.figures or heading.lower() in _FIGURE_HEADINGS)):
            return None
        if any(self._unusable(*place) for place in ((table.header, col), (row, item_col))):
            return None
        if max(len(item), len(heading)) > _MAX_LABEL:
            return None
        return item, heading

    # --- reading the sheet ---------------------------------------------------

    def _text(self, row: int, col: int) -> str | None:
        cell = self._rows[row].get(col)
        return cell.text if cell else None

    def _unusable(self, row: int, col: int) -> bool:
        return (row, col) in self._changed or any(
            r.min_row <= row <= r.max_row and r.min_col <= col <= r.max_col
            for r in self._merged)

    def _table(self, block: range, col: int) -> _Table | None:
        """The table around a column: its first all-text row is the heading."""
        for row in block:
            if self._text(row, col) is None:
                continue
            cells = self._rows[row]
            left = right = col
            while left - 1 in cells:
                left -= 1
            while right + 1 in cells:
                right += 1
            if left == right:
                continue  # a title or a note on its own
            if any(cells[c].text is None for c in range(left, right + 1)):
                return None  # data already, with no heading over it
            key = (row, left, right)
            if key not in self._tables:
                self._tables[key] = self._measure(block, *key)
            return self._tables[key]
        return None

    def _measure(self, block: range, header: int, left: int, right: int) -> _Table:
        columns = range(left, right + 1)
        items: dict[int, Counter] = {col: Counter() for col in columns}
        end, side_by_side = block.stop, 0
        for row in range(header + 1, block.stop):
            cells = self._rows[row]
            filled = [cells[c] for c in columns if c in cells]
            if len(filled) > 1 and all(cell.text is not None for cell in filled):
                # Another heading row, or data that looks like one.
                end = min(end, row)
            for col in columns:
                if col in cells and cells[col].text is not None:
                    items[col][cells[col].text] += 1
            if row < end and any(
                    c in cells and c + 1 in cells
                    and cells[c].text is None and cells[c + 1].text is None
                    for c in range(left, right)):
                side_by_side += 1
        return _Table(header, left, right, end,
                      Counter(self._rows[header][c].text for c in columns),
                      items, side_by_side >= 2)

    def _item_column(self, table: _Table, row: int) -> int | None:
        """The row's first text, past at most a running number.

        A gap before it means the item was left out (the line above still
        applies, say), and what follows is a unit or a remark.
        """
        for col in range(table.left, table.right + 1):
            cell = self._rows[row].get(col)
            if cell is None:
                return None
            if cell.text is not None:
                return col
        return None


def _read(cell) -> _Cell | None:
    value = cell.value
    if value is None:
        return None
    if cell.data_type in ("f", "e") or not isinstance(value, (str, CellRichText)):
        return _Cell(None)
    text = " ".join(str(value).split())
    if not text:
        return None
    try:
        float(text.replace(",", ""))
    except ValueError:
        return _Cell(text)
    return _Cell(None)  # a number typed as text names nothing
