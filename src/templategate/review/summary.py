"""What a list of changes adds up to: cells touched, and facts to look at.

Nothing here judges an edit.  A formula that is gone may be exactly what was
asked for; the list says that it is gone, and the reader decides.
"""

from __future__ import annotations

from dataclasses import dataclass

from openpyxl.formula.tokenizer import Tokenizer

from ..core.model import (
    ATTR_FORMAT,
    ATTR_FORMULA,
    ATTR_SHEET_STRUCTURE,
    ATTR_VALUE,
    Change,
)
from ..core.selector import normalize

# The attributes reported one cell at a time.  A merge names a range and a
# sheet names no cell at all, so those are counted as changes, not as cells.
SINGLE_CELL = (ATTR_VALUE, ATTR_FORMULA, ATTR_FORMAT)

FORMULA_REMOVED = "formula_removed"
FORMULA_CHANGED = "formula_changed"
ERROR_VALUE = "error_value"
SHEET_REMOVED = "sheet_removed"
# In the order they are shown.
ATTENTION = (FORMULA_REMOVED, FORMULA_CHANGED, ERROR_VALUE, SHEET_REMOVED)

_ERRORS = frozenset(Tokenizer.ERROR_CODES) | {"#SPILL!", "#CALC!"}


@dataclass(frozen=True)
class CellCounts:
    edited: int        # cells with at least one edit
    details: int       # the edits recorded on them
    recalculated: int  # cells where nothing but the result moved
    other: int         # changes that are not about one cell


def _place(location: str) -> tuple[str, str]:
    sheet, _, ref = location.rpartition("!")
    if sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    return normalize(sheet), ref.replace("$", "").upper()


def count_cells(changes: list[Change]) -> CellCounts:
    """One cell can carry several records (its value and its formula, say)."""
    on_cells = [change for change in changes if change.attribute in SINGLE_CELL]
    edits = [change for change in on_cells if not change.recalculated]
    edited = {_place(change.location) for change in edits}
    everything = {_place(change.location) for change in on_cells}
    return CellCounts(edited=len(edited), details=len(edits),
                      recalculated=len(everything - edited),
                      other=len(changes) - len(on_cells))


def attention(change: Change) -> str | None:
    """The fact that makes this record worth a look first, if there is one."""
    old, new = change.old, change.new
    if change.attribute == ATTR_FORMULA and old:
        return FORMULA_CHANGED if new else FORMULA_REMOVED
    if change.attribute == ATTR_VALUE and _is_error(new) and not _is_error(old):
        return ERROR_VALUE
    if change.attribute == ATTR_SHEET_STRUCTURE and old == "present" and new is None:
        return SHEET_REMOVED
    return None


def _is_error(value) -> bool:
    return isinstance(value, str) and value in _ERRORS


def cell_line(changes: list[Change], t) -> str:
    """The counts as one line; empty when no single cell changed."""
    counts = count_cells(changes)
    parts = []
    if counts.edited:
        parts.append(t("review.cells.edited", cells=counts.edited, details=counts.details))
    if counts.recalculated:
        parts.append(t("review.cells.recalculated", cells=counts.recalculated))
    if parts and counts.other:
        parts.append(t("review.cells.other", count=counts.other))
    return t("detail.join_clauses").join(parts)


def attention_lines(changes: list[Change], t) -> list[str]:
    """One line per kind of fact, counting each cell or sheet once."""
    found: dict[str, set] = {}
    for change in changes:
        fact = attention(change)
        if fact:
            found.setdefault(fact, set()).add(_place(change.location))
    return [t(f"review.attention.{fact}", count=len(found[fact]))
            for fact in ATTENTION if fact in found]
