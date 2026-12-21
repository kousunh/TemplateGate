"""What the Excel change list tells the person reading it.

Three things beyond the raw records: how many cells they amount to, what the
sheet itself calls each cell, and which facts deserve a look first.
"""

from __future__ import annotations

import hashlib

import pytest
from openpyxl import Workbook, load_workbook

from templategate import review_copy
from templategate.core.model import Change

from test_review import _with_cached_results

HEAD = ("管路", "数量", "単価", "金額")


def _sheet(path, rows, *, title="見積", edits=None, prepare=None):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    for number, row in enumerate(rows, 1):
        for col, value in enumerate(row, 1):
            if value is not None:
                ws.cell(row=number, column=col, value=value)
    if prepare:
        prepare(ws)
    for coord, value in (edits or {}).items():
        ws[coord] = value
    wb.save(path)
    return path


ESTIMATE = [("見積書",), (), HEAD,
            ("管路A", 100, 500, "=B4*C4"),
            ("管路B", 80, 600, "=B5*C5"),
            ("合計", None, None, "=SUM(D4:D5)")]


def _review(tmp_path, rows, edits, *, lang="ja", mark="fill", prepare=None):
    base = _sheet(tmp_path / "a.xlsx", rows, prepare=prepare)
    cand = _sheet(tmp_path / "b.xlsx", rows, edits=edits, prepare=prepare)
    before = [hashlib.sha256(p.read_bytes()).hexdigest() for p in (base, cand)]
    result = review_copy(base, cand, tmp_path / "out.xlsx", lang=lang, mark=mark)
    assert [hashlib.sha256(p.read_bytes()).hexdigest() for p in (base, cand)] == before
    return load_workbook(result.path).worksheets[0]


def _locations(ws):
    return [c.value for c in ws["B"][9:] if c.value]


# --- how many cells ----------------------------------------------------------

@pytest.mark.parametrize("lang, records, cells", [
    ("ja", "3 件", "修正されたセル 2 個（明細 3 件）"),
    ("en", "3", "Edited cells: 2 (list entries: 3)"),
])
def test_count_cells_apart_from_records(tmp_path, lang, records, cells):
    ws = _review(tmp_path, ESTIMATE, {"B4": 120, "D5": 48000}, lang=lang)
    assert ws["C4"].value == records
    assert ws["A8"].value == cells
    assert ws["A9"].value == "No." and ws.freeze_panes == "A10"


def test_count_recalculated_cells_on_their_own(tmp_path):
    rows = [("=SUM(A2:A3)",), (1,), (2,)]
    base = _with_cached_results(_sheet(tmp_path / "a.xlsx", rows),
                                {"A1": "SUM(A2:A3)"}, {"A1": "3"})
    cand = _with_cached_results(_sheet(tmp_path / "b.xlsx", rows, edits={"A2": 5}),
                                {"A1": "SUM(A2:A3)"}, {"A1": "7"})
    ws = load_workbook(review_copy(base, cand, lang="ja").path).worksheets[0]
    assert ws["A8"].value == "修正されたセル 1 個（明細 1 件）、再計算だけのセル 1 個"


def test_count_keeps_other_changes_apart():
    from templategate.review.summary import count_cells

    counts = count_cells([
        Change("S!A1", "value", 1, 2, recalculated=True),
        Change("S!A1", "format", {}, {}),          # edited too: not "only" recalculated
        Change("'S'!B1", "value", 1, 2),
        Change("S!B1", "formula", None, "=A1"),     # the same cell again
        Change("T!B1", "value", 1, 2),
        Change("S!C1:D1", "merge", None, "C1:D1"),
        Change("sheet:Old", "sheet_structure", "present", None),
    ])
    assert (counts.edited, counts.details, counts.recalculated, counts.other) == (3, 4, 0, 2)


def test_no_cell_line_without_changes(tmp_path):
    assert _review(tmp_path, ESTIMATE, {})["A8"].value is None


# --- what the sheet calls a cell ---------------------------------------------

@pytest.mark.parametrize("lang", ["ja", "en"])
def test_label_under_the_address(tmp_path, lang):
    ws = _review(tmp_path, ESTIMATE, {"B4": 120, "D5": 48000}, lang=lang)
    assert _locations(ws) == ["見積!B4\n管路A / 数量"] + ["見積!D5\n管路B / 金額"] * 2
    assert ws["B10"].hyperlink.location == "'見積'!B4"
    assert ws["B10"].alignment.wrap_text


def test_label_in_a_two_column_list_with_a_known_heading(tmp_path):
    rows = [("Item", "Qty"), ("Pipe A", 1), ("Pipe B", 2)]
    assert _locations(_review(tmp_path, rows, {"B3": 5})) == ["見積!B3\nPipe B / Qty"]


def _merge(ref):
    return lambda ws: ws.merge_cells(ref)


@pytest.mark.parametrize("rows, edit, prepare", [
    # A form: the row above is another field, not a heading.
    ([("件名", "配水管工事"), ("金額", 100), ("数量", 3)], "B2", None),
    ([("件名", "工事A", "担当", "山田"), ("金額", 100, "税", 10), ("計", 1, "他", 2)], "B2", None),
    ([("品名", "ポンプ"), ("数量", 3), ("単価", 5)], "B2", None),
    ([("Item", "Widget"), ("Qty", 3), ("Price", 5)], "B2", None),
    # The same item, or the same heading, twice.
    ([HEAD, ("管路A", 1, 2, 3), ("管路A", 4, 5, 6)], "B2", None),
    ([("管路", "数量", "数量"), ("管路A", 1, 2), ("管路B", 4, 5)], "B2", None),
    # Two heading rows; no heading; numbers as headings.
    ([HEAD, ("名称", "昼", "夜", "計"), ("管路A", 1, 2, 3), ("管路B", 1, 2, 3)], "B3", None),
    ([("管路A", 1, 2), ("管路B", 3, 4)], "B2", None),
    ([("管路", 2024, 2025), ("管路A", 1, 2), ("管路B", 3, 4)], "B2", None),
    # The item is left out, or the table is a different one beside it.
    ([HEAD, ("管路A", 1, 2, 3), (None, 4, 5, 6)], "B3", None),
    ([("管路", "数量", "単価", None, "数", "額"), ("管路A", 1, 2, None, 3, 4),
      ("管路B", 1, 2, None, 3, 4)], "F2", None),
    # A blank row ends the table; merged headings span more than one column.
    ([HEAD, ("管路A", 1, 2, 3), (), ("管路B", 4, 5, 6)], "B4", None),
    ([("管路", "数量", None, "金額"), ("管路A", 1, 2, 3), ("管路B", 4, 5, 6)], "B2",
     _merge("B1:C1")),
    ([HEAD, ("管路A", 1, 2, 3), (None, 4, 5, 6)], "B2", _merge("A2:A3")),
])
def test_no_label_when_the_sheet_is_ambiguous(tmp_path, rows, edit, prepare):
    ws = _review(tmp_path, rows, {edit: 999}, prepare=prepare)
    assert _locations(ws) == [f"見積!{edit}"]


@pytest.mark.parametrize("edits", [{"A4": "管路Z", "B4": 7}, {"B3": "本数", "B4": 7}])
def test_no_label_from_a_heading_that_changed_too(tmp_path, edits):
    """Before and after would belong to differently named things."""
    assert "見積!B4" in _locations(_review(tmp_path, ESTIMATE, edits))


def test_labels_do_not_rescan_a_long_table_for_every_cell():
    from templategate.review.labels import SheetLabels

    wb = Workbook()
    ws = wb.active
    ws.append(HEAD)
    for n in range(3000):
        ws.append((f"管路{n}", n, n, n))
    cells = dict(ws._cells)

    class Counting(dict):
        reads = 0

        def values(self):
            Counting.reads += 1
            return super().values()

    ws._cells = Counting(cells)
    labels = SheetLabels(ws, set())
    assert labels.label("B3001") == ("管路2999", "数量")
    assert all(labels.label(f"C{row}") for row in range(2, 3002))
    assert Counting.reads == 1 and len(ws._cells) == len(cells)


# --- facts to look at --------------------------------------------------------

@pytest.mark.parametrize("lang, title, fact", [
    ("ja", "目を通したい点（一覧では薄い黄色）", "数式がなくなったセル: 1 個"),
    ("en", "Worth a look (light yellow in the list)", "Cells that lost their formula: 1"),
])
@pytest.mark.parametrize("mark", ["fill", "none"])
def test_a_removed_formula_stands_out(tmp_path, lang, title, fact, mark):
    ws = _review(tmp_path, ESTIMATE, {"B4": 120, "D5": 48000}, lang=lang, mark=mark)
    assert [ws[f"F{row}"].value for row in range(2, 7)] == [title, fact, None, None, None]
    shaded = [row for row in range(10, 13) if ws[f"C{row}"].fill.fill_type]
    # Only the formula record: the quantity and the value record are plain.
    assert [ws[f"D{row}"].value for row in shaded] == ["=B5*C5"]
    assert ws[f"C{shaded[0]}"].fill.fgColor.rgb == ws["F2"].fill.fgColor.rgb
    assert ws[f"C{shaded[0]}"].font.bold


def test_plain_edits_raise_nothing(tmp_path):
    ws = _review(tmp_path, ESTIMATE, {"B4": 120})
    assert all(ws[f"F{row}"].value is None for row in range(2, 7))
    assert ws["C10"].fill.fill_type is None


def test_attention_facts():
    from templategate.review.summary import attention

    def fact(*args, **kw):
        return attention(Change(*args, **kw))

    assert fact("S!A1", "formula", "=B1", None) == "formula_removed"
    assert fact("S!A1", "formula", "=B1", "=B2") == "formula_changed"
    assert fact("S!A1", "formula", None, "=B2") is None
    assert fact("S!A1", "value", 3, "#REF!", recalculated=True) == "error_value"
    assert fact("S!A1", "value", "#N/A", "#REF!") is None  # it was an error already
    assert fact("S!A1", "value", 3, "#1") is None
    assert fact("sheet:Old", "sheet_structure", "present", None) == "sheet_removed"
    assert fact("sheet:Old", "sheet_structure", "present", "New") is None
