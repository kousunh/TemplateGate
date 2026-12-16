"""A stale merge is visible even when the policy allows every value edit."""

import pytest
from openpyxl import Workbook, load_workbook

from templategate import check, diff
from templategate.core.messages import Translator
from templategate.core.policy import parse_policy


def _pair(tmp_path, edit, repeated=False, merge="B8:D8"):
    base, cand = tmp_path / "base.xlsx", tmp_path / "cand.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan"
    for row in range(1, 21):
        ws.append([f"item-{0 if repeated else row}-{col}" for col in range(10)])
    ws.merge_cells(merge)
    wb.save(base)
    wb = load_workbook(base)
    edit(wb.active)
    wb.save(cand)
    return base, cand


@pytest.mark.parametrize("edit,expected", [
    (lambda s: s.insert_rows(5), "B9:D9"),
    (lambda s: s.delete_rows(5, 2), "B6:D6"),
    (lambda s: s.move_range("A6:F15", rows=3), "B11:D11"),
    (lambda s: s.move_range("A6:F15", rows=2, cols=3), "E10:G10"),
    (lambda s: s.insert_cols(2, 4), "F8:H8"),
    (lambda s: s.insert_cols(2), "C8:E8"),
    (lambda s: s.delete_cols(1), "A8:C8"),
])
def test_stale_merge_blocks_value_only_policy(tmp_path, edit, expected):
    base, cand = _pair(tmp_path, edit)
    policy = parse_policy({"version": 1, "allow": [
        {"selector": "Plan!A1:Z50", "attributes": ["value"]}]})
    result = check(base, cand, policy)
    assert [v.change.location for v in result.violations] == ["Plan!" + expected]
    change = result.violations[0].change
    assert change.attribute == "merge"
    assert "B8:D8" in change.detail
    assert "結合" in change.detail.render(Translator("ja"))


def _insert_with_merge(sheet):
    sheet.unmerge_cells("B8:D8")
    sheet.insert_rows(5)
    sheet.merge_cells("B9:D9")


@pytest.mark.parametrize("edit,repeated,count", [
    (lambda s: s.cell(8, 2, "new label"), False, 0),
    (lambda s: s.move_range("A7:J9", rows=3), False, 0),
    (lambda s: s.insert_rows(5), True, 0),
    (lambda s: s.move_range("E5:J15", rows=3), False, 0),
    (_insert_with_merge, False, 2),
    (lambda s: s.unmerge_cells("B8:D8"), False, 1),
])
def test_no_extra_merge_reports(tmp_path, edit, repeated, count):
    changes = diff(*_pair(tmp_path, edit, repeated))
    merges = [change for change in changes if change.attribute == "merge"]
    assert len(merges) == count
    assert all(change.detail.key in ("detail.merged", "detail.unmerged") for change in merges)


def test_vertical_merge_hides_its_moved_anchor(tmp_path):
    pair = _pair(tmp_path, lambda s: s.insert_rows(5), merge="B8:B10")
    assert [c.location for c in diff(*pair) if c.attribute == "merge"] == ["Plan!B9:B11"]


def test_rewriting_sequences_in_place_is_not_a_move(tmp_path):
    def rewrite(sheet):
        for row in range(5, 15):
            for col in (1, 2, 5, 6):
                sheet.cell(row, col).value = f"item-{row - 1}-{col - 1}"

    assert not any(c.attribute == "merge" for c in diff(*_pair(tmp_path, rewrite)))


def _estimate(tmp_path, edit, repeated=False):
    base, cand = tmp_path / "estimate.xlsx", tmp_path / "edited.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan"
    for r in range(7, 19):
        ws.cell(r, 1, "item" if repeated else f"item {r}")
        ws.merge_cells(f"A{r}:B{r}")
        ws.cell(r, 3, 1)
        ws.cell(r, 4, "box")
        ws.cell(r, 5, r if repeated else r % 3)
        ws.cell(r, 6, f"=C{r}*E{r}")
    ws["A20"], ws["B20"] = "Notes", "None"
    ws.merge_cells("B20:F20")
    wb.save(base)
    edit(ws)
    wb.save(cand)
    return {c.location for c in diff(base, cand) if c.attribute == "merge"}


@pytest.mark.parametrize("edit,expected", [
    (lambda s: s.delete_rows(9), {"Plan!B19:F19"}),
    (lambda s: s.insert_rows(5), {"Plan!A19:B19", "Plan!B21:F21"}),
    (lambda s: s.insert_rows(17), {"Plan!A19:B19", "Plan!B21:F21"}),
    (lambda s: s.move_range("A7:F18", rows=2), {"Plan!A19:B19", "Plan!A20:B20"}),
])
def test_estimate_with_blank_line_and_distant_columns(tmp_path, edit, expected):
    assert _estimate(tmp_path, edit) == expected


def test_repeated_label_with_two_independent_witnesses(tmp_path):
    assert _estimate(tmp_path, lambda s: s.insert_rows(10), repeated=True) == {
        "Plan!A19:B19", "Plan!B21:F21"}


def test_only_item_names_shift(tmp_path):
    def shift_names(ws):
        for r in range(18, 7, -1):
            ws.cell(r, 1).value = ws.cell(r - 1, 1).value
        ws["A7"] = "new"

    assert not _estimate(tmp_path, shift_names)


@pytest.mark.parametrize("order", [
    [100, *range(1, 100)], list(range(100, 0, -1)), [*range(51, 101), *range(1, 51)],
])
def test_reordering_rows_does_not_imply_missing_merges(tmp_path, order):
    def save(name, rows):
        wb = Workbook()
        ws = wb.active
        for r, item in enumerate(rows, 1):
            # A blank column makes shifted labels look like lost merges.
            ws.append([f"item-{item}", None, f"code-{item}", item])
            if r % 3 == 0:
                ws.merge_cells(f"A{r}:B{r}")
        wb.save(tmp_path / name)
        return tmp_path / name

    pair = save("base.xlsx", range(1, 101)), save("sorted.xlsx", order)
    assert not any(c.attribute == "merge" for c in diff(*pair))
