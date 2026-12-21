"""Word review copy: what the marks do not show comes first, numbers are named."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from docx import Document

from templategate import review_copy
from templategate.core.messages import Translator
from templategate.review import common


def _digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _document(path: Path, paragraphs) -> Path:
    doc = Document()
    for text, bold in paragraphs:
        doc.add_paragraph().add_run(text).bold = bold or None
    doc.save(path)
    return path


@pytest.fixture()
def pair(tmp_path):
    """One reworded paragraph (marked in the text) and one made bold (not)."""
    base = _document(tmp_path / "terms.docx", [
        ("Payment is due within 30 days.", False),
        ("The supplier keeps records.", False),
        ("Closing line.", False),
    ])
    cand = _document(tmp_path / "terms.edited.docx", [
        ("Payment is due within 45 days.", False),
        ("The supplier keeps records.", True),
        ("Closing line.", False),
    ])
    return base, cand


def _list_rows(path: Path) -> list[list[str]]:
    table = Document(str(path)).tables[1]
    rows = []
    for row in table.rows[1:]:
        cells = []
        for cell in row.cells:  # a merged band repeats its one cell
            if not cells or cell._tc is not row.cells[len(cells) - 1]._tc:
                cells.append(cell.text)
        rows.append(cells)
    return rows


def _summary(path: Path) -> dict[str, str]:
    return {row.cells[0].text: row.cells[1].text
            for row in Document(str(path)).tables[0].rows}


BANDS = {
    "en": ("No mark confirmed in the text", "Marked in the text"),
    "ja": ("本文の印を確認できていない変更", "本文に印がある変更"),
}


@pytest.mark.parametrize("lang", ["en", "ja"])
def test_word_list_puts_changes_the_marks_do_not_show_first(pair, lang):
    base, cand = pair
    before = _digest(base), _digest(cand)
    result = review_copy(base, cand, lang=lang)
    assert (_digest(base), _digest(cand)) == before

    rows = _list_rows(result.path)
    unmarked, marked = BANDS[lang]
    assert len(rows[0]) == 1 and rows[0][0].startswith(unmarked)
    band = next(i for i, row in enumerate(rows) if len(row) == 1 and i > 0)
    assert rows[band][0].startswith(marked)
    t = Translator(lang)
    first, second = rows[1:band], rows[band + 1:]
    assert first and second
    assert all(row[2] != t("review.attr.text") for row in first)
    assert all(row[2] == t("review.attr.text") for row in second)
    # Numbered in the order shown, every change listed once.
    assert [row[0] for row in first + second] == [
        str(n) for n in range(1, len(result.changes) + 1)]


@pytest.mark.parametrize("lang, expected", [
    ("en", "2 (1 with no mark confirmed in the text, 1 marked in the text)"),
    ("ja", "2 件（本文の印を確認できていない変更 1 件、本文に印がある変更 1 件）"),
])
def test_word_summary_counts_what_the_marks_do_not_show(pair, lang, expected):
    base, cand = pair
    result = review_copy(base, cand, lang=lang)
    assert _summary(result.path)[Translator(lang)("review.label.count")] == expected


def test_word_list_is_not_split_when_nothing_is_marked(pair):
    base, cand = pair
    result = review_copy(base, cand, mark="none")
    rows = _list_rows(result.path)
    assert all(len(row) == 6 for row in rows)
    assert [row[0] for row in rows] == ["1", "2"]
    assert _summary(result.path)["Changes"] == "2"


def test_word_list_has_no_band_when_every_change_is_marked(tmp_path):
    base = _document(tmp_path / "a.docx", [("Due in 30 days.", False)])
    cand = _document(tmp_path / "b.docx", [("Due in 45 days.", False)])
    result = review_copy(base, cand)
    assert all(len(row) == 6 for row in _list_rows(result.path))
    assert _summary(result.path)["Changes"] == "1"


@pytest.mark.parametrize("lang, note", [
    ("en", "Numbers differ: 30 -> 45"),
    ("ja", "数字の違い: 30 → 45"),
])
def test_word_list_names_the_numbers_that_differ(pair, lang, note):
    base, cand = pair
    result = review_copy(base, cand, lang=lang)
    text_rows = [row for row in _list_rows(result.path)
                 if len(row) == 6 and row[2] == Translator(lang)("review.attr.text")]
    assert [row[5] for row in text_rows] == [note]


def test_number_flag_reports_only_numbers_that_differ():
    t = Translator("en")
    assert common.number_flag("Pay 30 by 2026-04-01.", "Pay 30 by 2026-05-01.", t) \
        == "Numbers differ: 04 -> 05"
    assert common.number_flag("Fee: 1,200.50 yen", "Fee: 1,300.50 yen", t) \
        == "Numbers differ: 1,200.50 -> 1,300.50"
    assert common.number_flag("３０日以内", "45日以内", t) == "Numbers differ: 30 -> 45"
    assert common.number_flag("See clause 4.", "See clause 4 below.", t) == ""
    assert common.number_flag("Within 30 days.", None, t) == "Numbers removed: 30"
    assert common.number_flag(None, "Within 30 days.", t) == "Numbers added: 30"
    assert common.number_flag("No limit.", "Limit of 5.", t) == "Numbers added: 5"
    assert common.number_flag({"a": 1}, {"a": 2}, t) == ""
    many = common.number_flag("", " ".join(str(n) for n in range(10, 30)), t)
    assert many.endswith("…") and many.count(",") == 7


def test_number_flag_keeps_an_existing_note(tmp_path):
    base = _document(tmp_path / "a.docx", [("Keep.", False), ("Fee 100.", False)])
    cand = _document(tmp_path / "b.docx", [("Keep.", False)])
    result = review_copy(base, cand)
    notes = [row[5] for row in _list_rows(result.path) if len(row) == 6]
    assert len(notes) == 1
    assert "removed" in notes[0] and notes[0].endswith("Numbers removed: 100")


# --- "marked in the text" is only said of a mark that was actually made ------

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _marked_group(path: Path) -> list[list[str]]:
    """The rows under "Marked in the text"; none when that band is absent."""
    rows = _list_rows(path)
    for index, row in enumerate(rows):
        if len(row) == 1 and row[0].startswith(BANDS["en"][1]):
            return rows[index + 1:]
    return [] if any(len(row) == 1 for row in rows) else rows


def _mark_count(path: Path) -> int:
    body = Document(str(path)).element.body
    return sum(1 for r in body.iter(W + "r")
               if r.find(f"{W}rPr/{W}highlight") is not None
               and "".join(t.text or "" for t in r.iter(W + "t")))


def _equation(path: Path, value: str) -> Path:
    from docx.oxml import parse_xml
    doc = Document()
    doc.add_paragraph("Lead-in.")
    doc.add_paragraph()._p.append(parse_xml(
        f'<m:oMath xmlns:m="{M}"><m:r><m:t>x={value}</m:t></m:r></m:oMath>'))
    doc.save(path)
    return path


def test_a_changed_equation_is_not_called_marked(tmp_path):
    base = _equation(tmp_path / "a.docx", "30")
    cand = _equation(tmp_path / "b.docx", "45")
    result = review_copy(base, cand)
    assert result.changes
    assert _mark_count(result.path) == 0
    assert _marked_group(result.path) == []
    assert _list_rows(result.path)[0][0].startswith(BANDS["en"][0])
    assert _summary(result.path)["Changes"].endswith(
        "with no mark confirmed in the text, 0 marked in the text)")


def test_an_added_empty_paragraph_is_not_called_marked(tmp_path):
    base = _document(tmp_path / "a.docx", [("One.", False), ("Two.", False)])
    cand = _document(tmp_path / "b.docx", [("One.", False), ("", False), ("Two.", False)])
    result = review_copy(base, cand)
    assert result.changes
    assert _mark_count(result.path) == 0
    assert _marked_group(result.path) == []


def test_an_added_table_is_not_called_unmarked(tmp_path):
    base = _document(tmp_path / "a.docx", [("One.", False)])
    doc = Document()
    doc.add_paragraph("One.")
    doc.add_table(rows=1, cols=2).cell(0, 0).text = "New cell"
    doc.save(tmp_path / "b.docx")
    result = review_copy(base, tmp_path / "b.docx")
    text = "\n".join(cell for row in _list_rows(result.path) for cell in row)
    assert "Not marked" not in text and "not marked" not in text
    assert "not marked" not in _summary(result.path)["Changes"]


def test_every_row_called_marked_has_its_words_marked(tmp_path):
    base = _document(tmp_path / "a.docx", [
        ("Alpha stays.", False), ("Fee is 100 yen.", False), ("Going away.", False)])
    cand = _document(tmp_path / "b.docx", [
        ("Alpha stays.", False), ("Fee is 120 yen.", False), ("Brand new.", True)])
    result = review_copy(base, cand)
    body = Document(str(result.path)).element.body
    marked = "".join(t.text or "" for r in body.iter(W + "r")
                     if r.find(f"{W}rPr/{W}highlight") is not None
                     for t in r.iter(W + "t"))
    rows = _marked_group(result.path)
    assert rows
    for row in rows:
        assert row[2] == "text"
        assert any(word and word in marked for word in (row[3], row[4], "120"))
