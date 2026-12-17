"""Review copies: the candidate again, with its changes marked."""

from __future__ import annotations

import hashlib
import os
import re
from datetime import datetime
from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill

from templategate import review_copy
from templategate.cli import main
from templategate.review import default_output
from templategate.review.excel import split_location
from templategate.review.tokens import text_ops, tokenize
from templategate.review.word import body_paragraphs, paragraph_text

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


# --- tokens ------------------------------------------------------------------

def test_tokens_split_words_and_every_japanese_character():
    assert tokenize("total 1750 yen") == ["total", " ", "1750", " ", "yen"]
    assert tokenize("更新方針") == ["更", "新", "方", "針"]


def test_text_ops_mark_only_what_moved():
    ops = text_ops("概要を記載する。", "概要と更新方針を記載する。")
    assert ops == [("insert", 2, 7, "")]
    ops = text_ops("2026年度", "2027年度")
    assert ops == [("delete", 0, 0, "2026"), ("insert", 0, 4, "")]


def test_split_location_handles_quoted_sheet_names():
    assert split_location("計画表!B4") == ("計画表", "B4")
    assert split_location("'Q1!Q4'!A1") == ("Q1!Q4", "A1")
    assert split_location("'It''s'!C3") == ("It's", "C3")
    assert split_location("sheet:Old") is None
    assert split_location("name:Total") is None


# --- Excel -------------------------------------------------------------------

def _workbook(path: Path, values: dict, *, fill=None, red=None, note=None,
              title="Plan") -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = title
    for coord, value in values.items():
        ws[coord] = value
    for coord in fill or ():
        ws[coord].fill = PatternFill("solid", fgColor="FFC7CE")
    for coord in red or ():
        ws[coord].font = Font(color="FF0000")
    if note:
        ws[note[0]].comment = Comment(note[1], "someone")
    wb.save(path)
    return path


@pytest.fixture()
def excel_pair(tmp_path):
    base = _workbook(tmp_path / "plan.xlsx",
                     {"A1": "Item", "B1": "Qty", "B2": 100, "B3": 250,
                      "B4": "=SUM(B2:B3)"})
    cand = _workbook(tmp_path / "plan.edited.xlsx",
                     {"A1": "Item", "B1": "Qty", "B2": 120, "B3": 250,
                      "B4": 370})
    return base, cand


def test_excel_review_marks_changed_cells_only(excel_pair):
    base, cand = excel_pair
    before = _digest(base), _digest(cand)
    result = review_copy(base, cand)
    assert (_digest(base), _digest(cand)) == before
    assert result.path == cand.with_name("plan.edited_changes.xlsx")

    wb = load_workbook(result.path)
    ws = wb["Plan"]
    assert ws["B2"].fill.fgColor.rgb.endswith("FFC7CE")
    assert ws["B4"].fill.fgColor.rgb.endswith("FFC7CE")
    assert ws["B3"].fill.fill_type is None
    assert "100 -> 120" in ws["B2"].comment.text
    assert "=SUM(B2:B3)" in ws["B4"].comment.text
    assert ws["B3"].comment is None


def test_excel_review_list_sheet_comes_first_with_links(excel_pair):
    base, cand = excel_pair
    result = review_copy(base, cand, lang="ja")
    assert result.path.name == "plan.edited_修正点.xlsx"
    wb = load_workbook(result.path)
    assert wb.sheetnames[0] == "修正点一覧"
    assert wb.active.title == "修正点一覧"
    ws = wb["修正点一覧"]
    rows = [[c.value for c in row] for row in ws.iter_rows(min_row=9)]
    locations = [row[1] for row in rows]
    assert "Plan!B2" in locations and "Plan!B4" in locations
    link = next(c for c in ws["B"] if c.value == "Plan!B2").hyperlink
    assert link.location == "'Plan'!B2"
    # A quoted formula stays text in the list instead of being recalculated.
    formula_cell = next(c for row in ws.iter_rows(min_row=9) for c in row
                        if c.value == "=SUM(B2:B3)")
    assert formula_cell.data_type == "s"


def _with_cached_results(path: Path, formulas: dict, results: dict) -> Path:
    """openpyxl writes formulas without answers; put Excel's answers in."""
    import zipfile
    parts = {}
    with zipfile.ZipFile(path) as source:
        for name in source.namelist():
            parts[name] = source.read(name)
    sheet = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
    for coord, formula in formulas.items():
        sheet, done = re.subn(
            rf'(<c r="{coord}"[^>]*>)<f>{re.escape(formula)}</f><v\s*/>(</c>)|'
            rf'(<c r="{coord}"[^>]*>)<f>{re.escape(formula)}</f><v></v>(</c>)',
            lambda m: f"{m[1] or m[3]}<f>{formula}</f><v>{results[coord]}</v></c>", sheet)
        assert done == 1, sheet
    parts["xl/worksheets/sheet1.xml"] = sheet.encode("utf-8")
    with zipfile.ZipFile(path, "w") as target:
        for name, data in parts.items():
            target.writestr(name, data)
    return path


@pytest.fixture()
def recalculated_pair(tmp_path):
    """A1 is a total above the edited cell, C1 a formula somebody overwrote."""
    total = {"A1": "SUM(A2:A3)"}
    base = _with_cached_results(
        _workbook(tmp_path / "a.xlsx", {"A1": "=SUM(A2:A3)", "A2": 1.5, "A3": 2, "C1": "=A2"}),
        {**total, "C1": "A2"}, {"A1": "178.40500000000003", "C1": "1.5"})
    cand = _with_cached_results(
        _workbook(tmp_path / "b.xlsx", {"A1": "=SUM(A2:A3)", "A2": 2.5, "A3": 2, "C1": 9}),
        total, {"A1": "178.90500000000003"})
    return base, cand


@pytest.mark.parametrize("mark", ["fill", "font", "border", "none"])
def test_excel_review_lists_edits_before_recalculated_results(recalculated_pair, mark):
    result = review_copy(*recalculated_pair, lang="ja", mark=mark)
    wb = load_workbook(result.path)
    ws = wb.worksheets[0]
    rows = [[c.value for c in row] for row in ws.iter_rows(min_row=10)]
    assert ws["C4"].value == "修正 3 件、再計算 1 件（計 4 件）"
    # The overwritten formula is an edit, both its value and its formula.
    assert [row[1] for row in rows] == ["Plan!A2", "Plan!C1", "Plan!C1", None, "Plan!A1"]
    assert [row[0] for row in rows if row[1]] == [1, 2, 3, 4]
    assert rows[3][0].startswith("再計算で変わった値")
    assert rows[4][3:5] == ["178.405", "178.905"]
    assert ws["B14"].hyperlink.location == "'Plan'!A1"

    plan = wb["Plan"]
    assert "再計算" in plan["A1"].comment.text
    assert "再計算" not in plan["C1"].comment.text
    if mark == "fill":
        edited, moved = (plan[c].fill.fgColor.rgb[-6:] for c in ("A2", "A1"))
        assert edited == plan["C1"].fill.fgColor.rgb[-6:] == result.colour
        assert moved != edited and ws["A13"].fill.fgColor.rgb[-6:] == moved


def test_review_keeps_full_digits_when_they_are_the_difference():
    from templategate.review.common import readable_numbers
    assert readable_numbers(198.35199999999998, 198.4) == ("198.352", "198.4")
    assert readable_numbers(0.1 + 0.2, 0.3) == (0.1 + 0.2, 0.3)
    assert readable_numbers(None, "x") == (None, "x")


def _when(text: str) -> float:
    return datetime.strptime(text, "%Y-%m-%d %H:%M").timestamp()


def test_word_review_states_when_each_file_was_modified(word_pair):
    base, cand = word_pair
    os.utime(base, (_when("2024-03-05 09:07"),) * 2)
    os.utime(cand, (_when("2024-03-06 18:30"),) * 2)
    result = review_copy(base, cand, lang="ja")
    rows = [[c.text for c in row.cells] for row in Document(result.path).tables[0].rows]
    assert rows[0] == ["変更前", f"{base.name}（2024-03-05 09:07 更新）"]
    assert rows[1] == ["変更後", f"{cand.name}（2024-03-06 18:30 更新）"]
    assert rows[3][0] == "比較した日時"
    assert re.fullmatch(r"\d{4}-\d\d-\d\d \d\d:\d\d", rows[3][1])


@pytest.mark.parametrize("baseline_time", ["2024-03-06 18:30", "2024-03-07 08:00"])
def test_file_times_that_say_nothing_are_left_out(word_pair, baseline_time):
    """Same time, or the original "newer": the files were copied, not edited."""
    base, cand = word_pair
    os.utime(base, (_when(baseline_time),) * 2)
    os.utime(cand, (_when("2024-03-06 18:30"),) * 2)
    rows = Document(review_copy(base, cand).path).tables[0].rows
    assert [row.cells[1].text for row in rows][:2] == [base.name, cand.name]


@pytest.mark.parametrize("older, shown", [
    ("base", ("2026-11-01 01:50", "2026-11-01 01:10")),
    ("cand", ("2026-11-01 01:10", "2026-11-01 01:50")),
])
def test_file_times_are_left_out_when_summer_time_ends(word_pair, monkeypatch, older, shown):
    """Local time repeats an hour, so it can contradict the real order."""
    base, cand = word_pair
    os.utime(base, (1000 if older == "base" else 3000,) * 2)
    os.utime(cand, (2000,) * 2)
    times = {base: shown[0], cand: shown[1], None: "2026-11-02 09:00"}
    monkeypatch.setattr("templategate.review.common.timestamp",
                        lambda path=None: times[path])
    rows = Document(review_copy(base, cand).path).tables[0].rows
    assert [row.cells[1].text for row in rows][:2] == [base.name, cand.name]


def test_excel_list_sheet_shows_the_end_of_a_long_file_name(tmp_path):
    base = _workbook(tmp_path / "a.xlsx", {"A1": 1})
    cand = _workbook(tmp_path / ("見積" * 35 + "B.xlsx"), {"A1": 2})
    ws = load_workbook(review_copy(base, cand, tmp_path / "out.xlsx").path).worksheets[0]
    assert ws["C3"].alignment.wrap_text
    assert ws.row_dimensions[3].height >= 2 * ws.row_dimensions[2].height


def test_word_list_page_without_section_properties_or_visible_style(tmp_path):
    """sectPr may be missing, and it must stay last in the body."""
    for name, text in (("a.docx", "old"), ("b.docx", "new")):
        doc = Document()
        doc.styles["Normal"].font.hidden = True
        doc.add_paragraph(text)
        doc.element.body.remove(doc.element.body.sectPr)
        doc.save(tmp_path / name)
    doc = Document(review_copy(tmp_path / "a.docx", tmp_path / "b.docx", mark="none").path)
    assert [n.tag for n in doc.element.body].index(qn("w:sectPr")) == len(doc.element.body) - 1
    assert doc.paragraphs[-1].text == "new"
    assert doc.paragraphs[0].runs[0].font.hidden is False


def test_word_list_page_leaves_the_documents_own_pages_alone(tmp_path):
    """The list is a section in front: no header, and page 1 stays page 1."""
    for name, text in (("a.docx", "old"), ("b.docx", "new")):
        doc = Document()
        doc.sections[0].header.paragraphs[0].text = "Company header"
        doc.add_paragraph(text)
        doc.add_section(WD_SECTION.CONTINUOUS)
        doc.sections[0].start_type = WD_SECTION.CONTINUOUS
        doc.add_paragraph("second section")
        doc.save(tmp_path / name)
    result = review_copy(tmp_path / "a.docx", tmp_path / "b.docx")
    doc = Document(result.path)
    front, first, second = doc.sections
    assert doc.paragraphs[0].text == "TemplateGate review copy"
    assert front.header.is_linked_to_previous  # nothing before it: no header
    assert first.header.paragraphs[0].text == "Company header"
    assert first.start_type == WD_SECTION.NEW_PAGE
    assert first._sectPr.find(qn("w:pgNumType")).get(qn("w:start")) == "1"
    assert second.start_type == WD_SECTION.CONTINUOUS
    assert front.page_width == first.page_width


@pytest.mark.parametrize("lang, font", [("en", "Calibri"), ("ja", "Yu Gothic")])
@pytest.mark.parametrize("mark", ["fill", "font", "border", "none"])
def test_excel_list_sheet_layout_is_fixed(tmp_path, lang, font, mark):
    """Same block, same rows, same font, whatever the workbook looks like."""
    for count in (0, 1, 12):
        # A name starting with "=" must not turn into a formula either.
        base = _workbook(tmp_path / f"=a{count}.xlsx", {f"A{n}": n for n in range(1, 14)})
        wb = load_workbook(base)
        wb._fonts[0].name = "Courier New"
        wb.save(base)
        wb = load_workbook(base)
        for n in range(1, count + 1):
            wb["Plan"][f"A{n}"] = n + 100
        cand = tmp_path / f"b{count}.xlsx"
        wb.save(cand)
        os.utime(base, (_when("2024-03-05 09:07"),) * 2)
        os.utime(cand, (_when("2024-03-06 18:30"),) * 2)
        result = review_copy(base, cand, lang=lang, mark=mark)
        ws = load_workbook(result.path).worksheets[0]

        sample = mark != "none"
        assert {str(r) for r in ws.merged_cells.ranges} == {
            "A1:F1", "A2:B2", "A3:B3", "A4:B4", "A5:B5", "A6:B6", "A7:F7",
            "C2:E2", "C3:E3", "C4:E4", "C5:E5", "D6:E6" if sample else "C6:E6"}
        assert ws["C2"].data_type == "s"
        assert ws["C2"].value.startswith(base.name)
        assert ws["C3"].value.startswith(cand.name)
        assert ws["C4"].value == (f"{count} 件" if lang == "ja" else f"{count}")
        assert "2024-03-05 09:07" in ws["C2"].value
        assert "2024-03-06 18:30" in ws["C3"].value
        assert re.fullmatch(r"\d{4}-\d\d-\d\d \d\d:\d\d", ws["C5"].value)
        assert ws["A9"].value == "No." and ws.freeze_panes == "A10"
        assert not ws.sheet_view.showGridLines
        assert {c.font.name for row in ws.iter_rows() for c in row
                if c.value is not None} == {font}
        # Only the sample cell carries the mark, not the words beside it.
        if mark == "fill":
            assert ws["C6"].fill.fgColor.rgb.endswith(result.colour)
            assert ws["D6"].fill.patternType is None
        elif mark == "font":
            assert ws["C6"].font.color.rgb.endswith(result.colour)
        elif mark == "border":
            assert ws["C6"].border.top.color.rgb.endswith(result.colour)


def test_excel_fill_skips_a_colour_the_workbook_already_uses(tmp_path):
    base = _workbook(tmp_path / "a.xlsx", {"A1": 1, "A2": 2}, fill=["A1"])
    cand = _workbook(tmp_path / "b.xlsx", {"A1": 1, "A2": 3}, fill=["A1"])
    result = review_copy(base, cand)
    assert result.colour != "FFC7CE"
    ws = load_workbook(result.path)["Plan"]
    assert ws["A2"].fill.fgColor.rgb.endswith(result.colour)
    assert ws["A1"].fill.fgColor.rgb.endswith("FFC7CE")


def test_excel_font_mark_avoids_red_when_the_template_is_full_of_it(tmp_path):
    base = _workbook(tmp_path / "a.xlsx", {"A1": 1, "A2": 2}, red=["A1"])
    cand = _workbook(tmp_path / "b.xlsx", {"A1": 1, "A2": 3}, red=["A1"])
    result = review_copy(base, cand, mark="font")
    assert result.colour != "FF0000"
    ws = load_workbook(result.path)["Plan"]
    assert ws["A2"].font.color.rgb.endswith(result.colour)
    assert ws["A2"].fill.fill_type is None


def test_excel_border_and_none_marks(tmp_path):
    base = _workbook(tmp_path / "a.xlsx", {"A1": 1})
    cand = _workbook(tmp_path / "b.xlsx", {"A1": 2})
    boxed = review_copy(base, cand, tmp_path / "boxed.xlsx", mark="border")
    cell = load_workbook(boxed.path)["Plan"]["A1"]
    assert cell.border.left.style == "medium"
    plain = review_copy(base, cand, tmp_path / "plain.xlsx", mark="none")
    cell = load_workbook(plain.path)["Plan"]["A1"]
    assert cell.fill.fill_type is None and cell.border.left.style is None
    assert cell.comment is not None  # the note still says what changed


def test_excel_existing_comment_is_kept(tmp_path):
    base = _workbook(tmp_path / "a.xlsx", {"A1": 1}, note=("A1", "check me"))
    cand = _workbook(tmp_path / "b.xlsx", {"A1": 2}, note=("A1", "check me"))
    result = review_copy(base, cand)
    text = load_workbook(result.path)["Plan"]["A1"].comment.text
    assert text.startswith("check me") and "1 -> 2" in text


def test_excel_renamed_sheet_is_marked_under_its_new_name(tmp_path):
    values = {f"A{i}": i for i in range(1, 6)}
    base = _workbook(tmp_path / "a.xlsx", values, title="Old")
    cand = _workbook(tmp_path / "b.xlsx", {**values, "A5": 50}, title="New")
    result = review_copy(base, cand)
    ws = load_workbook(result.path)["New"]
    assert ws["A5"].fill.fill_type == "solid"
    assert ws["A4"].fill.fill_type is None


def test_review_refuses_to_overwrite(excel_pair, tmp_path):
    base, cand = excel_pair
    with pytest.raises(ValueError):
        review_copy(base, cand, cand, overwrite=True)
    with pytest.raises(ValueError):
        review_copy(base, cand, base, overwrite=True)
    review_copy(base, cand)
    with pytest.raises(FileExistsError):
        review_copy(base, cand)
    review_copy(base, cand, overwrite=True)


def test_review_rejects_marks_a_format_cannot_show(excel_pair):
    base, cand = excel_pair
    with pytest.raises(ValueError):
        review_copy(base, cand, mark="tracked")


def test_review_keeps_the_candidates_file_type(excel_pair, tmp_path):
    base, cand = excel_pair
    with pytest.raises(ValueError):
        review_copy(base, cand, tmp_path / "out.docx")


def test_review_refuses_a_legacy_xls_candidate(tmp_path):
    base = tmp_path / "old.xls"
    cand = tmp_path / "old.edited.xls"
    for path in (base, cand):
        path.write_bytes(b"")
    with pytest.raises(ValueError, match="xlsx"):
        review_copy(base, cand)


def test_default_output_names():
    assert default_output("dir/report.docx").as_posix() == "dir/report_changes.docx"
    assert default_output("dir/report.docx", "ja").name == "report_修正点.docx"


# --- Word --------------------------------------------------------------------

def _document(path: Path, paragraphs, *, table=None) -> Path:
    doc = Document()
    for item in paragraphs:
        p = doc.add_paragraph()
        for text, bold in (item if isinstance(item, list) else [(item, False)]):
            p.add_run(text).bold = bold or None
    if table:
        grid = doc.add_table(rows=len(table), cols=len(table[0]))
        for r, row in enumerate(table):
            for c, value in enumerate(row):
                grid.cell(r, c).text = value
    doc.save(path)
    return path


def _runs(path: Path):
    body = Document(str(path)).element.body
    return body, list(body.iter(W + "r"))


def _highlighted(path: Path) -> str:
    _, runs = _runs(path)
    return "".join(t.text or "" for r in runs if r.find(f"{W}rPr/{W}highlight") is not None
                   and r.find(f"{W}rPr/{W}strike") is None
                   for t in r.iter(W + "t"))


def _struck(path: Path) -> str:
    _, runs = _runs(path)
    return "".join(t.text or "" for r in runs if r.find(f"{W}rPr/{W}strike") is not None
                   for t in r.iter(W + "t", W + "delText"))


@pytest.fixture()
def word_pair(tmp_path):
    base = _document(tmp_path / "notes.docx", [
        "Title",
        [("The plan covers ", False), ("2026", True), (" to 2030.", False)],
        "This paragraph is removed.",
        "Unchanged closing line.",
    ], table=[["Owner", "Alice"]])
    cand = _document(tmp_path / "notes.edited.docx", [
        "Title",
        [("The plan covers ", False), ("2027", True), (" to 2030 in full.", False)],
        "Unchanged closing line.",
        "A brand new paragraph.",
    ], table=[["Owner", "Bob"]])
    return base, cand


def test_word_review_highlights_exactly_the_changed_words(word_pair):
    base, cand = word_pair
    before = _digest(base), _digest(cand)
    result = review_copy(base, cand)
    assert (_digest(base), _digest(cand)) == before
    assert result.path.name == "notes.edited_changes.docx"

    added = _highlighted(result.path)
    assert "2027" in added and " in full" in added and "A brand new paragraph." in added
    assert "Bob" in added
    assert "The plan covers" not in added and "Unchanged" not in added
    removed = _struck(result.path)
    assert "2026" in removed and "This paragraph is removed." in removed
    assert "Alice" in removed


def test_word_review_keeps_run_formatting_when_splitting(word_pair):
    base, cand = word_pair
    result = review_copy(base, cand)
    _, runs = _runs(result.path)
    marked = next(r for r in runs if "".join(t.text or "" for t in r.iter(W + "t")) == "2027")
    assert marked.find(f"{W}rPr/{W}b") is not None


def test_word_review_reads_the_same_text_as_the_candidate(word_pair):
    base, cand = word_pair
    result = review_copy(base, cand, mark="none")
    want = [paragraph_text(p) for p in body_paragraphs(Document(str(cand)).element.body)]
    got = [paragraph_text(p) for p in body_paragraphs(Document(str(result.path)).element.body)]
    # The change list comes first; everything after it is untouched.
    assert got[-len(want):] == want
    assert _struck(result.path) == "" and _highlighted(result.path) == ""


def test_word_tracked_changes_can_be_accepted_in_word(word_pair):
    base, cand = word_pair
    result = review_copy(base, cand, mark="tracked", lang="ja")
    assert result.path.name == "notes.edited_修正点.docx"
    body, _ = _runs(result.path)
    inserted = "".join(t.text or "" for ins in body.iter(W + "ins") for t in ins.iter(W + "t"))
    deleted = "".join(t.text or "" for d in body.iter(W + "del") for t in d.iter(W + "delText"))
    assert "2027" in inserted and "Bob" in inserted
    assert "2026" in deleted and "This paragraph is removed." in deleted
    ids = [e.get(W + "id") for e in body.iter(W + "ins", W + "del")]
    assert len(ids) == len(set(ids))
    assert all(e.get(W + "author") == "TemplateGate" for e in body.iter(W + "ins", W + "del"))


def test_word_font_and_border_marks(word_pair, tmp_path):
    base, cand = word_pair
    coloured = review_copy(base, cand, tmp_path / "font.docx", mark="font")
    body, runs = _runs(coloured.path)
    assert any(r.find(f"{W}rPr/{W}color") is not None and r.find(f"{W}rPr/{W}u") is not None
               for r in runs)
    boxed = review_copy(base, cand, tmp_path / "box.docx", mark="border")
    _, runs = _runs(boxed.path)
    assert any(r.find(f"{W}rPr/{W}bdr") is not None for r in runs)


def test_word_review_lists_every_change_in_the_readers_language(word_pair):
    base, cand = word_pair
    result = review_copy(base, cand, lang="ja")
    text = "\n".join(p.text for p in Document(str(result.path)).paragraphs)
    assert "修正点の確認用ファイル" in text
    table = Document(str(result.path)).tables[1]
    assert [c.text for c in table.rows[0].cells][:3] == ["No.", "場所", "変わったもの"]
    assert len(table.rows) > 1


def test_word_highlight_skips_a_colour_the_document_already_uses(tmp_path):
    from docx.enum.text import WD_COLOR_INDEX

    def make(path, text):
        doc = Document()
        doc.add_paragraph().add_run("marked already").font.highlight_color = WD_COLOR_INDEX.YELLOW
        doc.add_paragraph(text)
        doc.save(path)
        return path

    result = review_copy(make(tmp_path / "a.docx", "one"), make(tmp_path / "b.docx", "two"))
    assert result.colour != "yellow"


# --- CLI ---------------------------------------------------------------------

def test_cli_review_writes_the_copy_and_refuses_to_overwrite(excel_pair, capsys):
    base, cand = excel_pair
    args = ["review", "--baseline", str(base), "--candidate", str(cand), "--lang", "ja"]
    assert main(args) == 0
    assert "修正点" in capsys.readouterr().out
    assert cand.with_name("plan.edited_修正点.xlsx").exists()
    assert main(args) == 2
    assert "--force" in capsys.readouterr().err
    assert main(args + ["--force", "--mark", "border"]) == 0


def test_cli_review_rejects_tracked_for_excel(excel_pair, capsys):
    base, cand = excel_pair
    assert main(["review", "--baseline", str(base), "--candidate", str(cand),
                 "--mark", "tracked"]) == 2
    assert "tracked" in capsys.readouterr().err


def test_review_added_merge(tmp_path):
    base = _workbook(tmp_path / "base.xlsx", {"A1": "A", "B1": "B"})
    cand = tmp_path / "merged.xlsx"
    wb = load_workbook(base)
    wb.active.merge_cells("A1:B1")
    wb.save(cand)
    assert main(["review", "--baseline", str(base), "--candidate", str(cand)]) == 0
    sheet = load_workbook(default_output(cand))["Plan"]
    assert sheet["A1"].comment and sheet["A1"].fill.patternType == "solid"
    assert sheet["B1"].comment is None


def test_review_sparse_sheet(tmp_path):
    from templategate.review.excel import _pick_colours

    base = _workbook(tmp_path / "base.xlsx", {"Z100": 1})
    cand = _workbook(tmp_path / "sparse.xlsx", {"Z100": 2})
    wb = load_workbook(cand)
    _pick_colours(wb, "fill")
    assert len(wb.active._cells) == 1
    assert main(["review", "--baseline", str(base), "--candidate", str(cand)]) == 0
    assert load_workbook(default_output(cand))["Plan"]["Z100"].comment


def test_review_deleted_cell_paragraph(tmp_path):
    base, cand = tmp_path / "base.docx", tmp_path / "edited.docx"
    doc = Document()
    left, right = doc.add_table(rows=1, cols=2).rows[0].cells
    left.text, right.text = "A", "B"
    doc.save(cand)
    right.paragraphs[0].insert_paragraph_before("deleted")
    doc.save(base)
    result = review_copy(base, cand)
    cells = Document(result.path).tables[-1].rows[0].cells
    assert [cell.text for cell in cells] == ["A", "deleted\nB"]


def test_review_concurrent_output(excel_pair, tmp_path, monkeypatch):
    out = tmp_path / "out.xlsx"
    save = Workbook.save

    def concurrent_save(book, filename):
        save(book, filename)
        out.write_bytes(b"other writer")

    monkeypatch.setattr(Workbook, "save", concurrent_save)
    with pytest.raises(FileExistsError):
        review_copy(*excel_pair, output=out)
    assert out.read_bytes() == b"other writer"
    assert not list(tmp_path.glob(".templategate-*"))
