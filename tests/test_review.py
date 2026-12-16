"""Review copies: the candidate again, with its changes marked."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from docx import Document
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
    # The banner comes first and the change list last; in between, untouched.
    assert got[1:1 + len(want)] == want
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
    assert "修正点の確認用ファイル" in text and "変更前: notes.docx" in text
    table = Document(str(result.path)).tables[-1]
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
    from templategate.review.excel import _pick_colour

    base = _workbook(tmp_path / "base.xlsx", {"Z100": 1})
    cand = _workbook(tmp_path / "sparse.xlsx", {"Z100": 2})
    wb = load_workbook(cand)
    _pick_colour(wb, "fill")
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
    cells = Document(result.path).tables[0].rows[0].cells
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
