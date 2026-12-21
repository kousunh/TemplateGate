"""What ``review_copy`` and the CLI say about parts the Excel copy lacks."""

from __future__ import annotations

import pytest
from docx import Document
from openpyxl import Workbook

from templategate import review_copy
from templategate.cli import main
from templategate.review import fidelity
from templategate.review.fidelity import FidelityReport, Loss


@pytest.fixture()
def books(tmp_path):
    paths = []
    for name, value in (("plan.xlsx", 1), ("plan.edited.xlsx", 2)):
        wb = Workbook()
        wb.active.title = "Summary"
        wb.active["A1"] = value
        wb.save(tmp_path / name)
        paths.append(tmp_path / name)
    return paths


@pytest.fixture()
def lossy(monkeypatch):
    """Every save is measured as having lost one shape on ``Summary``."""
    monkeypatch.setattr(fidelity, "compare", lambda candidate, saved: FidelityReport(
        [Loss("shape", "Summary", 1)]))


def test_result_carries_what_the_excel_copy_lacks(books, lossy):
    result = review_copy(*books)
    assert [(loss.kind, loss.sheet, loss.count) for loss in result.fidelity.missing] \
        == [("shape", "Summary", 1)]


def test_result_of_a_complete_excel_copy_reports_nothing_missing(books):
    result = review_copy(*books)
    assert result.fidelity is not None and not result.fidelity


def test_word_result_has_no_fidelity_report(tmp_path):
    for name, text in (("a.docx", "One."), ("b.docx", "Two.")):
        doc = Document()
        doc.add_paragraph(text)
        doc.save(tmp_path / name)
    assert review_copy(tmp_path / "a.docx", tmp_path / "b.docx").fidelity is None


@pytest.mark.parametrize("lang, heading, word", [
    ("en", "not in the review copy", "shapes and text boxes"),
    ("ja", "確認用ファイルに含まれない項目", "図形"),
])
def test_cli_names_what_the_copy_lacks(books, lossy, capsys, lang, heading, word):
    base, cand = books
    assert main(["review", "--baseline", str(base), "--candidate", str(cand),
                 "--lang", lang]) == 0
    lines = capsys.readouterr().out.splitlines()
    assert len(lines) == 3
    assert heading in lines[1]
    assert lines[2].startswith("  ") and word in lines[2] and "Summary" in lines[2]


def test_cli_says_nothing_more_for_a_complete_copy(books, capsys):
    base, cand = books
    assert main(["review", "--baseline", str(base), "--candidate", str(cand)]) == 0
    assert len(capsys.readouterr().out.splitlines()) == 1
