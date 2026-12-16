"""An allow rule with no ``attributes`` permits every kind of change.

That is a fair default for somebody who means it and a trap for somebody who
wrote down a range and thought of its values: every merged cell in the range
can be split and the check still passes.  The verdict stays as it is — these
tests pin that the report says so, and that it stays quiet otherwise.
"""

import json

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from templategate import check
from templategate.cli import main
from templategate.core.policy import parse_policy
from templategate.reporters import render_json, render_markdown, render_text

RANGE = "Plan!A1:D20"


@pytest.fixture
def baseline(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan"
    ws["D1"] = 1
    for row in range(2, 5):
        ws.merge_cells(f"A{row}:C{row}")
    wb.save(tmp_path / "b.xlsx")
    return tmp_path / "b.xlsx"


def _edit(baseline, *, value=False, unmerge=False, bold=False):
    wb = load_workbook(baseline)
    ws = wb.active
    if value:
        ws["D1"] = 2
    if unmerge:
        for merged in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(merged))
    if bold:
        ws["D1"].font = Font(bold=True)
    path = baseline.with_name("c.xlsx")
    wb.save(path)
    return path


def _check(baseline, candidate, *allow, **policy):
    return check(baseline, candidate,
                 parse_policy({"target": "excel", "allow": list(allow), **policy}))


@pytest.mark.parametrize("rule", [RANGE, {"selector": RANGE}],
                         ids=["shorthand", "mapping"])
def test_a_rule_without_attributes_says_what_it_let_through(baseline, rule):
    candidate = _edit(baseline, value=True, unmerge=True, bold=True)
    result = _check(baseline, candidate, rule)

    assert result.passed and result.violations == []
    assert len(result.warnings) == 1
    warning = result.warnings[0]
    assert "allow rule 1" in warning
    assert repr(RANGE) in warning
    assert "merge (3), format (1)" in warning
    assert "value (" not in warning
    assert "attributes: [value]" in warning
    assert 'attributes: ["*"]' in warning


def test_the_warning_names_the_rule_that_did_it(baseline):
    candidate = _edit(baseline, value=True, unmerge=True)
    result = _check(baseline, candidate,
                    {"selector": "Plan!D1", "attributes": ["value"]}, RANGE)
    assert len(result.warnings) == 1
    assert "allow rule 2" in result.warnings[0]


def test_two_open_rules_count_a_change_once(baseline):
    result = _check(baseline, _edit(baseline, unmerge=True), RANGE, "Plan")
    assert len(result.warnings) == 1
    assert "merge (3)" in result.warnings[0]


def test_a_value_edit_is_not_worth_a_warning(baseline):
    """Most runs are this one; a warning here would teach people to skip it."""
    assert _check(baseline, _edit(baseline, value=True), RANGE).warnings == []


@pytest.mark.parametrize("attributes", [["*"], "*", ["value", "merge"]])
def test_spelling_the_attributes_out_is_an_answer(baseline, attributes):
    result = _check(baseline, _edit(baseline, unmerge=True),
                    {"selector": RANGE, "attributes": attributes})
    assert result.passed
    assert result.warnings == []


@pytest.mark.parametrize("open_rule_first", [True, False])
def test_a_change_another_rule_names_is_not_reported(baseline, open_rule_first):
    rules = [RANGE, {"selector": RANGE, "attributes": ["merge"]}]
    if not open_rule_first:
        rules.reverse()
    assert _check(baseline, _edit(baseline, unmerge=True), *rules).warnings == []


def test_a_protected_change_is_a_violation_not_a_warning(baseline):
    result = _check(baseline, _edit(baseline, unmerge=True), RANGE,
                    protect=[{"selector": "*", "attributes": ["merge"]}])
    assert not result.passed
    assert len(result.violations) == 3
    assert result.warnings == []


def test_a_protect_rule_without_attributes_stays_quiet(baseline):
    """There the default is the strict one, and nobody is surprised by it."""
    result = _check(baseline, _edit(baseline, unmerge=True),
                    protect=[{"selector": "*"}])
    assert result.warnings == []


def test_a_word_policy_is_pointed_at_text(tmp_path):
    from docx import Document

    for name, bold in (("b.docx", False), ("c.docx", True)):
        document = Document()
        document.add_paragraph().add_run("Delivery terms").bold = bold
        document.save(tmp_path / name)
    result = check(tmp_path / "b.docx", tmp_path / "c.docx",
                   parse_policy({"allow": ["body"]}))
    assert result.passed
    assert len(result.warnings) == 1
    assert "format (1)" in result.warnings[0]
    assert "attributes: [text]" in result.warnings[0]


def test_the_warning_reads_in_both_languages_and_the_json_in_english(baseline):
    result = _check(baseline, _edit(baseline, unmerge=True), RANGE)

    assert "has no attributes" in render_text(result, "en")
    for render in (render_text, render_markdown):
        japanese = render(result, "ja")
        assert "attributes の指定がない" in japanese
        assert "merge (3)" in japanese
        assert "has no attributes" not in japanese

    payload = json.loads(render_json(result))
    assert payload["warnings"] == result.warnings
    assert "has no attributes" in payload["warnings"][0]


def test_the_exit_code_does_not_move(baseline, tmp_path, capsys):
    candidate = _edit(baseline, unmerge=True)
    policy = tmp_path / "p.yaml"
    policy.write_text(f'version: 1\ntarget: excel\nallow:\n  - "{RANGE}"\n',
                      encoding="utf-8")
    code = main(["check", "--baseline", str(baseline), "--candidate",
                 str(candidate), "--policy", str(policy), "--report", "json"])
    captured = capsys.readouterr()
    assert code == 0
    assert "has no attributes" in json.loads(captured.out)["warnings"][0]
    assert "has no attributes" in captured.err
