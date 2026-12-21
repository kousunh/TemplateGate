"""False passes found in review of declare/verify, each pinned by a test.

A declaration is written by the party being judged.  These are the ways it
could say "pass" about something nobody had looked at.
"""

import json
import shutil

import pytest
import yaml
from openpyxl import load_workbook
from openpyxl.styles import Font

from templategate import verify
from templategate.cli import main
from templategate.declaration import parse_declaration


def declaration(allow, require, task="管路Aの数量を120に"):
    return parse_declaration({"version": 1, "task": task, "allow": allow,
                              "require": require})


def permit(selector, attributes, kind="edit"):
    return {"selector": selector, "attributes": attributes, "kind": kind,
            "reason": "declared"}


def policy_file(tmp_path, text):
    path = tmp_path / "human.policy.yaml"
    path.write_text(text, encoding="utf-8")
    return path


# A fact that was already true in the baseline: it holds whatever the edit did.
COVER_TITLE = {"id": "title", "at": "表紙!A1", "equals": "架空市 表紙(サンプル)",
               "evidence": {"source": "baseline", "quote": "架空市 表紙(サンプル)"}}


# --- F1: structure permitted only by the declaration ------------------------

def test_a_self_permitted_removal_of_an_image_is_not_a_pass(fixtures):
    d = declaration([permit("表紙", ["images"])], [COVER_TITLE])
    result = verify(fixtures["excel_image_baseline"],
                    fixtures["excel_image_removed"], d)
    assert not result.violations  # the declaration did allow it
    assert result.status == "review" and result.exit_code == 3
    assert any("images" in entry for entry in result.review)


def test_self_permitted_package_damage_is_not_a_pass(fixtures):
    everything = ["vba", "charts", "pivot_tables", "comments", "embedded",
                  "custom_xml", "drawings", "parts", "links"]
    d = declaration(
        [permit("package#*", everything, "collateral"),
         permit("vba", ["vba"], "collateral")],
        [{"id": "head", "at": "計画表!A3", "equals": "項目",
          "evidence": {"source": "baseline", "quote": "項目"}}])
    result = verify(fixtures["excel_package_baseline"],
                    fixtures["excel_package_stripped"], d)
    assert result.status != "pass"
    if not result.violations:
        assert result.status == "review"
        assert any("package#charts" in entry for entry in result.review)


def test_a_human_policy_that_allows_the_structure_settles_it(fixtures, tmp_path):
    d = declaration([permit("表紙", ["images"])], [COVER_TITLE])
    allows = policy_file(tmp_path, 'version: 1\nallow:\n'
                                   '  - {selector: "表紙", attributes: [images]}\n')
    result = verify(fixtures["excel_image_baseline"],
                    fixtures["excel_image_removed"], d, policy=allows)
    assert result.status == "pass" and not result.review


def test_a_report_only_policy_settles_nothing(fixtures, tmp_path):
    d = declaration([permit("表紙", ["images"])], [COVER_TITLE])
    report_only = policy_file(tmp_path, 'version: 1\nmode: review_only\nallow:\n'
                                        '  - {selector: "表紙", attributes: [images]}\n')
    result = verify(fixtures["excel_image_baseline"],
                    fixtures["excel_image_removed"], d, policy=report_only)
    assert result.status == "pass"  # nothing to report: the policy allowed it
    silent = policy_file(tmp_path, "version: 1\nmode: review_only\nallow: []\n")
    result = verify(fixtures["excel_image_baseline"],
                    fixtures["excel_image_removed"], d, policy=silent)
    assert result.status == "review"


def test_a_self_permitted_format_change_is_not_a_pass(fixtures, tmp_path):
    out = tmp_path / "bold.xlsx"
    book = load_workbook(fixtures["excel_baseline"])
    book["計画表"]["B4"] = 120
    book["計画表"]["A4"].font = Font(bold=True)
    book.save(out)
    d = declaration(
        [permit("計画表!B4", ["value"]), permit("計画表!A4", ["format"])],
        [{"id": "qty", "at": "計画表!B4", "equals": 120,
          "evidence": {"source": "task", "quote": "数量を120"}}])
    result = verify(fixtures["excel_baseline"], out, d)
    assert result.requirements[0]["status"] == "met"
    assert result.status == "review"
    assert any("計画表!A4 (format)" in entry for entry in result.review)


# --- F2: content no requirement looks at ------------------------------------

def test_a_true_but_idle_fact_does_not_cover_an_arbitrary_edit(fixtures, tmp_path):
    """B6 was 12 before and after; B4 became 999 and nothing asked what it is."""
    out = tmp_path / "wrong.xlsx"
    book = load_workbook(fixtures["excel_baseline"])
    book["計画表"]["B4"] = 999
    book.save(out)
    d = declaration(
        [permit("計画表!B4:B6", ["value"])],
        [{"id": "idle", "at": "計画表!B6", "equals": 12,
          "evidence": {"source": "baseline", "quote": "12"}}])
    result = verify(fixtures["excel_baseline"], out, d)
    assert result.status == "review"
    assert any("計画表!B4 (value)" in entry for entry in result.review)


def test_every_changed_cell_with_a_requirement_still_passes(fixtures):
    d = declaration(
        [permit("計画表!B4:B5", ["value"])],
        [{"id": "a", "at": "計画表!B4", "equals": 120,
          "evidence": {"source": "task", "quote": "数量を120"}},
         {"id": "b", "at": "計画表!B5", "changed": True}])
    result = verify(fixtures["excel_baseline"], fixtures["excel_good"], d)
    assert result.status == "pass" and not result.review


def test_a_value_requirement_does_not_cover_a_replaced_formula(fixtures):
    """excel_bad overwrites =SUM(D4:D6); stating the new value is not enough."""
    d = declaration(
        [permit("計画表!D8", ["value", "formula"]), permit("計画表!B4", ["value"]),
         permit("計画表!A3", ["format"], "collateral")],
        [{"id": "total", "at": "計画表!D8", "equals": 9999999,
          "evidence": {"source": "task", "quote": "9999999"}},
         {"id": "qty", "at": "計画表!B4", "changed": True}],
        task="合計を9999999に")
    result = verify(fixtures["excel_baseline"], fixtures["excel_bad"], d)
    assert result.status != "pass"
    if not result.violations:
        assert any("計画表!D8 (formula)" in entry for entry in result.review)


# --- F3 / F4: batch ----------------------------------------------------------

@pytest.fixture
def batch(tmp_path, fixtures):
    (tmp_path / "in").mkdir()
    (tmp_path / "out").mkdir()
    shutil.copyfile(fixtures["excel_baseline"], tmp_path / "in/a.xlsx")
    shutil.copyfile(fixtures["excel_good"], tmp_path / "out/a.xlsx")
    (tmp_path / "d.yaml").write_text(yaml.safe_dump({
        "version": 1, "task": "update",
        "allow": [permit("計画表!B4:B5", ["value"])],
        "require": [{"id": "a", "at": "計画表!B4", "changed": True},
                    {"id": "b", "at": "計画表!B5", "changed": True}],
    }, allow_unicode=True), encoding="utf-8")
    (tmp_path / "strict.yaml").write_text("version: 1\nallow: []\n", encoding="utf-8")
    (tmp_path / "lax.yaml").write_text(
        'version: 1\nallow:\n  - {selector: "*", attributes: ["*"]}\n', encoding="utf-8")

    def write(**manifest):
        path = tmp_path / "batch.yaml"
        path.write_text(yaml.safe_dump({
            "version": 1, "declaration": "d.yaml",
            "items": [{"baseline": "in/a.xlsx", "candidate": "out/a.xlsx"}],
            **manifest}), encoding="utf-8")
        return str(path)
    return tmp_path, write


def test_a_cli_policy_cannot_replace_the_manifests(batch, capsys):
    root, write = batch
    manifest = write(policy="strict.yaml")
    assert main(["verify", "--batch", manifest]) == 1
    capsys.readouterr()
    assert main(["verify", "--batch", manifest, "--policy", str(root / "lax.yaml")]) == 2
    assert "cannot replace" in capsys.readouterr().err
    # Naming the same policy again is not a replacement.
    assert main(["verify", "--batch", manifest, "--policy", str(root / "strict.yaml")]) == 1


def test_a_cli_policy_still_applies_when_the_manifest_has_none(batch, capsys):
    root, write = batch
    manifest = write()
    assert main(["verify", "--batch", manifest, "--report", "json"]) == 0
    assert json.loads(capsys.readouterr().out)["assurance"] == "self"
    assert main(["verify", "--batch", manifest, "--policy", str(root / "strict.yaml")]) == 1


@pytest.mark.parametrize("command", ["declare", "verify"])
def test_an_original_edited_in_place_cannot_be_declared_unchanged(batch, capsys, command):
    root, write = batch
    manifest = write(items=[
        {"baseline": "in/a.xlsx", "candidate": "out/a.xlsx"},
        {"baseline": "out/a.xlsx", "candidate": "out/../out/a.xlsx",
         "unchanged": True, "reason": "already current"}])
    assert main([command, "--batch", manifest]) == 2
    assert "same file" in capsys.readouterr().err
