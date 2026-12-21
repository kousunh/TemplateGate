"""Declare before editing, verify after: what passes, fails and stays open."""

import json
import shutil
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook, load_workbook

from templategate import DeclarationError, check, declare, load_declaration, verify
from templategate.declaration import parse_declaration

EXAMPLE = Path(__file__).parent.parent / "examples" / "excel-quantity-update.declaration.yaml"
B4 = "計画表!B4"
TASK = "管路Aの数量を120、管路Bを300に。定価は1,200円、値引は10%。"


def allowed(selector=B4, attributes=("value",), **more):
    return {"selector": selector, "attributes": list(attributes), "reason": "asked", **more}


def need(operator="equals", value=120, *, at=B4, quote=None, **more):
    item = {"id": "r", "at": at, operator: value, **more}
    if quote:
        item["evidence"] = {"source": "task", "quote": quote}
    return item


def declaration(*require, allow=None, folder=None, **more):
    return parse_declaration(
        {"version": 1, "task": TASK, "allow": allow or [allowed()],
         "require": list(require), **more},
        source_path=str(folder / "d.yaml") if folder else "")


GOOD = need(quote="数量を120")


@pytest.fixture
def base(fixtures):
    return fixtures["excel_baseline"]


@pytest.fixture
def edit(base, tmp_path):
    def make(name="out.xlsx", **cells):
        book = load_workbook(base)
        for ref, value in cells.items():
            book["計画表"][ref] = value
        book.save(tmp_path / name)
        return tmp_path / name
    return make


def only(result):
    (requirement,) = result.requirements
    return requirement


# --- the worked example ------------------------------------------------------

def test_example_passes_on_the_good_edit(fixtures, base):
    sealed = declare(base, EXAMPLE)
    result = verify(base, fixtures["excel_good"], EXAMPLE, pin=sealed.digest)
    assert (result.status, result.assurance, result.exit_code) == ("pass", "pinned", 0)
    assert result.digest == sealed.digest
    out = json.loads(json.dumps(result.to_dict(), default=str))
    assert set(out) == {
        "tool", "kind", "status", "assurance", "digest", "target", "baseline",
        "candidate", "summary", "binding", "violations", "allowed_changes",
        "permissions", "requirements", "review", "policy", "warnings"}
    assert out["summary"] == {"changes": 2, "allowed": 2, "violations": 0,
                              "requirements_met": 3, "unmet": 0, "unresolved": 0}
    assert set(out["requirements"][0]) == {
        "id", "at", "attribute", "operator", "expected", "actual", "status",
        "already_met", "message"}
    assert [r["already_met"] for r in out["requirements"]] == [False, False, True]
    assert out["permissions"] == [{"selector": "計画表!B4:B5", "attributes": ["value"],
                                   "kind": "edit", "matched": 2, "status": "used"}]


def test_example_fails_on_the_bad_edit(fixtures, base):
    result = verify(base, fixtures["excel_bad"], EXAMPLE)
    assert (result.status, result.exit_code) == ("fail", 1)
    assert result.violations
    assert {r["id"]: r["status"] for r in result.requirements} == {
        "qty-a": "met", "qty-b": "unmet", "total-formula": "unmet"}


def test_example_fails_when_nothing_was_done(base, tmp_path):
    copy = shutil.copy(base, tmp_path / "copy.xlsx")
    result = verify(base, copy, EXAMPLE)
    assert result.status == "fail" and not result.violations
    assert result.permissions[0]["status"] == "unused"


# --- operators ---------------------------------------------------------------

@pytest.mark.parametrize("requirement, status", [
    (need(value=120.0, quote="数量を120"), "met"),
    (need(value=300, quote="管路Bを300"), "unmet"),
    (need("changed", True), "met"),
    (need("changed", True, at="計画表!B5"), "unmet"),
    (need("from", {"source": "baseline", "at": "計画表!B4"}), "unmet"),
    (need("from", {"source": "baseline", "at": "計画表!B5"}, at="計画表!B5"), "met"),
    (need("contains", "管路", at="計画表!A4", quote="管路A"), "met"),
    (need("contains", "定価", at="メモ", quote="定価"), "unmet"),
    (need("absent", "バルブ", at="メモ"), "met"),
    (need("absent", "バルブ", at="計画表!A6"), "unmet"),
    (need("absent", "架空市サンプル資料", at="計画表"), "unmet"),  # the page header
])
def test_operators(base, edit, requirement, status):
    # The edit to B4 needs a requirement of its own when this one looks elsewhere.
    cover = [] if requirement["at"] == B4 else [{**need("changed", True), "id": "cover"}]
    result = verify(base, edit(B4=120), declaration(requirement, *cover))
    assert result.requirements[0]["status"] == status
    assert result.status == ("pass" if status == "met" else "fail")


def test_a_number_stored_as_text_is_not_that_number(base, edit):
    result = verify(base, edit(B4="120"), declaration(GOOD))
    assert only(result)["status"] == "unmet"


def test_formula_without_a_stored_result_is_unresolved(base, edit):
    item = need(value=1200, at="計画表!D4", quote="1,200")
    assert only(verify(base, edit(B4=120), declaration(item)))["status"] == "unresolved"
    # Text that a formula might be producing cannot be ruled out either.
    result = verify(base, edit(B4=120), declaration(need("absent", "zzz", at="計画表")))
    assert result.status == "review"


def test_from_another_workbook(base, edit, tmp_path):
    order = Workbook()
    order.active.title = "注文"
    order.active["C2"] = 120
    order.active["C3"] = 121
    order.save(tmp_path / "order.xlsx")
    sources = [{"id": "order", "path": "order.xlsx"}]
    for ref, status in (("C2", "pass"), ("C3", "fail")):
        item = need("from", {"source": "order", "at": f"注文!{ref}"})
        result = verify(base, edit(B4=120),
                        declaration(item, sources=sources, folder=tmp_path))
        assert result.status == status
    for at in ("注文!Z9", "none!A1"):
        with pytest.raises(DeclarationError):
            declare(base, declaration(need("from", {"source": "order", "at": at}),
                                      sources=sources, folder=tmp_path))


def test_from_a_word_table_with_thousands_separator(base, edit, tmp_path):
    doc = Document()
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "1,200"
    doc.save(tmp_path / "order.docx")
    item = need("from", {"source": "order", "at": "table1!r1c1"})
    result = verify(base, edit(B4=1200), declaration(
        item, sources=[{"id": "order", "path": "order.docx"}], folder=tmp_path))
    assert result.status == "pass"


# --- evidence ----------------------------------------------------------------

@pytest.mark.parametrize("value, quote", [
    (120, "数量を120"), (1200, "定価は1,200円"), (120, "数量を １２０"), (0.1, "値引は10%")])
def test_valid_citation(base, value, quote):
    task = "管路Aの数量を  120 に。定価は1,200円、値引は10%。数量を120"
    d = parse_declaration({"version": 1, "task": task, "allow": [allowed()],
                           "require": [need(value=value, quote=quote.replace(" ", ""))]})
    assert not any("evidence" in w for w in declare(base, d).warnings)


@pytest.mark.parametrize("value, quote", [
    (120, "数量は120"), (12, "数量を120"), (121, "数量を120"), (-120, "数量を120")])
def test_invalid_citation_is_an_error(base, fixtures, value, quote):
    d = declaration(need(value=value, quote=quote))
    with pytest.raises(DeclarationError):
        declare(base, d)
    with pytest.raises(DeclarationError):
        verify(base, fixtures["excel_good"], d)


def test_a_negative_written_the_japanese_way(base):
    def sealed(value):
        return declare(base, parse_declaration({
            "version": 1, "task": "差額は▲120円", "allow": [allowed()],
            "require": [need(value=value, quote="▲120円")]}))
    sealed(-120)
    with pytest.raises(DeclarationError):
        sealed(120)


def test_missing_evidence_is_review_unless_wrong(base, edit):
    assert verify(base, edit(B4=120), declaration(need())).status == "review"
    assert verify(base, edit(B4=121), declaration(need())).status == "fail"


def test_text_and_unreadable_sources(base, edit, tmp_path):
    (tmp_path / "memo.txt").write_text("\ufeffA is 120", encoding="utf-8")
    (tmp_path / "memo.pdf").write_bytes(b"%PDF-1.7 A is 120")
    out = edit(B4=120)
    for name, status in (("memo.txt", "pass"), ("memo.pdf", "review")):
        item = {**need(), "evidence": {"source": "memo", "quote": "A is 120"}}
        d = declaration(item, sources=[{"id": "memo", "path": name}], folder=tmp_path)
        assert verify(base, out, d).status == status
    missing = declaration(GOOD, sources=[{"id": "m", "path": "no.txt"}], folder=tmp_path)
    with pytest.raises(DeclarationError):
        declare(base, missing)


def test_the_candidate_cannot_be_its_own_source(base, edit, tmp_path):
    out = edit(B4=120)
    d = declaration(need("from", {"source": "s", "at": B4}),
                    sources=[{"id": "s", "path": out.name}], folder=tmp_path)
    with pytest.raises(DeclarationError):
        verify(base, out, d)


# --- permissions -------------------------------------------------------------

def test_unused_permissions(base, edit):
    out = edit(B4=120)
    unused = allowed("計画表!B5")
    assert verify(base, out, declaration(GOOD, allow=[allowed(), unused])).status == "fail"
    collateral = {**unused, "kind": "collateral"}
    result = verify(base, out, declaration(GOOD, allow=[allowed(), collateral]))
    assert result.status == "pass"
    assert result.permissions[1]["status"] == "unused"


def test_preserve_wins_over_allow(base, edit):
    d = declaration(GOOD, allow=[allowed("計画表!B4:B6")],
                    preserve=[{"selector": "計画表!B6"}])
    assert verify(base, edit(B4=120), d).status == "pass"
    result = verify(base, edit(B4=120, B6=1), d)
    assert result.status == "fail" and result.violations[0].rule == "protected"


def test_an_allowed_change_nothing_checks_is_for_a_person(base, edit):
    result = verify(base, edit(B4=120, B5=7),
                    declaration(GOOD, allow=[allowed("計画表!B4:B5")]))
    assert result.status == "review" and result.exit_code == 3
    assert any("計画表!B5" in entry for entry in result.review)


def test_dead_selectors_are_errors(base, fixtures):
    for d in (declaration(GOOD, allow=[allowed("計画!B4")]),
              declaration(GOOD, preserve=[{"selector": "計画!B4"}]),
              declaration(need("changed", True, at="計画!B4")),
              declaration(GOOD, target="word"),
              declaration(GOOD, mode="page_extension"),
              declaration(need("changed", True, attribute="text"))):
        with pytest.raises(DeclarationError):
            declare(base, d)


def test_declare_foresees_a_requirement_outside_the_permissions(base):
    d = declaration(need(value=300, at="計画表!B5", quote="管路Bを300"))
    assert any("not permitted" in w for w in declare(base, d).warnings)
    assert not declare(base, declaration(GOOD)).warnings


# --- review ------------------------------------------------------------------

def test_open_questions_never_pass(base, edit):
    out = edit(B4=120)
    for d in (declaration(), declaration(GOOD, review=["is the date still right?"])):
        pin = declare(base, d).digest
        result = verify(base, out, d, pin=pin)
        assert (result.status, result.assurance, result.exit_code) == ("review", "pinned", 3)


# --- human policy ------------------------------------------------------------

def policy(tmp_path, selector, extra=""):
    path = tmp_path / "human.yaml"
    path.write_text(f'version: 1\nallow:\n  - selector: "{selector}"\n'
                    f"    attributes: [value]\n{extra}", encoding="utf-8")
    return path


def test_human_policy_binds(base, edit, tmp_path):
    out = edit(B4=120)
    assert verify(base, out, declaration(GOOD), policy=policy(tmp_path, B4)).status == "pass"
    narrow = policy(tmp_path, "計画表!B5")
    result = verify(base, out, declaration(GOOD), policy=narrow)
    assert result.status == "fail" and not result.violations
    assert result.to_dict()["policy"] == check(base, out, narrow).to_dict()


def test_a_wide_policy_does_not_widen_the_declaration(base, edit, tmp_path):
    result = verify(base, edit(B4=120, B5=1), declaration(GOOD),
                    policy=policy(tmp_path, "計画表"))
    assert result.policy.passed and result.status == "fail"


def test_review_only_findings_are_for_a_person(base, edit, tmp_path):
    human = policy(tmp_path, "計画表!B5", "mode: review_only\n")
    result = verify(base, edit(B4=120), declaration(GOOD), policy=human)
    assert result.policy.passed and result.status == "review"


def test_the_policys_semantic_mode_cannot_be_lowered(base, edit, tmp_path):
    human = policy(tmp_path, B4, "semantic:\n  mode: gate\n")
    with pytest.raises(ValueError, match="semantic"):
        verify(base, edit(B4=120), declaration(GOOD), policy=human, semantic_mode="off")


# --- pin ---------------------------------------------------------------------

def test_pin_mismatch_fails(base, edit):
    out = edit(B4=120)
    result = verify(base, out, declaration(GOOD), pin="sha256:" + "0" * 64)
    assert (result.status, result.assurance) == ("fail", "self") and result.binding
    result = verify(base, out, declaration(GOOD))
    assert (result.status, result.assurance) == ("pass", "self") and not result.binding


def test_digest_covers_declaration_baseline_and_sources(base, edit, tmp_path):
    memo = tmp_path / "memo.txt"
    memo.write_text("a", encoding="utf-8")
    sources = [{"id": "memo", "path": "memo.txt"}]
    d = declaration(GOOD, sources=sources, folder=tmp_path)
    first = declare(base, d).digest
    assert first == declare(base, d).digest and first.startswith("sha256:")
    digests = {first, declare(edit(B5=1), d).digest,
               declare(base, declaration(GOOD, sources=sources, folder=tmp_path,
                                         review=["x"])).digest}
    memo.write_text("b", encoding="utf-8")
    digests.add(declare(base, d).digest)
    assert len(digests) == 4


# --- word and damage ---------------------------------------------------------

def test_word_insertion_with_alignment(fixtures):
    text = "補足: 本節は追記された段落です。"
    raw = {"version": 1, "task": f"2段落目の後に「{text}」を追記", "target": "word",
           "mode": "page_extension",
           "allow": [allowed("p3", ["text"])],
           "require": [{"id": "note", "at": "p3", "equals": text,
                        "evidence": {"source": "task", "quote": text}},
                       {"id": "new", "at": "p3", "changed": True},
                       {"id": "old", "at": "body", "absent": "旧"}]}
    d = parse_declaration(raw)
    base, out = fixtures["word_baseline"], fixtures["word_inserted"]
    assert verify(base, out, d).status == "pass"
    raw["mode"] = "normal_input"
    assert verify(base, out, parse_declaration(raw)).status == "fail"


def test_word_absent_looks_in_tables(fixtures):
    d = parse_declaration({
        "version": 1, "task": "x", "allow": [allowed("p4", ["text"])],
        "require": [{"id": "a", "at": "body", "absent": "架空部署"}]})
    result = verify(fixtures["word_baseline"], fixtures["word_good"], d)
    assert only(result)["status"] == "unmet"


def test_a_damaged_document_fails(base, edit, tmp_path, monkeypatch):
    from templategate import api
    from templategate.excel import snapshot as excel

    out = edit(B4=120)
    real = excel.take_snapshot

    def broken(path):
        if Path(path) == out:
            raise KeyError("styles")
        return real(path)

    monkeypatch.setattr(excel, "take_snapshot", broken)
    assert api.snapshot(out)["degraded"]
    result = verify(base, out, declaration(GOOD))
    assert result.status == "fail"
    assert only(result)["status"] == "unresolved"
    with pytest.raises(DeclarationError):
        declare(out, declaration(GOOD))


def test_load_declaration_resolves_sources_beside_the_file(base, edit, tmp_path):
    shutil.copy(edit("src.xlsx", B4=120), tmp_path / "order.xlsx")
    (tmp_path / "d.yaml").write_text(json.dumps({
        "version": 1, "task": "copy", "allow": [allowed()],
        "sources": [{"id": "o", "path": "order.xlsx"}],
        "require": [need("from", {"source": "o", "at": B4})]}), encoding="utf-8")
    d = load_declaration(tmp_path / "d.yaml")
    assert verify(base, edit(B4=120), d).status == "pass"


# --- things that do not exist before the edit --------------------------------

def test_an_added_sheet(base, tmp_path):
    book = load_workbook(base)
    book.create_sheet("追加")["A1"] = 120
    book.save(tmp_path / "out.xlsx")
    item = need(at="追加!A1", quote="数量を120")
    d = declaration(item, allow=[allowed("sheet:追加", ["sheet_structure"])])
    result = verify(base, tmp_path / "out.xlsx", d)
    # The cell is a stated fact; the new sheet itself is structure, which only
    # a person or a human policy can accept.
    assert only(result)["status"] == "met" and result.status == "review"
    assert any("sheet:追加" in entry for entry in result.review)
    with pytest.raises(DeclarationError):  # without the permission it is a typo
        declare(base, declaration(item))


def test_an_appended_paragraph(fixtures, tmp_path):
    doc = Document(fixtures["word_baseline"])
    doc.add_paragraph("以上")
    doc.save(tmp_path / "out.docx")
    raw = {"version": 1, "task": "末尾に「以上」", "allow": [allowed("p5", ["text"])],
           "require": [{"id": "end", "at": "p5", "equals": "以上",
                        "evidence": {"source": "task", "quote": "「以上」"}}]}
    base = fixtures["word_baseline"]
    assert declare(base, parse_declaration(raw)).warnings
    assert verify(base, tmp_path / "out.docx", parse_declaration(raw)).status == "pass"
    raw["require"][0]["at"] = "計画表!B4"  # a cell, in a Word document
    with pytest.raises(DeclarationError):
        declare(base, parse_declaration(raw))


def test_dates_and_values_only_recalculated(base, tmp_path, monkeypatch):
    import datetime

    from templategate import api
    from templategate.core.model import Change

    book = load_workbook(base)
    book["計画表"]["B4"] = datetime.date(2026, 7, 1)
    book.save(tmp_path / "out.xlsx")
    d = parse_declaration({"version": 1, "task": "x", "allow": [allowed()],
                           "require": [need(value=datetime.date(2026, 7, 1))]})
    assert only(verify(base, tmp_path / "out.xlsx", d))["status"] == "unresolved"
    # A recalculated result is a consequence and cannot use up an edit permission.
    monkeypatch.setattr(api, "_diff_snapshots", lambda *a, **k: [
        Change(B4, "value", old=1, new=2, recalculated=True)])
    result = verify(base, tmp_path / "out.xlsx", d)
    assert result.permissions[0]["status"] == "unused" and result.status == "fail"
