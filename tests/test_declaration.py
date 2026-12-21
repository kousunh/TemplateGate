"""The declaration format is stricter than a policy, and says so early."""

import copy

import pytest

from templategate import Declaration, DeclarationError, load_declaration
from templategate.declaration import parse_declaration

RAW = {
    "version": 1,
    "task": "B4 is 120",
    "allow": [{"selector": "S!B4", "attributes": ["value"], "reason": "asked"}],
    "require": [{"id": "a", "at": "S!B4", "equals": 120,
                 "evidence": {"source": "task", "quote": "B4 is 120"}}],
}


def raw(**changes):
    return {**copy.deepcopy(RAW), **changes}


def allow(**changes):
    rule = {**RAW["allow"][0], **changes}
    return raw(allow=[{k: v for k, v in rule.items() if v is not ...}])


def require(**changes):
    item = {**RAW["require"][0], **changes}
    return raw(require=[{k: v for k, v in item.items() if v is not ...}])


def test_defaults_and_policy():
    declaration = parse_declaration(raw(preserve=[{"selector": "*", "attributes": ["formula"]}]))
    assert isinstance(declaration, Declaration)
    assert (declaration.target, declaration.mode) == ("auto", "normal_input")
    assert declaration.allow[0].kind == "edit"
    policy = declaration.to_policy()
    assert [r.selector for r in policy.allow] == ["S!B4"]
    assert [r.attributes for r in policy.protect] == [["formula"]]
    assert policy.structural == {} and policy.semantic.mode == "off"
    assert policy.mode == "normal_input"


@pytest.mark.parametrize("bad", [
    raw(version=2), raw(version=True), raw(task=" "), raw(target="pdf"),
    raw(mode="review_only"), raw(mode="page_extention"),
    raw(structural={"images": "ignore"}), raw(semantic={"mode": "off"}),
    raw(allow=[]), raw(allow="S!B4"), raw(allow=["S!B4"]),
    allow(selector="*"), allow(selector=" * "), allow(selector=""),
    allow(attributes=...), allow(attributes=["*"]), allow(attributes=[]),
    allow(attributes=["valeu"]), allow(kind="maybe"), allow(reason=...), allow(extra=1),
    raw(preserve=[{"selector": "S", "attributes": ["nope"]}]),
    raw(preserve=[{"selector": "S", "reasons": "x"}]),
    raw(sources=[{"id": "task", "path": "x"}]), raw(sources=[{"id": "baseline", "path": "x"}]),
    raw(sources=[{"id": "a", "path": "x"}, {"id": "a", "path": "y"}]),
    raw(sources=[{"id": "a"}]),
    require(id=...), require(at=...), require(equals=...), require(contains="x"),
    require(equals=None), require(equals=""), require(equals=[1]),
    require(equals=float("nan")), require(attribute="format"), require(attribute=["value"]),
    require(equals=..., changed=False), require(equals=..., absent=""),
    require(equals=..., contains=12), require(at="S!B4:B5"), require(at="S"),
    require(evidence={"source": "task"}), require(evidence={"source": "task", "quote": ""}),
    require(evidence={"source": "nowhere", "quote": "x"}),
    require(evidence="task"), require(equalz=1),
    require(equals=..., **{"from": {"source": "task", "at": "S!B4"}}),
    require(equals=..., **{"from": {"source": "nowhere", "at": "S!B4"}}),
    require(equals=..., **{"from": {"source": "baseline", "at": "body"}}),
    raw(require=RAW["require"] * 2), raw(review="x"), raw(review=[""]), [],
])
def test_rejected(bad):
    with pytest.raises(DeclarationError):
        parse_declaration(bad)


def test_scope_is_for_contains_and_absent():
    for operator in ("contains", "absent"):
        for at in ("S", "body"):
            parse_declaration(require(equals=..., at=at, evidence=..., **{operator: "x"}))


def test_load_reports_missing_broken_and_duplicate(tmp_path):
    path = tmp_path / "d.yaml"
    with pytest.raises(DeclarationError):
        load_declaration(path)
    path.write_text("version: [", encoding="utf-8")
    with pytest.raises(DeclarationError):
        load_declaration(path)
    path.write_text("version: 1\ntask: a\ntask: b\n", encoding="utf-8")
    with pytest.raises(DeclarationError, match="duplicate"):
        load_declaration(path)
    path.write_bytes(b"task: \xff\xfe")
    with pytest.raises(DeclarationError):
        load_declaration(path)
