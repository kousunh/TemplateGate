"""Seal a declaration before an edit; verify the edit against it afterwards.

Nothing here decides what counts as a change: the snapshots, the comparison
and default deny are the ones ``check`` uses.  What is added is the other half
of the question — was the work done, and do the values come from somewhere.

What a result does and does not prove:

* ``assurance: self``   the document matches what its editor declared.  When
  the declaration was written, and by whom, is unknown.
* ``assurance: pinned`` the caller supplied the digest recorded at declare
  time, so declaration, baseline and sources have not moved since.  That is
  only worth as much as the caller's care in keeping the digest away from the
  editor, and it proves order, not correctness.
* A quote is a citation, not an interpretation: "do not use 120" contains 120.
"""

from __future__ import annotations

import datetime
import hashlib
import json
import math
import re
import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterator

from . import api
from .core.evaluator import evaluate
from .core.liveness import _complaint
from .core.model import (
    ATTR_FORMULA,
    ATTR_TEXT,
    ATTR_VALUE,
    Change,
    CheckResult,
    Violation,
)
from .core.policy import MODE_PAGE_EXTENSION, Policy, load_policy
from .core.selector import (
    _bounds,
    _split_sheet,
    match_attributes,
    match_selector,
    normalize,
)
from .declaration import (
    SOURCE_BASELINE,
    SOURCE_TASK,
    _WORD_PLACE,
    Declaration,
    DeclarationError,
    Requirement,
    is_single_place,
    load_declaration,
)
from .semantic.base import extract_text

PASS, REVIEW, FAIL = "pass", "review", "fail"
MET, UNMET, UNRESOLVED = "met", "unmet", "unresolved"
_EXIT_CODES = {PASS: 0, FAIL: 1, REVIEW: 3}
_CONTENT = (ATTR_VALUE, ATTR_FORMULA, ATTR_TEXT)
_SEMANTIC_STRENGTH = ("off", "review", "gate")


class _Unknown(Exception):
    """The document or source cannot answer; a person has to."""


@dataclass
class Sealed:
    digest: str
    warnings: list[str] = field(default_factory=list)


@dataclass
class VerifyResult:
    status: str  # "pass" | "review" | "fail"
    assurance: str  # "self" | "pinned"
    digest: str
    target: str
    baseline: str
    candidate: str
    changes: list[Change] = field(default_factory=list)
    allowed: list[Change] = field(default_factory=list)
    violations: list[Violation] = field(default_factory=list)
    binding: list[str] = field(default_factory=list)
    permissions: list[dict] = field(default_factory=list)
    requirements: list[dict] = field(default_factory=list)
    review: list[str] = field(default_factory=list)
    policy: CheckResult | None = None
    warnings: list[str] = field(default_factory=list)

    @property
    def exit_code(self) -> int:
        return _EXIT_CODES[self.status]

    def to_dict(self) -> dict:
        def count(status: str) -> int:
            return sum(r["status"] == status for r in self.requirements)

        return {
            "tool": "templategate",
            "kind": "verify",
            "status": self.status,
            "assurance": self.assurance,
            "digest": self.digest,
            "target": self.target,
            "baseline": self.baseline,
            "candidate": self.candidate,
            "summary": {
                "changes": len(self.changes),
                "allowed": len(self.allowed),
                "violations": len(self.violations),
                "requirements_met": count(MET),
                "unmet": count(UNMET),
                "unresolved": count(UNRESOLVED),
            },
            "binding": list(self.binding),
            "violations": [v.to_dict() for v in self.violations],
            "allowed_changes": [c.to_dict() for c in self.allowed],
            "permissions": list(self.permissions),
            "requirements": list(self.requirements),
            "review": list(self.review),
            "policy": self.policy.to_dict() if self.policy is not None else None,
            "warnings": list(self.warnings),
        }


# --- reading documents -------------------------------------------------------

def _default_attribute(target: str) -> str:
    return ATTR_TEXT if target == "word" else ATTR_VALUE


def _word_texts(snap: dict, *, headers: bool = False) -> dict[str, str]:
    """Every addressable piece of text in a Word snapshot, by location."""
    texts = {f"p{i}": block["text"]
             for i, block in enumerate(snap["paragraphs"], start=1)}
    tables = {f"table{i}": table for i, table in enumerate(snap["tables"], start=1)}
    for location, block in snap["blocks"].items():
        if block.get("kind") == "table":
            tables[location] = block
        elif "text" in block:
            texts[location] = block["text"]
    for location, table in tables.items():
        for r, row in enumerate(table["rows"], start=1):
            for c, text in enumerate(row, start=1):
                texts[f"{location}!r{r}c{c}"] = text
    if headers:
        for i, found in enumerate(snap["header_footer"], start=1):
            texts.update({f"section{i}#{kind}": text for kind, text in found.items()})
    return texts


def _sheet_name(snap: dict, at: str) -> str | None:
    wanted = normalize(_split_sheet(at)[0])
    return next((name for name in snap["sheets"] if normalize(name) == wanted), None)


def _place_problem(snap: dict, at: str, attribute: str) -> str | None:
    """Why ``at`` can never be read from this document, or None."""
    if snap["target"] == "word":
        if attribute != ATTR_TEXT:
            return f"a Word document has text, not {attribute}"
        if at == "body" or at in _word_texts(snap):
            return None
        return f"there is no {at}"
    if attribute == ATTR_TEXT:
        return "a workbook has value and formula, not text"
    if _sheet_name(snap, at) is None:
        return f"there is no sheet {_split_sheet(at)[0]!r}"
    return None


def _cell_content(cell: dict, attribute: str):
    if attribute == ATTR_FORMULA:
        formula = cell["formula"]
        # ("array", ref, text): what a person would write is the text.
        return (formula[2] if isinstance(formula, tuple) and formula[0] == "array"
                else formula)
    if cell["value"] is None and cell["formula"] is not None:
        raise _Unknown("the formula has no stored result; recalculate the file "
                       "in Excel, or require the formula instead")
    return cell["value"]


def _read(snap: dict, at: str, attribute: str):
    """What one place holds; None when it is empty or missing."""
    if snap.get("degraded"):
        raise _Unknown("the document could not be opened properly")
    if snap["target"] == "word":
        return _word_texts(snap).get(at)
    name = _sheet_name(snap, at)
    if name is None:
        return None
    column, row = _bounds(_split_sheet(at)[2])[:2]
    from openpyxl.utils import get_column_letter

    cell = snap["sheets"][name]["cells"].get(f"{get_column_letter(column)}{row}")
    return None if cell is None else _cell_content(cell, attribute)


def _scan(snap: dict, at: str, attribute: str, *,
          headers: bool) -> Iterator[tuple[str, Any]]:
    """Every (location, content) in a sheet or body; _Unknown where unreadable."""
    if snap["target"] == "word":
        yield from _word_texts(snap, headers=headers).items()
        return
    name = _sheet_name(snap, at)
    if name is None:
        return
    sheet = snap["sheets"][name]
    for coordinate, cell in sheet["cells"].items():
        try:
            yield coordinate, _cell_content(cell, attribute)
        except _Unknown as exc:
            yield coordinate, exc
    if headers:
        for kind, parts in sheet["header_footer"].items():
            texts = parts.values() if isinstance(parts, dict) else [parts]
            yield kind, " ".join(map(str, texts))


# --- comparing ---------------------------------------------------------------

def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _parse_number(text: str) -> float | None:
    text = unicodedata.normalize("NFKC", text).strip()
    if not re.fullmatch(r"[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?", text):
        return None
    return float(text.replace(",", ""))


def _same(expected, actual, target: str) -> bool:
    if actual is None:
        return False
    if isinstance(expected, bool) or isinstance(actual, bool):
        return expected is actual
    if _is_number(actual) and isinstance(expected, str):
        expected = _parse_number(expected)  # a figure read from a Word source
        if expected is None:
            return False
    elif _is_number(expected) and isinstance(actual, str):
        if target == "excel":
            return False  # a number stored as text does not add up
        actual = _parse_number(actual)
        if actual is None:
            return False
    if _is_number(expected) and _is_number(actual):
        return expected == actual or math.isclose(expected, actual, rel_tol=1e-12)
    return normalize(str(expected)) == normalize(str(actual))


def _holds(item: Requirement, attribute: str, expected, snap: dict,
           changes: list[Change] | None) -> tuple[bool, Any]:
    """Whether a requirement holds in one document, and what was found there."""
    if item.operator == "changed":
        hits = [c for c in changes or () if c.attribute == attribute
                and normalize(c.location) == normalize(item.at)]
        return bool(hits), hits[0].new if hits else None
    if is_single_place(item.at):
        actual = _read(snap, item.at, attribute)
        if item.operator in ("equals", "from"):
            return _same(expected, actual, snap["target"]), actual
        found = actual is not None and normalize(expected) in normalize(str(actual))
        return found == (item.operator == "contains"), actual

    if snap.get("degraded"):
        raise _Unknown("the document could not be opened properly")
    unknown = None
    if snap["target"] == "excel" and _sheet_name(snap, item.at) is None:
        return False, None
    for location, content in _scan(snap, item.at, attribute,
                                   headers=item.operator == "absent"):
        if isinstance(content, _Unknown):
            unknown = unknown or _Unknown(f"{location}: {content}")
        elif content is not None and normalize(expected) in normalize(str(content)):
            return item.operator == "contains", f"{location}: {content}"
    if unknown is not None:
        raise unknown
    return item.operator == "absent", None


# --- evidence ----------------------------------------------------------------

def _collapse(text: str) -> str:
    return " ".join(unicodedata.normalize("NFKC", text).split())


_NUMBER = re.compile(r"(?<![\d.,])([-−▲△]?)((?:\d{1,3}(?:,\d{3})+(?!\d)|\d+)(?:\.\d+)?)(%?)")


def _numbers_in(text: str) -> set[Decimal]:
    found = set()
    for match in _NUMBER.finditer(text):
        sign, digits, percent = match.groups()
        value = Decimal(digits.replace(",", ""))
        # "A-120" and "10-120" join two things; "-120" on its own is negative.
        joined = sign == "-" and match.start() and text[match.start() - 1].isalnum()
        if sign and not joined:
            value = -value
        found.add(value)
        if percent:
            found.add(value / 100)
    return found


def _quotes_literal(quote: str, literal) -> bool:
    if _is_number(literal):
        try:
            return Decimal(str(literal)) in _numbers_in(quote)
        except InvalidOperation:  # pragma: no cover - finite numbers parse
            return False
    return _collapse(str(literal)) in quote


class _Sources:
    """The task, the baseline and the declared files, read once each."""

    def __init__(self, declaration: Declaration, base_snap: dict):
        self.declaration = declaration
        self.hashes: dict[str, str] = {}
        self.cited: set[str] = set()
        self._snaps: dict[str, dict | None] = {SOURCE_BASELINE: base_snap}
        self._texts: dict[str, str | None] = {SOURCE_TASK: _collapse(declaration.task)}
        for name in declaration.sources:
            path = declaration.source_file(name)
            try:
                self.hashes[name] = _file_hash(path)
            except OSError as exc:
                raise DeclarationError(f"source {name!r} cannot be read: {exc}") from exc

    def snapshot(self, name: str) -> dict | None:
        """The source as an Office document; None if it is not a readable one."""
        self.cited.add(name)
        if name not in self._snaps:
            try:
                self._snaps[name] = api.snapshot(self.declaration.source_file(name))
            except ValueError:
                self._snaps[name] = None
        snap = self._snaps[name]
        return None if snap is None or snap.get("degraded") else snap

    def text(self, name: str) -> str | None:
        """The source as whitespace-collapsed text; None if there is no reading it."""
        self.cited.add(name)
        if name not in self._texts:
            self._texts[name] = self._load_text(name)
        return self._texts[name]

    def _load_text(self, name: str) -> str | None:
        snap = self.snapshot(name)
        if snap is not None:
            text = extract_text(snap)
            if snap["target"] == "word":
                # extract_text leaves out text boxes, content controls, headers.
                text += "\n" + "\n".join(_word_texts(snap, headers=True).values())
            return _collapse(text)
        if name == SOURCE_BASELINE:
            return None
        path = self.declaration.source_file(name)
        if path.suffix.lower() in api.EXCEL_SUFFIXES + api.WORD_SUFFIXES:
            return None
        data = path.read_bytes()
        if data.startswith(b"%PDF") or b"\0" in data:
            return None
        try:
            return _collapse(data.decode("utf-8-sig"))
        except UnicodeDecodeError:
            return None


def _evidence_gap(item: Requirement, sources: _Sources) -> str | None:
    """Why a requirement is not grounded, or None.  A false citation raises."""
    where = f"require {item.id!r}"
    if item.evidence is None:
        return ("no evidence for this value" if item.operator in ("equals", "contains")
                else None)
    name, quote = item.evidence["source"], _collapse(item.evidence["quote"])
    text = sources.text(name)
    if text is None:
        return f"source {name!r} is not a format that can be read here"
    if quote not in text:
        raise DeclarationError(f"{where}: the quote does not occur in {name!r}")
    if (item.operator in ("equals", "contains")
            and not _quotes_literal(quote, item.operand)):
        raise DeclarationError(f"{where}: {item.operand!r} does not occur in the "
                               "quote; quote the words that state it, or leave "
                               "evidence out to hand it to a person")
    return None


# --- binding a declaration to its documents ----------------------------------

@dataclass
class _Bound:
    """One requirement with everything known before the edit exists."""

    item: Requirement
    attribute: str
    expected: Any
    gap: str | None  # why it can never be more than unresolved
    already_met: bool


@dataclass
class _Binding:
    digest: str
    facts: list[_Bound]
    warnings: list[str]


def _file_hash(path: str | Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as stream:
        for chunk in iter(lambda: stream.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _canonical(value):
    if isinstance(value, (datetime.date, datetime.datetime)):
        return value.isoformat()
    raise TypeError(f"cannot seal {type(value).__name__}")


def _digest(declaration: Declaration, baseline: str | Path,
            sources: _Sources) -> str:
    text = json.dumps(
        {"declaration": declaration.raw, "baseline": _file_hash(baseline),
         "sources": sources.hashes},
        sort_keys=True, ensure_ascii=False, separators=(",", ":"),
        default=_canonical)
    return "sha256:" + hashlib.sha256(text.encode("utf-8")).hexdigest()


def _added_sheet(selector: str, declaration: Declaration) -> bool:
    """A sheet the declaration itself asks to create is not a typo."""
    sheet = normalize(_split_sheet(selector)[0])
    return any(normalize(p.selector) == f"sheet:{sheet}" for p in declaration.allow)


def _check_selectors(declaration: Declaration, base: dict) -> list[str]:
    """Raise on selectors that cannot match; return the merely doubtful ones."""
    doubtful = []
    rules = ([("allow", p.selector) for p in declaration.allow]
             + [("preserve", r.selector) for r in declaration.preserve])
    for kind, selector in rules:
        complaint = _complaint(selector, base)
        if not complaint or (kind == "allow" and _added_sheet(selector, declaration)):
            continue
        if kind == "allow" and base["target"] == "word":
            # Appended paragraphs and tables do not exist yet.  A typo is still
            # caught: an edit permission that matches nothing fails.
            doubtful.append(f"allow {selector!r}: {complaint}")
            continue
        raise DeclarationError(f"{kind} {selector!r}: {complaint}")
    return doubtful


def _resolve_from(item: Requirement, sources: _Sources, attribute: str):
    """(expected value, gap) for a ``from`` requirement."""
    where, name = f"require {item.id!r}", item.operand["source"]
    snap = sources.snapshot(name)
    if snap is None:
        return None, f"source {name!r} is not an Office document that can be read"
    if item.operand["attribute"]:
        attribute = item.operand["attribute"]
    elif attribute != ATTR_FORMULA or snap["target"] == "word":
        attribute = _default_attribute(snap["target"])
    at = item.operand["at"]
    problem = _place_problem(snap, at, attribute)
    if problem is None and snap["target"] == "excel" and not _split_sheet(at)[1]:
        problem = f"{at!r} is not a cell"
    if problem:
        raise DeclarationError(f"{where}: {name!r}: {problem}")
    try:
        expected = _read(snap, at, attribute)
    except _Unknown as exc:
        return None, f"{name!r} {at}: {exc}"
    if expected is None or expected == "":
        raise DeclarationError(f"{where}: {at} is empty in {name!r}")
    return expected, None


def _bind_fact(item: Requirement, declaration: Declaration, base: dict,
               sources: _Sources, warnings: list[str]) -> _Bound:
    where = f"require {item.id!r}"
    attribute = item.attribute or _default_attribute(base["target"])
    problem = _place_problem(base, item.at, attribute)
    if problem and not (base["target"] == "excel"
                        and _added_sheet(item.at, declaration)):
        if (base["target"] == "word" and attribute == ATTR_TEXT
                and _WORD_PLACE.fullmatch(item.at)):  # it may be about to be added
            warnings.append(f"{where}: {problem} in the baseline yet")
        else:
            raise DeclarationError(f"{where}: {problem}")
    if (base["target"] == "excel" and not _split_sheet(item.at)[1]
            and item.operator not in ("contains", "absent")):
        raise DeclarationError(f"{where}: {item.at!r} is not a cell")

    gap = _evidence_gap(item, sources)
    expected = None if item.operator == "changed" else item.operand
    if item.operator == "from":
        expected, unread = _resolve_from(item, sources, attribute)
        gap = gap or unread
        if unread:
            return _Bound(item, attribute, None, gap, False)
    try:
        already_met = _holds(item, attribute, expected, base, None)[0]
    except _Unknown:
        already_met = False
    return _Bound(item, attribute, expected, gap, already_met)


def _bind(baseline: str | Path, declaration: Declaration, target: str,
          base: dict) -> _Binding:
    """Everything about a declaration that can be judged before the edit."""
    if declaration.target not in ("auto", target):
        raise DeclarationError(f"declaration targets {declaration.target!r} but "
                               f"the document is {target!r}")
    if declaration.mode == MODE_PAGE_EXTENSION and target != "word":
        raise DeclarationError("mode page_extension is for Word documents")
    sources = _Sources(declaration, base)
    digest = _digest(declaration, baseline, sources)
    if base.get("degraded"):
        return _Binding(digest, [], [])
    warnings = _check_selectors(declaration, base)
    facts = [_bind_fact(item, declaration, base, sources, warnings)
             for item in declaration.require]
    warnings += [f"source {name!r} is declared but nothing cites it"
                 for name in declaration.sources if name not in sources.cited]
    return _Binding(digest, facts, warnings)


def _load(declaration: Declaration | str | Path) -> Declaration:
    return (declaration if isinstance(declaration, Declaration)
            else load_declaration(declaration))


def _forecast(binding: _Binding, declaration: Declaration) -> list[str]:
    """What the agent can still fix, because nothing has been edited yet."""
    said = []
    policy = declaration.to_policy()
    for fact in binding.facts:
        item, where = fact.item, f"require {fact.item.id!r}"
        if fact.gap:
            said.append(f"{where}: {fact.gap}; the result cannot be better than review")
        kept = (item.operator == "from"
                and item.operand["source"] == SOURCE_BASELINE) or item.operator == "absent"
        if fact.already_met and not kept:
            said.append(f"{where}: already true in the baseline, so it does not "
                        "show that any work was done")
        elif (not fact.already_met and not fact.gap and is_single_place(item.at)
              and declaration.mode != MODE_PAGE_EXTENSION
              and evaluate([Change(item.at, fact.attribute)], policy)[1]):
            said.append(f"{where}: {item.at} has to change, but a change to its "
                        f"{fact.attribute} is not permitted by allow")
    if not declaration.require:
        said.append("require is empty: nothing can show that the work was done, "
                    "so the result cannot be better than review")
    if declaration.review:
        said.append("review has entries, so the result cannot be better than review")
    return said


def declare(baseline: str | Path,
            declaration: Declaration | str | Path) -> Sealed:
    """Validate a declaration before editing and return the digest to record.

    A host that wants a ``pinned`` result keeps this digest out of the
    editor's reach and passes it to :func:`verify`.
    """
    declaration = _load(declaration)
    base = api.snapshot(baseline)
    if base.get("degraded"):
        raise DeclarationError(f"the baseline {baseline} is damaged and cannot be "
                               f"declared against: {base['degraded']}")
    binding = _bind(baseline, declaration, api.detect_target(baseline), base)
    return Sealed(binding.digest, binding.warnings + _forecast(binding, declaration))


# --- the verdict -------------------------------------------------------------

def _judge_fact(fact: _Bound, cand: dict, changes: list[Change]) -> dict:
    item, actual, message = fact.item, None, ""
    if item.operator == "from" and fact.expected is None:
        status, message = UNRESOLVED, fact.gap
    else:
        try:
            if cand.get("degraded"):
                raise _Unknown("the candidate could not be opened properly")
            held, actual = _holds(item, fact.attribute, fact.expected, cand, changes)
        except _Unknown as exc:
            status, message = UNRESOLVED, str(exc)
        else:
            # A wrong value is wrong whether or not anybody can say why.
            status = UNMET if not held else UNRESOLVED if fact.gap else MET
            if held:
                message = fact.gap or ""
            else:
                message = {
                    "changed": "it did not change",
                    "contains": f"{fact.expected!r} was not found",
                    "absent": f"{fact.expected!r} is still there",
                }.get(item.operator,
                      f"expected {fact.expected!r}, found {actual!r}")
    return {"id": item.id, "at": item.at, "attribute": fact.attribute,
            "operator": item.operator, "expected": fact.expected,
            "actual": actual, "status": status,
            "already_met": fact.already_met, "message": message}


def _permission_use(declaration: Declaration, allowed: list[Change]) -> list[dict]:
    used = []
    for permission in declaration.allow:
        # A recalculated total is a consequence, not the work: it cannot stand
        # in for the edit a permission was granted for.
        matched = sum(
            match_selector(permission.selector, change.location)
            and match_attributes(permission.attributes, change.attribute)
            for change in allowed
            if permission.kind != "edit" or not change.recalculated)
        used.append({"selector": permission.selector,
                     "attributes": list(permission.attributes),
                     "kind": permission.kind, "matched": matched,
                     "status": "used" if matched else "unused"})
    return used


def _shown(changes: list[Change]) -> str:
    places = [f"{c.location} ({c.attribute})" for c in changes[:10]]
    return ", ".join(places) + (", ..." if len(changes) > 10 else "")


def _unchecked(allowed: list[Change], facts: list[_Bound],
               human: CheckResult | None) -> list[str]:
    """Changes the declaration permits but that nothing else vouches for.

    A permission its own author wrote shows only that a change was intended.
    Content is vouched for by a requirement at that place; anything else — a
    removed image, a format, a chart — cannot be stated as a fact at all, so
    only a human policy that allows it can.  What is left is for a person.
    """
    checked = {(normalize(f.item.at), f.attribute) for f in facts}
    sanctioned = set()
    if human is not None and human.passed and not human.violations:
        sanctioned = {(normalize(c.location), c.attribute) for c in human.allowed}
    content, other = [], []
    for change in allowed:
        key = (normalize(change.location), change.attribute)
        if change.attribute in _CONTENT:
            if not change.recalculated and key not in checked:
                content.append(change)
        elif key not in sanctioned:
            other.append(change)
    said = []
    if content:
        said.append(f"{len(content)} permitted content change(s) have no requirement "
                    f"that says what they should be: {_shown(content)}")
    if other:
        said.append(f"{len(other)} change(s) outside content are permitted only by "
                    f"the declaration, and no requirement can check them: "
                    f"{_shown(other)}")
    return said


def _stored_results(facts: list[_Bound], judged: list[dict], cand: dict) -> list[str]:
    if cand["target"] != "excel" or cand.get("degraded"):
        return []
    return [f"require {f.item.id!r}: {f.item.at} is a formula; its stored result was "
            "compared, not recalculated"
            for f, row in zip(facts, judged)
            if row["status"] == MET and f.attribute == ATTR_VALUE
            and is_single_place(f.item.at)
            and _read(cand, f.item.at, ATTR_FORMULA) is not None]


def _human_check(baseline, candidate, policy: Policy, target: str, base: dict,
                 cand: dict, semantic_mode: str | None) -> CheckResult:
    if (semantic_mode is not None and _SEMANTIC_STRENGTH.index(semantic_mode)
            < _SEMANTIC_STRENGTH.index(policy.semantic.mode)):
        raise ValueError(f"the policy sets semantic mode {policy.semantic.mode!r}; "
                         f"verify cannot lower it to {semantic_mode!r}")
    return api._check_snapshots(baseline, candidate, policy, target, base, cand,
                                semantic_mode)


def verify(
    baseline: str | Path,
    candidate: str | Path,
    declaration: Declaration | str | Path,
    *,
    policy: Policy | str | Path | None = None,
    pin: str | None = None,
    semantic_mode: str | None = None,
) -> VerifyResult:
    """Judge an edit against its declaration and, if given, a human policy.

    Both must accept every change, so a declaration can narrow a policy but
    never widen it.  Anything unresolved ends as ``review``, pinned or not.
    """
    declaration = _load(declaration)
    if policy is not None and not isinstance(policy, Policy):
        policy = load_policy(policy)
    target = api.detect_target(baseline)
    if api.detect_target(candidate) != target:
        raise ValueError("baseline and candidate must be the same document type")
    for name in declaration.sources:
        if declaration.source_file(name).resolve() == Path(candidate).resolve():
            raise DeclarationError(f"source {name!r} is the candidate itself")

    base, cand = api.snapshot(baseline), api.snapshot(candidate)
    binding = _bind(baseline, declaration, target, base)
    changes = api._diff_snapshots(base, cand, target,
                                  align=declaration.mode == MODE_PAGE_EXTENSION)
    allowed, violations = evaluate(changes, declaration.to_policy())
    permissions = _permission_use(declaration, allowed)
    requirements = [_judge_fact(fact, cand, changes) for fact in binding.facts]
    human = (None if policy is None else
             _human_check(baseline, candidate, policy, target, base, cand,
                          semantic_mode))

    mismatch = []
    if pin is not None and pin != binding.digest:
        mismatch.append(f"digest is {binding.digest}, but {pin} was pinned: the "
                        "declaration, the baseline or a source changed since")
    review = list(declaration.review)
    warnings = list(binding.warnings)
    if not declaration.require:
        review.append("No requirement was declared, so nothing shows that the "
                      "work was done.")
    if human is not None and human.passed:
        if human.violations:
            review.append(f"The human policy only reports ({len(human.violations)} "
                          "finding(s)); a person has to read them.")
        if any(f.verdict in ("fail", "error") for f in human.semantic_findings):
            review.append("The human policy's semantic review raised findings.")
    for role, snap in (("baseline", base), ("candidate", cand)):
        if snap.get("degraded"):
            warnings.append(f"the {role} is damaged: {snap['degraded']}")
    review += _unchecked(allowed, binding.facts, human)
    warnings += _stored_results(binding.facts, requirements, cand)
    if human is not None:
        warnings += [f"policy: {warning}" for warning in human.warnings]

    states = {row["status"] for row in requirements}
    if (mismatch or violations or UNMET in states
            or base.get("degraded") or cand.get("degraded")
            or (human is not None and not human.passed)
            or any(p["kind"] == "edit" and p["status"] == "unused"
                   for p in permissions)):
        status = FAIL
    elif review or UNRESOLVED in states:
        status = REVIEW
    else:
        status = PASS

    return VerifyResult(
        status=status,
        assurance="pinned" if pin is not None and not mismatch else "self",
        digest=binding.digest,
        target=target,
        baseline=str(baseline),
        candidate=str(candidate),
        changes=changes,
        allowed=allowed,
        violations=violations,
        binding=mismatch,
        permissions=permissions,
        requirements=requirements,
        review=review,
        policy=human,
        warnings=warnings,
    )
