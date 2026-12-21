"""Declarations: what an agent says it will change, written before it edits.

A declaration is not a policy.  A policy is the human's trusted word; a
declaration is the editor's own, so it is stricter by construction: no
report-only mode, no ignored categories, no unnamed attributes, no bare "*"
permission.  It adds what a policy cannot say — the facts the finished
document must show, and where those facts come from.

This module knows only the format.  Whether a declaration fits a particular
document is checked in verify.py.
"""

from __future__ import annotations

import datetime
import math
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import yaml

from .core.model import ALL_ATTRIBUTES
from .core.policy import MODE_PAGE_EXTENSION, Policy, Rule, VALID_TARGETS
from .core.selector import _bounds, _split_sheet

MODES = ("normal_input", MODE_PAGE_EXTENSION)
KINDS = ("edit", "collateral")
OPERATORS = ("equals", "contains", "from", "absent", "changed")
SCOPED_OPERATORS = ("contains", "absent")
FACT_ATTRIBUTES = ("value", "formula", "text")
SOURCE_TASK = "task"
SOURCE_BASELINE = "baseline"

_KEYS = ("version", "task", "target", "mode", "sources", "allow", "preserve",
         "require", "review")
_CELL_PATH = r"table\d+!r\d+c\d+"
_WORD_PLACE = re.compile(
    rf"p\d+|{_CELL_PATH}(?:!{_CELL_PATH})*|(?:sdt|textbox)\d+(?:!{_CELL_PATH})*")


class DeclarationError(ValueError):
    """The declaration is malformed, or does not fit the documents it names."""


@dataclass
class Permission:
    selector: str
    attributes: list[str]
    kind: str = "edit"
    reason: str = ""


@dataclass
class Requirement:
    id: str
    at: str
    operator: str
    operand: Any
    attribute: str | None = None  # None: the document type's default
    evidence: dict | None = None  # {"source": id, "quote": text}


@dataclass
class Declaration:
    version: int
    task: str
    target: str = "auto"
    mode: str = "normal_input"
    sources: dict[str, str] = field(default_factory=dict)  # id -> path as written
    allow: list[Permission] = field(default_factory=list)
    preserve: list[Rule] = field(default_factory=list)
    require: list[Requirement] = field(default_factory=list)
    review: list[str] = field(default_factory=list)
    raw: dict = field(default_factory=dict)
    source_path: str = ""

    def to_policy(self) -> Policy:
        """The permissions as an ordinary strict, default-deny policy."""
        return Policy(
            target=self.target,
            mode=self.mode,
            allow=[Rule(p.selector, list(p.attributes)) for p in self.allow],
            protect=list(self.preserve),
            source_path=self.source_path,
        )

    def source_file(self, source_id: str) -> Path:
        return Path(self.source_path).parent / self.sources[source_id]


def is_single_place(at: str) -> bool:
    """One cell or one block, as opposed to a whole sheet or body."""
    if _WORD_PLACE.fullmatch(at):
        return True
    _sheet, separator, rest = _split_sheet(at)
    bounds = _bounds(rest) if separator == "!" else None
    return bounds is not None and bounds[:2] == bounds[2:]


class _Loader(yaml.SafeLoader):
    """YAML silently keeps the last of two equal keys; here that is an error."""

    def construct_mapping(self, node, deep=False):
        mapping = super().construct_mapping(node, deep=deep)
        if len(mapping) != len(node.value):
            raise DeclarationError("duplicate key in declaration, line "
                                   f"{node.start_mark.line + 1}")
        return mapping


def load_declaration(path: str | Path) -> Declaration:
    path = Path(path)
    try:
        raw = yaml.load(path.read_text(encoding="utf-8"), Loader=_Loader)
    except FileNotFoundError:
        raise DeclarationError(f"declaration not found: {path}") from None
    except (yaml.YAMLError, UnicodeDecodeError) as exc:
        raise DeclarationError(f"cannot parse declaration {path}: {exc}") from exc
    return parse_declaration(raw, source_path=str(path))


def _mapping(value, keys, where: str) -> dict:
    if not isinstance(value, dict):
        raise DeclarationError(f"{where} must be a mapping")
    for key in value:
        if key not in keys:
            raise DeclarationError(
                f"{where}: unknown key {key!r} (valid: {', '.join(keys)})")
    return value


def _list(raw: dict, key: str) -> list:
    value = raw.get(key)
    if value is None:
        return []
    if not isinstance(value, list):
        raise DeclarationError(f"{key} must be a list")
    return value


def _text(data: dict, key: str, where: str) -> str:
    value = data.get(key)
    if not isinstance(value, str) or not value.strip():
        raise DeclarationError(f"{where}: {key} must be a non-empty string")
    return value


def _choice(raw: dict, key: str, options, default: str) -> str:
    value = raw.get(key, default)
    if value not in options:
        raise DeclarationError(
            f"{key}: {value!r} is not one of {', '.join(options)}")
    return value


def _attributes(value, where: str, *, wildcard: bool) -> list[str]:
    if not isinstance(value, list) or not value:
        raise DeclarationError(f"{where}: attributes must be a non-empty list")
    for attribute in value:
        if attribute == "*" and wildcard:
            continue
        if not isinstance(attribute, str) or attribute not in ALL_ATTRIBUTES:
            raise DeclarationError(
                f"{where}: {attribute!r} is not an attribute that can be named here")
    return list(value)


def _permission(raw, where: str) -> Permission:
    _mapping(raw, ("selector", "attributes", "kind", "reason"), where)
    selector = _text(raw, "selector", where).strip()
    if selector == "*":
        raise DeclarationError(f'{where}: selector "*" allows everything; '
                               "name the places the task needs")
    return Permission(selector,
                      _attributes(raw.get("attributes"), where, wildcard=False),
                      _choice(raw, "kind", KINDS, "edit"),
                      _text(raw, "reason", where))


def _preserved(raw, where: str) -> Rule:
    _mapping(raw, ("selector", "attributes", "reason"), where)
    return Rule(_text(raw, "selector", where).strip(),
                _attributes(raw.get("attributes", ["*"]), where, wildcard=True))


def _fact_attribute(raw: dict, where: str) -> str | None:
    if "attribute" not in raw:
        return None
    return _choice(raw, "attribute", FACT_ATTRIBUTES, "")


def _source_id(raw: dict, known, where: str) -> str:
    source = _text(raw, "source", where)
    if source not in known:
        raise DeclarationError(f"{where}: unknown source {source!r} "
                               f"(declared: {', '.join(known)})")
    return source


def _operand(operator: str, value, known, where: str):
    if operator == "changed":
        if value is not True:
            raise DeclarationError(f"{where}: changed can only be true; "
                                   "use preserve for what must not change")
        return True
    if operator == "from":
        _mapping(value, ("source", "at", "attribute"), f"{where}: from")
        source = _source_id(value, known, where)
        if source == SOURCE_TASK:
            raise DeclarationError(f"{where}: the task has no cells to read from; "
                                   "use equals with a quote as evidence")
        at = _text(value, "at", where).strip()
        if not is_single_place(at):
            raise DeclarationError(f"{where}: from.at must be one cell or block")
        return {"source": source, "at": at,
                "attribute": _fact_attribute(value, where)}
    if operator == "equals":
        if isinstance(value, datetime.date):
            # Snapshots hold every date as an ISO date-time.
            if not isinstance(value, datetime.datetime):
                value = datetime.datetime.combine(value, datetime.time())
            return value.isoformat()
        if isinstance(value, float) and not math.isfinite(value):
            raise DeclarationError(f"{where}: equals must be a finite number")
        if isinstance(value, (bool, int, float)):
            return value
    if not isinstance(value, str) or not value:
        raise DeclarationError(
            f"{where}: {operator} must be a non-empty "
            + ("literal (for a cleared cell use changed or absent)"
               if operator == "equals" else "string"))
    return value


def _requirement(raw, known, where: str) -> Requirement:
    _mapping(raw, ("id", "at", "attribute", "evidence", *OPERATORS), where)
    name = _text(raw, "id", where)
    where = f"require {name!r}"
    operators = [key for key in OPERATORS if key in raw]
    if len(operators) != 1:
        raise DeclarationError(f"{where}: exactly one of {', '.join(OPERATORS)} "
                               f"is needed, found {len(operators)}")
    operator = operators[0]
    at = _text(raw, "at", where).strip()
    if not is_single_place(at):
        _sheet, separator, _rest = _split_sheet(at)
        if separator or operator not in SCOPED_OPERATORS:
            raise DeclarationError(f"{where}: at must be one cell or block (only "
                                   "contains/absent take a whole sheet or body)")
    evidence = None
    if raw.get("evidence") is not None:
        evidence = _mapping(raw["evidence"], ("source", "quote"),
                            f"{where}: evidence")
        _source_id(evidence, known, where)
        _text(evidence, "quote", where)
    return Requirement(name, at, operator,
                       _operand(operator, raw[operator], known, where),
                       _fact_attribute(raw, where), evidence)


def parse_declaration(raw: dict, *, source_path: str = "") -> Declaration:
    _mapping(raw, _KEYS, "declaration")
    if type(raw.get("version")) is not int or raw["version"] != 1:
        raise DeclarationError("declaration version must be 1")

    sources: dict[str, str] = {}
    for number, item in enumerate(_list(raw, "sources"), start=1):
        where = f"sources #{number}"
        _mapping(item, ("id", "path"), where)
        source = _text(item, "id", where)
        if source in sources or source in (SOURCE_TASK, SOURCE_BASELINE):
            raise DeclarationError(f"{where}: id {source!r} is already taken")
        sources[source] = _text(item, "path", where)
    known = (SOURCE_TASK, SOURCE_BASELINE, *sources)

    allow = [_permission(item, f"allow #{number}")
             for number, item in enumerate(_list(raw, "allow"), start=1)]
    if not allow:
        raise DeclarationError("allow must name at least one permission")

    require = [_requirement(item, known, f"require #{number}")
               for number, item in enumerate(_list(raw, "require"), start=1)]
    if len({item.id for item in require}) != len(require):
        raise DeclarationError("require ids must be unique")

    review = _list(raw, "review")
    if not all(isinstance(item, str) and item.strip() for item in review):
        raise DeclarationError("review entries must be non-empty strings")

    return Declaration(
        version=1,
        task=_text(raw, "task", "declaration"),
        target=_choice(raw, "target", VALID_TARGETS, "auto"),
        mode=_choice(raw, "mode", MODES, "normal_input"),
        sources=sources,
        allow=allow,
        preserve=[_preserved(item, f"preserve #{number}")
                  for number, item in enumerate(_list(raw, "preserve"), start=1)],
        require=require,
        review=list(review),
        raw=raw,
        source_path=source_path,
    )
