"""Default-deny evaluation of observed changes against a trusted policy.

Order of precedence per change:
  1. structural category set to "ignore"  -> dropped (not even reported)
  2. matches a protect rule               -> violation ("protected")
  3. matches an allow rule                -> allowed
  4. otherwise                            -> violation ("not_allowed")

Violations are errors, except under ``mode: review_only``, where they are
reported as warnings so the run still passes.
"""

from __future__ import annotations

from collections import Counter

from .messages import message
from .model import (
    ATTR_TEXT,
    ATTR_VALUE,
    Change,
    SEVERITY_ERROR,
    SEVERITY_WARNING,
    STRUCTURAL_ATTRIBUTES,
    Violation,
)
from .policy import MODE_REVIEW_ONLY, Policy
from .selector import match_attributes, match_selector

# The policy parser checks rules against this same map, so a structural key
# that evaluates to nothing here is rejected there rather than ignored.
_STRUCTURAL_ATTRS = STRUCTURAL_ATTRIBUTES

# What somebody who allows a range without saying more has in mind.
_CONTENT_ATTRS = frozenset({ATTR_VALUE, ATTR_TEXT})


def evaluate(changes: list[Change], policy: Policy) -> tuple[list[Change], list[Violation]]:
    """Return (allowed_changes, violations)."""
    ignored_attrs = {
        attr
        for key, attr in _STRUCTURAL_ATTRS.items()
        if policy.structural_setting(key) == "ignore"
    }
    severity = SEVERITY_WARNING if policy.mode == MODE_REVIEW_ONLY else SEVERITY_ERROR

    allowed: list[Change] = []
    violations: list[Violation] = []
    for change in changes:
        if change.attribute in ignored_attrs:
            continue

        protected = any(
            match_selector(rule.selector, change.location)
            and match_attributes(rule.attributes, change.attribute)
            for rule in policy.protect
        )
        if protected:
            violations.append(
                Violation(
                    change=change,
                    rule="protected",
                    severity=severity,
                    message=f"protected attribute '{change.attribute}' changed",
                )
            )
            continue

        if any(
            match_selector(rule.selector, change.location)
            and match_attributes(rule.attributes, change.attribute)
            for rule in policy.allow
        ):
            allowed.append(change)
            continue

        violations.append(
            Violation(
                change=change,
                rule="not_allowed",
                severity=severity,
                message=(
                    f"change to '{change.attribute}' is not allowed "
                    "by the policy (default deny)"
                ),
            )
        )
    return allowed, violations


def breadth_warnings(allowed: list[Change], policy: Policy,
                     target: str) -> list[str]:
    """Allow rules that let through more than contents by not saying so.

    A rule without ``attributes`` allows every kind of change, so a range
    written down with its values in mind also permits splitting its merged
    cells.  The verdict stands.  This speaks up only when such a change
    really happened and no rule that names its attributes allows it too,
    because a warning on every ordinary edit would soon go unread.
    """
    counts: dict[int, Counter] = {}
    for change in allowed:
        if change.attribute in _CONTENT_ATTRS:
            continue
        matching = [
            number for number, rule in enumerate(policy.allow, start=1)
            if match_selector(rule.selector, change.location)
            and match_attributes(rule.attributes, change.attribute)
        ]
        if matching and all(policy.allow[number - 1].attributes_omitted
                            for number in matching):
            counts.setdefault(matching[0], Counter())[change.attribute] += 1

    return [
        message("breadth.allow_rule", number=number,
                selector=policy.allow[number - 1].selector,
                counts=", ".join(
                    f"{attribute} ({count})" for attribute, count in
                    sorted(counter.items(), key=lambda item: (-item[1], item[0]))),
                content=ATTR_TEXT if target == "word" else ATTR_VALUE)
        for number, counter in sorted(counts.items())
    ]
