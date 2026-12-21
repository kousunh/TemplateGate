"""Manifest validation, sealing and verification for sets of Office edits."""

from __future__ import annotations

import hashlib
import json
from dataclasses import dataclass
from pathlib import Path

import yaml

from .api import detect_target, diff_report, snapshot
from .core.policy import Policy, load_policy
from .declaration import DeclarationError
from .verify import Sealed, _human_check, declare, verify


@dataclass
class _Item:
    baseline: Path
    candidate: Path
    declaration: Path | None
    exception: str | None
    reason: str


@dataclass
class BatchResult:
    status: str
    assurance: str
    digest: str
    summary: dict[str, int]
    unlisted: list[str]
    items: list[dict]

    @property
    def exit_code(self) -> int:
        return {"pass": 0, "fail": 1, "review": 3}[self.status]

    def to_dict(self) -> dict:
        return {"tool": "templategate", "kind": "verify-batch", **vars(self)}


class _Loader(yaml.SafeLoader):
    def construct_mapping(self, node, deep=False):
        mapping = super().construct_mapping(node, deep=deep)
        if len(mapping) != len(node.value):
            raise DeclarationError("duplicate key in batch manifest")
        return mapping


def _keys(data, allowed: set[str], context: str) -> None:
    if not isinstance(data, dict):
        raise DeclarationError(f"{context} must be a mapping")
    for key in data:
        if key not in allowed:
            raise DeclarationError(f"unknown {context} key: {key}")


def _string(data: dict, key: str) -> str:
    value = data.get(key)
    if not isinstance(value, str) or not value.strip() or "\0" in value:
        raise DeclarationError(f"batch {key} must be a non-empty string")
    return value


def _load(path: Path) -> tuple[dict, list[_Item], list[str]]:
    try:
        raw = yaml.load(path.read_text(encoding="utf-8"), Loader=_Loader)
    except yaml.YAMLError as exc:
        raise DeclarationError(f"invalid manifest {path}: {exc}") from exc
    _keys(raw, {"version", "declaration", "policy", "cover", "items"}, "manifest")
    if type(raw.get("version")) is not int or raw["version"] != 1:
        raise DeclarationError("expected batch version 1")
    if not isinstance(raw.get("items"), list) or not raw["items"]:
        raise DeclarationError("batch items must be a non-empty list")
    root = path.parent
    if "policy" in raw:
        _string(raw, "policy")
    default = root / _string(raw, "declaration") if "declaration" in raw else None
    seen: dict[str, set[Path]] = {"baseline": set(), "candidate": set()}
    items = []
    for row in raw["items"]:
        _keys(row, {"baseline", "candidate", "declaration", "unchanged", "reason"}, "item")
        baseline = root / _string(row, "baseline")
        candidate = root / _string(row, "candidate")
        if baseline.resolve() == candidate.resolve():
            # An original edited in place has no original left to compare with.
            raise DeclarationError(f"baseline and candidate are the same file: {baseline}")
        for role, file in (("baseline", baseline), ("candidate", candidate)):
            resolved = file.resolve()
            if resolved in seen[role]:
                raise DeclarationError(f"duplicate {role}: {file}")
            seen[role].add(resolved)

        exception = None
        declaration = default
        if "unchanged" in row:
            if row["unchanged"] is not True or "declaration" in row:
                raise DeclarationError("unchanged requires true and excludes an item declaration")
            exception = "unchanged"
            declaration = None
        elif "declaration" in row:
            exception = "declaration"
            declaration = root / _string(row, "declaration")
        elif default is None:
            raise DeclarationError(f"no declaration for {baseline}")
        reason = _string(row, "reason") if exception or "reason" in row else ""
        items.append(_Item(baseline, candidate, declaration, exception, reason))

    unlisted = []
    if "cover" in raw:
        cover = raw["cover"]
        _keys(cover, {"dir", "pattern"}, "cover")
        directory = root / _string(cover, "dir")
        pattern = _string(cover, "pattern")
        glob = Path(pattern)
        if (not directory.is_dir() or glob.anchor or not glob.parts
                or ".." in glob.parts or pattern.endswith("/")):
            raise DeclarationError("cover requires an existing directory and relative file pattern")
        unlisted = sorted(str(p) for p in directory.glob(pattern)
                          if p.is_file() and p.resolve() not in seen["baseline"])
    return raw, items, unlisted


def _digest(raw: dict, digests: list[str]) -> str:
    encoded = json.dumps({"manifest": raw, "items": digests}, sort_keys=True,
                         ensure_ascii=False, separators=(",", ":")).encode()
    return "sha256:" + hashlib.sha256(encoded).hexdigest()


def _seal(item: _Item) -> Sealed:
    if item.declaration is not None:
        return declare(item.baseline, item.declaration)
    digest = hashlib.sha256()
    with item.baseline.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return Sealed(digest="unchanged:" + digest.hexdigest(), warnings=[])


def declare_batch(manifest: str | Path) -> Sealed:
    raw, items, unlisted = _load(Path(manifest))
    warnings = [f"Unlisted baseline: {file}" for file in unlisted]
    digests = []
    for item in items:
        sealed = _seal(item)
        digests.append(sealed.digest)
        warnings.extend(f"{item.baseline}: {w}" for w in sealed.warnings)
    return Sealed(digest=_digest(raw, digests), warnings=warnings)


def _verify_item(item: _Item, policy, semantic_mode) -> tuple[str, dict]:
    if not item.candidate.is_file():
        return _seal(item).digest, {"status": "fail", "message": "Missing candidate"}
    if item.declaration is not None:
        result = verify(item.baseline, item.candidate, item.declaration,
                        policy=policy, semantic_mode=semantic_mode)
        return result.digest, result.to_dict()

    changes, degraded = diff_report(item.baseline, item.candidate)
    status = "fail" if changes or degraded else "pass"
    human = None
    if policy is not None:
        # Keep the same semantic mode floor as verify(), even for an exception.
        human = _human_check(item.baseline, item.candidate, policy, detect_target(item.baseline),
                             snapshot(item.baseline), snapshot(item.candidate), semantic_mode)
        if not human.passed:
            status = "fail"
        elif status == "pass" and (human.violations or any(
                f.verdict in ("fail", "error") for f in human.semantic_findings)):
            status = "review"
    return _seal(item).digest, {
        "status": status,
        "changes": [change.to_dict() for change in changes],
        "degraded": degraded,
        "policy": human.to_dict() if human is not None else None,
    }


def verify_batch(manifest: str | Path, *, policy=None, pin: str | None = None,
                 semantic_mode: str | None = None) -> BatchResult:
    path = Path(manifest)
    raw, items, unlisted = _load(path)
    if "policy" in raw:
        pinned_policy = path.parent / raw["policy"]
        # The manifest's policy is part of what was sealed; a caller may repeat
        # it but not put another in its place.
        if (policy is not None and not isinstance(policy, Policy)
                and Path(policy).resolve() != pinned_policy.resolve()) or isinstance(policy, Policy):
            raise DeclarationError(
                f"the manifest names the policy {raw['policy']!r}; "
                "--policy cannot replace it")
        policy = pinned_policy
    if policy is not None and not isinstance(policy, Policy):
        policy = load_policy(policy)
    summary = {"pass": 0, "fail": 0, "review": 0, "exceptions": 0}
    digests, reports = [], []
    for item in items:
        digest, result = _verify_item(item, policy, semantic_mode)
        digests.append(digest)
        summary[result["status"]] += 1
        if item.exception:
            summary["exceptions"] += 1
        reports.append({"baseline": str(item.baseline), "candidate": str(item.candidate),
                        "exception": item.exception, "reason": item.reason, "result": result})
    digest = _digest(raw, digests)
    status = "review" if summary["review"] else "pass"
    if summary["fail"] or unlisted or (pin is not None and pin != digest):
        status = "fail"
    assurance = "pinned" if pin == digest else "self"
    return BatchResult(status, assurance, digest, summary, unlisted, reports)
