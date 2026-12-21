"""English text reports for declaration verification."""

from __future__ import annotations


def _details(data: dict) -> list[str]:
    lines = [f"Binding: {message}" for message in data.get("binding", [])]
    if data.get("message"):
        lines.append(data["message"])
    for role, reason in data.get("degraded", {}).items():
        lines.append(f"Degraded {role}: {reason}")
    for change in data.get("changes", []):
        lines.append(f"Unexpected change: {change['location']} ({change['attribute']})")
    for violation in data.get("violations", []):
        change = violation["change"]
        lines.append(f"Violation: {change['location']} ({change['attribute']}) "
                     f"{violation['rule']} {violation['message']}".rstrip())
    for status in ("unmet", "unresolved"):
        for req in data.get("requirements", []):
            if req["status"] == status:
                message = req["message"] or f"expected {req['expected']!r}, found {req['actual']!r}"
                lines.append(f"{status.title()}: {req['id']} at {req['at']} "
                             f"({req['operator']}) {message}")
    for permission in data.get("permissions", []):
        if permission["status"] == "unused":
            lines.append(f"Unused {permission['kind']}: {permission['selector']} "
                         f"({', '.join(permission['attributes'])})")
    lines.extend(f"Review: {message}" for message in data.get("review", []))
    policy = data.get("policy")
    if policy:
        if not policy["passed"]:
            lines.append("Human policy failed")
        lines.extend(f"Policy: {line}" for line in _details(policy))
        for finding in policy["semantic"]["findings"]:
            if finding["verdict"] != "pass":
                lines.append(f"Policy: {finding['check']} {finding['verdict']} {finding['message']}")
    lines.extend(f"Warning: {message}" for message in data.get("warnings", []))
    return lines


def render(data: dict, *, pin: str | None = None) -> str:
    passed = "PASS (pinned)" if data["assurance"] == "pinned" else "SELF-CHECK PASS"
    headline = {"pass": passed, "fail": "FAIL", "review": "NEEDS REVIEW"}[data["status"]]
    lines = [headline, f"Digest: {data['digest']}"]
    if data["kind"] == "verify-batch":
        if pin is not None and pin != data["digest"]:
            lines.append("Binding: batch digest differs from the supplied pin")
        lines.extend(f"Unlisted baseline: {file}" for file in data["unlisted"])
        for item in data["items"]:
            result = item["result"]
            label = f"{result['status'].upper()} {item['baseline']} -> {item['candidate']}"
            if item["exception"]:
                label += f" [{item['exception']}: {item['reason']}]"
            lines.append(label)
            lines.extend(f"  {line}" for line in _details(result))
    else:
        lines.extend(_details(data))
    return "\n".join(lines)
