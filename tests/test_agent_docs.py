"""The declare → verify workflow as the skill, the READMEs and the listings tell it.

Nothing executes these documents, so they can drift from the tool in ways no
other test sees: a flag the CLI does not have, a declaration example that no
longer parses, a listing text that differs from the manifest it was copied
from.  An agent follows the skill literally, so a wrong example there is a
wrong edit somewhere else.
"""

import contextlib
import io
import json
import re
import shlex
import shutil
from pathlib import Path

import pytest
import yaml

from templategate.cli import main

ROOT = Path(__file__).parent.parent
PLUGIN = ROOT / "plugins" / "templategate"
SKILL = PLUGIN / "skills" / "office-document-regression" / "SKILL.md"
REFERENCES = SKILL.parent / "references"
README_EN = ROOT / "README.md"
README_JA = ROOT / "README.ja.md"
RATIONALE = ROOT / "docs" / "agent-verification.md"
SUBMISSION = ROOT / "docs" / "plugin-submission.md"
CLAUDE_CHECKLIST = ROOT / "docs" / "submission" / "claude-directory-checklist.md"
OPENAI_CHECKLIST = ROOT / "docs" / "submission" / "openai-directory-checklist.md"
EXAMPLE = ROOT / "examples" / "excel-quantity-update.declaration.yaml"

WORKFLOW_DOCS = [SKILL, README_EN, README_JA, PLUGIN / "README.md",
                 REFERENCES / "reading-the-report.md",
                 REFERENCES / "mixed-editors.md"]

FENCE = re.compile(r"^[ \t]*```(\w*)\n(.*?)^[ \t]*```", re.S | re.M)
DECLARATION_KEYS = {"version", "task", "target", "mode", "sources", "allow",
                    "preserve", "require", "review"}
MANIFEST_KEYS = {"version", "declaration", "policy", "cover", "items"}
ITEM_KEYS = {"baseline", "candidate", "declaration", "unchanged", "reason"}


def text(path):
    return path.read_text(encoding="utf-8")


def blocks(path, language):
    return [body for lang, body in FENCE.findall(text(path)) if lang == language]


def yaml_documents(path):
    """Fenced YAML that is a whole document, not a fragment of one."""
    out = []
    for body in blocks(path, "yaml"):
        try:
            data = yaml.safe_load(body)
        except yaml.YAMLError:
            continue
        if isinstance(data, dict):
            out.append(data)
    return out


def declarations(path):
    return [d for d in yaml_documents(path) if "task" in d]


def manifests(path):
    return [d for d in yaml_documents(path) if "items" in d]


def help_text(command):
    out = io.StringIO()
    with contextlib.redirect_stdout(out), pytest.raises(SystemExit) as stop:
        main([command, "--help"])
    assert stop.value.code == 0
    return out.getvalue()


def documented_commands(path, command):
    """``templategate <command> …`` lines from the shell examples, joined."""
    found = []
    for body in blocks(path, "bash"):
        joined = body.replace("\\\n", " ")
        for line in joined.splitlines():
            line = line.strip()
            if line.startswith(f"templategate {command} "):
                found.append(line)
    return found


# --- the skill tells the declared workflow, in order ------------------------

def test_the_skill_declares_before_it_edits_and_verifies_after():
    body = text(SKILL)
    order = [body.index(marker) for marker in (
        "### 3. Write the declaration", "### 4. Declare",
        "### 5–6. Edit, then verify", "### 7. Act on the exit code")]
    assert order == sorted(order)
    assert "templategate declare --baseline" in body
    assert "templategate verify --baseline" in body


def test_the_skill_keeps_a_human_policy_binding():
    body = text(SKILL)
    assert "A policy that exists is\nbinding on every route" in body
    assert "A human policy outranks your declaration" in body
    [verify] = [c for c in documented_commands(SKILL, "verify") if "--baseline" in c]
    assert "--policy" in verify


def test_the_skill_never_lets_the_agent_refit_or_pin_itself():
    body = text(SKILL)
    assert "NEVER change the declaration after you start editing" in body
    assert "never pin your own run" in body
    assert "NEVER invent evidence" in body
    # The older rules still stand next to the new ones.
    assert "NEVER modify the policy file to make a failing check pass" in body
    assert "NEVER run `templategate suggest`" in body


def test_the_skill_does_not_call_a_self_check_or_a_review_a_pass():
    body = text(SKILL)
    assert "NEVER present a self-check as approval" in body
    assert "`assurance: self`" in body and "`assurance: pinned`" in body
    review = body[body.index("- `3` (needs review)"):body.index("- `2`: an execution error")]
    assert "Never describe\n  this as a pass" in review
    assert "unresolved" in review and "`review[]`" in review


def test_the_skill_falls_back_on_a_cli_without_verify():
    """The pinned CLI version may predate ``verify``; the skill must notice."""
    body = text(SKILL)
    assert "templategate verify --help" in body
    assert "## The policy-only route" in body
    assert "(#the-policy-only-route)" in body
    assert documented_commands(SKILL, "check")


def test_the_report_reference_explains_every_verify_list():
    body = text(REFERENCES / "reading-the-report.md")
    for field in ("`binding[]`", "`violations[]`", "`policy`", "`requirements[]`",
                  "`permissions[]`", "`review[]`", "`unlisted[]`",
                  "status: unmet", "status: unresolved", "status: unused"):
        assert field in body, field
    assert "- The verify report" in body  # listed in the contents


# --- documented commands exist ---------------------------------------------

@pytest.mark.parametrize("command", ["declare", "verify"])
@pytest.mark.parametrize("path", [SKILL, README_EN, README_JA],
                         ids=lambda p: p.name)
def test_documented_flags_are_real(path, command):
    known = set(re.findall(r"--[a-z][a-z-]*", help_text(command)))
    commands = documented_commands(path, command)
    assert commands, f"{path.name} shows no `templategate {command}`"
    for line in commands:
        line = line.replace("[", " ").replace("]", " ")
        used = {token for token in shlex.split(line, comments=True)
                if token.startswith("--")}
        assert used <= known, f"{path.name}: {sorted(used - known)}"


@pytest.mark.parametrize("path", [SKILL, README_EN, README_JA],
                         ids=lambda p: p.name)
def test_both_single_and_batch_forms_are_shown(path):
    for command in ("declare", "verify"):
        lines = documented_commands(path, command)
        assert any("--batch" in line for line in lines), command
        assert any("--declaration" in line for line in lines), command


# --- documented declarations and manifests ---------------------------------

@pytest.mark.parametrize("path", [SKILL, README_EN, README_JA],
                         ids=lambda p: p.name)
def test_declaration_examples_use_only_the_schema(path):
    found = declarations(path)
    assert found, f"{path.name} shows no declaration"
    for declaration in found:
        assert set(declaration) <= DECLARATION_KEYS
        assert declaration["version"] == 1 and declaration["task"].strip()
        for rule in declaration["allow"]:
            assert rule["selector"] != "*"
            assert rule["attributes"] and "*" not in rule["attributes"]
            assert rule.get("kind", "edit") in ("edit", "collateral")
        for entry in declaration["require"]:
            operators = set(entry) & {"equals", "contains", "from", "absent", "changed"}
            assert len(operators) == 1, entry
            if operators & {"equals", "contains"}:
                quote = entry["evidence"]["quote"]
                assert entry["evidence"]["source"] == "task"
                assert quote in declaration["task"]
                assert str(entry[operators.pop()]) in quote


@pytest.mark.parametrize("path", [SKILL, README_EN, README_JA],
                         ids=lambda p: p.name)
def test_declaration_examples_parse(path):
    declaration = pytest.importorskip("templategate.declaration")
    for raw in declarations(path):
        declaration.parse_declaration(raw)


@pytest.mark.parametrize("path", [SKILL, README_EN, README_JA],
                         ids=lambda p: p.name)
def test_manifest_examples_follow_the_batch_rules(path):
    found = manifests(path)
    assert found, f"{path.name} shows no batch manifest"
    for manifest in found:
        assert set(manifest) <= MANIFEST_KEYS
        assert set(manifest["cover"]) == {"dir", "pattern"}
        kinds = set()
        for item in manifest["items"]:
            assert set(item) <= ITEM_KEYS and {"baseline", "candidate"} <= set(item)
            exception = {"declaration", "unchanged"} & set(item)
            assert len(exception) <= 1
            if exception:
                assert item["reason"].strip(), "an exception needs a reason"
                kinds |= exception
            else:
                assert "reason" not in item
        assert kinds == {"declaration", "unchanged"}, "show both exceptions"


def test_the_collateral_fragment_never_allows_a_formula():
    [fragment] = [yaml.safe_load(b) for b in blocks(REFERENCES / "mixed-editors.md", "yaml")]
    [rule] = fragment
    assert rule["kind"] == "collateral" and rule["attributes"] == ["value"]


# --- the skill's example, run for real -------------------------------------

@pytest.fixture
def skill_declaration(tmp_path):
    [raw] = declarations(SKILL)
    path = tmp_path / "task.declaration.yaml"
    path.write_text(yaml.safe_dump(raw, allow_unicode=True), encoding="utf-8")
    return path


def test_the_skill_example_passes_as_a_self_check(fixtures, skill_declaration):
    templategate = pytest.importorskip("templategate.verify")
    sealed = templategate.declare(fixtures["excel_baseline"], skill_declaration)
    assert sealed.digest.startswith("sha256:")
    result = templategate.verify(fixtures["excel_baseline"], fixtures["excel_good"],
                                 skill_declaration)
    assert (result.status, result.assurance) == ("pass", "self")
    pinned = templategate.verify(fixtures["excel_baseline"], fixtures["excel_good"],
                                 skill_declaration, pin=sealed.digest)
    assert (pinned.status, pinned.assurance) == ("pass", "pinned")


def test_the_skill_example_fails_an_untouched_copy_and_a_bad_edit(
        fixtures, skill_declaration, tmp_path):
    templategate = pytest.importorskip("templategate.verify")
    untouched = tmp_path / "untouched.xlsx"
    shutil.copyfile(fixtures["excel_baseline"], untouched)
    for candidate in (untouched, fixtures["excel_bad"]):
        result = templategate.verify(fixtures["excel_baseline"], candidate,
                                     skill_declaration)
        assert result.status == "fail" and result.exit_code == 1


def test_a_human_policy_still_decides_the_skill_example(
        fixtures, skill_declaration, tmp_path):
    """The declaration allows B4:B5; a policy that allows only B4 wins."""
    templategate = pytest.importorskip("templategate.verify")
    policy = tmp_path / "narrow.policy.yaml"
    policy.write_text(
        'version: 1\ntarget: excel\nallow:\n'
        '  - selector: "計画表!B4"\n    attributes: [value]\n', encoding="utf-8")
    result = templategate.verify(fixtures["excel_baseline"], fixtures["excel_good"],
                                 skill_declaration, policy=policy)
    assert result.status == "fail"


def test_the_readme_example_is_the_shipped_example_file():
    if not EXAMPLE.is_file():
        pytest.skip("example file not written yet")
    shipped = yaml.safe_load(text(EXAMPLE))
    for path in (README_EN, README_JA):
        [shown] = declarations(path)
        assert shown["task"] == shipped["task"]
        assert [r["selector"] for r in shown["allow"]] == [
            r["selector"] for r in shipped["allow"]]
        shown_ids = {r["id"] for r in shown["require"]}
        assert shown_ids <= {r["id"] for r in shipped["require"]}
        assert f"examples/{EXAMPLE.name}" in text(path)


# --- READMEs and rationale --------------------------------------------------

@pytest.mark.parametrize("path, heading", [
    (README_EN, "## Without a policy: declare, then verify"),
    (README_JA, "## ポリシーなしで使う: 宣言してから検証する"),
], ids=["en", "ja"])
def test_the_readmes_explain_statuses_and_exit_codes(path, heading):
    body = text(path)
    start = body.index(heading)
    section = body[start:body.index("\n## ", start + 1)]
    for row in ("| 0 | `pass` |", "| 1 | `fail` |", "| 3 | `review` |", "| 2 | — |"):
        assert row in section, row
    for word in ("`self`", "`pinned`", "SELF-CHECK PASS", "--pin", "--policy",
                 "docs/agent-verification.md"):
        assert word in section, word


def test_the_readme_anchors_resolve():
    assert "(#without-a-policy-declare-then-verify)" in text(README_EN)
    assert "(#ポリシーなしで使う-宣言してから検証する)" in text(README_JA)


def test_the_rationale_covers_the_decisions_and_the_limits():
    body = text(RATIONALE)
    for heading in ("## The problem", "## The workflow", "## What a result is worth",
                    "## Known limits",
                    "### A self-authored rule is circular",
                    "### A human policy is binding without any subset logic",
                    "### Missing work needs two rules",
                    "### Evidence is citation, not truth",
                    "### Unresolved never passes",
                    "### Batch exceptions are verified, not skipped"):
        assert heading in body, heading
    assert "docs/agent-verification.md" in text(ROOT / "CHANGELOG.md")


# --- submission materials ---------------------------------------------------

def manifest(name):
    return json.loads(text(PLUGIN / name / "plugin.json"))


def test_listing_texts_describe_verification_not_only_check():
    description = manifest(".claude-plugin")["description"]
    assert "the work was done and nothing else changed" in description
    long_description = manifest(".codex-plugin")["interface"]["longDescription"]
    for claim in ("declares", "always binding", "self-check", "needing review",
                  "never install anything"):
        assert claim in long_description, claim


def test_paste_ready_listing_texts_match_the_manifests():
    description = manifest(".claude-plugin")["description"]
    long_description = manifest(".codex-plugin")["interface"]["longDescription"]
    assert description in text(CLAUDE_CHECKLIST)
    assert long_description in text(CLAUDE_CHECKLIST)
    assert long_description in text(OPENAI_CHECKLIST)
    marketplace = json.loads(text(ROOT / ".claude-plugin" / "marketplace.json"))
    assert marketplace["plugins"][0]["description"] == description


def test_submission_notes_hold_the_listing_until_verify_is_released():
    body = text(SUBMISSION)
    assert "## Agent verification (since 0.4.0)" in body
    assert "Release first" in body
    for checklist in (CLAUDE_CHECKLIST, OPENAI_CHECKLIST):
        assert "only from the release that ships\n> `verify`" in text(checklist)


def test_the_plugin_readme_says_what_each_result_means():
    body = text(PLUGIN / "README.md")
    for term in ("Self-check pass", "Pass (pinned)", "Needs review", "Fail"):
        assert f"**{term}**" in body, term
