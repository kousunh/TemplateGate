"""The agent skill and its plugin marketplace entry.

Nothing imports these files, so a typo in them breaks no other test — it
just makes the skill silently stop loading in whichever agent reads it.
These checks pin the parts of the Agent Skills specification
(https://agentskills.io/specification) and of the Claude Code marketplace
format that a loader would reject.
"""

import json
import re
from pathlib import Path

import pytest
import yaml

ROOT = Path(__file__).parent.parent
SKILLS = sorted((ROOT / "skills").glob("*/SKILL.md"))
MARKETPLACE = ROOT / ".claude-plugin" / "marketplace.json"

NAME = re.compile(r"^[a-z0-9]+(-[a-z0-9]+)*$")
LINK = re.compile(r"\]\(([^)#\s]+)\)")


def split_skill(path):
    text = path.read_text(encoding="utf-8")
    assert text.startswith("---\n"), "SKILL.md must open with YAML frontmatter"
    _, front, body = text.split("---\n", 2)
    return yaml.safe_load(front), body


def test_the_skills_directory_is_not_empty():
    """A glob that matches nothing would make the tests below vacuous."""
    assert SKILLS


@pytest.mark.parametrize("path", SKILLS, ids=lambda p: p.parent.name)
def test_frontmatter_follows_the_agent_skills_spec(path):
    front, _ = split_skill(path)
    name = front["name"]
    assert NAME.match(name) and len(name) <= 64
    assert name == path.parent.name, "name must match the skill's directory"
    description = front["description"]
    assert isinstance(description, str) and 0 < len(description) <= 1024
    assert "<" not in description, "no XML tags in the description"
    if "compatibility" in front:
        assert 0 < len(front["compatibility"]) <= 500


@pytest.mark.parametrize("path", SKILLS, ids=lambda p: p.parent.name)
def test_the_body_stays_short_and_its_links_resolve(path):
    _, body = split_skill(path)
    assert len(body.splitlines()) < 500
    links = [l for l in LINK.findall(body) if "://" not in l]
    for link in links:
        assert (path.parent / link).is_file(), f"broken link: {link}"


@pytest.mark.parametrize("path", SKILLS, ids=lambda p: p.parent.name)
def test_reference_files_are_one_level_deep(path):
    """Agents may only skim a file reached through another reference file."""
    for ref in (path.parent / "references").glob("*.md"):
        linked = [l for l in LINK.findall(ref.read_text(encoding="utf-8"))
                  if l.endswith(".md") and "://" not in l]
        assert not linked, f"{ref.name} links on to {linked}"


def test_the_marketplace_lists_every_shipped_skill():
    data = json.loads(MARKETPLACE.read_text(encoding="utf-8"))
    assert data["name"] and data["owner"]["name"]
    listed = set()
    for plugin in data["plugins"]:
        assert plugin["name"] and plugin["source"].startswith("./")
        for skill in plugin["skills"]:
            assert skill.startswith("./") and ".." not in skill
            assert (ROOT / skill / "SKILL.md").is_file()
            listed.add(Path(skill).name)
    assert listed == {p.parent.name for p in SKILLS}
