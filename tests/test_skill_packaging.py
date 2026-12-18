"""The agent skills and the Claude Code / Codex plugin packaging around them.

Nothing imports these files, so a typo in them breaks no other test — it
just makes a skill silently stop loading in whichever agent reads it, or
gets the plugin refused at directory submission.  These checks pin the
parts of the Agent Skills specification (https://agentskills.io/specification),
the Claude Code plugin and marketplace formats
(https://code.claude.com/docs/en/plugins-reference) and the Codex plugin
format and upload rules (https://developers.openai.com/plugins/build/plugins,
https://developers.openai.com/plugins/deploy/submission) that a loader or
validator would reject.

The plugin is the folder ``plugins/templategate/``, not the repository root: the
Claude directory refuses a plugin folder that holds program code unless the
organization is Verified.  The skills exist once, in that folder, and the OpenAI
ZIP is generated from it, so there is no second copy to drift.
"""

import importlib.util
import json
import re
import shlex
import subprocess
import zipfile
from pathlib import Path

import pytest
import yaml

ROOT = Path(__file__).parent.parent
PLUGIN = ROOT / "plugins" / "templategate"
SKILLS_DIR = PLUGIN / "skills"
SKILLS = sorted(SKILLS_DIR.glob("*/SKILL.md"))
EXPECTED_SKILLS = {"office-document-regression", "show-office-changes"}
CLAUDE_PLUGIN = PLUGIN / ".claude-plugin" / "plugin.json"
CLAUDE_MARKETPLACE = ROOT / ".claude-plugin" / "marketplace.json"
CODEX_PLUGIN = PLUGIN / ".codex-plugin" / "plugin.json"
CODEX_MARKETPLACE = ROOT / ".agents" / "plugins" / "marketplace.json"
COMPONENT_KEYS = {"commands", "agents", "skills", "hooks", "mcpServers",
                  "lspServers", "outputStyles", "themes"}

NAME = re.compile(r"^[a-z0-9]+(-[a-z0-9]+)*$")
SEMVER = re.compile(r"^\d+\.\d+\.\d+$")
LINK = re.compile(r"\]\(([^)#\s]+)\)")


def load(path):
    return json.loads(path.read_text(encoding="utf-8"))


def split_skill(path):
    text = path.read_text(encoding="utf-8")
    assert text.startswith("---\n"), "SKILL.md must open with YAML frontmatter"
    _, front, body = text.split("---\n", 2)
    return yaml.safe_load(front), body


def project_version():
    # tomllib is 3.11+; CI also runs 3.10.
    text = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    return re.search(r'^version = "([^"]+)"', text, re.M).group(1)


def builder():
    spec = importlib.util.spec_from_file_location(
        "build_plugin_zip", ROOT / "tools" / "build_plugin_zip.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


# --- the skills themselves -------------------------------------------------

def test_exactly_the_expected_skills_ship():
    """Pinned by name: losing one must fail here, not pass vacuously."""
    assert {p.parent.name for p in SKILLS} == EXPECTED_SKILLS


def tracked_files():
    try:
        out = subprocess.run(["git", "-C", str(ROOT), "ls-files"],
                             capture_output=True, text=True, check=True).stdout
    except (OSError, subprocess.CalledProcessError):
        pytest.skip("not a git checkout")
    return out.splitlines()


def test_there_is_one_copy_of_the_skills():
    """No root ``skills/`` or ``.agents/skills/`` tree or ``.codex/`` folder to drift from.

    Checked on tracked files: a sandbox or the user's own setup may put an
    untracked ``.codex/`` next to the checkout, and that never ships.
    """
    for path in tracked_files():
        assert not path.startswith(("skills/", ".codex/", ".claude/skills/", ".agents/skills/")), path


def test_no_symlinks_in_the_skills():
    for path in SKILLS_DIR.rglob("*"):
        assert not path.is_symlink(), path


@pytest.mark.parametrize("path", SKILLS, ids=lambda p: p.parent.name)
def test_frontmatter_follows_the_agent_skills_spec(path):
    front, body = split_skill(path)
    name = front["name"]
    assert NAME.match(name) and len(name) <= 64
    assert name == path.parent.name, "name must match the skill's directory"
    # Plugin-qualified names (templategate:<skill>) are capped at 64 by OpenAI.
    assert len(f"templategate:{name}") <= 64
    description = front["description"]
    assert isinstance(description, str) and 0 < len(description) <= 1024
    assert "<" not in description, "no XML tags in the description"
    if "compatibility" in front:
        assert 0 < len(front["compatibility"]) <= 500
    assert body.strip()


@pytest.mark.parametrize("path", SKILLS, ids=lambda p: p.parent.name)
def test_the_body_stays_short_and_its_links_resolve(path):
    _, body = split_skill(path)
    assert len(body.splitlines()) < 500
    links = [l for l in LINK.findall(body) if "://" not in l]
    for link in links:
        target = (path.parent / link).resolve()
        assert target.is_relative_to(path.parent.resolve()), f"escapes: {link}"
        assert target.is_file(), f"broken link: {link}"


def test_every_reference_file_is_linked_from_its_skill():
    """A reference nobody links to is dead weight the agent never reads."""
    for skill in SKILLS:
        _, body = split_skill(skill)
        linked = {Path(l).as_posix() for l in LINK.findall(body)}
        for ref in (skill.parent / "references").glob("*"):
            assert f"references/{ref.name}" in linked, ref
    refs = {p.name for p in SKILLS_DIR.glob("office-document-regression/references/*")}
    assert refs == {"mixed-editors.md", "reading-the-report.md"}


@pytest.mark.parametrize("path", SKILLS, ids=lambda p: p.parent.name)
def test_reference_files_are_one_level_deep(path):
    """Agents may only skim a file reached through another reference file."""
    for ref in (path.parent / "references").glob("*.md"):
        linked = [l for l in LINK.findall(ref.read_text(encoding="utf-8"))
                  if l.endswith(".md") and "://" not in l]
        assert not linked, f"{ref.name} links on to {linked}"


@pytest.mark.parametrize("path", SKILLS, ids=lambda p: p.parent.name)
def test_skills_do_not_install_from_a_moving_branch(path):
    text = path.read_text(encoding="utf-8")
    assert "refs/heads/" not in text and "main.zip" not in text


PIP_INSTALL = re.compile(
    r"\bpip(?:\d+(?:\.\d+)*)?(?:\.exe)?\b[^`\n]*?[ \t]+install\b[^`\n]*"
)
PINNED = re.compile(r"templategate(?:\[xls\])?==(\d+\.\d+\.\d+)")


def check_install_commands(text, version):
    """Check single-line shell examples, including pip global options."""
    assert not re.search(r"\bpipx\b", text)
    commands = PIP_INSTALL.findall(text.replace("\\\n", " "))
    assert commands, "expected a pip install example"
    for command in commands:
        try:
            tokens = shlex.split(command, comments=True)
        except ValueError as exc:
            raise AssertionError(f"invalid quoting: {command}") from exc
        assert "install" in tokens, command
        args = tokens[tokens.index("install") + 1:]
        assert len(args) == 1, command
        pin = PINNED.fullmatch(args[0])
        assert pin and pin.group(1) == version, command


@pytest.mark.parametrize("command", [
    "pip --quiet install 'templategate==1.2.3'",
    'python -m pip --isolated install "templategate[xls]==1.2.3"',
    "pip3 install templategate==1.2.3 # example",
])
def test_pinned_install_examples(command):
    check_install_commands(command, "1.2.3")


@pytest.mark.parametrize("command", [
    "pip --quiet install templategate",
    "pip --isolated install templategate",
    "python -m pip install templategate",
    "pip install templategate==1.2.2",
    "pip install 'templategate>=1.2.3'",
    "pip install --upgrade templategate==1.2.3",
    "pip install templategate==1.2.3 other",
    "pip install 'templategate==1.2.3",
    'pip install templategate==1.2.3"',
    "pipx install templategate==1.2.3",
])
def test_invalid_install_examples_are_not_hidden_by_a_valid_pin(command):
    with pytest.raises(AssertionError):
        check_install_commands(f"`pip install templategate==1.2.3`\n{command}", "1.2.3")


@pytest.mark.parametrize("path", SKILLS, ids=lambda p: p.parent.name)
def test_skill_install_hints_are_pinned_to_the_project_version(path):
    """The skills tell the user what to install; the pin moves with releases."""
    text = path.read_text(encoding="utf-8")
    front, _ = split_skill(path)
    minimum = f"Requires the templategate CLI {project_version()} or later"
    assert front["compatibility"].startswith(minimum)
    pins = PINNED.findall(text)
    assert pins, "name the exact templategate version to install"
    assert set(pins) == {project_version()}, "bump the SKILL.md pins on release"


@pytest.mark.parametrize("path", SKILLS, ids=lambda p: p.parent.name)
def test_skills_have_no_unpinned_pip_install(path):
    """Every ``pip install`` names exactly one ``templategate==x.y.z``; no
    ranges, no ``--upgrade``, no pipx and nothing else."""
    text = path.read_text(encoding="utf-8")
    check_install_commands(text, project_version())


# --- the plugin folder -----------------------------------------------------

def test_the_plugin_folder_holds_no_code():
    """The Claude directory takes code only from Verified organizations."""
    files = {path.removeprefix("plugins/templategate/") for path in tracked_files()
             if path.startswith("plugins/templategate/")}
    assert files == {
        ".claude-plugin/plugin.json", ".codex-plugin/plugin.json",
        "LICENSE", "README.md", "assets/logo.svg",
        "skills/office-document-regression/SKILL.md",
        "skills/office-document-regression/references/mixed-editors.md",
        "skills/office-document-regression/references/reading-the-report.md",
        "skills/show-office-changes/SKILL.md",
    }


def test_the_plugin_license_matches_the_repository():
    assert (PLUGIN / "LICENSE").read_text(encoding="utf-8") == (
        ROOT / "LICENSE").read_text(encoding="utf-8")


# --- manifests -------------------------------------------------------------

def check_common_manifest(data):
    assert data["name"] == "templategate"
    assert not data["name"].startswith(("claude-", "anthropic", "cc-plugin-"))
    assert SEMVER.match(data["version"])
    assert data["version"] == project_version(), "bump plugin versions on release"
    assert 0 < len(data["description"]) <= 1024
    assert 0 < len(data["author"]["name"]) <= 120
    assert data["license"] == "MIT"
    assert data["homepage"].startswith("https://")
    assert data["skills"] == "./skills/"
    assert (PLUGIN / data["skills"]).is_dir()


def test_the_claude_plugin_manifest():
    data = load(CLAUDE_PLUGIN)
    check_common_manifest(data)
    for key in ("documentationUrl", "supportUrl"):
        assert data[key].startswith("https://")
    assert "hooks" not in data and "mcpServers" not in data
    assert data["privacyPolicyUrl"] == PRIVACY_URL


PRIVACY_URL = "https://github.com/kousunh/TemplateGate#privacy"


def test_the_privacy_link_has_a_readme_section():
    """The directory follows privacyPolicyUrl, so the anchor must exist."""
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    assert re.search(r"^## Privacy$", readme, re.M)


def test_the_claude_marketplace_defers_to_the_plugin_manifest():
    """With a plugin.json present, ``strict: false`` plus component fields
    in the entry is a load error ("conflicting manifests")."""
    data = load(CLAUDE_MARKETPLACE)
    assert data["name"] == "templategate" and data["owner"]["name"]
    [entry] = data["plugins"]
    assert entry["name"] == load(CLAUDE_PLUGIN)["name"]
    assert entry["source"] == "./plugins/templategate"
    assert "strict" not in entry
    assert not COMPONENT_KEYS & entry.keys()
    assert "version" not in entry, "the version lives in plugin.json only"


def test_the_codex_plugin_manifest():
    data = load(CODEX_PLUGIN)
    check_common_manifest(data)
    assert len(data.get("keywords", [])) <= 25
    ui = data["interface"]
    for key, limit in (("displayName", 30), ("shortDescription", 30),
                       ("developerName", 80)):
        assert 0 < len(ui[key]) <= limit and "\n" not in ui[key], key
    assert 0 < len(ui["longDescription"]) <= 4000
    assert ui["category"] == "Productivity"
    assert ui["capabilities"] == []
    prompts = ui["defaultPrompt"]
    assert len(prompts) <= 3 and len(set(prompts)) == len(prompts)
    assert all(0 < len(p) <= 128 and "\n" not in p for p in prompts)
    for key in ("composerIcon", "logo"):
        assert ui[key].startswith("./") and (PLUGIN / ui[key]).is_file()
    assert ui["privacyPolicyURL"] == PRIVACY_URL
    for key in ("websiteURL", "supportURL"):
        assert ui[key].startswith("https://")
    # Skills-only: no MCP server, app or lifecycle hook to review.
    assert not {"mcpServers", "hooks", "apps"} & data.keys()


def test_codex_requires_local_execution_in_repository_and_zip(plugin_zip):
    assert load(CODEX_PLUGIN)["requires_local_executor"] is True
    with zipfile.ZipFile(plugin_zip) as zf:
        manifest = json.loads(zf.read(".codex-plugin/plugin.json"))
    assert manifest["requires_local_executor"] is True


def test_the_claude_and_codex_manifests_agree():
    claude, codex = load(CLAUDE_PLUGIN), load(CODEX_PLUGIN)
    for key in ("name", "version", "description", "author", "homepage",
                "repository", "license", "keywords", "skills"):
        assert claude[key] == codex[key], key


def test_the_codex_marketplace():
    data = load(CODEX_MARKETPLACE)
    assert data["name"] and data["interface"]["displayName"]
    [entry] = data["plugins"]
    assert entry["name"] == load(CODEX_PLUGIN)["name"]
    assert entry["source"] == {"source": "local", "path": "./plugins/templategate"}
    assert entry["policy"]["installation"] == "AVAILABLE"
    assert entry["policy"]["authentication"] == "ON_INSTALL"
    assert entry["category"] == "Productivity"


# --- the OpenAI submission ZIP --------------------------------------------

@pytest.fixture(scope="module")
def plugin_zip(tmp_path_factory):
    path = tmp_path_factory.mktemp("zip") / "plugin.zip"
    builder().build(path)
    return path


def test_the_zip_holds_exactly_the_plugin(plugin_zip):
    with zipfile.ZipFile(plugin_zip) as zf:
        assert zf.testzip() is None
        names = zf.namelist()
    # Pinned, not derived from the directory, so a stray file fails here.
    assert set(names) == {
        ".codex-plugin/plugin.json", "LICENSE", "README.md", "assets/logo.svg",
        "skills/office-document-regression/SKILL.md",
        "skills/office-document-regression/references/mixed-editors.md",
        "skills/office-document-regression/references/reading-the-report.md",
        "skills/show-office-changes/SKILL.md",
    }
    assert len(names) == len(set(names))


def test_the_zip_refuses_untracked_skill_files(tmp_path):
    stray = SKILLS_DIR / "show-office-changes" / "draft-notes.md"
    tracked_files()  # skips outside a git checkout
    stray.write_text("scratch", encoding="utf-8")
    try:
        with pytest.raises(ValueError, match="untracked"):
            builder().build(tmp_path / "x.zip")
    finally:
        stray.unlink()


def test_zip_paths_are_safe_and_within_upload_limits(plugin_zip):
    with zipfile.ZipFile(plugin_zip) as zf:
        infos = zf.infolist()
    assert len(infos) <= 5000
    assert plugin_zip.stat().st_size <= 100 * 1024 * 1024
    assert sum(i.file_size for i in infos) <= 512 * 1024 * 1024
    folded = set()
    for info in infos:
        name = info.filename
        assert not name.startswith("/") and "\\" not in name and ".." not in name.split("/")
        assert len(name.split("/")) <= 20
        assert info.file_size <= 100 * 1024 * 1024
        assert not name.split("/")[0].startswith(".") or name == ".codex-plugin/plugin.json"
        assert name.casefold() not in folded
        folded.add(name.casefold())


def test_zip_contents_match_the_repository_byte_for_byte(plugin_zip):
    with zipfile.ZipFile(plugin_zip) as zf:
        for path in SKILLS_DIR.rglob("*"):
            if path.is_file():
                arc = "skills/" + path.relative_to(SKILLS_DIR).as_posix()
                assert zf.read(arc) == path.read_bytes(), arc
        for name in (".codex-plugin/plugin.json", "LICENSE", "README.md",
                     "assets/logo.svg"):
            assert zf.read(name) == (PLUGIN / name).read_bytes()


def test_zip_text_uses_lf_even_on_windows(plugin_zip):
    with zipfile.ZipFile(plugin_zip) as zf:
        for name in zf.namelist():
            if name == "LICENSE" or name.endswith((".md", ".svg", ".json")):
                assert b"\r\n" not in zf.read(name), name


def test_gitattributes_text_rules_set_lf():
    """The Claude directory rejects a line-ending rule without eol=lf."""
    lines = (ROOT / ".gitattributes").read_text(encoding="utf-8").splitlines()
    rules = [line.split() for line in lines if line.strip() and not line.startswith("#")]
    for pattern, *attributes in rules:
        if any(a.split("=")[0] in {"text", "eol", "crlf"} for a in attributes):
            assert "eol=lf" in attributes, f"{pattern} needs eol=lf"


def test_the_zip_build_is_reproducible(plugin_zip, tmp_path):
    again = builder().build(tmp_path / "again.zip")
    assert again.read_bytes() == plugin_zip.read_bytes()
