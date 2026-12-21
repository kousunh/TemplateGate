# Claude plugin directory: pre-submission audit

> **Layout change after this audit.** The portal's validation refused the
> repository root as the plugin folder: it holds program code, which the
> directory accepts only from Verified organizations. The plugin now lives in
> `plugins/templategate/`. Paths below that start at `.claude-plugin/plugin.json`,
> `.codex-plugin/`, `.agents/skills/` or `assets/logo.svg` describe the audited
> layout; see [plugin-submission.md](../plugin-submission.md) for the current one.

> **Update (branch `feat/agent-verification`, unreleased).** The
> `office-document-regression` skill now follows declare → edit → verify, and
> the description, long description and first example prompt below were
> rewritten to match. The skill needs a CLI that has `templategate verify`;
> `0.3.1` on PyPI does not, and with it the skill falls back to the policy
> route. **Submit or update the listing only from the release that ships
> `verify`**, after its version and pins are bumped. See "Agent verification"
> in [plugin-submission.md](../plugin-submission.md). No component was added:
> still two skills, no hooks, MCP servers or scripts, nothing sent anywhere.

Audit of `kousunh/TemplateGate`, now integrated on `integrate/plugin-submission`
(the earlier audit and fix branches are merged into it), against the official
requirements as published on 2026-12-18. Nothing has been submitted, tagged or
released.

**Update (branch `cloud/claude-directory-fixes`):** the owner decided the open
questions and proposals P-A to P-F were applied. Statuses below are updated;
the original findings are kept for reference.

**Update (second review, against [CHK], [SUB] and [REF] read in full):** N-1
was not a gap (see the item); L-7, the icon note, the data-handling questions
and the toggle name were corrected. The submission is planned with the
`v0.3.1` tag. The release commit has raised every version and pin to
`0.3.1`; remaining mentions of `0.3.0` describe the state at audit time or the
old `v0.3.0` tag.

Status legend: **PASS** = meets the requirement · **GAP** = missing or likely
to be flagged · **DECIDE** = needs the owner's decision · **FIXED** = fixed in
this branch.

## Sources

| Key | URL |
| --- | --- |
| [CHK] | https://claude.com/docs/plugins/pre-submission-checklist |
| [SUB] | https://claude.com/docs/plugins/submit |
| [PUB] | https://claude.com/docs/directory/publish |
| [POL] | https://support.claude.com/en/articles/13145358-anthropic-software-directory-policy |
| [REF] | https://code.claude.com/docs/en/plugins-reference |
| [MKT] | https://code.claude.com/docs/en/plugins/marketplace-reference |
| [SKL] | https://code.claude.com/docs/en/skills |
| [SPEC] | https://agentskills.io/specification |

The portal itself (https://claude.ai/directory/manage) needs a signed-in paid
account and could not be read. The form fields below come from [SUB]. Check
them against the live form before you paste anything.

## Local validation (run in this audit)

```text
$ claude plugin validate --strict --profile directory .     # Claude Code 2.1.352
√ These checks found nothing to report
√ Validation passed
$ claude plugin validate --strict .claude-plugin/marketplace.json
√ Validation passed
$ python -m pytest -q tests/test_skill_packaging.py
all passed (`tests/test_skill_packaging.py`)
```

`--profile directory` comes from `claude plugin validate --help` (Claude Code
2.1.352): it also fails the run when the directory would refuse the plugin on
a check the CLI runs. None of the source pages mentions it.

Re-run on `cloud/claude-directory-fixes` after the fixes:

```text
$ claude plugin validate --strict --profile directory .     # Claude Code 2.1.352
√ These checks found nothing to report
√ Validation passed
$ claude plugin validate --strict .claude-plugin/marketplace.json
√ Validation passed
$ python -m pytest -q
full suite passed
```

The CLI still notes "Hosts not read for: skills (2)": the skills run the local
`templategate` CLI, which the validator cannot inspect. That CLI makes no
network calls with `semantic: off`, and the skills no longer run `pip`.

Original note: "Hosts not read for: skills (2)" (reason `process`). The skills
run a local process (`templategate`, `pip`), so the validator cannot tell
which hosts they reach. See item N-2. The portal also runs a safety scan and a
policy review that the CLI does not [CHK].

## Checklist

### Repository and layout

| # | Requirement | Status | Evidence |
| --- | --- | --- | --- |
| L-1 | Folder contains `.claude-plugin/plugin.json` [CHK] | PASS | Plugin folder = repo root |
| L-2 | One plugin per submission; in a marketplace repo, submit each plugin folder [CHK] | PASS | `marketplace.json` lists one plugin, `"source": "./"`. Submit with the plugin path empty (repo root) |
| L-3 | No `..` paths; all used files inside the plugin folder [CHK] | PASS | Only `./.agents/skills/` and `./assets/logo.svg` are referenced |
| L-4 | No symlinks, submodules or LFS pointers [CHK] | PASS | `git ls-files -s` shows no mode 120000/160000 entries; a test guards symlinks in skills |
| L-5 | No `.DS_Store` / `Thumbs.db` / `desktop.ini` / `__MACOSX` [CHK] | PASS | None tracked |
| L-6 | Names valid on Windows and macOS; folder names `[A-Za-z0-9._-]` [CHK] | PASS | |
| L-7 | No `export-ignore` or `export-subst` in any `.gitattributes` [CHK] | PASS | Only `text`/`binary` attributes |
| L-7a | Every line-ending rule in `.gitattributes` sets `eol=lf` (found by the portal's validation, which rejected `v0.3.1`) | PASS | `test_gitattributes_text_rules_set_lf` |
| L-8 | Repo < 50 MiB archived, < 10,000 entries, each file < 5 MiB [CHK] | PASS | `git archive` ≈ 0.9 MB, 93 tracked files, largest < 256 KiB |
| L-9 | Each non-image file < 256 KiB; ≤ 512 files; only text, images and fonts (no other binaries) [CHK] | PASS | Text files (`.py`, `.md`, `.yml`, `.json`, `.svg`, ...) plus one binary image, `assets/logo-512.png`; images (PNG, SVG) are allowed [CHK], so the PNG is not a binary-file problem. Office fixtures are generated at test time, not committed |
| L-10 | Readable source, not minified or packed [CHK] | PASS | |

Because the plugin folder is the whole repository, the directory scans the
Python package, tests, GitHub Action and docs as plugin content. That is
allowed. Note that L-9 only stays a PASS while no `.xlsx`/`.docx` binary is
committed. Committing one would get the submission **held**.

### Manifest (`.claude-plugin/plugin.json`)

| # | Requirement | Status | Evidence |
| --- | --- | --- | --- |
| M-1 | `name` is lowercase kebab-case, ≤ 64 chars, ASCII [CHK][REF] | PASS | `templategate` |
| M-2 | Not a reserved or official-sounding name; no `claude-`/`anthropic-` prefix [CHK][REF] | PASS | |
| M-3 | Name not taken by another organization's plugin [CHK][SUB] | DECIDE | Can only be checked in the portal ("Already submitted by another organization") |
| M-4 | `name`/`displayName`/`author.name` not mistakable for an existing brand; one script, no look-alike characters [CHK] | PASS | `TemplateGate` / `TemplateGate contributors`. Do a quick trademark search if unsure |
| M-5 | Component keys spelled as in the reference, not inside `experimental` [CHK] | PASS | Only `skills` |
| M-6 | `description`, `author`, `version` set [CHK] | PASS | `0.3.1` (raised from `0.3.0` by the release commit); always matching `pyproject.toml` (enforced by test) |
| M-7 | Component paths start with `./` and resolve inside the plugin [REF] | PASS | `"skills": "./.agents/skills/"`. A custom `skills` path is *added to* the default `skills/` scan [REF]. No `skills/` dir exists, so nothing loads twice |
| M-8 | Listing fields read by the directory: `icon`, `documentationUrl`, `supportUrl`, `privacyPolicyUrl`, `termsOfServiceUrl` [REF] | FIXED | Added `"icon": "./assets/logo.svg"` (256×256 square SVG, 434 bytes). SVG is an allowed file type ("text files, SVG included" [CHK]), but [REF] sets no format for `icon` (its example is `./logo.png`), so nothing guarantees the directory renders an SVG icon. If the listing shows no icon, switch `icon` to the PNG fallback `./assets/logo-512.png`. Added `"privacyPolicyUrl": "https://github.com/kousunh/TemplateGate#privacy"` (P-D). No terms of service (none needed) |
| M-9 | `displayName` (optional, any casing) [REF] | FIXED | Added `"displayName": "TemplateGate"` to match the Codex `interface.displayName` |
| M-10 | `license` SPDX or `LICENSE` file [CHK] | PASS | Both: `"license": "MIT"` and root `LICENSE` |
| M-11 | `network.hosts` (informational; "doesn't allow or block any host") [REF] | DECIDED: not declared | See N-2 |

### Marketplace (`.claude-plugin/marketplace.json`)

| # | Requirement | Status | Evidence |
| --- | --- | --- | --- |
| K-1 | Requires `name`, `owner.name`, `plugins[]` with `name` + `source` [MKT] | PASS | |
| K-2 | Marketplace name not reserved (`claude-*`, `anthropic-*`, `agent-skills`, ...) [MKT] | PASS | `templategate` |
| K-3 | Relative source starts with `./`, no `..` [MKT] | PASS | `"./"` |
| K-4 | With a `plugin.json`, no `strict: false` plus component fields ("conflicting manifests") [MKT] | PASS | Default `strict`, no component keys in the entry (enforced by test) |

The directory submission does not use `marketplace.json`; it reads
`plugin.json` from the submitted folder [SUB]. The marketplace only serves
`/plugin marketplace add kousunh/TemplateGate`.

### Skills (`.agents/skills/*/SKILL.md`)

| # | Requirement | Status | Evidence |
| --- | --- | --- | --- |
| S-1 | Valid YAML frontmatter on line 1; `description` a single text value [CHK][SKL] | PASS | Both use a folded `>-` scalar |
| S-2 | `name` 1–64 chars, `[a-z0-9-]`, no leading, trailing or double hyphen, matches directory [SPEC] | PASS | `office-document-regression`, `show-office-changes` |
| S-3 | `description` 1–1024 chars, says what and when [SPEC]; listing truncates at 1,536 [SKL]; no `<`/`>` [SKL] | PASS | 722 and 414 chars; no angle brackets |
| S-4 | `compatibility` ≤ 500 chars [SPEC] | PASS | 134 and 91 chars |
| S-5 | Only portable keys (`name`, `description`, `license`, `compatibility`, `metadata`, `allowed-tools`) [SKL] | PASS | `name`, `description`, `license`, `compatibility` |
| S-6 | Exact spelling `SKILL.md`; body < 500 lines; references one level deep [CHK][SPEC] | PASS | 328 and 79 lines (enforced by test) |
| S-7 | No `!` inline shell lines and no hooks in skills [CHK] | PASS | |

No frontmatter change was needed.

### What the plugin runs and connects to

| # | Requirement | Status | Evidence |
| --- | --- | --- | --- |
| N-1 | Code a plugin runs or installs must be installable in a way the directory can check: a command that runs or installs a Python package (`uvx`, `pip install`) "in a hook, a skill's `` !`…` `` line, or a script" is flagged "Installs code in a way the directory can't check" [CHK] | PASS (not in scope of the check) | The check covers commands the plugin itself runs. [CHK]: "A script that `SKILL.md` only tells Claude to run isn't part of this check." Neither `SKILL.md` has a `` !`…` `` line (S-7), and the `pip install` lines are prose instructions, so this check never applied. The first audit marked it "GAP (likely held)"; that was wrong. P-A was still applied as an optional improvement: the skills stop and ask the user to run `pip install templategate==<version>` (now `0.3.1`); tests keep the pin equal to `pyproject.toml`. Note that this is **not** a pin in [CHK]'s sense: "For Python, a PyPI version alone isn't a pin"; a pin there means `uv init --bare` + `uv add <pkg>==x.y.z` with `pyproject.toml` and `uv.lock` committed. That only matters if the plugin itself ran the install |
| N-2 | Describe in the README everything the plugin runs, sends or fetches [CHK]; `network.hosts` lists reached hosts [REF] | FIXED (README) · `network.hosts` not declared | README "For AI agents" (EN/JA) now states what the plugin runs and sends (P-B): only the local CLI, nothing sent; the only network access is the user's own `pip install` from PyPI. `network.hosts` is **not** declared: since P-A the skills install nothing, so the plugin itself reaches no host |
| N-3 | No real credentials in any file; no reading env credentials [CHK] | PASS | None. `semantic.command` (user-configured) is documented in `SECURITY.md` |
| N-4 | No MCP servers or hooks to validate [CHK] | PASS | Skills only |

### README, license, security

| # | Requirement | Status | Evidence |
| --- | --- | --- | --- |
| R-1 | README ≥ 40 words outside code blocks, in the plugin folder [CHK] | PASS | ≈ 5,000 words; install steps under "For AI agents" |
| R-2 | Bundled images shown in the README with Markdown image syntax; not referenced from commands, hooks or scripts [CHK] | FIXED (P-C) | `![TemplateGate logo](assets/logo.svg)` at the top of `README.md` and `README.ja.md` |
| R-3 | `LICENSE` present [CHK] | PASS | MIT, 2026 TemplateGate contributors |
| R-4 | Security contact | PASS | `SECURITY.md` → GitHub Security Advisories |

### Policy, privacy and listing

| # | Requirement | Status | Evidence |
| --- | --- | --- | --- |
| P-1 | A privacy policy link is required for "Software that collects user data or connects to a remote service" [POL §3A] | FIXED (P-D: link added although not required) | The plugin collects no data, has no MCP server or remote service, and the CLI runs locally. The skills never install anything; the only network access is the `pip install` the user runs themselves from PyPI. A privacy policy is not required as far as the policy text shows. Added anyway: README "## Privacy" (JA "## プライバシー"), `privacyPolicyUrl` in `.claude-plugin/plugin.json`, and `interface.privacyPolicyURL` in `.codex-plugin/plugin.json` (a documented Codex field, https://developers.openai.com/plugins/deploy/submission) |
| P-2 | "At least three working examples of prompts or use cases" [POL §3D–3E] | FIXED (P-E) | The three "Example prompts" below are in README "For AI agents" (EN/JA) |
| P-3 | Data-handling questions in the portal [SUB] | DECIDE | Suggested answers below. [SUB] only paraphrases the questions; check the live form's wording |
| P-4 | Contact email + four acknowledgements [SUB] | DECIDE | Owner only. Do not put a personal email in the repo |

### Source and version

| # | Requirement | Status | Evidence |
| --- | --- | --- | --- |
| V-1 | Repository field: GitHub URL or `owner/repo`; plugin path optional; branch or tag optional (empty = default branch). No tag, release or SHA is required [SUB] | PASS | `kousunh/TemplateGate`, path empty |
| V-2 | Which ref the directory follows | DECIDED: submit with tag `v0.3.1` (to be released on a separate branch) | Tag `v0.3.0` (and `v1`) point at `d2c714b`, which is **before** PR #4. At that commit `.claude-plugin/plugin.json` does not exist, so validating at `v0.3.0` fails ("No plugin.json"). Options: (a) leave the branch empty (follows `main`; with auto-publish every push to `main` becomes a candidate version), or (b) release `0.3.1` with a new tag that contains the manifests and enter that tag. (b) is recommended: a tag "stays on its commit until you change the tag" [SUB]. `version` must be bumped in `pyproject.toml` and both manifests together (enforced by test) |
| V-3 | Raise `version` with every release [CHK][REF] | PASS (process) | Documented in `docs/plugin-submission.md` |
| V-4 | Repo must be public before publishing [SUB] | PASS | Public |
| V-5 | Auto-publish / delivery mode | DECIDE | Recommended: **Auto-publish passing versions** off for the first listing; delivery = **GitHub push webhook** (the default; the other choice is **Scheduled check only**) [SUB] |

### Behavior testing (manual) [CHK]

- [ ] Install from the marketplace: `/plugin marketplace add kousunh/TemplateGate`,
      `/plugin install templategate@templategate`. Confirm both
      `templategate:` skills appear in `/`.
- [ ] Compare a run with and without the plugin (`claude plugin eval` can do
      this for the whole plugin).
- [ ] Try it on each surface users will use (Claude Code CLI, desktop, web).

## Proposed changes (P-A to P-F applied on `cloud/claude-directory-fixes`)

These touched files the audit was told not to edit. The owner accepted P-A to
P-F; they are applied as described in the items above. P-G needed no change
(only `privacyPolicyURL` was added to the Codex manifest).

**P-A (N-1): installation instructions in the SKILL.md bodies.** *Applied as an optional improvement (stop-and-ask form, exact version).* N-1 turned out not to apply (prose in `SKILL.md` is outside the check), so this was not needed to pass; it is kept because a skill that never installs packages itself is easier to review. Original proposal:

> If `templategate` is missing, stop and tell the user to install it
> (`pip install templategate==0.3.1`, or `templategate[xls]==0.3.1` for `.xls`).
> Do not install packages yourself.

Apply this to `office-document-regression/SKILL.md` ("Before you start") and
`show-office-changes/SKILL.md` (section 1; also drop the
`pip install --upgrade "templategate>=0.2"` range). An alternative is to pin
an exact version (`pip install templategate==<version>`) and keep the "ask the
user first" rule. (Correction: neither form is a pin in [CHK]'s sense, which
requires `uv add` plus a committed `uv.lock`, and neither would be checked,
because the skills only tell Claude what to run.) Whichever wording you choose, the version in
it must be bumped with each release. Consider extending
`tests/test_skill_packaging.py` to check that the pinned version equals
`project_version()`. The `compatibility` frontmatter field can keep saying
`pip install templategate` as a requirement statement. Rewrite it too if the
scan flags it.

**P-B (N-2): README, "For AI agents" section.** *Applied, reworded: the skills no longer install anything, so the only PyPI access is the user's own install.* Proposed text:

> What the plugin runs: the two skills only run the local `templategate` CLI
> on files you point them at. They send nothing anywhere. The only network
> access is installing the CLI from PyPI (`pypi.org`,
> `files.pythonhosted.org`), and only after you approve it.

**P-C (R-2): README.** *Applied.* Show the bundled icon, for example at the top of
`README.md`: `![TemplateGate logo](assets/logo.svg)`. Use
Markdown image syntax, not `<img>`.

**P-D (P-1, optional): README "Privacy" section + `privacyPolicyUrl`.** *Applied.* If you
want a privacy link anyway, add a section such as:

> ## Privacy
> TemplateGate runs entirely on your machine. It collects no data, has no
> telemetry and calls no service. `semantic.mode: off` (the default) makes no
> network calls; other modes run only the command you configure.

Then set `"privacyPolicyUrl": "https://github.com/kousunh/TemplateGate#privacy"`
in `.claude-plugin/plugin.json`. Do this only after the README anchor exists,
because the directory follows the link.

**P-E (P-2): README.** *Applied.* List the three example prompts below under "For AI
agents".

**P-F: `docs/plugin-submission.md`.** *Applied (Claude section only).* Update the Claude section with the
following:
- the `displayName` and `icon` fields added here
- that `v0.3.0` predates the manifests (V-2)
- the source-step values below
- a pointer to this checklist
- `claude plugin validate --strict --profile directory .` as the validation
  command

**P-G (optional): `.codex-plugin/plugin.json`.** No change is needed for
Claude. `test_the_claude_and_codex_manifests_agree` does not compare
`displayName` or `icon`, so the manifests still agree on every checked key.

## Portal entries (paste-ready)

Field names follow [SUB]. Listing details are read from `plugin.json` and the
README, not typed in [SUB].

**Submit new → Plugin bundle**

| Field | Value |
| --- | --- |
| Repository | `kousunh/TemplateGate` |
| Plugin path | *(leave empty: the plugin is the repository root)* |
| Branch or tag | `v0.3.1` (see V-2). **Not `v0.3.0`** |

**Listing (from `plugin.json`, for checking what the portal shows)**

| Item | Value |
| --- | --- |
| Name | `templategate` |
| Display name | `TemplateGate` |
| Description | Edit existing .xlsx/.xlsm/.xls/.docx files on a copy and verify with TemplateGate that the work was done and nothing else changed before delivering; on request, show what changed in a marked review copy |
| Author | TemplateGate contributors |
| Icon | `./assets/logo.svg` (PNG fallback: `./assets/logo-512.png`) |
| Privacy policy | https://github.com/kousunh/TemplateGate#privacy |
| Homepage / repository | https://github.com/kousunh/TemplateGate |
| Documentation | https://github.com/kousunh/TemplateGate#for-ai-agents |
| Support | https://github.com/kousunh/TemplateGate/issues |
| License | MIT |
| Components | 2 skills (`templategate:office-document-regression`, `templategate:show-office-changes`); no commands, agents, hooks or MCP servers |

**Longer description (if the form or reviewer asks for one)**

> Two skills for existing Office documents. office-document-regression edits an .xlsx, .xlsm, .xls or .docx file on a copy. Before editing it declares the changes it needs and the facts the result must show; afterwards templategate verifies that the work was done, that the values are grounded in the task or the source files, and that formulas, formatting, charts and everything else stay intact. No policy has to be written first; a policy the user does have is always binding, and the skill never weakens it or rewrites its own declaration to make a failing run pass. A run checked only against the agent's own declaration is reported as a self-check, and anything that could not be checked is handed to the user as needing review. show-office-changes writes a review copy with every change marked in place and listed, only when the user asks to see what changed. Both run the open-source templategate CLI (Python 3.10+) locally on the user's files; the plugin has no MCP server, collects no data and needs no account. The skills never install anything themselves: if the CLI is missing or too old, they stop and ask the user to install the pinned version from PyPI.

**Example prompts (three, for [POL §3E])**

1. Update the quantities in this Excel quote from `order.xlsx` and check nothing else changed.
2. Fill in the dates on this Word contract template, then verify it against `contract.policy.yaml`.
3. Show me what changed between these two Word documents.

**Data handling (suggested answers)**

The questions are paraphrased from [SUB], which does not quote the form.
Match each answer to the live form's wording before pasting.

| Question (paraphrased from [SUB]) | Answer |
| --- | --- |
| Does the plugin read or store personal data? | It reads only the Office files the user points it at, locally, to compare them. It stores nothing beyond the files the user asks for (the edited copy, an optional review copy). No data leaves the machine. |
| Does it send data to services other than its declared connectors? | No. It has no connectors and sends no data. The plugin installs nothing; the only network access is the user's own install of the `templategate` package from PyPI. |
| How long does it keep data? | It keeps nothing. There is no server-side storage, and local output files are under the user's control. |
| Intended for people under 18? | No. It is a developer and business productivity tool. |

**Compliance**: contact email and the four acknowledgements are for the
account owner only.

**Review and submit**: **Auto-publish passing versions** off for the first
listing (V-5); delivery: **GitHub push webhook**.

## Open questions for the owner

1. ~~V-2~~: decided — release `0.3.1` (separate branch) and submit with its tag.
2. ~~N-1 / P-A~~: decided — the skills stop and ask; nothing self-installs (optional; N-1 did not apply).
3. ~~N-2~~: decided — no `network.hosts`.
4. ~~P-1 / P-D~~: decided — README "Privacy" section and `privacyPolicyUrl` added.
5. M-3: still open — confirm the `templategate` name is free in the portal's validate step.
6. When releasing 0.3.1, bump the pin in both `SKILL.md` files with the other version fields (the tests fail otherwise).
