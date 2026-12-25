# OpenAI plugin directory: submission checklist for `templategate`

> **Layout change after this audit.** The portal's validation refused the
> repository root as the plugin folder: it holds program code, which the
> directory accepts only from Verified organizations. The plugin now lives in
> `plugins/templategate/`. Paths below that start at `.claude-plugin/plugin.json`,
> `.codex-plugin/`, `.agents/skills/` or `assets/logo.svg` describe the audited
> layout; see [plugin-submission.md](../plugin-submission.md) for the current one.

Updated on 2026-12-18 with the desktop-only decision for the planned
0.3.1 submission. The audit ran when the manifest said 0.3.0; the release
commit has since raised it to 0.3.1. Nothing has been
uploaded or submitted as part of this audit.

Status key:

- **PASS**: meets the documented requirement.
- **GAP**: missing or wrong; the fix is either applied below or proposed.
- **DECIDE**: a decision for the maintainer.

> **Update (released in `0.4.0`).** The
> `office-document-regression` skill now follows declare → edit → verify, and
> the description, long description and first example prompt below were
> rewritten to match. The skill needs a CLI that has `templategate verify`;
> `0.3.1` on PyPI does not, and with it the skill falls back to the policy
> route. **Submit or update the listing only from the release that ships
> `verify`** (`v0.4.0` or later). See "Agent verification"
> in [plugin-submission.md](../plugin-submission.md). No component was added:
> still two skills, no hooks, MCP servers or scripts, nothing sent anywhere.

## Sources

All pages were read on 2026-12-18. The old `/codex/...` and `/apps-sdk/...`
URLs now redirect to the pages below.

| Key | URL |
| --- | --- |
| BUILD | https://developers.openai.com/plugins/build/plugins |
| SKILLS | https://developers.openai.com/plugins/build/skills |
| SUBMIT | https://developers.openai.com/plugins/deploy/submission |
| ERR | https://developers.openai.com/plugins/deploy/submission-errors |
| REVIEW | https://developers.openai.com/plugins/deploy/app-review |
| DESKTOP | https://developers.openai.com/plugins/deploy/desktop-only |
| WORK | https://help.openai.com/en/articles/20001275-agentic-tools-in-chatgpt |
| GUIDE | https://developers.openai.com/plugins/plugin-guidelines |
| USAGE | https://openai.com/policies/usage-policies/ |
| CODE | https://github.com/openai/codex/blob/main/codex-rs/plugin-materialization/src/manifest.rs and https://github.com/openai/codex/blob/main/codex-rs/core-plugins/src/marketplace.rs |

The portal itself (https://platform.openai.com/plugins) requires sign-in, so it
could not be inspected. The form fields listed below come from SUBMIT and
REVIEW.

Some pages disagree with each other. Where they do, this checklist follows the
stricter rule:

- The manifest `description` limit is 4000 characters in SUBMIT and 1,024 in
  ERR. Ours is 165.
- BUILD and SUBMIT accept a path or an array of paths for `skills`. ERR says
  that for a submission, `skills` "must resolve to the root `skills/`
  directory."

## Integrated listing changes

- Both skills run the local CLI. They never install packages or contact
  PyPI. If the CLI is missing or too old, they stop and ask the user to
  install the pinned version. The manifest and portal text reflect this.
- The manifest links to the README privacy section. Check public access
  before submission (C9, D1).
- The SVG remains the primary icon. The project chose a 512×512 PNG as a
  fallback for manual upload. Only the SVG ships in the ZIP.

## Checklist

### A. Package and ZIP

| # | Item | Status | Evidence |
| --- | --- | --- | --- |
| A1 | The ZIP has one plugin root, at the archive root | PASS | `python tools/build_plugin_zip.py` writes 8 entries with no top-level folder and `.codex-plugin/plugin.json` at the root. ERR `plugin_root_ambiguous` / `plugin_root_has_siblings`. |
| A2 | `skills` is the string `"./skills/"` and root `skills/<name>/SKILL.md` exists | PASS | The builder maps `.agents/skills/` to `skills/` and rewrites only this field. ERR `plugin_skills_path_unsupported`: "`skills` must resolve to the root `skills/` directory." |
| A3 | At least one valid skill | PASS | The ZIP has 2 skills. ERR: "A public submission ZIP must contain at least one valid skill." |
| A4 | Limits and path safety | PASS | The ZIP is about 25 kB with 8 entries. Paths use `/`, contain no `..`, are not absolute, and include no symlinks. Files are mode 0644 and the build is reproducible. ERR limits: compressed ≤100 MB, extracted ≤512 MiB, ≤5,000 entries, ≤20 path segments. |
| A5 | No `apps`, `.app.json` or hooks | PASS | None. SUBMIT: ZIPs "containing app references … or lifecycle hooks cannot currently be submitted." |
| A6 | No secrets, `test_credentials` or `reviewer_instructions` | PASS | None in the ZIP (SUBMIT). |
| A7 | Manifest format | PASS (with a note) | The legacy `.codex-plugin/plugin.json` is still accepted. BUILD now recommends a portable root `plugin.json` with OpenAI settings under `extensions.com.openai`. "OpenAI also accepts legacy and Claude-compatible manifests, but new packages should use this format." This is optional; see proposal P5. |
| A8 | The README inside the ZIP has links that do not resolve | GAP (cosmetic) | The ZIP's `README.md` links to `README.ja.md`, `examples/` and `docs/plugin-submission.md`, which are not in the archive. No documented validator rejects this. See proposal P4. |

### B. Manifest (`.codex-plugin/plugin.json`)

| # | Field | Status | Evidence |
| --- | --- | --- | --- |
| B1 | `name` `templategate` | PASS | ≤64 characters, ASCII letters and hyphens (ERR). The longest combined name, `templategate:office-document-regression`, is 39 characters, within the 64 limit. |
| B2 | `version` `0.4.3` | PASS | Semver, required for Codex (SUBMIT). |
| B3 | `description` (165 characters) | PASS | ≤1,024 (ERR). |
| B4 | `author.name`, `homepage`, `repository`, `license`, `keywords` (5) | PASS | `author.name` ≤120. URLs are HTTPS. `keywords` ≤25 (SUBMIT). |
| B5 | Paths start with `./` and stay inside the plugin root | PASS | BUILD and ERR `branding_asset_path_missing_root_prefix`. |

### C. `interface` block

| # | Field | Value | Status | Evidence |
| --- | --- | --- | --- | --- |
| C1 | `displayName` | TemplateGate (12) | PASS | ≤30, one line (SUBMIT). GUIDE says not to append "Plugin" or "MCP", and it doesn't. |
| C2 | `shortDescription` | Safe Excel and Word edits (25) | PASS | ≤30 (SUBMIT). |
| C3 | `longDescription` | 769 characters | PASS | ≤4000 (SUBMIT). Matches the user-managed installation steps in both skills. |
| C4 | `developerName` | TemplateGate contributors | DECIDE | SUBMIT: "The directory name is set automatically from your selected verified developer identity." ERR `developer_name_defaulted`. REVIEW: "Publishing under an unverified individual or business name will result in rejection." The listing will show the verified identity's name, not this string. See D2. |
| C5 | `category` | Productivity | PASS | It is in ERR's list: `Productivity`, `Creativity`, `Developer Tools`, `Business & Operations`, `Data & Analytics`, `Communication`, `Education & Research`, `Security`, `Finance`, `Healthcare`, `Travel`, `Entertainment`, `Other`. |
| C6 | `capabilities` | `[]` | PASS | Required for Codex; "use [] if there are none" (SUBMIT). |
| C7 | `defaultPrompt` | 2 prompts (72 and 53 characters) | PASS | ≤3 prompts, each ≤128, unique, no `@mentions` (SUBMIT). |
| C8 | `websiteURL`, `supportURL` | GitHub repository and issues | PASS | HTTPS, ≤1024. |
| C9 | `privacyPolicyURL`, `termsOfServiceURL` | [README privacy section](https://github.com/kousunh/TemplateGate#privacy), no terms URL | PASS (manifest) | The privacy link is present. Skills-only ZIP validation allows omitted URLs (ERR), but GUIDE §4.1 requires a published privacy policy before submission. Verify publication under D1. |
| C10 | `logo`, `composerIcon` | `./assets/logo.svg` | PASS | SUBMIT: "Supported image formats are PNG, JPEG, WebP, and SVG, at most 5 MiB each. Icons and logos must be square and at least 48 by 48 pixels." For SVG, it requires "square numeric dimensions or a square `viewBox` of at least 48 by 48." Ours has `width="256" height="256" viewBox="0 0 256 256"`, is 434 bytes, and is UTF-8 XML with a root `<svg>`, so it is valid (ERR `svg_dimensions_missing`). |
| C11 | PNG fallback | `assets/logo-512.png` | PASS (added) | If the SVG is refused, use this file. Requirements: square; ≥48×48 (512×512 is our choice); ≤4096 px on each side; ≤5 MiB; the file extension must match the format (ERR). To switch, point both `logo` and `composerIcon` at `./assets/logo-512.png` and add that file to `EXTRA_FILES` in the builder. The pinned ZIP list in `tests/test_skill_packaging.py` would then need the new name too. |
| C12 | `brandColor` | `#1f6f4a` | PASS | Contrast against white is 6.12:1 (minimum 2:1). OpenAI derives the dark color when `brandColorDark` is omitted. The light color’s contrast does not guarantee the contrast of that derived color. |
| C13 | `logoDark`, `composerIconDark`, `brandColorDark`, `screenshots` | absent | PASS | All optional. `screenshots` is parsed in CODE but has no documented requirements. |

### D. Account, identity and policy

| # | Item | Status | Evidence |
| --- | --- | --- | --- |
| D1 | Published privacy policy | **REQUIRED before submission** | README `#privacy` and `interface.privacyPolicyURL` are in the integration branch. After merge, open the C9 link signed out and verify that it covers data categories, purposes, recipients, retention and user controls (GUIDE §4.1). The skills send no data. The user handles PyPI installation. The default semantic mode is off. Any optional command is user-configured. |
| D2 | Verified developer identity | DECIDE (user action) | Complete individual or business verification at https://platform.openai.com/settings/organization/general (SUBMIT, GUIDE "All plugin submissions must come from verified individuals or organizations"). Choose the identity the listing should show, since "TemplateGate contributors" is not a verifiable entity. |
| D3 | Portal permission | DECIDE (user action) | "Organization owners can submit; other members need **Apps Management Write**" (SUBMIT). |
| D4 | Support contact | PASS | GUIDE §2.2 requires "customer support contact details"; GitHub issues are linked from `supportURL`. |
| D5 | Desktop-only flag (`requires_local_executor`) | PASS (adopted) | The repository and ZIP manifests both set the top-level flag to `true`. See the execution evidence and portal fallback below. |
| D6 | Skills-only eligibility | DECIDE (external) | Skills-only plugins are accepted, with a "Skills only" upload path. GUIDE: they "may be subject to additional Directory eligibility requirements." There is nothing to change in the repository for this. |
| D7 | Automated skill scans | Pending portal scan | Neither skill installs software, downloads scripts or needs network access. The pinned pip commands are instructions for the user. Allow up to two hours for scans (ERR). |
| D8 | MCP-only review items (test cases, demo video, reviewer credentials) | PASS (not applicable) | SUBMIT: "Skills-only plugins don't need MCP app review cases or a demo recording." |
| D9 | Content suitability | PASS | Office document editing, suitable for ages 13+, no commerce and no ads (GUIDE). |
| D10 | Future MCP server | Note | SUBMIT: "Adding an MCP server to an existing skills-only plugin is not currently supported." If an MCP server is ever planned, decide before the first submission. |

#### D5 execution evidence

Both skills need a shell on the user's computer to invoke the user-installed
`templategate` CLI on local files. [ChatGPT execution environments][work]
explains that web and mobile tasks run in the cloud. A cloud task cannot
directly invoke that local installation. Remote access to an existing desktop
task still uses the desktop executor. We have no evidence that a separate
cloud runtime supplies the pinned CLI, and the skills cannot install it.

[OpenAI's desktop-only instructions][desktop] cover skills that call local
programs. The legacy `.codex-plugin/plugin.json` sets
`"requires_local_executor": true` at the top level.
This limits directory installation to the ChatGPT desktop app and mentions
to local threads. Test both workflows on a clean desktop installation.

If the portal reports that the field isn't allowed, choose one of these options.

- **OpenAI guidance.** Send the submitting organization's ID to your OpenAI
  representative to confirm access while keeping the desktop restriction.
- **Project fallback.** In a separate checkout, remove only the
  `"requires_local_executor": true,` line and rebuild the ZIP with
  `python tools/build_plugin_zip.py`. This drops the desktop restriction
  and the test that pins the flag will fail. Recheck execution support
  before submitting this variant. Removing the flag does not make the
  local CLI available in cloud tasks.

[work]: https://help.openai.com/en/articles/20001275-agentic-tools-in-chatgpt
[desktop]: https://developers.openai.com/plugins/deploy/desktop-only

### E. Repository marketplace (`.agents/plugins/marketplace.json`)

| # | Item | Status | Evidence |
| --- | --- | --- | --- |
| E1 | `name`, `interface.displayName`, `plugins[]` | PASS | Matches the BUILD example. |
| E2 | `source` `{source: local, path: "./"}` | PASS | "start it with `./`, and keep it inside that root" (BUILD). Paths resolve from the marketplace root. |
| E3 | `policy.installation` `AVAILABLE`, `policy.authentication` `ON_INSTALL`, `category` | PASS | "Always include `policy.installation`, `policy.authentication`, and `category`" (BUILD). The values are valid per CODE. |

### F. Build tool (`tools/build_plugin_zip.py`)

| # | Item | Status | Evidence |
| --- | --- | --- | --- |
| F1 | Output layout, determinism, symlink and untracked-file guards | PASS | Verified by building and inspecting the ZIP, and by the tests. |
| F2 | Docstring claim that the root `skills/` is "the only" accepted layout | PASS | Consistent with the ERR `plugin_skills_*` codes for submission. |

## Follow-up proposals

P1 (README privacy policy and manifest link) and P2 (OpenAI submission
instructions) are implemented. Public access still needs the D1 check.

- **P3 (`tests/test_skill_packaging.py`).** Consider these additions:
  - Pin `brandColor` and its 2:1 contrast.
  - Assert the SVG's square numeric `width`/`height`/`viewBox` ≥48.
  - Assert that `logo-512.png` is square PNG.
  - Enforce the full category list, not only `Productivity`.
- **P4 (README in the ZIP).** Ship a short plugin README instead of the
  repository README, so the archive has no dangling relative links. It could
  be generated by the builder or kept as a separate file, which would require
  updating the test's pinned file list. Alternatively, make the README's
  relative links absolute GitHub URLs.
- **P5 (portable manifest).** Consider migrating to a root `plugin.json` with
  `extensions.com.openai.interface`, which BUILD now recommends. Because
  `.claude-plugin/plugin.json` also lives in the repository, this needs a
  joint design with the Claude manifest. It is not required today.
- **P6 (`.agents/skills/*/SKILL.md`).** No change needed. Optionally add
  `agents/openai.yaml` with `policy.allow_implicit_invocation`. The
  `show-office-changes` skill says it runs only on request, and its
  description already says so.

## Portal fields: text to paste

Build `dist/templategate-plugin-0.4.3.zip`
from a clean release checkout with `python tools/build_plugin_zip.py`.
Choose **Skills only**.

| Portal field | Text |
| --- | --- |
| Developer identity | *(your verified individual or business identity; see D2)* |
| Plugin name / display name | `TemplateGate` |
| Short description | `Safe Excel and Word edits` |
| Long description | see the block below |
| Category | `Productivity` |
| Logo / primary app icon | `assets/logo.svg` (fallback: `assets/logo-512.png`) |
| Brand color | `#1f6f4a` |
| Website URL | `https://github.com/kousunh/TemplateGate` |
| Support URL | `https://github.com/kousunh/TemplateGate/issues` |
| Privacy policy URL | `https://github.com/kousunh/TemplateGate#privacy` (verify D1 first) |
| Terms of service URL | Leave blank (optional for skills-only metadata). |
| Starter prompts | `Update the quantities in this Excel quote and check nothing else changed`<br>`Show me what changed between these two Word documents` |
| Release notes | `0.4.3: Excel print settings are compared correctly: switching fit to page on or off is reported, an unused print scale is not, and each changed setting shows its old and new value. Printer driver data saved in .xls files is no longer reported as a change. Since 0.4.2, Excel review copies of workbooks with external links open without a repair prompt. Since 0.4.1, comment boxes in Excel review copies fit their full text. Since 0.4.0, office-document-regression no longer needs a policy written first. It declares the intended changes and required facts before editing, then verifies that the work was done and nothing else changed. A policy you have stays binding. Results say whether they are a self-check, and anything that could not be checked is listed for review.` |
| Countries / translations | leave the defaults (all countries; English) |
| Policy attestations | confirm only after D1 and D2 are done |

Long description:

```
Two skills for existing Office documents. office-document-regression edits an .xlsx, .xlsm, .xls or .docx file on a copy. Before editing it declares the changes it needs and the facts the result must show; afterwards templategate verifies that the work was done, that the values are grounded in the task or the source files, and that formulas, formatting, charts and everything else stay intact. No policy has to be written first; a policy the user does have is always binding, and the skill never weakens it or rewrites its own declaration to make a failing run pass. A run checked only against the agent's own declaration is reported as a self-check, and anything that could not be checked is handed to the user as needing review. show-office-changes writes a review copy with every change marked in place and listed, only when the user asks to see what changed. Both run the open-source templategate CLI (Python 3.10+) locally on the user's files; the plugin has no MCP server, collects no data and needs no account. The skills never install anything themselves: if the CLI is missing or too old, they stop and ask the user to install the pinned version from PyPI.
```

## Before pressing Submit

1. Confirm public access to the privacy policy (D1), select the verified
   identity (C4, D2), check permissions (D3) and test both desktop workflows
   (D5). Confirm the manifests and skill install instructions match the
   published 0.4.3 CLI.
2. Build the ZIP from a clean checkout: `python tools/build_plugin_zip.py`.
3. Run `python -m pytest -q tests/test_skill_packaging.py`.
4. Upload the ZIP, wait for the metadata and skill scans (up to 2 hours), and
   fix anything listed under ERR codes.
5. Submit for review, then publish after approval. Only one review can be
   active per plugin; to appeal, reply to the rejection email (REVIEW).
