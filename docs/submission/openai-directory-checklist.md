# OpenAI plugin directory: submission checklist for `templategate`

This audit was done on 2026-12-18 against `main` after PR #4, on branch
`cloud/openai-directory-audit`. Nothing has been uploaded, submitted, tagged
or released. A person with portal access does those steps.

Status key:

- **PASS**: meets the documented requirement.
- **GAP**: missing or wrong; the fix is either applied below or proposed.
- **DECIDE**: a decision for the maintainer.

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

## Changes made on this branch

| File | Change | Why |
| --- | --- | --- |
| `.codex-plugin/plugin.json` | Added `interface.brandColor: "#1f6f4a"`, the logo's background green. Its contrast is 6.12:1 against white and 2.63:1 against `#212121`. | Optional field. The rule is "#RRGGBB … at least 2:1 contrast against white" (SUBMIT, ERR `plugin_brand_color_contrast`). Because it also passes 2:1 against `#212121`, the dark color derived from it works too. |
| `.codex-plugin/plugin.json` | In `longDescription`, replaced "no network service … is involved" with a sentence saying the only network use is `pip install templategate` from PyPI when the CLI is missing. | Both SKILL.md files tell the agent to run `pip install`, so the old wording was inaccurate. GUIDE asks for accurate listings, and the skill scans compare what skills do with what the listing claims. |
| `assets/logo-512.png` (new) | A 512×512 PNG rendered from `assets/logo.svg`, with a transparent background outside the rounded square (17 KB). | A fallback, in case the dashboard's "primary app icon" upload or a reviewer refuses the SVG. The manifest and the ZIP still use the SVG. |

`python -m pytest -q tests/test_skill_packaging.py` passes (22 tests) after
these changes.

## Checklist

### A. Package and ZIP

| # | Item | Status | Evidence |
| --- | --- | --- | --- |
| A1 | The ZIP has one plugin root, at the archive root | PASS | `python tools/build_plugin_zip.py` writes 8 entries with no top-level folder and `.codex-plugin/plugin.json` at the root. ERR `plugin_root_ambiguous` / `plugin_root_has_siblings`. |
| A2 | `skills` is the string `"./skills/"` and root `skills/<name>/SKILL.md` exists | PASS | The builder maps `.agents/skills/` to `skills/` and rewrites only this field. ERR `plugin_skills_path_unsupported`: "`skills` must resolve to the root `skills/` directory." |
| A3 | At least one valid skill | PASS | The ZIP has 2 skills. ERR: "A public submission ZIP must contain at least one valid skill." |
| A4 | Limits and path safety | PASS | The ZIP is 24.9 KB with 8 entries. Paths use `/`, contain no `..`, are not absolute, and include no symlinks. Files are mode 0644 and the build is reproducible. ERR limits: compressed ≤100 MB, extracted ≤512 MiB, ≤5,000 entries, ≤20 path segments. |
| A5 | No `apps`, `.app.json` or hooks | PASS | None. SUBMIT: ZIPs "containing app references … or lifecycle hooks cannot currently be submitted." |
| A6 | No secrets, `test_credentials` or `reviewer_instructions` | PASS | None in the ZIP (SUBMIT). |
| A7 | Manifest format | PASS (with a note) | The legacy `.codex-plugin/plugin.json` is still accepted. BUILD now recommends a portable root `plugin.json` with OpenAI settings under `extensions.com.openai`. "OpenAI also accepts legacy and Claude-compatible manifests, but new packages should use this format." This is optional; see proposal P5. |
| A8 | The README inside the ZIP has links that do not resolve | GAP (cosmetic) | The ZIP's `README.md` links to `README.ja.md`, `examples/` and `docs/plugin-submission.md`, which are not in the archive. No documented validator rejects this. See proposal P4. |

### B. Manifest (`.codex-plugin/plugin.json`)

| # | Field | Status | Evidence |
| --- | --- | --- | --- |
| B1 | `name` `templategate` | PASS | ≤64 characters, ASCII letters and hyphens (ERR). The longest combined name, `templategate:office-document-regression`, is 39 characters, within the 64 limit. |
| B2 | `version` `0.3.0` | PASS | Semver, required for Codex (SUBMIT). |
| B3 | `description` (165 characters) | PASS | ≤1,024 (ERR). |
| B4 | `author.name`, `homepage`, `repository`, `license`, `keywords` (5) | PASS | `author.name` ≤120. URLs are HTTPS. `keywords` ≤25 (SUBMIT). |
| B5 | Paths start with `./` and stay inside the plugin root | PASS | BUILD and ERR `branding_asset_path_missing_root_prefix`. |

### C. `interface` block

| # | Field | Value | Status | Evidence |
| --- | --- | --- | --- | --- |
| C1 | `displayName` | TemplateGate (12) | PASS | ≤30, one line (SUBMIT). GUIDE says not to append "Plugin" or "MCP", and it doesn't. |
| C2 | `shortDescription` | Safe Excel and Word edits (25) | PASS | ≤30 (SUBMIT). |
| C3 | `longDescription` | 721 characters | PASS (fixed) | ≤4000 (SUBMIT). The network sentence was corrected on this branch. |
| C4 | `developerName` | TemplateGate contributors | DECIDE | SUBMIT: "The directory name is set automatically from your selected verified developer identity." ERR `developer_name_defaulted`. REVIEW: "Publishing under an unverified individual or business name will result in rejection." The listing will show the verified identity's name, not this string. See D2. |
| C5 | `category` | Productivity | PASS | It is in ERR's list: `Productivity`, `Creativity`, `Developer Tools`, `Business & Operations`, `Data & Analytics`, `Communication`, `Education & Research`, `Security`, `Finance`, `Healthcare`, `Travel`, `Entertainment`, `Other`. |
| C6 | `capabilities` | `[]` | PASS | Required for Codex; "use [] if there are none" (SUBMIT). |
| C7 | `defaultPrompt` | 2 prompts (76 and 64 characters) | PASS | ≤3 prompts, each ≤128, unique, no `@mentions` (SUBMIT). |
| C8 | `websiteURL`, `supportURL` | GitHub repository and issues | PASS | HTTPS, ≤1024. |
| C9 | `privacyPolicyURL`, `termsOfServiceURL` | absent | DECIDE | SUBMIT: "Skills-only metadata validation doesn't require all four URLs." ERR: the URLs are "optional for ZIP uploads, for skills-only plugins." However, GUIDE §4.1 says "Plugin submissions must include a clear, published privacy policy…" and applies to "all plugins … including MCP and skills-only plugins." Recommendation: publish a short privacy statement and add the URL. See P1 and D1. |
| C10 | `logo`, `composerIcon` | `./assets/logo.svg` | PASS | SUBMIT: "Supported image formats are PNG, JPEG, WebP, and SVG, at most 5 MiB each. Icons and logos must be square and at least 48 by 48 pixels." For SVG, it requires "square numeric dimensions or a square `viewBox` of at least 48 by 48." Ours has `width="256" height="256" viewBox="0 0 256 256"`, is 434 bytes, and is UTF-8 XML with a root `<svg>`, so it is valid (ERR `svg_dimensions_missing`). |
| C11 | PNG fallback | `assets/logo-512.png` | PASS (added) | If the SVG is refused, use this file. Requirements: square; ≥48×48 (512×512 recommended); ≤4096 px on each side; ≤5 MiB; the file extension must match the format (ERR). To switch, point both `logo` and `composerIcon` at `./assets/logo-512.png` and add that file to `EXTRA_FILES` in the builder. The pinned ZIP list in `tests/test_skill_packaging.py` would then need the new name too. |
| C12 | `brandColor` | `#1f6f4a` | PASS (added) | Optional. |
| C13 | `logoDark`, `composerIconDark`, `brandColorDark`, `screenshots` | absent | PASS | All optional. `screenshots` is parsed in CODE but has no documented requirements. |

### D. Account, identity and policy

| # | Item | Status | Evidence |
| --- | --- | --- | --- |
| D1 | Privacy policy | DECIDE | See C9. Neither the package nor the plugin collects any data. A one-page statement is enough to meet GUIDE §4.1, covering: data categories (none collected), purpose, recipients (PyPI only, for the install), retention (none) and controls. |
| D2 | Verified developer identity | DECIDE (user action) | Complete individual or business verification at https://platform.openai.com/settings/organization/general (SUBMIT, GUIDE "All plugin submissions must come from verified individuals or organizations"). Choose the identity the listing should show, since "TemplateGate contributors" is not a verifiable entity. |
| D3 | Portal permission | DECIDE (user action) | "Organization owners can submit; other members need **Apps Management Write**" (SUBMIT). |
| D4 | Support contact | PASS | GUIDE §2.2 requires "customer support contact details"; GitHub issues are linked from `supportURL`. |
| D5 | Desktop-only flag (`requires_local_executor`) | DECIDE | DESKTOP: "Desktop-only plugins require local execution on the user's computer. This includes … plugins that call local programs." Both skills run the local `templategate` CLI in a shell. For a legacy `.codex-plugin/plugin.json`, the flag is `"requires_local_executor": true` at the top level. It marks the plugin **Desktop only**, installable only from the ChatGPT desktop app. DESKTOP also warns: "If the portal reports that the field isn't allowed, send your submitting organization's ID to your OpenAI representative." I have not set it, because it changes where the plugin can be installed and it may need allowlisting. If you want it, it is a one-line addition to `.codex-plugin/plugin.json`. |
| D6 | Skills-only eligibility | DECIDE (external) | Skills-only plugins are accepted, with a "Skills only" upload path. GUIDE: they "may be subject to additional Directory eligibility requirements." There is nothing to change in the repository for this. |
| D7 | Automated skill scans | PASS (expected) | The skills contain no secrets, no remote script execution and no `refs/heads/` installs. Their only network use is `pip install templategate`. ERR: scans "can take up to 2 hours." |
| D8 | MCP-only review items (test cases, demo video, reviewer credentials) | PASS (not applicable) | SUBMIT: "Skills-only plugins don't need MCP app review cases or a demo recording." |
| D9 | Content suitability | PASS | Office document editing, suitable for ages 13+, no commerce and no ads (GUIDE). |
| D10 | Future MCP server | Note | SUBMIT: "Adding an MCP server to an existing skills-only plugin is not currently supported." If an MCP server is ever planned, decide before the first submission. |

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

## Proposals for files outside this audit's scope (not changed)

- **P1 (privacy policy).** Add a `PRIVACY.md` at the repository root and link
  it as `interface.privacyPolicyURL`, for example
  `https://github.com/kousunh/TemplateGate/blob/main/PRIVACY.md`. A terms
  document is optional for skills-only plugins; if wanted, point
  `termsOfServiceURL` at `LICENSE`. Once the file exists, adding the URLs to
  `.codex-plugin/plugin.json` is a one-line change. Suggested text:
  > TemplateGate does not collect, store or transmit personal data. The
  > plugin's skills run the open-source `templategate` CLI on the user's own
  > computer, on files the user chooses. The only network request the skills
  > make is installing the CLI from PyPI (`pip install templategate`), which
  > is governed by the Python Package Index's own terms and privacy policy.
  > Nothing is retained by TemplateGate. Questions:
  > https://github.com/kousunh/TemplateGate/issues
- **P2 (`docs/plugin-submission.md`).** Make three updates:
  - Replace "Privacy policy / terms: none supplied (optional …)" with a
    pointer to C9 and D1, since GUIDE §4.1 asks every submission for a
    privacy policy.
  - Mention the `requires_local_executor` decision (D5).
  - Mention that `developerName` is overridden by the verified identity (C4).
  - Update the URLs it cites: `/codex/...` pages now redirect to
    `/plugins/...`.
- **P3 (`tests/test_skill_packaging.py`).** The test file is outside the
  allowed edit paths. Consider these additions:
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

The upload is `dist/templategate-plugin-0.3.0.zip`, built from a clean
checkout with `python tools/build_plugin_zip.py`. Choose the **Skills only**
path.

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
| Privacy policy URL | `https://github.com/kousunh/TemplateGate/blob/main/PRIVACY.md` *(once P1 is merged)* |
| Terms of service URL | `https://github.com/kousunh/TemplateGate/blob/main/LICENSE` *(optional)* |
| Starter prompts | `Update the quantities in this Excel quote and check nothing else changed`<br>`Show me what changed between these two Word documents` |
| Release notes | `0.3.0: first directory release. Two skills: office-document-regression (edit an existing .xlsx/.xlsm/.xls/.docx on a copy and verify it with templategate check before delivery) and show-office-changes (on request, write a review copy with every change marked and listed).` |
| Countries / translations | leave the defaults (all countries; English) |
| Policy attestations | confirm only after D1 and D2 are done |

Long description:

```
Two skills for existing Office documents. office-document-regression edits an .xlsx, .xlsm, .xls or .docx file on a copy and runs the templategate check against a policy before delivering it, so formulas, formatting, charts and everything outside the allowed edit stay intact; it never weakens the policy to make a failing check pass. show-office-changes writes a review copy with every change marked in place and listed, only when the user asks to see what changed. Both run the open-source templategate CLI (Python 3.10+) locally on the user's files; the plugin has no MCP server, collects no data and needs no account. The only network use is installing the CLI from PyPI (pip install templategate) when it is missing.
```

## Before pressing Submit

1. Merge this branch, then decide D1, D5 and C4.
2. Build the ZIP from a clean checkout: `python tools/build_plugin_zip.py`.
3. Run `python -m pytest -q tests/test_skill_packaging.py`.
4. Upload the ZIP, wait for the metadata and skill scans (up to 2 hours), and
   fix anything listed under ERR codes.
5. Submit for review, then publish after approval. Only one review can be
   active per plugin; to appeal, reply to the rejection email (REVIEW).
