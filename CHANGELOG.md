# Changelog

All notable changes to this project are documented here.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.4.3] - 2026-12-25

### Fixed

- Excel: switching "fit to page" on or off is now reported as a print settings
  change, in `.xlsx` and `.xls` files. It went unnoticed when the page counts
  and the scale stayed the same.
- Excel: a different print scale is no longer reported when the sheet is fitted
  to pages both before and after. The scale is not used for printing then, and
  Excel rewrites it whenever it works out the page breaks again.
- Excel: a print settings change now shows the old and new value of each
  setting, such as `scale 86 -> 83`, instead of only the setting's name.
  Each page margin is listed on its own.
- Excel: a changed "fit to page" page count is now also found in `.xls` files
  that carry no printer settings.
- Excel: saving an `.xls` file no longer reports `Workbook#<sheet>/records` as
  changed because Excel rebuilt its internal cache (the EntExU2 record) or
  stored the current printer's own driver settings. The latter were already
  left out for `.xlsx`. Paper size, orientation, scale and margins are still
  compared.
  Workbooks with charts can still report `charts`, `drawings` and
  `Workbook#records` after a plain save.

## [0.4.2] - 2026-12-25

### Fixed

- `templategate review` no longer writes a copy that Excel reports as damaged
  when the workbook links to other workbooks. Current Excel versions store two
  relationships per external link, and the copy could keep the wrong one,
  leaving the link without its target. OLE links came out empty, with the same
  result. External links are now copied over from the file as they are.

## [0.4.1] - 2026-12-25

### Fixed

- The comment boxes `templategate review` adds to changed Excel cells are now
  sized to their full text, counting the lines that wrap, so nothing is cut
  off at the bottom. The height was based on line breaks alone and capped.
  Comments already in the workbook, which came out at a small default size,
  are sized the same way.

## [0.4.0] - 2026-12-22

### Added

- Agent verification without a human policy. The agent writes a
  *declaration* before editing (minimal `allow` permissions, `require` facts
  with evidence, `review` items it cannot check); `templategate declare`
  validates it against the baseline and prints a digest, and
  `templategate verify` judges the edited copy: nothing else changed, the
  work was done (an unused `edit` permission or an unmet requirement fails),
  and each value is read from a source or quoted from the task. Python API:
  `templategate.declare` / `templategate.verify`.
- Results distinguish a self-check from a pinned run (`assurance: self` /
  `pinned`, via `--pin`), and add a third status, `review` (exit code 3), for
  runs where nothing failed but something could not be checked. It is never
  reported as a pass.
- A permission alone never passes a change: content that changed without a
  requirement naming that place, and any change outside content (format,
  images, charts, structure) that no human policy allows, give `review`.
- `--policy` on `verify` runs the existing `check` as well; both must pass,
  so a declaration can only narrow a human policy. `check` itself, its exit
  codes and its JSON are unchanged.
- Batch verification (`declare --batch` / `verify --batch`) from a manifest.
  Per-file exceptions (an own declaration, or `unchanged`) need a reason, are
  still verified and are always listed; there is no skip. A policy named in
  the manifest cannot be replaced with `--policy`, and an item whose baseline
  and candidate are the same file is rejected.
- The `office-document-regression` skill now follows declare → edit → verify,
  keeps a human policy binding, and falls back to `check` on a CLI without
  `verify`. `docs/agent-verification.md` records the design and its limits.
- Excel review copies count changed cells apart from list entries, and count
  four facts above the list: cells that lost their formula, cells whose
  formula changed, cells now showing an error, and sheets removed. A cell is
  also given its own name where the sheet leaves only one reading.
- `review` measures which charts, shapes and other parts of the edited
  workbook are missing from the saved Excel copy, and names them in the list
  sheet and the command output. Python API: `ReviewResult.fidelity`.
- Word review copies list first, and count apart, every change whose mark in
  the text is not confirmed, and name the numbers that differ in a changed
  passage.

### Changed

- Plugin descriptions and listing texts describe the declared workflow.

- The plugin moved from the repository root to `plugins/templategate/`, with
  its own README and licence copy, and the skills moved with it from
  `.agents/skills/`. The Claude plugin directory refuses a plugin folder that
  holds program code unless the organization is Verified. Both marketplaces
  point at the new folder; vendoring instructions now copy from
  `plugins/templategate/skills/`. The CLI and the Python package are unchanged.

### Fixed

- Every text rule in `.gitattributes` now sets `eol=lf`. The Claude plugin
  directory rejects a line-ending rule without it.

## [0.3.1] - 2026-12-18

### Added

- The repository root is a plugin for both Claude Code
  (`.claude-plugin/plugin.json`) and Codex (`.codex-plugin/plugin.json`,
  listed in `.agents/plugins/marketplace.json`), ready for the Claude and
  OpenAI plugin directories. `tools/build_plugin_zip.py` builds a
  reproducible OpenAI upload ZIP; `docs/plugin-submission.md` lists the
  listing fields and the steps that stay manual.
- Packaging tests pin both skills and their references, both manifests and
  marketplaces, matching versions, and the ZIP's contents byte for byte.
- Claude plugin directory listing fields: `displayName`, `icon`
  (`assets/logo.svg`, now also shown at the top of the README) and
  `privacyPolicyUrl`; the Codex manifest gains `interface.privacyPolicyURL`.
  Both point to the new README "Privacy" section.
- The README's "For AI agents" section states what the plugin runs and
  sends (only the local CLI; nothing leaves the machine) and gives three
  example prompts.
- `docs/submission/claude-directory-checklist.md`: pre-submission audit
  against the Claude plugin directory requirements, and
  `docs/submission/openai-directory-checklist.md` for the OpenAI directory.
- `interface.brandColor` in the Codex manifest, and `assets/logo-512.png` as a
  spare PNG icon.
- `.gitattributes` `eol=lf` rules for the files copied byte for byte into the
  upload ZIP, with a test that checks they stay LF.
- `docs/plugin-submission.md` describes an isolated install check (a fresh
  environment) for the pinned CLI version.

### Changed

- The skills moved from `skills/` to `.agents/skills/`, where Codex discovers
  repository skills; both plugin manifests point there, so there is a single
  copy. Vendoring instructions now copy from `.agents/skills/`.
- The Claude marketplace entry no longer lists the skills or sets
  `strict: false`; the plugin manifest declares them.
- The skills no longer install anything themselves. If the CLI is missing
  (or too old), they stop and ask the user to run
  `pip install templategate==0.3.1` (`templategate[xls]==0.3.1` for `.xls`).
  The pin replaces the unpinned `pip install` / `pipx install` and the
  `templategate>=0.2` range, and tests keep it equal to the package version.
  They never suggest installing from the moving `main` branch.

## [0.3.0] - 2026-12-17

### Added

- Excel review copies separate edits from recalculated results. A value that
  moved while its formula stayed the same is listed after the edits, under a
  heading of its own, and its cell is marked in a second colour. The summary
  counts the two apart. `Change` carries this as `recalculated`, which also
  appears in the JSON report; `check` verdicts are unchanged.

### Changed

- Review copies show numbers with Excel's 15 significant digits, so binary
  rounding noise such as `178.40500000000003` reads `178.405`.

## [0.2.0] - 2026-12-16

### Added

- The repository is a Claude Code plugin marketplace
  (`.claude-plugin/marketplace.json`): `/plugin marketplace add
  kousunh/TemplateGate` then `/plugin install templategate@templategate`
  installs the skills. The same file lets the `skills` CLI
  (`npx skills add kousunh/TemplateGate`) install them into other agents.
- A second agent skill, `show-office-changes`, writes a review copy when the
  user asks what changed in a document ("修正点を出して"). It is part of the
  plugin (`/templategate:show-office-changes`) and never runs on its own
  after an edit.
- Tests that pin the skill's frontmatter to the specification and check that
  the marketplace lists every shipped skill.
- `templategate review` and `templategate.review_copy()`: write a review copy
  of the candidate, in its own format, with every change marked in place and
  listed — a `TemplateGate changes` sheet in front for Excel (cells marked,
  old and new value in a note, links to each cell), a list page in front for
  Word (only the differing words marked; removed words put back struck
  through). `--mark fill|font|border|tracked|none` picks the marking, with
  colours chosen from those the document does not already use; `tracked`
  writes real Word tracked changes. `--lang ja` gives Japanese notes, list
  and file name (`_修正点` instead of `_changes`). Inputs are never modified.
  The list states when the two files were compared and, when the file times
  tell them apart, when each was last modified. Its layout is always the same.
- Legacy Excel 97-2003 workbooks (`.xls`, BIFF8) can now be checked, diffed
  and snapshotted wherever `.xlsx` can, with the same policies and reports.
  Install the optional reader with `pip install 'templategate[xls]'`; without
  it a `.xls` is refused with that hint rather than half-checked.
  - Values, cell formats, merges, row and column layout, sheet visibility,
    order and protection, headers and footers, page setup, defined names,
    data validation, conditional formatting, notes, hyperlinks, external
    workbook links and the VBA project are compared.
  - Formulas are decompiled from the workbook's own records, including
    shared (filled-down) and array formulas, so a formula replaced by the
    number it showed is caught exactly as it is in `.xlsx`.
  - What cannot be modelled — drawings and pictures, embedded charts, pivot
    tables, and any record the reader does not recognise — is fingerprinted
    per sheet, so losing it still fails the check.
  - Comparing an `.xls` with its `.xlsx` copy reports the format change.
- The GitHub Action installs the `.xls` reader.

### Changed

- The agent skill follows the current Agent Skills specification: its
  `description` is written in the third person and names the triggers
  (`*.policy.yaml`, `templategate`), the frontmatter declares `license` and
  `compatibility` (the `templategate` CLI it runs), and the skill checks
  that the CLI is installed before starting. The report reference and the
  notes on mixed editors moved to `references/`, which the agent reads only
  when a check fails; the hard rules stay in `SKILL.md`.
- The Codex install path in the README is now `~/.agents/skills/`, where
  current Codex looks for user skills.
- `check` warns when an `allow` rule without `attributes` is the only reason a
  change other than `value` or `text` was allowed, such as merged cells being
  split. The warning names the rule, the attributes and how many changes it
  let through. The verdict and exit code are unchanged; write
  `attributes: ["*"]` to allow everything without the warning.

### Fixed

- Excel: values and formulas stored in the covered cells of a merged range are
  now compared. They are invisible in Excel but formulas can still refer to
  them, and losing one — openpyxl drops them on save — went unnoticed.
- Excel: merged cells left behind when rows are inserted, deleted or moved are
  now reported as `merge` changes. Libraries such as openpyxl move the
  contents but not the merges, so the old ranges compared equal and the check
  could pass. Detection needs enough distinct contents to follow a move;
  short moves and some column moves can still go unreported.

## [0.1.3] - 2026-08-06

### Fixed

- `templategate --version` reported a stale number in both 0.1.1 (`0.1.0`)
  and 0.1.2 (`0.1.1`): a hardcoded `__version__` next to the real version in
  `pyproject.toml` let the two drift apart twice in a row. `__version__` is
  now read from the installed package's metadata at import time, so there is
  only one number to update per release.

## [0.1.2] - 2026-08-06

### Fixed

- `templategate --version` reported `0.1.0` in the 0.1.1 release: the
  package's `__version__` was not updated along with `pyproject.toml`.

## [0.1.1] - 2026-08-06

### Fixed

- A sheet that was renamed and, in the same edit, hidden, moved or swapped
  for a chartsheet reported only the rename. A renamed sheet's visibility,
  position and kind are now compared too, under its baseline name. Sheets
  that were merely paired for content comparison (a deletion plus an
  unrelated addition) still get no structure comparison.
- The CLI no longer surfaces openpyxl's "extension is not supported and
  will be removed" warning. The extension blocks it refers to (sparklines,
  x14 rules, slicers) are hashed and compared by the package layer, so the
  warning claimed the opposite of what happens. The library API leaves
  warning policy to the caller, as before.

### Changed

- The agent skill's trigger description now matches any edit to an existing
  Office document, in English and Japanese, instead of qualifying itself to
  documents "that must keep their structure intact".
- Both READMEs document skill installation per agent (Claude Code, Codex,
  ChatGPT / ChatGPT Work) and recommend committing the skill to the document
  repository's `.agents/skills/` next to the baseline and policy.

## [0.1.0] - 2026-07-31

Initial release.

### Added

- `templategate check` — compare a baseline and a candidate document against a
  trusted policy. Exit codes: `0` PASS, `1` FAIL, `2` execution error.
- `templategate diff`, `templategate snapshot`, and `templategate init`.
- `templategate suggest` — draft a commented policy from one reviewed edit.
  It sorts the differences into what the edit changed (allowed with tight
  selectors, contiguous cells merged into ranges), what the save produced
  (cached formula results, chart caches, a column width read back, a default
  font — allowed, each with the mechanism explained), and what neither
  accounts for (a replaced formula, a removed image, a dropped package part).
  The third group is never allowed automatically, so a draft taken from an
  edit that contained real damage names that damage in its header and does
  not pass the edit it came from. `--policy` proposes additions to an
  existing policy instead, commented out so that adopting one is a decision.
- Default-deny policy evaluation with `allow` / `protect` rules and
  `structural` settings.
- Excel (`.xlsx` / `.xlsm`) checks: values, formulas, formats, merged cells,
  conditional formatting, data validation, sheet structure, defined names,
  images, headers and footers, print settings, VBA.
- Word (`.docx`) checks: paragraphs, tables, styles, sections, headers and
  footers, images.
- OOXML package-part detection, read directly from the document's zip
  container rather than through an editing library, so parts that a library
  cannot represent are still compared. Covers `charts`, `pivot_tables`,
  `drawings` (shapes and textboxes), `comments`, `embedded`, and
  `custom_xml`, each available both as a `structural` key (default `strict`,
  set to `ignore` to opt out) and as an attribute in `allow` / `protect`.
  Parts are addressable as `package#*`, `package#<category>:*`, or by exact
  part name. Drawings are compared by shape summary rather than raw bytes, so
  the presentation defaults an editing library injects on a legitimate save
  do not raise false alarms. The VBA project keeps its existing `vba`
  selector, attribute, and location.
- `parts` and `links` structural keys. `parts` is a catch-all covering every
  package part, including ones the tool does not model, so an unrecognised
  part going missing counts as damage rather than passing unnoticed. `links`
  compares the external targets of relationships, catching a hyperlink
  repointed to a different URL while its display text is unchanged.
  Locations: `package#parts:<partname>`, `package#parts:<partname>#extLst`,
  `package#links:<url>`.
- Excel attributes `layout` (row and column visibility and sizes, addressable
  with whole-row and whole-column selectors such as `Sheet1!1:10`),
  `protection` (`Sheet1#protection`), and `sheet_settings`
  (`Sheet1#settings`, `workbook#settings`), the last covering a workbook
  switched to manual calculation. Data-validation enforcement fields,
  conditional-format `dxf` styling, sheet-scoped defined names
  (`name:Sheet1!<name>`) and rich-text run formatting are compared under the
  existing attributes. A workbook saved from `.xlsm` to `.xlsx`, losing its
  VBA project, is reported at `workbook#format`.
- Word attributes `paragraph_format`, `field`, `bookmark`, `revision`,
  `content_control`, and `moved`, read by walking `document.xml` directly
  rather than through the editing library's object graph. Content controls
  and text boxes are addressed as `sdt<N>` and `textbox<N>`, and a table
  nested in a cell as `<cell>!table<N>`. Text inserted as a tracked change
  counts as displayed text, so an agent editing through tracked changes is
  fully visible.
- Excel-style quoting for sheet names containing `'`, `!` or `#`:
  `'Q1!Q4'!A1` addresses cell A1 of the sheet named `Q1!Q4`, which bare
  `Q1!Q4` would otherwise read as cell Q4 of a sheet named `Q1`.
- Word attribute `markup`, a residual backstop comparing whatever is left in
  a block once every modelled attribute is accounted for. It needs no rule
  per feature, so it catches an unmodelled character style, a deleted
  footnote reference, a removed comment anchor, or a legacy form field
  disabled. Markup is held as a set of fragments, so re-flowing the same
  content across a different number of runs — what an allowed text edit
  routinely does — is not reported as a change.
- `sheet_settings` now covers `ignored_errors`, so suppressing Excel's
  warning triangles is visible.
- `--lang ja` on `check` and `diff` (or `TEMPLATEGATE_LANG=ja` set once for a
  whole job), for text and Markdown reports in Japanese — the register of
  README.ja.md, for the reader deciding whether a document may ship. The flag
  wins over the environment variable. The JSON report is unaffected by
  `--lang`: it stays English, since agents and CI parse it as a contract.

### Changed

- A candidate that still opens as a package but has lost parts it referenced
  is now treated as damaged rather than unreadable: the check FAILs (exit 1)
  and names the missing parts in plain language, instead of exiting 2 as a
  tool error. Exit 2 now means only that a file will not open at all, or that
  the configuration is wrong. Neither `review_only` mode nor
  `structural: ignore` can bless a document that cannot be opened.
- Reports name the sub-key that changed — `font.bold True -> False` rather
  than "the format changed". Where one edit shifts everything after it, the
  text and Markdown reports collapse the knock-on changes into one line while
  the JSON report keeps every change, related by a new `group` field.
- A package whose member names are duplicated or which escape the package
  root is refused outright (exit 2) rather than compared, because different
  readers would open different documents from it. Damage remains a FAIL
  (exit 1); exit 2 now means the file could not be read unambiguously.

### Fixed

- A sheet with cells in far corners of the grid no longer hangs the check;
  cost tracks the number of populated cells rather than the addressed range.
- Optional semantic review (`off` / `review` / `gate`) through a
  user-supplied command; no vendor is pinned and `off` performs no network
  calls.
- Text, JSON, and Markdown reporters.
- Python API: `check`, `diff`, `snapshot`, `detect_target`.
- GitHub Action in `action/` and an agent skill in
  `skills/office-document-regression/`.

[Unreleased]: https://github.com/kousunh/TemplateGate/compare/v0.4.3...HEAD
[0.4.3]: https://github.com/kousunh/TemplateGate/compare/v0.4.2...v0.4.3
[0.4.2]: https://github.com/kousunh/TemplateGate/compare/v0.4.1...v0.4.2
[0.4.1]: https://github.com/kousunh/TemplateGate/compare/v0.4.0...v0.4.1
[0.4.0]: https://github.com/kousunh/TemplateGate/compare/v0.3.1...v0.4.0
[0.3.1]: https://github.com/kousunh/TemplateGate/compare/v0.3.0...v0.3.1
[0.3.0]: https://github.com/kousunh/TemplateGate/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/kousunh/TemplateGate/compare/v0.1.3...v0.2.0
[0.1.0]: https://github.com/kousunh/TemplateGate/releases/tag/v0.1.0
