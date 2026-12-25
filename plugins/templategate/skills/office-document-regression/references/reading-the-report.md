# Reading a TemplateGate report

Read this when `templategate verify` or `templategate check` does not exit
`0` and you need to know what an entry means before deciding how to react.

## Contents

- The verify report
- Where to look in the JSON
- One broken cell, several entries
- `package#` violations: parts that went missing
- A damaged candidate
- `markup` violations
- What the check can see

## The verify report

`status` is `pass`, `fail` or `review`; the worst finding wins. `assurance`
is `self` (you wrote the declaration and nobody recorded it beforehand) or
`pinned` (the digest the host recorded matches). Read these lists in order:

| Field | What an entry means | What to do |
| --- | --- | --- |
| `binding[]` | The `--pin` digest does not match: the declaration, the baseline or a source changed after it was recorded | Stop and tell the user. Do not re-pin |
| `violations[]` | A change your declaration does not allow | Same as a policy violation; see the sections below |
| `policy` | The human policy's own check result; `passed: false` fails the run whatever you declared | Read its `violations[]`. Never touch the policy |
| `requirements[]` `status: unmet` | A required fact is not in the candidate; `expected` and `actual` show the gap | The work is missing or wrong. Redo the edit |
| `requirements[]` `status: unresolved` | The fact holds no evidence the tool can check | Not a failure. Hand the entry to the user |
| `permissions[]` `status: unused`, `kind: edit` | You declared an edit and made no change there | A no-op. Do the work, or, if the task needed no change, start over with a declaration that does not ask for one |
| `review[]` | Obligations you declared as not checkable, and what the tool adds: changed content that no requirement names, and changes outside content (format, images, charts, structure) that only your declaration permits | Hand the list to the user. Do not add requirements afterwards to clear it |

`already_met: true` on a requirement means the baseline already satisfied
it; that is fine. An empty `require` list gives `review`, because nothing
shows the work was done.

In a batch report each entry of `items[]` carries one such result, plus
`exception` (`declaration` or `unchanged`) and its `reason`. `unlisted[]`
names files the manifest's `cover` rule found on disk that no item mentions:
work that was never declared.

## Where to look in the JSON

Each entry in `violations[]` has `change.location` (e.g. `Sheet1!D8`),
`change.attribute` (e.g. `formula`) and `message`. The location tells you
where, the attribute tells you what kind of thing changed.

## One broken cell, several entries

Value and formula are compared independently, so overwriting `=SUM(D4:D6)`
with a literal reports both a `value` violation and a `formula` one at the
same location. Restoring the formula clears both — fix the cause, not each
entry.

## `package#` violations: parts that went missing

A violation whose location starts with `package#` means part of the document
itself went missing or changed — attribute `charts`, `pivot_tables`,
`drawings` (shapes and textboxes), `comments`, `embedded`, `custom_xml`,
`parts` (anything else in the file, including parts the tool does not model),
or `links` (an external hyperlink target).

Read these as: **the library you edited with could not represent that part,
so it was dropped on save.** You usually cannot repair this by editing the
candidate further, because the content is simply gone. Start over from a
fresh copy of the baseline — and do not re-save the candidate, which only
compounds the loss.

## A damaged candidate

A FAIL can also mean the candidate is *damaged*: it still opens as a package
but has lost parts it referenced. That is a failed check, not a tool error,
and it is not repairable by further editing.

## `markup` violations

A `markup` violation means something structural changed inside that block
that is not its text and not its formatting — a footnote reference or comment
anchor that got dropped, a form field disabled, a character style removed.
Retyping the text will not fix it, because the text was never the problem.
Restart from the baseline.

## What the check can see

Assume everything is visible. Beyond cell values and paragraph text, the
check covers hidden rows and columns, sheet protection, manual-calculation
mode, hyperlink targets even when the display text is unchanged, paragraph
formatting, fields, bookmarks, content controls, text boxes (`sdt<N>` /
`textbox<N>`), nested tables, and every package part in the file.

Editing through tracked changes hides nothing: a tracked insertion is text on
the page, so it is reported as a `text` change and a `revision` change.
Anything in a block that no named attribute covers is still compared, under
`markup`. There is no way to make an edit that the report will not mention,
apart from the unused print scale of a sheet that is fitted to pages both
before and after, and the printer driver's own settings.
