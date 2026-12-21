---
name: show-office-changes
description: >-
  Compares two versions of an Excel (.xlsx/.xlsm) or Word (.docx) file and
  writes a review copy with every change marked in place and listed on the
  first sheet or page. Use only when the user asks to see, list, mark or
  highlight what changed in an Office document, or asks for a review copy
  (修正点を出して・修正点一覧・変更箇所に色を付けて・どこが変わったか見せて・変更前と変更後を比較して).
  Not an automatic step after an edit, and not for making the edit itself.
license: MIT
compatibility: >-
  Requires the templategate CLI 0.3.1 or later, installed by the user beforehand
  (Python 3.10+, `pip install templategate==0.3.1`), and a shell to run it.
---

# Show what changed in an Office document (TemplateGate)

This writes one new file for the user to open. It needs no policy, and
neither input is modified. Run it when the user asks; do not produce a
review copy unasked after every edit.

## 1. Check the command

```bash
templategate --version
```

Accept the version pinned below or any newer version. If the CLI is missing
or older, stop. Do not install or upgrade packages yourself. Ask the user to
run `pip install templategate==0.3.1`. After they confirm, rerun
`templategate --version`. Continue only if you can verify that the installed
version meets the minimum.

Then run `templategate review --help`. If it fails, stop and report the error.

## 2. Find both versions

- **baseline:** the document before the edit
- **candidate:** the document after the edit

Use the files the user named, or the original and the edited copy from your
own work in this conversation. If only the edited file is left but it is in
git, write the old version to a temporary file with the same extension and
leave the working tree alone:

```bash
git show HEAD:path/to/plan.xlsx > <temporary folder>/plan.xlsx
```

That redirect must run in a shell that keeps bytes as they are (bash, or
PowerShell 7.4+). Windows PowerShell 5.1 corrupts the file.

If you cannot tell which file is older, or there is no earlier version, ask.
**Never** recreate a baseline by undoing the edit yourself: the list would
show what you remember, not what happened.

## 3. Write the review copy

```bash
templategate review --baseline <before> --candidate <after> --lang ja
```

- `--lang`: the user's language, `ja` or `en`.
- `--output`: omit it to get `<after>_修正点.xlsx` (`_changes` in English) next
  to the edited file. The file type must stay the same.
- `--mark`: omit it unless the user wants a particular look. `fill` shades
  (default), `font` colours the text, `border` draws boxes, `none` gives the
  list alone. `tracked` is for Word only and writes real tracked changes the
  user can accept or reject.

Exit code `0` means the copy was written; the first line of output gives its
path and the number of changes. Newer versions may print more lines after it,
naming charts, shapes or other items that are in the edited file but not in
the copy. Exit code `2` means nothing was written:

- **The output file exists:** it may be an earlier copy the user has open or
  wrote notes in. Choose another `--output` name; use `--force` only if the
  user agrees to replace it.
- **The edited file is `.xls`:** review copies cannot be written in that
  format. List the changes with `templategate diff` instead, or ask the user
  to save both versions as `.xlsx`.

## 4. Tell the user

Give the path, the number of changes, and the few that matter most. Say what
applies:

- The list is on the first sheet (Excel) or the first page (Word).
- In Excel, edits are listed first; values that only recalculated (same
  formula, new result) follow under their own heading, in a second colour.
  Report the two counts separately, as the list sheet does.
- Newer versions also show, above the Excel list, how many cells changed
  (apart from the number of list entries) and counts of four facts: cells
  that lost their formula, cells whose formula changed, cells now showing an
  error, sheets removed. Pass these counts on as they stand. They are counts,
  not findings of a mistake.
- Where the list gives a cell a name under its address (`管路A / 数量`), use
  it. Where it gives only the address, do not make up a name from the sheet.
- In Word, some changes carry no mark in the text (formatting, headers and
  footers, page setup, pictures, text boxes, equations) and are in the list
  only. Newer versions list first, under their own heading, every change
  whose mark in the text is not confirmed, and count them apart. Give that
  count when the list has it, so the user does not take the highlights for
  the whole edit. Do not say a change is unmarked unless the list says so.
- The copy is for reading, not for delivery. In Excel, charts and other parts
  may be missing **from the copy**; the edited file still has them. If the
  command printed lines naming missing items (the list sheet has the same
  lines at its end, linked from cell `G2`), pass them on as printed, and
  say they are about the copy. Never describe such an item as removed by the
  edit unless the change list says so.
- Pass on what the list says in its own words: counts, headings, notes such
  as "Numbers differ: 30 -> 45". Do not add a reading of why a change was
  made or whether it is acceptable.
- A review copy shows changes; it does not judge them. Whether the edit was
  allowed is decided by `templategate check` with a policy.
