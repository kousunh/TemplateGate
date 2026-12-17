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
  Requires the templategate CLI with the review command (Python 3.10+) and a
  shell to run it.
---

# Show what changed in an Office document (TemplateGate)

This writes one new file for the user to open. It needs no policy, and
neither input is modified. Run it when the user asks; do not produce a
review copy unasked after every edit.

## 1. Check the command

```bash
templategate review --help
```

- `templategate` not found: install it with `pip install templategate`.
- `invalid choice: 'review'`: the installed version is too old. Run
  `pip install --upgrade templategate`. If `review` is still missing, the
  release does not have it yet; install the current source instead:
  `pip install --upgrade "templategate @ https://github.com/kousunh/TemplateGate/archive/refs/heads/main.zip"`.

If your environment asks before installing packages, ask the user first.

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

Exit code `0` means the copy was written; the last line gives its path and the
number of changes. Exit code `2` means nothing was written:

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
- The copy is for reading, not for delivery. In Excel, charts and other parts
  may be missing **from the copy**; the edited file still has them.
- A review copy shows changes; it does not judge them. Whether the edit was
  allowed is decided by `templategate check` with a policy.
