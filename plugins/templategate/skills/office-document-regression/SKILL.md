---
name: office-document-regression
description: >-
  Edits an existing Excel (.xlsx/.xlsm/.xls) or Word (.docx) file on a copy and
  verifies it with the TemplateGate policy check before delivering it, so
  formulas, formatting, charts and every other part outside the allowed edit
  stay intact. Use for any request to modify, update, fill in or correct an
  existing Office document — quotes, invoices, order forms, reports,
  contracts, forms
  (Excel・Word文書の編集・更新・修正・記入。見積書・請求書・発注書・報告書・契約書など)
  — or when a `*.policy.yaml` or `templategate` is mentioned. Not needed when creating a brand-new document from scratch.
license: MIT
compatibility: >-
  Requires the templategate CLI 0.3.1 or later, installed by the user beforehand
  (Python 3.10+, `pip install templategate==0.3.1`, or
  `templategate[xls]==0.3.1` for .xls files), and a shell to run it.
---

# Office document regression check (TemplateGate)

You are editing an Office document whose structure must not break. Follow
this workflow exactly.

## Before you start

Check the installed CLI version before editing:

```bash
templategate --version
```

Accept the version pinned below or any newer version. If the CLI is missing
or older, stop. Do not install or upgrade packages yourself. Ask the user to run:

```bash
pip install templategate==0.3.1
```

For `.xls` files they need `pip install "templategate[xls]==0.3.1"` instead.
After they confirm, rerun `templategate --version`. Continue only if you can
verify that the installed version meets the minimum.

## Workflow

Copy this checklist and tick it off as you go:

```
- [ ] 1. Copy the original (baseline) to a candidate
- [ ] 2. Read the policy
- [ ] 3. Edit the candidate only
- [ ] 4. Run templategate check
- [ ] 5. Act on the exit code
```

1. **Never edit the original.** Copy it first:
   - baseline: the untouched original file
   - candidate: the copy you edit
2. **Read the policy** (`*.policy.yaml`, usually provided by the user or the
   repository). It defines what you may change (`allow`) and what must never
   change (`protect`, `structural`). If no policy exists, ask the user for
   one or propose a draft **for the user to review** — see the hard rules.
3. **Make your edits on the candidate copy.** An `.xls` (Excel 97-2003)
   file must come back as `.xls`: openpyxl cannot write that format, so edit
   it in Excel or LibreOffice instead of saving an `.xlsx` copy — the gate
   reports a format change as a violation.
4. **Run the check:**

   ```bash
   templategate check --baseline <original> --candidate <edited> \
     --policy <policy.yaml> --report json
   ```

5. **Act on the exit code:**
   - `0` (PASS): report the allowed changes and any `warnings` to the user
     (a warning can mean the policy allowed more than was intended), then deliver the
     candidate file.
   - `1` (FAIL): read `violations[]` in the JSON. Each entry has
     `change.location` (e.g. `Sheet1!D8`), `change.attribute` (e.g.
     `formula`) and `message`. Classify the failure (below), then follow the
     retry loop. If you cannot fix it, deliver nothing: quarantine the
     candidate, show the violations to the user, and let them decide.
     For what `package#`, `markup` and other attributes mean, read
     [references/reading-the-report.md](references/reading-the-report.md).
   - `2`: an execution error (bad path, invalid policy, or a file that will
     not open at all). Fix the invocation, not the document.

## When it FAILs, classify before you react

The first question is never "how do I fix this edit" — it is **whose limit
did I just hit**.

**Your mistake.** `text` or `value` violations at locations you deliberately
edited. You changed something you were not allowed to change. Fix the edit
and re-run. This is the only class that retrying helps. One broken cell can
report both a `value` and a `formula` violation; restoring the formula clears
both.

**Your tool's ceiling.** `package#...`, `charts`, `images`, `parts`,
`format`, `markup` or metadata violations you did not intend, usually far
from where you were working. The library you are using cannot represent that
part, so it dropped it on save. **This is deterministic — running the same
library again produces the same loss.** Retrying is not a strategy. Escalate
instead:

1. Re-do the edit with real Excel or Word driven through COM (xlwings, or
   the automation interface). It is the richest editor available and is on
   any machine with Office installed.
2. If only a value needs changing, edit the XML part inside the package
   directly — by construction that touches nothing else.
3. If neither is available, stop and hand the violation list to the human.
   Say which tool you used and what it dropped. That is a useful report, not
   a failure to finish.

Do not try to repair a dropped part by editing the candidate further, and do
not re-save it — the second save loses more than the first.

**A different editor on each side.** Two differences are expected when the
baseline was last saved by real Excel or Word and you edited with a library,
or the other way round: computed cell values and chart caches you never
touched, and the style and settings parts real Word rewrites the first time
it saves a library-made document. The fix is the user's (widen the policy on
computed ranges, or re-baseline). Read
[references/mixed-editors.md](references/mixed-editors.md) before reporting
it. Do not change the policy yourself. A drawing, chart or other part that
disappeared because a library saved the file is not this case: it is damage,
covered by your tool's ceiling above.

## The retry loop

TemplateGate never writes to the document, so it cannot repair anything. The
baseline is the backup, and a failed candidate is a scratch file:

1. Read `violations[]`.
2. Delete the candidate. Do not patch it and do not re-save it.
3. Copy the baseline again, redo the edit, and re-run the check — using the
   previous report as your own feedback about what to avoid this time.
4. If the same violation appears twice, the method you are using cannot
   preserve that part of the file. Change the method, tell the user, and
   stop. Do not change the policy.

Assume the check sees everything: hidden rows, hyperlink targets, tracked
changes, text boxes and every package part. There is no way to make an edit
that the report will not mention.

## Hard rules

- **NEVER modify the policy file to make a failing check pass.** The policy
  is the user's trusted specification. If you believe the policy is wrong,
  propose a change and wait for explicit user approval.
- **NEVER run `templategate suggest` to widen the policy governing your own
  edit.** `suggest` drafts a policy from an edit a *human* has reviewed and
  approved. Pointing it at your own candidate and adopting the result would
  make you the author of the rules you are judged by, which defeats the
  whole arrangement — the check would then only confirm that you did what
  you did. If the user asks you to run it, draft from an edit they have
  approved, write it to a file, and leave adopting it to them.
- **NEVER deliver a candidate that fails the check** without telling the
  user it failed and why.
- Do not "fix" unexpected diffs by re-saving the baseline or swapping files.
- If the check reports formula/format/VBA violations you did not intend, or
  any `package#` violation, assume your editing tool corrupted the file —
  start over from a fresh copy.

## Useful commands

```bash
templategate diff --baseline a.xlsx --candidate b.xlsx --json  # inspect all changes
templategate snapshot file.xlsx                                 # what TemplateGate sees
templategate init --target excel                                # policy template (draft for the user)
templategate review --baseline a.xlsx --candidate b.xlsx        # copy of b with its changes marked
```

`review` is for when the user asks to see the changes in the document itself
(the `show-office-changes` skill has the details). Offer it if it would help;
do not write a review copy unasked.

When you show the outcome to the user, speak their language: `--report text
--lang ja` (or `en`) renders the human-readable report. Keep `--report json`
for your own loop — its structure never changes with the language.
