---
name: office-document-regression
description: >-
  Edits an existing Excel (.xlsx/.xlsm/.xls) or Word (.docx) file on a copy and
  verifies it with TemplateGate before delivering it: declares the permitted
  changes and required facts before editing, then checks that the work was
  done, that its values are grounded in the task or sources, and that
  formulas, formatting, charts and every other part stay intact. A human
  policy, when one exists, is always binding. Use for any request to modify, update, fill in or correct an
  existing Office document — quotes, invoices, order forms, reports,
  contracts, forms
  (Excel・Word文書の編集・更新・修正・記入。見積書・請求書・発注書・報告書・契約書など)
  — or when a `*.policy.yaml` or `templategate` is mentioned. Not needed when creating a brand-new document from scratch.
license: MIT
compatibility: >-
  Requires the templategate CLI 0.4.0 or later, installed by the user beforehand
  (Python 3.10+, `pip install templategate==0.4.0`, or
  `templategate[xls]==0.4.0` for .xls files), and a shell to run it.
---

# Office document regression check (TemplateGate)

You are editing an Office document whose structure must not break. Follow
this workflow exactly.

## Before you start

Check the installed CLI before editing:

```bash
templategate --version
templategate verify --help
```

Accept the version pinned below or any newer version. If the CLI is missing
or older, stop. Do not install or upgrade packages yourself. Ask the user to run:

```bash
pip install templategate==0.4.0
```

For `.xls` files they need `pip install "templategate[xls]==0.4.0"` instead.
After they confirm, rerun `templategate --version`. Continue only if you can
verify that the installed version meets the minimum.

Then pick the route:

- `templategate verify --help` works: use **the declared route** below. It
  needs no setup from the user.
- It does not (an older CLI without `verify`): use
  [the policy-only route](#the-policy-only-route).

Either way, look for a human policy first (`*.policy.yaml` next to the
document, in the repository, or named by the user). **A policy that exists is
binding on every route**: you pass it with `--policy`, and you never widen,
replace or skip it.

## The declared route

Copy this checklist and tick it off as you go:

```
- [ ] 1. Copy the original (baseline) to a candidate; never edit the original
- [ ] 2. Read the task, the baseline and every source; find the obligations
- [ ] 3. Write the declaration
- [ ] 4. templategate declare  -> record the digest
- [ ] 5. Edit the candidate only
- [ ] 6. templategate verify
- [ ] 7. Act on the exit code
```

### 2. Find the obligations

Read before you write anything. `templategate snapshot <baseline>` shows what
the tool sees. Besides what the task says outright, look for what it implies:

- the same value shown elsewhere (a total, a summary sheet, a header, a date
  in the footer) that must move with the edit;
- an old name, date or number that must not survive anywhere;
- formulas, validation and formatting on the cells you will touch;
- which source each new value comes from.

Each obligation becomes a `require` entry if a machine can check it, and a
`review` entry if it cannot. Do not drop one because it is hard to express.

### 3. Write the declaration

A declaration is your stated intent, written **before** the edit: the
smallest set of changes you need, and the facts the result must show.
Everything you do not list is denied.

```yaml
version: 1
task: |
  計画表の数量を更新してください。管路Aの数量を120、管路Bを300に。
target: excel             # excel | word | auto
mode: normal_input        # page_extension when you insert Word paragraphs

sources: []               # [{id: order, path: order.xlsx}], relative to this file
                          # always available: task (the text above), baseline

allow:
  - selector: "計画表!B4:B5"
    attributes: [value]   # always named; "*" is rejected
    kind: edit            # edit: must be used, or the run FAILs (work missing)
                          # collateral: may go unused (recalculated results)
    reason: "the two quantities the task names"

preserve:                 # optional: carve-outs that win over allow
  - selector: "計画表!D4:D8"
    attributes: [formula]

require:                  # one operator per entry
  - id: qty-a
    at: "計画表!B4"
    equals: 120
    evidence: {source: task, quote: "管路Aの数量を120"}
  - id: qty-b
    at: "計画表!B5"
    equals: 300
    evidence: {source: task, quote: "管路Bを300"}
  - id: total-formula
    at: "計画表!D8"
    attribute: formula
    from: {source: baseline, at: "計画表!D8"}

review: []                # obligations you cannot state as a check
```

Rules for writing it:

- **`task`** is the user's request, verbatim. Do not paraphrase it.
- **`allow`** names cells or paragraphs, never `*`. Use `kind: collateral`
  only for changes a save produces by itself; see
  [references/mixed-editors.md](references/mixed-editors.md).
- **`require`** operators: `equals`, `contains`, `from` (the value at a
  location in a source), `absent` (a string that must be gone), `changed`.
  `at` is one cell, `p<N>` or `table<N>!r<R>c<C>`; `contains` and `absent`
  also take `body` or a sheet name.
- **Evidence.** An `equals` or `contains` value needs a `quote` that appears
  word for word in the task or a source and contains the value. Prefer `from`
  when the value sits in a source document. If the value comes from a file
  the tool cannot read (a PDF, an image) or from your own reasoning, leave
  the evidence out: the entry is then reported as unresolved, which is the
  truth.
- **`review`** takes anything you found but cannot check: "tone matches
  section 2", "the figure agrees with the scanned invoice". One entry means
  a human has to look. That is the correct outcome, not a failure.
- **Every cell or paragraph you change needs its own `require` entry** at
  that place: the value it must have, or at least `changed: true`. A change
  no entry names is reported for review, not passed.
- Changes outside content (formatting, images, charts, sheets, package
  parts) cannot be stated as a fact. If the task needs one, allow it and
  expect "needs review", unless a human policy allows the same change.
- A declaration with no `require` cannot show the work was done and is never
  a pass.

### 4. Declare

```bash
templategate declare --baseline <original> --declaration <task.declaration.yaml>
```

Exit `2` means the declaration is wrong (a selector that matches nothing, a
quote that is not in its source): fix the declaration, not the document. Exit
`0` prints a digest (`sha256:…`). If your host or the user records digests,
hand it over now. **After this step the declaration is frozen.**

### 5–6. Edit, then verify

Edit the candidate copy only. An `.xls` (Excel 97-2003) file must come back as
`.xls`: openpyxl cannot write that format, so edit it in Excel or LibreOffice.

```bash
templategate verify --baseline <original> --candidate <edited> \
  --declaration <task.declaration.yaml> --report json \
  [--policy <human.policy.yaml>] [--pin <digest the host recorded>]
```

Pass `--policy` whenever a human policy exists. Pass `--pin` only with a
digest the host or user gave back to you; never pin your own run.

### 7. Act on the exit code

- `0` (pass): deliver the candidate and say which kind of pass it was.
  `assurance: self` means *you* wrote the rules: tell the user "self-checked
  against my own declaration", list the allowed changes and the requirements
  met, and do not call it approved. `assurance: pinned` means the host
  recorded the declaration before the edit.
- `1` (fail): read the report, classify the failure (below), and follow the
  retry loop. If you cannot fix it, deliver nothing.
- `3` (needs review): nothing failed, but something could not be checked.
  Deliver the candidate **together with** the unresolved list
  (`requirements[]` with `status: unresolved`, and `review[]`) and say that
  it is not verified until a person has looked at those items. Never describe
  this as a pass.
- `2`: an execution error (bad path, invalid declaration or policy). Fix the
  invocation.

For the fields of the report, read
[references/reading-the-report.md](references/reading-the-report.md).

### Several documents at once

For a batch, write one shared declaration and a manifest that lists every
file. A file that needs different rules gets its own declaration and a
`reason`; a file that must stay as it is gets `unchanged: true` and a
`reason`. There is no way to skip a file.

```yaml
version: 1
declaration: shared.declaration.yaml
cover: {dir: in, pattern: "*.xlsx"}   # every match must be listed below
items:
  - {baseline: in/a.xlsx, candidate: out/a.xlsx}
  - {baseline: in/b.xlsx, candidate: out/b.xlsx,
     declaration: b.declaration.yaml, reason: "has an extra row 7"}
  - {baseline: in/c.xlsx, candidate: out/c.xlsx,
     unchanged: true, reason: "already current"}
```

```bash
templategate declare --batch <manifest.yaml>
templategate verify  --batch <manifest.yaml> --report json
```

The batch result is its worst item. Report every exception to the user with
its reason, pass or not.

## The policy-only route

Use this only when the CLI has no `verify`. It needs a human policy:

1. Copy the original; edit the copy only.
2. Read the policy (`*.policy.yaml`). If none exists, ask the user for one or
   propose a draft **for the user to review**; see the hard rules.
3. Edit, then run:

   ```bash
   templategate check --baseline <original> --candidate <edited> \
     --policy <policy.yaml> --report json
   ```

4. `0` is PASS: report the allowed changes and any `warnings`, then deliver.
   `1` is FAIL: read `violations[]`, classify, retry. `2` is an execution
   error.

## When it FAILs, classify before you react

The first question is never "how do I fix this edit" — it is **whose limit
did I just hit**.

**Your mistake.** `text` or `value` violations at locations you deliberately
edited, a requirement reported `unmet`, or an `edit` permission reported
`unused` (you declared work and did not do it). Fix the edit and re-run. This is the only class that retrying helps. One broken cell can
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
it. Do not change the policy yourself, and do not add the differences to
your declaration after the fact. A drawing, chart or other part that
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
   stop. Do not change the policy or the declaration.

Assume the check sees everything: hidden rows, hyperlink targets, tracked
changes, text boxes and every package part. There is no way to make an edit
that the report will not mention.

## Hard rules

- **NEVER change the declaration after you start editing** to make a run
  pass. If it was wrong, say so, discard the candidate, write a new
  declaration, declare it again and redo the edit from the baseline. A
  declaration fitted to the edit only confirms that you did what you did.
- **A human policy outranks your declaration.** Always pass it with
  `--policy`. A declaration can narrow what the policy allows and never
  widen it; a policy violation is a FAIL whatever you declared.
- **NEVER present a self-check as approval, or "needs review" as a pass.**
- **NEVER invent evidence.** A quote must be in the task or a source as
  written. No evidence means the entry stays unresolved.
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

When you show the outcome of `check` to the user, speak their language:
`--report text --lang ja` (or `en`) renders the human-readable report. The
`verify` text report is English; translate its findings yourself. Keep
`--report json` for your own loop — its structure never changes with the
language.
