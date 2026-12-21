# When the baseline and the candidate come from different editors

Read this when cells or parts you never touched show up as changed, and the
baseline was last saved by a different program than the one you are editing
with (real Excel or Word on one side, a library such as openpyxl or
python-docx on the other).

## Contents

- If you are driving Excel itself
- If the document is opened in real Word

## If you are driving Excel itself

Whenever the baseline and the candidate come from different tools, cells you
never touched will differ — and that is expected, not damage. Excel
recalculates dependent formulas and refreshes chart caches on every save; a
library does the opposite and discards the cached results, leaving those
cells empty until Excel next opens the file. So editing an Excel-authored
workbook with openpyxl cascades just as much as editing through Excel does.

If the policy allows only the cells you edited, a correct edit still FAILs.
Report that to the user as a policy needing widening on the computed ranges,
rather than assuming you broke the file. Do not edit the policy yourself.

In a declaration, say this **before** editing: if the baseline came from real
Excel and you will save with a library (or the other way round), list the
dependent formula cells as their own rule,

```yaml
  - selector: "計画表!D4:D8"
    attributes: [value]        # results only; formula stays denied
    kind: collateral
    reason: "cached results of formulas that depend on B4:B5"
```

and `package#charts:*` with `attributes: [charts]` if the workbook has charts.
Recalculated results pass by themselves. A refreshed chart cache is a change
outside content, so it is reported as needing review unless a human policy
allows it; say so when you deliver. Never list `formula`. If you only find out after a failed run, the
declaration was incomplete: discard the candidate and start again with a new
declaration, as the hard rules say. A human policy still has to allow the
same ranges; if it does not, that is the user's call.

## If the document is opened in real Word

The first time real Word saves a document that a library produced, it
rewrites the scaffolding — style, numbering and settings parts, footnote and
endnote parts it adds, legacy parts it drops. That is a one-time
re-authoring, not damage you caused, and it looks alarming because it is many
parts at once. Word-to-Word saves after that report nothing.

If you see it, say so and stop: the fix is for the user to re-baseline (save
once in Word and adopt that file as the baseline), which is their call, not
yours. Do not widen the policy to absorb it, and do not declare those parts
as collateral: a declaration that allows every style and settings part
protects nothing.
