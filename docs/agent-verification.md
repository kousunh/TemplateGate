# Agent verification: design and rationale

How `templategate declare` and `templategate verify` came to look the way
they do, what a result is worth, and what it is not. The user-facing
description is in the README ("Without a policy: declare, then verify").

## The problem

`check` is only useful after a human has written a policy. Most requests to
an agent ("update these quantities", "fix the date in this contract") never
get one, so they ran with no gate at all. The goal was a workflow that needs
no human setup and is still decided by a deterministic tool, without
weakening the case where a human policy does exist.

## The workflow

1. The host agent reads the task, the original and the source files, and
   works out what the edit is obliged to do, including what the task only
   implies (a total that must follow, an old name that must not survive).
2. **Before editing**, it writes a declaration: the minimal permissions it
   needs (`allow`), carve-outs (`preserve`), the facts the result must show
   (`require`) and the obligations it cannot state as a check (`review`).
3. `declare` validates the declaration against the baseline and the sources
   and prints a digest.
4. The agent edits a copy.
5. `verify` decides: `pass`, `fail` or `review`.

## Decisions, and what each one answers

### A self-authored rule is circular, so the result says who wrote it

An agent judged by a declaration it wrote itself has only shown that the
edit matches its own statement. That is worth something (it catches damage
outside the intended edit, missing work and values with no source) and it
is not approval. Every result therefore carries `assurance`:

- `self`: no pin. The tool cannot know the declaration was written first,
  and says so. The text report is headed `SELF-CHECK PASS`.
- `pinned`: the host passed back, as `--pin`, the digest it recorded before
  the edit, and it matches. The rules provably predate the edit.

The digest covers the parsed declaration, the baseline file and every source
file, so changing any of them breaks the pin. A pin that does not match is a
failure, not a downgrade to `self`.

### A human policy is binding without any subset logic

"The declaration must stay inside the human policy" would need a proof that
one set of selectors is contained in another. Instead `verify --policy` runs
both: the declaration's own evaluation and the unchanged `check`. A change
has to be allowed by both, so a declaration can only narrow. `check` never
reads a declaration, and its behaviour, exit codes and JSON did not change.

### A declaration is stricter than a policy by construction

It has no `review_only` mode, cannot set a structural category to `ignore`,
cannot configure semantic checks, cannot use a bare `*` selector, and must
name its attributes. A human may choose those trade-offs in a policy; an
agent may not choose them for itself.

### Missing work needs two rules

Preservation alone passes an untouched copy. So:

- every `require` entry must hold in the candidate, and
- every `kind: edit` permission must have matched at least one change
  (`kind: collateral` exists for changes a save may or may not produce).

A declaration with no `require` at all cannot show the work was done; it
gives `review`, not `pass`.

### A permission is not a verdict

The first implementation passed two things nobody had looked at, and review
found both:

- an allowed content change at a place no requirement named (declare
  `B4:B6`, state a fact about `B6` that was already true, write anything into
  `B4`), and
- an allowed change outside content: an image removed, a chart dropped, a
  format changed, under a permission the agent gave itself.

A permission says a change was intended. Only something else can say it is
right. For content that is a requirement at that place. For everything
outside content no fact can be written, so the only thing that can vouch for
it is a human policy that allows the same change. Whatever is left gives
`review`. The consequence is deliberate: without a policy, a task that
changes formatting or structure ends as "needs review", and a bulk edit
needs a requirement per changed place.

### Evidence is citation, not truth

"Grounded" has to mean something a program can decide. A required value is
grounded when it is read from a location in a source document (`from`), or
sits inside a quote that occurs verbatim in the task text or a source.
Everything about a citation can be checked before editing, so a quote that is
not in its source is an invalid declaration (exit 2), found at `declare`
time. A value with no evidence, or one whose source the tool cannot read (a
PDF, an image), is *unresolved*.

This does not show the source is right, or that the agent quoted the passage
that matters. It shows the number was not made up.

### Unresolved never passes, and the tool never resolves it

Anything unresolved, and any `review` entry, gives status `review` and exit
code 3. There is no flag to mark an item as reviewed, because the agent
would be the one setting it. A pin does not upgrade it either: a pin proves
order and immutability, not correctness. Resolution belongs to the person
who receives the list.

### Batch exceptions are verified, not skipped

A "skip this file" exception would be a hole nobody checks. The only
exceptions are a file with its own declaration and a file declared
`unchanged`, which is verified as having zero differences. Both need a
reason and both are listed in the report whatever the outcome. The optional
`cover` rule fails the batch when a file on disk is not listed, which is the
batch-level form of missing work.

### Reuse over new machinery

The declaration compiles to a `Policy` and runs through the existing
default-deny evaluation; snapshots, diffs, selectors and the liveness check
for dead selectors are the ones `check` already uses. No second comparison
engine exists to drift from the first.

## What a result is worth

| Result | Shows | Does not show |
| --- | --- | --- |
| `pass`, `self` | Only declared changes happened; each changed value, formula or text is named by a requirement that holds; values are cited; nothing outside content changed | That the declaration was right, or written first |
| `pass`, `pinned` | The above, and the rules were fixed before the edit | That the agent understood the task |
| `pass` with `--policy` | The above, and the human's rules hold | Anything the policy does not cover |
| `review` | No failure found | Anything about the listed items |
| `fail` | A named reason the copy must not be delivered as verified | |

## Known limits

- A self-check cannot catch an agent that misreads the task and declares the
  wrong thing consistently. A pin does not fix that either; a human policy
  or a human reading the declaration does.
- The task text inside a declaration is whatever the agent wrote there. A
  host that pins should compare it with the request it actually received.
- Sources are Office documents and UTF-8 text files. PDFs and images are
  not read; values taken from them stay unresolved.
- Quote matching is literal after Unicode and whitespace normalization.
  A value written differently in the source ("1.2千" for 1200) will not
  match and has to go to `review`.
- Word paragraph numbers shift when text is inserted; requirements on
  inserted content should use `contains` / `absent` on `body`.
- The `verify` text report is English only; the JSON is the contract.
- A source file is whatever the declaration names. An agent can write a
  note, call it a source and quote it. A pin fixes the file's bytes, not its
  origin; the host has to know the sources are the user's.
- A quote can be as short as the value itself, so evidence only shows that
  the value occurs in the task or source, not that it is the right figure.
- `changed: true` covers a change without saying what it should be. That is
  the honest form for a rewrite, and it means the content was not checked.
- In a batch, a manifest policy cannot be replaced from the command line,
  but a manifest written without one is only as strict as the caller.
- The tool cannot find a human policy by itself. Passing `--policy` is the
  caller's duty, which the skill states as a hard rule.
