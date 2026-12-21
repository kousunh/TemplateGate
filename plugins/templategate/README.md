# TemplateGate plugin

![TemplateGate logo](assets/logo.svg)

Two skills for editing existing Excel and Word files without breaking them:

- **office-document-regression** edits an `.xlsx`, `.xlsm`, `.xls` or `.docx`
  file on a copy. Before editing, it writes down the changes it needs and the
  facts the result must show; afterwards the tool verifies that the work was
  done, that the new values come from your request or your source files, and
  that formulas, formatting, charts and everything else stayed intact. You do
  not have to write a policy first. If you do have one, it is binding: the
  skill never weakens it and never rewrites its own declaration to make a
  failing run pass.
- **show-office-changes** writes a review copy with every change marked in
  place and listed. It runs only when you ask to see what changed.

## What a result means

- **Self-check pass**: the edit matches what the agent declared before
  editing. The agent wrote those rules itself, so this shows the edit is
  what it intended, not that the intent was right.
- **Pass (pinned)**: the same, and the host recorded the declaration before
  the edit, so it cannot have been fitted afterwards.
- **Needs review**: nothing failed, but something could not be checked (a
  value taken from a PDF, a judgement about tone). You get the list.
- **Fail**: something else changed, work is missing, or your policy was
  violated. Nothing is delivered as verified.

## Requirements

Both skills run the open-source `templategate` command-line tool (Python
3.10+) on your machine. The plugin does not contain it and never installs it:
if it is missing or too old, the skills stop and ask you to install it. See
the [installation instructions](https://github.com/kousunh/TemplateGate#readme).

## Example prompts

1. "Update the quantities in this Excel quote from `order.xlsx` and check
   nothing else changed."
2. "Fill in the dates on this Word contract template, then verify it against
   `contract.policy.yaml`."
3. "Show me what changed between these two Word documents."

## What it runs and sends

The skills run only the local `templategate` tool on the files you point them
at, and write their output next to those files. The plugin has no MCP server,
hook or script, collects no data and needs no account. With the tool's default
setting (`semantic: off`) nothing is sent anywhere; a `semantic` mode you
configure yourself runs your own command. See the
[privacy policy](https://github.com/kousunh/TemplateGate#privacy).

## Support

Questions and bugs: [GitHub issues](https://github.com/kousunh/TemplateGate/issues).
License: MIT.
