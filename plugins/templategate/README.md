# TemplateGate plugin

![TemplateGate logo](assets/logo.svg)

Two skills for editing existing Excel and Word files without breaking them:

- **office-document-regression** edits an `.xlsx`, `.xlsm`, `.xls` or `.docx`
  file on a copy and checks the copy against a policy before delivering it.
  Formulas, formatting, charts and everything else outside the allowed edit
  must stay intact. It never changes the policy to make a failing check pass.
- **show-office-changes** writes a review copy with every change marked in
  place and listed. It runs only when you ask to see what changed.

## Requirements

Both skills run the open-source `templategate` command-line tool (Python
3.10+) on your machine. The plugin does not contain it and never installs it:
if it is missing or too old, the skills stop and ask you to install it. See
the [installation instructions](https://github.com/kousunh/TemplateGate#readme).

## Example prompts

1. "Update the quantities in this Excel quote and check nothing else changed."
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
