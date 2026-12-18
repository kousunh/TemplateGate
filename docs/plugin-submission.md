# Plugin directory submission

Preparation for listing the `templategate` plugin in the Claude plugin
directory and the OpenAI (ChatGPT / Codex) plugin directory. Nothing here is
submitted automatically: an account owner submits through each portal.

## Layout

| Path | Read by | Purpose |
| --- | --- | --- |
| `plugins/templategate/` | both plugins | The plugin folder: manifests, skills, its own `README.md`, `LICENSE` and icon, and no code |
| `plugins/templategate/skills/<name>/` | both plugins | The only copy of each skill, with its `references/` |
| `plugins/templategate/.claude-plugin/plugin.json` | Claude Code, Claude directory | Plugin manifest |
| `plugins/templategate/.codex-plugin/plugin.json` | Codex, OpenAI directory | Plugin manifest with the `interface` listing block |
| `.claude-plugin/marketplace.json` | Claude Code `/plugin marketplace add` | Self-hosted marketplace; points at the plugin folder |
| `.agents/plugins/marketplace.json` | Codex repo marketplace | Points at the plugin folder |
| `plugins/templategate/assets/logo.svg` | Codex `interface.logo` / `composerIcon`, Claude `icon` | Square SVG icon (also shown in the README) |
| `assets/logo-512.png` | fallback only | Spare PNG for `icon` if a directory shows no SVG icon |
| `tools/build_plugin_zip.py` | maintainers | Builds the OpenAI upload ZIP |

The plugin is a subfolder because the Claude directory accepts program code
only from Verified organizations, and the repository root holds the Python
package. There is no second copy of the skills and no `.codex/` folder, so
there is nothing to keep in sync. `tests/test_skill_packaging.py` fails if a second copy, a
symlink, a version mismatch between `pyproject.toml` and either manifest, or
a disagreement between the two manifests appears.

## Releasing a new version

Bump `version` in `pyproject.toml` and in both manifests under
`plugins/templategate/` together, and also the pinned version in both
`SKILL.md` files (`templategate==X.Y.Z` / `templategate[xls]==X.Y.Z` in the
body and in `compatibility`). The tests enforce all of it. Claude Code pins
installed plugins to `version`, so an unbumped release keeps users on cached
skills.

## Validation

```bash
python -m pytest -q tests/test_skill_packaging.py   # manifests, skills, ZIP
claude plugin validate --strict --profile directory plugins/templategate   # Claude plugin, directory checks
claude plugin validate --strict .claude-plugin/marketplace.json   # Claude marketplace
python tools/build_plugin_zip.py                    # dist/templategate-plugin-<version>.zip
```

## Claude plugin directory

- Portal: https://claude.ai/directory/manage (paid claude.ai plan; on Team /
  Enterprise an Owner, or a member granted the Directory permission).
- Source: this GitHub repository, plugin path `plugins/templategate`.
- Branch or tag: **not `v0.3.0` or `v0.3.1`**. The first has no plugin
  manifests; the second has the plugin at the repository root, which the
  portal refuses. Use a tag whose commit has `plugins/templategate/`.
- Before submitting, run
  `claude plugin validate --strict --profile directory plugins/templategate` and work through
  https://claude.com/docs/plugins/pre-submission-checklist. The portal applies
  checks the CLI does not (a safety scan and a policy review).
- The full audit, item by item, with paste-ready portal entries:
  [docs/submission/claude-directory-checklist.md](submission/claude-directory-checklist.md).

| Field | Value |
| --- | --- |
| Name | `templategate` |
| Display name | `TemplateGate` (`displayName`) |
| Icon | `./assets/logo.svg` (`icon`; also shown at the top of the README). The reference sets no icon format, so if the listing shows no icon, copy `assets/logo-512.png` into the plugin folder and point `icon` at it |
| Version | from the Claude manifest |
| Description | from the Claude manifest |
| Author | TemplateGate contributors |
| License | MIT (`LICENSE` in the plugin folder, same text as the root) |
| Homepage / repository | https://github.com/kousunh/TemplateGate |
| Documentation | https://github.com/kousunh/TemplateGate#for-ai-agents |
| Support | https://github.com/kousunh/TemplateGate/issues |
| Privacy policy | https://github.com/kousunh/TemplateGate#privacy (`privacyPolicyUrl`) |
| Components | 2 skills; no hooks, MCP servers, commands or agents |

The skills install nothing: when the CLI is missing they stop and ask the
user to run `pip install templategate==<version>`. The pinned version in both
`SKILL.md` files must match `pyproject.toml` (the tests enforce it), so bump
it with every release. No `network.hosts` is declared, since the plugin
itself reaches no host.

## OpenAI plugin directory (ChatGPT and Codex)

- Review the [submission checklist](submission/openai-directory-checklist.md)
  and [OpenAI submission instructions](https://developers.openai.com/plugins/deploy/submission).
  Use [the portal](https://platform.openai.com/plugins) with a verified
  developer identity and organization owner or Apps Management Write access.
- Before submission, verify the [privacy policy](https://github.com/kousunh/TemplateGate#privacy)
  is publicly readable. [Guidelines §4.1](https://developers.openai.com/plugins/plugin-guidelines)
  require publication even for skills-only plugins (C9, D1).
- Both skills call the user's local CLI, so the manifest and ZIP set
  `"requires_local_executor": true` for [desktop-only installation](https://developers.openai.com/plugins/deploy/desktop-only)
  (see [D5 for portal errors](submission/openai-directory-checklist.md#d5-execution-evidence)).
- Build `dist/templategate-plugin-<version>.zip` with
  `python tools/build_plugin_zip.py`. The archive is the plugin folder without
  the Claude manifest. All bytes are copied unchanged, and the build is
  reproducible. It refuses symlinks and any untracked file under the plugin's
  `skills/`, so build from a clean checkout.
- Skills-only plugin: no MCP server, app or lifecycle hook, so no test
  cases, demo video or reviewer credentials are needed. The automated
  metadata and skill scans must pass after upload.

| Field | Value |
| --- | --- |
| Display name | TemplateGate |
| Short description | Safe Excel and Word edits |
| Long description | `interface.longDescription` in the Codex manifest |
| Developer | The verified identity selected in the portal overrides `interface.developerName` (C4). |
| Category | Productivity |
| Website / support | GitHub repository / issues |
| Privacy policy / terms | `interface.privacyPolicyURL` points to the README privacy section. No terms URL is supplied. |
| Starter prompts | `interface.defaultPrompt` |

## External gates (not automated)

- Portal-side validation and review in both directories.
- Account eligibility, verified publisher identity and attestations.
- Name availability in each directory.
- A real install test after merge: `/plugin marketplace add kousunh/TemplateGate`
  then `/plugin install templategate@templategate`, and confirm both
  `templategate:` skills load; in Codex, add the repository marketplace and
  install the plugin.

### Install check without touching your own Claude config

Run either block from outside the checkout. Both use a fresh
`CLAUDE_CONFIG_DIR` for the user-scoped marketplace and plugin, restore the
previous environment on exit, and print the directory they leave for
inspection. After success or failure, you can remove that printed directory
once you finish inspecting it. To test a local checkout, replace
`kousunh/TemplateGate` with its quoted absolute path.

**Bash**

```bash
(
  config_dir="$(mktemp -d)" || exit 1
  [[ -n "$config_dir" && -d "$config_dir" ]] || exit 1
  export CLAUDE_CONFIG_DIR="$config_dir" || exit 1
  printf 'Temporary Claude config: %s\n' "$CLAUDE_CONFIG_DIR"
  claude plugin marketplace add kousunh/TemplateGate || exit 1
  claude plugin install templategate@templategate || exit 1
  claude plugin details templategate@templategate || exit 1
)
```

**Windows PowerShell**

```powershell
& {
    $ErrorActionPreference = 'Stop'
    $previous = $env:CLAUDE_CONFIG_DIR
    try {
        $path = Join-Path ([IO.Path]::GetTempPath()) ("tg-" + [guid]::NewGuid())
        $dir = New-Item -ItemType Directory -Path $path
        $env:CLAUDE_CONFIG_DIR = $dir.FullName
        Write-Host "Temporary Claude config: $env:CLAUDE_CONFIG_DIR"
        claude plugin marketplace add kousunh/TemplateGate
        if ($LASTEXITCODE -ne 0) { throw 'Marketplace add failed' }
        claude plugin install templategate@templategate
        if ($LASTEXITCODE -ne 0) { throw 'Plugin install failed' }
        claude plugin details templategate@templategate
        if ($LASTEXITCODE -ne 0) { throw 'Plugin details failed' }
    } finally {
        $env:CLAUDE_CONFIG_DIR = $previous
    }
}
```

Check that `plugin details` lists `Skills (2)` with
`office-document-regression` and `show-office-changes`. This inventory
check works without signing in or starting a `claude -p` session.
