# Contributing

Thanks for your interest in TemplateGate. Issues and pull requests are welcome.

## Development setup

```bash
git clone https://github.com/kousunh/TemplateGate.git
cd TemplateGate
uv venv
uv pip install -e ".[dev]"
uv run python -m pytest -q
```

Or with the standard library tooling, if you would rather not use uv:

```bash
python -m venv .venv
source .venv/bin/activate    # Windows: .venv\Scripts\activate
python -m pip install -e ".[dev]"
python -m pytest -q
```

Test fixtures are synthetic and generated on the fly by `fixtures/generate.py`;
they contain fictional data only. Run it directly to inspect the documents the
tests use:

```bash
python fixtures/generate.py    # writes to fixtures/generated/ (git-ignored)
```

## Pull requests

- Add a test for any behaviour change. CI runs the suite on Linux and Windows
  across Python 3.10–3.13, and all of them must pass.
- Keep the public surface (`templategate.check`, the CLI flags, the policy
  schema) backward compatible, or say clearly in the PR why a break is needed.
- Note user-visible changes under `## [Unreleased]` in `CHANGELOG.md`.
- Match the surrounding code style; the codebase is typed and ships `py.typed`,
  so keep annotations on public functions.

## Agent skills and plugins

The plugin is the folder `plugins/templategate/`, and the skills live only in
its `skills/`. Do not add another copy, a `.codex/` folder, symlinks or any
program code there — the packaging tests reject them. On a release, bump the
version in `pyproject.toml` and in the folder's `.claude-plugin/plugin.json`
and `.codex-plugin/plugin.json` together. See [docs/plugin-submission.md](docs/plugin-submission.md).

## Scope

TemplateGate reads documents and never writes them. Changes that make it edit,
convert, or auto-repair a document are out of scope — a failed candidate is for
a human to resolve.

Please do not attach real business documents to an issue. Reduce the problem to
a synthetic file first.
