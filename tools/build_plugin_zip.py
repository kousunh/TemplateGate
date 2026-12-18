"""Build the plugin ZIP that is uploaded to the OpenAI plugin directory.

The archive is the plugin folder, ``plugins/templategate/``, without the
Claude manifest.  Every byte comes from the repository unchanged.

The archive is reproducible: entries are sorted, timestamps fixed and
permissions normalized, so building twice gives the same bytes.

    python tools/build_plugin_zip.py            # writes dist/templategate-plugin-<version>.zip
    python tools/build_plugin_zip.py -o out.zip
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PLUGIN = "plugins/templategate"
SKILLS = "skills"
MANIFEST = ".codex-plugin/plugin.json"
# Files shipped besides the skills and the manifest.
EXTRA_FILES = ("LICENSE", "README.md", "assets/logo.svg")
# Never shipped even if they turn up under a skill directory.
SKIP_NAMES = {"__pycache__", ".DS_Store", "Thumbs.db"}
FIXED_TIME = (2026, 1, 1, 0, 0, 0)


def _tracked(root: Path) -> set[str] | None:
    """Git-tracked paths under the skills tree, or None outside a checkout."""
    try:
        out = subprocess.run(
            ["git", "-C", str(root), "ls-files", "-z", "--", f"{PLUGIN}/{SKILLS}"],
            capture_output=True, check=True,
        ).stdout
    except (OSError, subprocess.CalledProcessError):
        return None
    return {p for p in out.decode("utf-8").split("\0") if p}


def _skill_files(root: Path) -> list[Path]:
    base = root / PLUGIN / SKILLS
    if base.is_symlink():
        raise ValueError(f"symlink not allowed in a plugin archive: {base}")
    tracked = _tracked(root)
    files = []
    for path in sorted(base.rglob("*")):
        rel = path.relative_to(base)
        if any(part in SKIP_NAMES or part.endswith(".pyc") for part in rel.parts):
            continue
        if path.is_symlink():
            raise ValueError(f"symlink not allowed in a plugin archive: {path}")
        if path.is_file():
            posix = path.relative_to(root).as_posix()
            if tracked is not None and posix not in tracked:
                # Stray notes or drafts must not ship by accident.
                raise ValueError(f"untracked file under {PLUGIN}/{SKILLS}: {posix}")
            files.append(path)
    return files


def entries(root: Path = ROOT) -> dict[str, bytes]:
    """Archive path -> content, in archive order."""
    plugin = root / PLUGIN
    manifest = (plugin / MANIFEST).read_bytes()
    if json.loads(manifest).get("skills") != f"./{SKILLS}/":
        # The only value OpenAI's upload validator accepts.
        raise ValueError(f"{MANIFEST} must point skills at ./{SKILLS}/")
    out = {MANIFEST: manifest}
    for path in _skill_files(root):
        out[path.relative_to(plugin).as_posix()] = path.read_bytes()
    for name in EXTRA_FILES:
        if (plugin / name).is_symlink():
            raise ValueError(f"symlink not allowed in a plugin archive: {name}")
        out[name] = (plugin / name).read_bytes()
    return out


def build(output: Path, root: Path = ROOT) -> Path:
    output.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in entries(root).items():
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            info.create_system = 3  # Unix, so the permissions above are read
            zf.writestr(info, data)
    return output


def default_output(root: Path = ROOT) -> Path:
    version = json.loads((root / PLUGIN / MANIFEST).read_text(encoding="utf-8"))["version"]
    return root / "dist" / f"templategate-plugin-{version}.zip"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("-o", "--output", type=Path, help="archive path")
    args = parser.parse_args(argv)
    path = build(args.output or default_output())
    with zipfile.ZipFile(path) as zf:
        for name in zf.namelist():
            print(name)
    print(f"wrote {path}", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
