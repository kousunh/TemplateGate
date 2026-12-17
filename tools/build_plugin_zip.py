"""Build the plugin ZIP that is uploaded to the OpenAI plugin directory.

The skills live once, in ``.agents/skills/`` (where Codex discovers repository
skills and where both plugin manifests point).  OpenAI's upload validator only
accepts a root ``skills/`` directory named by the string ``"./skills/"``, so
the archive maps ``.agents/skills/<name>/...`` to ``skills/<name>/...`` and
rewrites that one manifest field.  Every other byte comes from the repository
unchanged.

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
from pathlib import Path, PurePosixPath

ROOT = Path(__file__).resolve().parent.parent
SKILLS_SOURCE = ".agents/skills"
SKILLS_IN_ZIP = "skills"
MANIFEST = ".codex-plugin/plugin.json"
# Files copied as-is besides the skills and the manifest.
EXTRA_FILES = ("LICENSE", "README.md", "assets/logo.svg")
# Never shipped even if they turn up under a skill directory.
SKIP_NAMES = {"__pycache__", ".DS_Store", "Thumbs.db"}
FIXED_TIME = (2026, 1, 1, 0, 0, 0)


def _tracked(root: Path) -> set[str] | None:
    """Git-tracked paths under the skills tree, or None outside a checkout."""
    try:
        out = subprocess.run(
            ["git", "-C", str(root), "ls-files", "-z", "--", SKILLS_SOURCE],
            capture_output=True, check=True,
        ).stdout
    except (OSError, subprocess.CalledProcessError):
        return None
    return {p for p in out.decode("utf-8").split("\0") if p}


def _skill_files(root: Path) -> list[Path]:
    base = root / SKILLS_SOURCE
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
                raise ValueError(f"untracked file under {SKILLS_SOURCE}: {posix}")
            files.append(path)
    return files


def zip_manifest(root: Path = ROOT) -> dict:
    """The Codex manifest as it appears inside the archive."""
    data = json.loads((root / MANIFEST).read_text(encoding="utf-8"))
    if data.get("skills") != f"./{SKILLS_SOURCE}/":
        raise ValueError(f"{MANIFEST} must point skills at ./{SKILLS_SOURCE}/")
    data["skills"] = f"./{SKILLS_IN_ZIP}/"
    return data


def entries(root: Path = ROOT) -> dict[str, bytes]:
    """Archive path -> content, in archive order."""
    out: dict[str, bytes] = {}
    manifest = zip_manifest(root)
    out[MANIFEST] = (json.dumps(manifest, indent=2, ensure_ascii=False) + "\n").encode("utf-8")
    base = root / SKILLS_SOURCE
    for path in _skill_files(root):
        rel = PurePosixPath(SKILLS_IN_ZIP, *path.relative_to(base).parts)
        out[str(rel)] = path.read_bytes()
    for name in EXTRA_FILES:
        if (root / name).is_symlink():
            raise ValueError(f"symlink not allowed in a plugin archive: {name}")
        out[name] = (root / name).read_bytes()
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
    version = json.loads((root / MANIFEST).read_text(encoding="utf-8"))["version"]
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
