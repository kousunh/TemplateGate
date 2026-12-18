"""Listing fields the Claude and OpenAI plugin directories read.

Claude Code itself ignores ``icon`` and the directory-only URLs, and Codex
ignores ``brandColor`` at run time, so a broken value here only shows up as a
bad or refused listing. ``test_skill_packaging.py`` covers the manifests'
load-bearing fields and the privacy URL; this file covers the cosmetic ones.

Sources: https://code.claude.com/docs/en/plugins-reference (``icon``,
``displayName``), https://developers.openai.com/plugins/deploy/submission
(``brandColor``: "#RRGGBB ... at least 2:1 contrast against white").
"""

import json
import re
import struct
from pathlib import Path

ROOT = Path(__file__).parent.parent
PLUGIN = ROOT / "plugins" / "templategate"
CLAUDE_PLUGIN = PLUGIN / ".claude-plugin" / "plugin.json"
CODEX_PLUGIN = PLUGIN / ".codex-plugin" / "plugin.json"
PNG_FALLBACK = ROOT / "assets" / "logo-512.png"
PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"


def load(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def relative_luminance(hex_color: str) -> float:
    """WCAG 2.x relative luminance of an sRGB ``#RRGGBB`` colour."""
    def channel(byte: int) -> float:
        c = byte / 255
        return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = (int(hex_color[i:i + 2], 16) for i in (1, 3, 5))
    return 0.2126 * channel(r) + 0.7152 * channel(g) + 0.0722 * channel(b)


def contrast_ratio(a: str, b: str) -> float:
    la, lb = sorted((relative_luminance(a), relative_luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def test_contrast_ratio_matches_wcag_reference_values():
    assert contrast_ratio("#000000", "#ffffff") == 21
    assert contrast_ratio("#ffffff", "#ffffff") == 1
    assert round(contrast_ratio("#777777", "#ffffff"), 2) == 4.48


def test_the_claude_icon_is_a_file_inside_the_plugin():
    icon = load(CLAUDE_PLUGIN)["icon"]
    assert icon.startswith("./") and ".." not in Path(icon).parts
    assert (PLUGIN / icon).is_file()


def test_both_manifests_show_the_same_display_name():
    claude = load(CLAUDE_PLUGIN)["displayName"]
    assert claude == load(CODEX_PLUGIN)["interface"]["displayName"]


def test_the_brand_color_is_readable_on_white():
    color = load(CODEX_PLUGIN)["interface"]["brandColor"]
    assert re.fullmatch(r"#[0-9A-Fa-f]{6}", color), color
    assert contrast_ratio(color, "#FFFFFF") >= 2


def test_the_japanese_readme_has_the_privacy_section():
    readme = (ROOT / "README.ja.md").read_text(encoding="utf-8")
    assert re.search(r"^## プライバシー$", readme, re.M)


def test_the_png_fallback_logo_is_a_512_square_png():
    """Read the IHDR header only, so no imaging library is needed."""
    head = PNG_FALLBACK.read_bytes()[:33]
    assert head[:8] == PNG_SIGNATURE
    length, chunk = struct.unpack(">I4s", head[8:16])
    assert chunk == b"IHDR" and length == 13
    width, height = struct.unpack(">II", head[16:24])
    assert (width, height) == (512, 512)
