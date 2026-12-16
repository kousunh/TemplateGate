"""Word-level differences inside one piece of text, for both scripts.

English separates words with spaces; Japanese does not, so a tokenizer that
splits on ``\\w+`` would treat a whole Japanese sentence as one word and mark
all of it as changed when one character moved.  The compromise here is the
one most redline tools settle on: runs of ASCII letters and digits are one
token, runs of whitespace are one token, and every other character — kana,
kanji, punctuation — is a token of its own.
"""

from __future__ import annotations

import re
from difflib import SequenceMatcher

_TOKEN = re.compile(r"[A-Za-z0-9_]+|\s+|.", re.DOTALL)


def tokenize(text: str) -> list[str]:
    return _TOKEN.findall(text)


def text_ops(old: str, new: str) -> list[tuple[str, int, int, str]]:
    """Edits that turn ``old`` into ``new``, in ``new``'s character offsets.

    Each entry is ``(kind, start, end, deleted_text)``:

    * ``("insert", start, end, "")`` — ``new[start:end]`` was added;
    * ``("delete", at, at, text)`` — ``text`` was removed just before ``new[at]``.

    A replacement is a deletion followed by an insertion at the same place,
    which is how a reader expects to see it: the old words struck through,
    then the new ones.
    """
    a, b = tokenize(old), tokenize(new)
    a_off = _offsets(a)
    b_off = _offsets(b)
    ops: list[tuple[str, int, int, str]] = []
    matcher = SequenceMatcher(None, a, b, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            continue
        at = b_off[j1]
        if tag in ("delete", "replace"):
            ops.append(("delete", at, at, old[a_off[i1]:a_off[i2]]))
        if tag in ("insert", "replace"):
            ops.append(("insert", at, b_off[j2], ""))
    return ops


def _offsets(tokens: list[str]) -> list[int]:
    out = [0]
    for token in tokens:
        out.append(out[-1] + len(token))
    return out
