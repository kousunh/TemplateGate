"""Pieces shared by the Excel and Word review copies."""

from __future__ import annotations

import os
import re
import tempfile
import unicodedata
from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable

from ..core.messages import Translator, say
from ..core.model import Change
from ..reporters.text_reporter import human

# Named outright: an unnamed font falls back to whatever the reviewed document
# uses, and the list would look different from one document to the next.
LIST_FONTS = {"en": "Calibri", "ja": "Yu Gothic"}

# How long a before/after value may run in a note or list row.  Long enough
# for a sentence, short enough that one rewritten paragraph does not turn the
# list into a copy of the document.
_VALUE_LIMIT = 200


@dataclass
class Row:
    kind: str
    before: str
    after: str
    note: str


def describe(change: Change, t: Translator) -> Row:
    """One change as the four things a reviewer reads about it."""
    key = f"review.attr.{change.attribute}"
    kind = t(key)
    if kind == key:  # no friendlier word than the policy vocabulary itself
        kind = change.attribute
    note = say(change.detail, t) if change.detail else ""
    structured = isinstance(change.old, dict) or isinstance(change.new, dict)
    # "present -> none" says nothing the note ("sheet removed") does not.
    if note and all(side is None or side == "present"
                    for side in (change.old, change.new)):
        return Row(kind, "", "", note)
    if structured and note:
        # A named delta already spells the fields out in the note; repeating
        # them as two dict dumps would only be noise.
        return Row(kind, "", "", note)
    old, new = readable_numbers(change.old, change.new)
    return Row(kind, human(old, _VALUE_LIMIT, t), human(new, _VALUE_LIMIT, t), note)


def readable_numbers(old, new):
    """Both sides with floats as Excel shows them: 178.405, not 178.40500000000003.

    Excel keeps 15 significant digits; what Python prints beyond them is
    binary rounding noise.  When that noise is the whole difference, the full
    digits stay, or the row would show two equal values as a change.
    """
    shown = tuple(format(value, ".15g") if isinstance(value, float) else value
                  for value in (old, new))
    return (old, new) if str(shown[0]) == str(shown[1]) else shown


_NUMBER = re.compile(r"\d+(?:[.,]\d+)*")
# Enough to name a changed date or amount; a rewritten table of figures is
# read in the document, not in a note.
_NUMBER_LIMIT = 8


def number_flag(old, new, t: Translator) -> str:
    """The numbers one side of a text change has and the other does not.

    A reworded sentence and a changed amount look alike in a list of edits;
    this names the digits that differ, and nothing when none do.  Full-width
    digits count as the digits they are.  Numbers written in words or kanji
    are not recognised.
    """
    sides = []
    for value in (old, new):
        if value is None:
            value = ""
        if not isinstance(value, str):
            return ""
        sides.append(_NUMBER.findall(unicodedata.normalize("NFKC", value)))
    before, after = sides

    def only_in(these: list[str], those: list[str]) -> str:
        spare = Counter(these) - Counter(those)
        kept = []
        for number in these:
            if spare[number] > 0:
                spare[number] -= 1
                kept.append(number)
        shown = ", ".join(kept[:_NUMBER_LIMIT])
        return shown + " …" if len(kept) > _NUMBER_LIMIT else shown

    gone, come = only_in(before, after), only_in(after, before)
    if gone and come:
        return t("review.flag.numbers_changed", old=gone, new=come)
    if gone:
        return t("review.flag.numbers_removed", old=gone)
    if come:
        return t("review.flag.numbers_added", new=come)
    return ""


def first_unused(palette: Iterable[str], used: set[str]) -> str:
    """The first colour of the palette the document does not use itself."""
    palette = list(palette)
    used = {colour.upper() for colour in used}
    for colour in palette:
        if colour.upper() not in used:
            return colour
    return palette[0]


def timestamp(path: Path | None = None) -> str:
    """When ``path`` was last modified, or the time now, in local time."""
    moment = datetime.fromtimestamp(path.stat().st_mtime) if path else datetime.now()
    return moment.strftime("%Y-%m-%d %H:%M")


def describe_files(baseline: Path, candidate: Path, t) -> tuple[str, str]:
    """Both file names, with the time each was modified when that says something.

    Copying, downloading or checking out resets the times, often leaving both
    files with the same one or the original with the later one. Such times say
    nothing about the edit, so they are left out.
    """
    before, after = timestamp(baseline), timestamp(candidate)
    # The shown times are local and can run backwards when summer time ends, so
    # the real order has to agree with them.
    if before >= after or baseline.stat().st_mtime >= candidate.stat().st_mtime:
        return baseline.name, candidate.name
    return (t("review.file_modified", name=baseline.name, time=before),
            t("review.file_modified", name=candidate.name, time=after))


def save_atomically(path: Path, save: Callable[[str], None], *,
                    overwrite: bool = False) -> None:
    """Write through a temporary file, so a failed save leaves nothing half-done."""
    handle, temp = tempfile.mkstemp(prefix=".templategate-", suffix=path.suffix,
                                    dir=str(path.parent))
    os.close(handle)
    try:
        save(temp)
        if overwrite:
            os.replace(temp, path)
        elif os.name == "nt":
            os.rename(temp, path)  # Windows refuses an existing destination.
        else:
            os.link(temp, path)  # Publish without replacing a concurrent writer.
    finally:
        try:
            os.unlink(temp)
        except OSError:
            pass
