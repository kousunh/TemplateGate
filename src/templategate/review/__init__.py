"""Review copies: the edited document again, with what changed marked.

``templategate diff`` lists changes; a review copy shows them where they
are.  It is a new file next to the candidate — never the baseline or the
candidate rewritten — in the candidate's own format, so the person signing
off on an edit can open it in Excel or Word and see at a glance which cells
or words moved, with a list of every change the gate found.

How changes are marked is a choice, because templates differ: a template
that already uses red text would hide red-text marks.  ``mark`` picks one:

* ``fill``    — shade changed cells / highlight changed words (default);
* ``font``    — colour changed cells' text / colour and underline words;
* ``border``  — box changed cells / box changed words;
* ``tracked`` — Word only: real tracked changes, accept/reject in Word;
* ``none``    — mark nothing in place; the list alone.

For ``fill``, ``font`` and ``border`` the colour is the first of a short
palette that the document does not already use, so the marks stand out.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from ..core.messages import Translator, message, normalise
from ..core.model import Change

MARKS = ("fill", "font", "border", "tracked", "none")
DEFAULT_MARK = "fill"
_MARKS_FOR = {"excel": ("fill", "font", "border", "none"), "word": MARKS}


@dataclass
class ReviewResult:
    """Where the review copy went and what it shows."""

    path: Path
    target: str
    mark: str
    colour: str | None
    changes: list[Change] = field(default_factory=list)
    # Excel only: what the edited workbook has that the copy, as saved, does
    # not (``fidelity.FidelityReport``; falsy when nothing is missing).
    fidelity: object | None = None


def default_output(candidate: str | Path, lang: str = "en") -> Path:
    """``plan.edited.xlsx`` -> ``plan.edited_changes.xlsx`` (``_修正点`` in ja)."""
    path = Path(candidate)
    suffix = Translator(normalise(lang))("review.file_suffix")
    return path.with_name(f"{path.stem}_{suffix}{path.suffix}")


def review_copy(baseline: str | Path, candidate: str | Path,
                output: str | Path | None = None, *, lang: str = "en",
                mark: str = DEFAULT_MARK, overwrite: bool = False) -> ReviewResult:
    """Write a copy of ``candidate`` with its changes from ``baseline`` marked.

    Neither input is modified.  ``output`` defaults to the candidate's name
    with ``_changes`` (English) or ``_修正点`` (Japanese) added; ``lang`` also
    sets the language of the notes and the change list.
    """
    from ..api import DocumentError, detect_target, diff_report

    lang = normalise(lang)
    t = Translator(lang)
    baseline, candidate = Path(baseline), Path(candidate)
    if candidate.suffix.lower() == ".xls":
        # The copy is written with openpyxl, which cannot write the binary
        # 97-2003 format.  Refused up front rather than producing an .xls
        # name on a file that is really .xlsx.
        raise ValueError("review copies need .xlsx or .xlsm; save the .xls "
                         "candidate as .xlsx first")
    target = detect_target(candidate)
    if mark not in _MARKS_FOR[target]:
        raise ValueError(message("review.bad_mark", mark=mark, target=target))

    out = Path(output) if output is not None else default_output(candidate, lang)
    if out.suffix.lower() != candidate.suffix.lower():
        raise ValueError(f"the review copy must keep the candidate's file type "
                         f"({candidate.suffix}), not {out.suffix or 'none'}")
    resolved = out.resolve()
    for source in (baseline, candidate):
        if source.exists() and resolved == source.resolve():
            raise ValueError(message("review.same_path", path=str(out)))
    if out.exists() and not overwrite:
        raise FileExistsError(message("review.exists", path=str(out)))

    # Word paragraphs are aligned, so one inserted paragraph reads as one
    # addition rather than every later paragraph "changing".
    changes, degraded = diff_report(baseline, candidate, align=target == "word")
    if degraded:
        role, reason = next(iter(degraded.items()))
        raise DocumentError(f"cannot make a review copy: the {role} document "
                            f"is damaged: {reason}")

    extra: dict = {}
    if target == "excel":
        from .excel import write_review
        colour = write_review(baseline, candidate, out, changes=changes, mark=mark,
                              t=t, overwrite=overwrite, report=extra)
    else:
        from .word import write_review
        colour = write_review(baseline, candidate, out, changes=changes,
                              mark=mark, t=t, overwrite=overwrite)
    return ReviewResult(path=out, target=target, mark=mark, colour=colour,
                        changes=changes, fidelity=extra.get("fidelity"))


__all__ = ["MARKS", "DEFAULT_MARK", "ReviewResult", "default_output", "review_copy"]
