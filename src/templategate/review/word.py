"""Review copy of an edited Word document: changed words marked in place.

The copy is the *candidate*, opened with python-docx (which keeps every part
of the package it does not understand), so it reads like the edited document.
Paragraphs are aligned against the baseline, and inside each pair the words
that differ are marked: added words on the candidate's own runs, removed
words put back where they were, struck through.  A list of every change the
gate found — formatting, headers, page setup included — comes first, on a
page of its own.

Only the runs that carry a change are touched.  A run that is partly changed
is split at the change, each piece keeping the run's own formatting, so the
marks land on exactly the words that moved.
"""

from __future__ import annotations

import copy
import re
from collections import Counter
from difflib import SequenceMatcher
from pathlib import Path

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Twips
from docx.text.run import Run

from ..core.messages import Translator
from ..core.model import ATTR_TEXT, Change
from . import common
from .tokens import text_ops

# Highlighter colours Word offers, the usual one first.  Like the Excel
# shades, the first one the document does not already use is taken.
HIGHLIGHTS = (
    ("yellow", WD_COLOR_INDEX.YELLOW),
    ("cyan", WD_COLOR_INDEX.TURQUOISE),
    ("green", WD_COLOR_INDEX.BRIGHT_GREEN),
    ("magenta", WD_COLOR_INDEX.PINK),
)
LINE_COLOURS = ("FF0000", "0070C0", "7030A0", "00B050", "FF00FF", "C65911")

AUTHOR = "TemplateGate"

# Containers a paragraph's own runs can sit in.  Deleted content (w:del,
# w:moveFrom) is not displayed text, and a run's children — a drawing with a
# text box inside — are handled as part of the run, never walked into.
_RUN_CONTAINERS = frozenset({
    "hyperlink", "ins", "moveTo", "smartTag", "fldSimple", "sdt",
    "sdtContent", "customXml", "dir", "bdo",
})
# Children of a run that take up one character of displayed text.
_ONE_CHAR = {"tab": "\t", "br": "\n", "cr": "\n", "noBreakHyphen": "-"}
# rPr children that must come after w:bdr, in schema order.
_AFTER_BDR = ("shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
              "eastAsianLayout", "specVanish", "oMath", "rPrChange")
# pPr children that must come after w:rPr, in schema order.
_AFTER_PPR_RPR = ("sectPr", "pPrChange")
_INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _local(element) -> str:
    tag = element.tag
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


# --- reading paragraphs ------------------------------------------------------

def body_paragraphs(body) -> list:
    """Every paragraph of the body in reading order, table cells included.

    Text boxes are left out: their paragraphs live inside a run of another
    paragraph, and marking them would mean rewriting that run twice.
    """
    out: list = []

    def walk(container) -> None:
        for child in container:
            name = _local(child)
            if name == "p":
                out.append(child)
            elif name == "tbl":
                for row in child.iterchildren(qn("w:tr")):
                    for cell in row.iterchildren(qn("w:tc")):
                        walk(cell)
            elif name in ("sdt", "customXml"):
                content = child.find(qn("w:sdtContent"))
                walk(content if content is not None else child)

    walk(body)
    return out


def paragraph_runs(paragraph) -> list:
    """The runs whose text the reader sees, in order."""
    runs: list = []

    def walk(node) -> None:
        for child in node:
            name = _local(child)
            if name == "r":
                runs.append(child)
            elif name in _RUN_CONTAINERS:
                walk(child)

    walk(paragraph)
    return runs


def _content_length(child) -> int:
    name = _local(child)
    if name == "t":
        return len(child.text or "")
    return 1 if name in _ONE_CHAR else 0


def _content_text(child) -> str:
    name = _local(child)
    if name == "t":
        return child.text or ""
    return _ONE_CHAR.get(name, "")


def paragraph_text(paragraph) -> str:
    return "".join(_content_text(child)
                   for run in paragraph_runs(paragraph)
                   for child in run if _local(child) != "rPr")


# --- splitting runs ----------------------------------------------------------

def _split_children(run) -> list:
    """Give every content child of ``run`` a run of its own, same formatting."""
    rpr = run.find(qn("w:rPr"))
    content = [child for child in run if _local(child) != "rPr"]
    if len(content) <= 1:
        return [run]
    pieces = [run]
    previous = run
    for child in content[1:]:
        piece = OxmlElement("w:r")
        for name, value in run.attrib.items():
            piece.set(name, value)
        if rpr is not None:
            piece.append(copy.deepcopy(rpr))
        piece.append(child)  # moves it, so a drawing keeps its identity
        previous.addnext(piece)
        pieces.append(piece)
        previous = piece
    return pieces


def _split_text_run(run, at: int):
    """Split a one-``w:t`` run after ``at`` characters; returns the second half."""
    t = run.find(qn("w:t"))
    text = t.text or ""
    tail = copy.deepcopy(run)
    t.text = text[:at]
    tail.find(qn("w:t")).text = text[at:]
    for node in (t, tail.find(qn("w:t"))):
        node.set(qn("xml:space"), "preserve")
    run.addnext(tail)
    return tail


def atomic_runs(paragraph, cuts: set[int]) -> list[tuple[object, int, int]]:
    """The paragraph's runs, cut so no run straddles an offset in ``cuts``.

    Returns ``(run, start, end)`` in displayed-text offsets.  A run with no
    displayed text (a field character, a picture) has ``start == end``.
    """
    pieces: list = []
    for run in paragraph_runs(paragraph):
        pieces.extend(_split_children(run))
    out: list[tuple[object, int, int]] = []
    offset = 0
    for run in pieces:
        content = [child for child in run if _local(child) != "rPr"]
        length = _content_length(content[0]) if content else 0
        start, end = offset, offset + length
        if content and _local(content[0]) == "t":
            inner = sorted(cut - start for cut in cuts if start < cut < end)
            consumed = 0
            for cut in inner:
                tail = _split_text_run(run, cut - consumed)
                out.append((run, start + consumed, start + cut))
                run, consumed = tail, cut
            out.append((run, start + consumed, end))
        else:
            out.append((run, start, end))
        offset = end
    return out


# --- marks -------------------------------------------------------------------

class Marker:
    """Applies one marking style to added runs and builds removed ones."""

    def __init__(self, mark: str, colour, document_element):
        self.mark = mark
        self.colour = colour
        self._next_id = _max_id(document_element) + 1

    def _id(self) -> str:
        value = self._next_id
        self._next_id += 1
        return str(value)

    def added(self, run) -> None:
        if self.mark == "tracked":
            parent = run.getparent()
            if parent is not None and _local(parent) in ("ins", "moveTo"):
                return  # already recorded as an insertion
            ins = self._revision("w:ins")
            run.addprevious(ins)
            ins.append(run)
            return
        self._style(run, removed=False)

    def removed(self, text: str, rpr) -> object:
        """A run (or ``w:del`` wrapping one) showing ``text`` as deleted."""
        run = _text_run(text, rpr, deleted=self.mark == "tracked")
        if self.mark == "tracked":
            wrapper = self._revision("w:del")
            wrapper.append(run)
            return wrapper
        self._style(run, removed=True)
        return run

    def paragraph_mark(self, paragraph, *, removed: bool) -> None:
        """Record a whole added/removed paragraph's mark as a revision too."""
        if self.mark != "tracked":
            return
        ppr = paragraph.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            paragraph.insert(0, ppr)
        rpr = ppr.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            _insert_before(ppr, rpr, _AFTER_PPR_RPR)
        rpr.append(self._revision("w:del" if removed else "w:ins"))

    def _revision(self, tag: str):
        element = OxmlElement(tag)
        element.set(qn("w:id"), self._id())
        element.set(qn("w:author"), AUTHOR)
        return element

    def _style(self, run, *, removed: bool) -> None:
        font = Run(run, None).font
        if self.mark == "fill":
            font.highlight_color = self.colour
        elif self.mark == "font":
            font.color.rgb = RGBColor.from_string(self.colour)
            if not removed:
                font.underline = True
        elif self.mark == "border":
            rpr = run.get_or_add_rPr()
            for old in rpr.findall(qn("w:bdr")):
                rpr.remove(old)
            bdr = OxmlElement("w:bdr")
            for name, value in (("val", "single"), ("sz", "8"), ("space", "0"),
                                ("color", self.colour)):
                bdr.set(qn(f"w:{name}"), value)
            _insert_before(rpr, bdr, _AFTER_BDR)
        if removed:
            font.strike = True


def _insert_before(parent, element, successors) -> None:
    for child in parent:
        if _local(child) in successors:
            child.addprevious(element)
            return
    parent.append(element)


def _max_id(root) -> int:
    highest = 0
    key = qn("w:id")
    for element in root.iter():
        value = element.get(key) if isinstance(element.tag, str) else None
        if value is not None and value.lstrip("-").isdigit():
            highest = max(highest, int(value))
    return highest


def _text_run(text: str, rpr, *, deleted: bool):
    """A run showing ``text``, tabs and line breaks as Word writes them."""
    run = OxmlElement("w:r")
    if rpr is not None:
        run.append(copy.deepcopy(rpr))
    text_tag = "w:delText" if deleted else "w:t"
    for piece in re.split(r"(\t|\n)", _INVALID_XML.sub("", text)):
        if not piece:
            continue
        if piece == "\t":
            run.append(OxmlElement("w:tab"))
        elif piece == "\n":
            run.append(OxmlElement("w:br"))
        else:
            node = OxmlElement(text_tag)
            node.text = piece
            node.set(qn("xml:space"), "preserve")
            run.append(node)
    return run


def _first_rpr(paragraph):
    for run in paragraph_runs(paragraph):
        rpr = run.find(qn("w:rPr"))
        if rpr is not None:
            return rpr
    return None


# --- marking one document ------------------------------------------------------

def mark_paragraph_edit(paragraph, old: str, marker: Marker) -> bool:
    """Mark, inside one paragraph, the words that differ from ``old``.

    Returns whether any word was marked.
    """
    new = paragraph_text(paragraph)
    ops = text_ops(old, new)
    if not ops:
        return False
    shown = False
    cuts = {op[1] for op in ops} | {op[2] for op in ops}
    pieces = atomic_runs(paragraph, cuts)
    for kind, start, end, _ in ops:
        if kind == "insert":
            for run, s, e in pieces:
                if start <= s and e <= end and s < e:
                    marker.added(run)
                    shown = True
    # Removed words go in after the insertions are wrapped, each placed in
    # front of the first visible run at its offset, or at the very end.
    for kind, at, _, text in ops:
        if kind != "delete":
            continue
        anchor = next((run for run, s, e in pieces if s == at and e > s), None)
        context = anchor if anchor is not None else _last_before(pieces, at)
        rpr = context.find(qn("w:rPr")) if context is not None else _first_rpr(paragraph)
        removed = marker.removed(text, rpr)
        if anchor is not None:
            _outermost(anchor, paragraph).addprevious(removed)
        elif context is not None:
            _outermost(context, paragraph).addnext(removed)
        else:
            paragraph.append(removed)
        shown = shown or bool(text)
    return shown


def _last_before(pieces, at):
    found = None
    for run, s, e in pieces:
        if e <= at and e > s:
            found = run
    return found if found is not None else (pieces[-1][0] if pieces else None)


def _outermost(run, paragraph):
    """The run itself, or the revision wrapper we put around it."""
    parent = run.getparent()
    if parent is not None and parent is not paragraph and _local(parent) == "ins" \
            and parent.get(qn("w:author")) == AUTHOR:
        return parent
    return run


def _top_level(paragraph, body):
    node = paragraph
    while node.getparent() is not None and node.getparent() is not body:
        node = node.getparent()
    return node


def _removed_paragraph(old_paragraph, marker: Marker):
    paragraph = OxmlElement("w:p")
    ppr = old_paragraph.find(qn("w:pPr"))
    if ppr is not None:
        ppr = copy.deepcopy(ppr)
        # A section break carried along would start a new section here.
        for node in ppr.findall(qn("w:sectPr")):
            ppr.remove(node)
        paragraph.append(ppr)
    text = paragraph_text(old_paragraph)
    if text:
        paragraph.append(marker.removed(text, _first_rpr(old_paragraph)))
    marker.paragraph_mark(paragraph, removed=True)
    return paragraph


def mark_document(base_body, cand_body, marker: Marker) -> Counter:
    """Mark the body, and return what was marked: (old text, new text) -> times.

    Only paragraphs where a word was really marked are counted, an added or
    removed paragraph having "" on its other side.  The list uses this to say
    "marked in the text" of nothing it cannot point to.
    """
    shown: Counter = Counter()
    olds = body_paragraphs(base_body)
    news = body_paragraphs(cand_body)
    old_texts = [paragraph_text(p) for p in olds]
    new_texts = [paragraph_text(p) for p in news]
    matcher = SequenceMatcher(None, old_texts, new_texts, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            continue
        paired = min(i2 - i1, j2 - j1) if tag == "replace" else 0
        for k in range(paired):
            if mark_paragraph_edit(news[j1 + k], old_texts[i1 + k], marker):
                shown[old_texts[i1 + k], new_texts[j1 + k]] += 1
        for j in range(j1 + paired, j2):
            for run in paragraph_runs(news[j]):
                marker.added(run)
            marker.paragraph_mark(news[j], removed=False)
            if new_texts[j]:
                shown["", new_texts[j]] += 1
        if marker.mark == "none":
            continue
        previous = news[j2 - 1] if j2 > 0 else None
        following = news[j2] if j2 < len(news) else None
        for i in range(i1 + paired, i2):
            removed = _removed_paragraph(olds[i], marker)
            _place(removed, olds[i], previous, following, cand_body)
            previous = removed
            if old_texts[i]:
                shown[old_texts[i], ""] += 1
    return shown


def _cell_path(paragraph) -> tuple[int, ...]:
    """Table, row and cell indices, including any enclosing tables."""
    path = []
    for node in paragraph.iterancestors():
        if _local(node) in ("tc", "tr", "tbl"):
            path.append(sum(1 for _ in node.itersiblings(node.tag, preceding=True)))
    return tuple(reversed(path))


def _place(removed, old, previous, following, body) -> None:
    """Put a removed paragraph back as close to where it was as possible."""
    location = _cell_path(old)
    for neighbour, after in ((previous, True), (following, False)):
        if neighbour is None:
            continue
        if _cell_path(neighbour) == location:
            (neighbour.addnext if after else neighbour.addprevious)(removed)
            return
    anchor = previous if previous is not None else following
    if anchor is None:
        sect = body.find(qn("w:sectPr"))
        (sect.addprevious if sect is not None else body.append)(removed)
        return
    top = _top_level(anchor, body)
    (top.addnext if anchor is previous else top.addprevious)(removed)


# --- the whole copy ------------------------------------------------------------

def _pick_colour(document_element, mark: str):
    if mark == "fill":
        used = {node.get(qn("w:val")) for node in document_element.iter(qn("w:highlight"))}
        for name, value in HIGHLIGHTS:
            if name not in used and value.name.lower() not in used:
                return value
        return HIGHLIGHTS[0][1]
    if mark in ("font", "border"):
        tag = "w:color" if mark == "font" else "w:bdr"
        used = {(node.get(qn("w:val")) if mark == "font" else node.get(qn("w:color"))) or ""
                for node in document_element.iter(qn(tag))}
        return common.first_unused(LINE_COLOURS, {u for u in used if u})
    return None


def write_review(baseline: Path, candidate: Path, output: Path, *,
                 changes: list[Change], mark: str, t: Translator, overwrite: bool = False):
    base_doc = Document(str(baseline))
    doc = Document(str(candidate))
    body = doc.element.body
    colour = _pick_colour(doc.element, mark)
    marker = Marker(mark, colour, doc.element)
    shown = (mark_document(base_doc.element.body, body, marker)
             if mark != "none" else Counter())
    _add_list(doc, baseline, candidate, changes, confirmed_marks(changes, shown), mark, t)
    common.save_atomically(output, doc.save, overwrite=overwrite)
    if mark == "fill":
        return next(name for name, value in HIGHLIGHTS if value == colour)
    return colour


def _plain_run(paragraph, text: str, font: str, *, bold=False, size=9, grey=False):
    """Text of the list page, with nothing left to the document's own styles."""
    run = paragraph.add_run(_INVALID_XML.sub("", text))
    run.bold = bold
    # A template's Normal style may hide, slant or underline its text.
    run.italic = run.underline = False
    run.font.hidden = False
    run.font.size = Pt(size)
    run.font.name = font
    run._r.rPr.rFonts.set(qn("w:eastAsia"), font)
    run.font.color.rgb = RGBColor.from_string("595959" if grey else "000000")
    spacing = paragraph.paragraph_format
    spacing.space_before = spacing.space_after = Pt(2)
    spacing.line_spacing = 1.0
    return run


def _add_list(doc, baseline: Path, candidate: Path, changes, confirmed, mark, t) -> None:
    """Put the list on pages of its own, in front of the document."""
    body = doc.element.body
    font = common.LIST_FONTS[t.lang]
    section = _first_section(body)
    original = list(body)  # after the line above, which may add a sectPr
    width = _text_width(section)

    _plain_run(doc.add_paragraph(), t("review.title"), font, bold=True, size=16)

    # Changes with no mark confirmed go first: a reader paging through the
    # highlights meets every marked change anyway, and may miss the others.
    marked = [change for index, change in enumerate(changes) if index in confirmed]
    listed = [change for index, change in enumerate(changes) if index not in confirmed]
    split = bool(listed) and mark != "none"
    count = (t("review.count_word_split", count=len(changes), listed=len(listed),
               marked=len(marked)) if split
             else t("review.count_value", count=len(changes)))

    before, after = common.describe_files(baseline, candidate, t)
    summary = _table(doc, width * 4 // 5, (24, 76))
    for label, value in (
            ("review.label.baseline", before),
            ("review.label.candidate", after),
            ("review.label.count", count),
            ("review.label.compared", common.timestamp()),
            ("review.label.mark_word", t(f"review.legend.word.{mark}"))):
        cells = summary.add_row().cells
        _shade(cells[0])
        _plain_run(cells[0].paragraphs[0], t(label), font, bold=True)
        _plain_run(cells[1].paragraphs[0], value, font)
    _plain_run(doc.add_paragraph(), t("review.notice.word"), font, grey=True)

    if changes:
        listing = _table(doc, width, (6, 14, 17, 24, 24, 15))
        header = listing.add_row()
        header._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for cell, key in zip(header.cells, (
                "review.col.no", "review.col.location", "review.col.kind",
                "review.col.before", "review.col.after", "review.col.detail")):
            _shade(cell)
            _plain_run(cell.paragraphs[0], t(key), font, bold=True)
        for number, change in enumerate(listed + marked, 1):
            if split and number in (1, len(listed) + 1) and (number == 1 or marked):
                _band(listing, t("review.word.band_listed" if number == 1
                                 else "review.word.band_marked"), font)
            row = common.describe(change, t)
            note = row.note
            if change.attribute == ATTR_TEXT:
                numbers = common.number_flag(change.old, change.new, t)
                note = "\n".join(part for part in (note, numbers) if part)
            for cell, value in zip(listing.add_row().cells, (
                    str(number), change.location, row.kind,
                    row.before, row.after, note)):
                _plain_run(cell.paragraphs[0], value, font)
    else:
        _plain_run(doc.add_paragraph(), t("review.no_changes"), font)

    _end_section(doc.add_paragraph(), section)
    known = {id(node) for node in original}
    for position, node in enumerate([n for n in body if id(n) not in known]):
        body.insert(position, node)


_BODY_TEXT = re.compile(r"p\d+|table\d+!r\d+c\d+")


def confirmed_marks(changes: list[Change], shown: Counter) -> set[int]:
    """Indexes of the changes whose mark in the text was actually made.

    A text change of a body paragraph or table cell is confirmed when
    ``mark_document`` marked a paragraph with that very before and after.
    Everything else is left unconfirmed, which claims nothing either way: a
    changed equation or text box is not marked, the cells of an added table
    are, and a cell of several paragraphs is marked but cannot be matched.
    """
    left = Counter(shown)
    confirmed: set[int] = set()
    for index, change in enumerate(changes):
        if (change.attribute != ATTR_TEXT
                or _BODY_TEXT.fullmatch(change.location) is None):
            continue
        key = (change.old or "", change.new or "")
        if all(isinstance(side, str) for side in key) and left[key] > 0:
            left[key] -= 1
            confirmed.add(index)
    return confirmed


def _band(table, text: str, font: str) -> None:
    """One shaded line across the list, opening a group of rows."""
    cells = table.add_row().cells
    band = cells[0].merge(cells[-1])
    _shade(band)
    _plain_run(band.paragraphs[0], text, font, bold=True)


def _first_section(body):
    """The sectPr that governs the first page of the document."""
    for node in body.iter(qn("w:sectPr")):
        if _local(node.getparent()) in ("pPr", "body"):
            return node
    node = OxmlElement("w:sectPr")
    body.append(node)
    return node


def _text_width(section) -> int:
    """Width between the margins, in twips."""
    size, margin = section.find(qn("w:pgSz")), section.find(qn("w:pgMar"))
    try:
        return max(int(size.get(qn("w:w"))) - int(margin.get(qn("w:left")))
                   - int(margin.get(qn("w:right"))), 2880)
    except (AttributeError, TypeError, ValueError):
        return 9000


def _end_section(paragraph, section) -> None:
    """Close the list's section, leaving the document's own pages as they were.

    The list gets the paper of the first page but none of its headers or
    footers, and the document still starts on a new page numbered 1.
    """
    paragraph.paragraph_format.space_before = paragraph.paragraph_format.space_after = Pt(0)
    own = OxmlElement("w:sectPr")
    for name in ("w:pgSz", "w:pgMar"):
        node = section.find(qn(name))
        if node is not None:
            own.append(copy.deepcopy(node))
    _insert_before(paragraph._p.get_or_add_pPr(), own, ("pPrChange",))

    kind = section.find(qn("w:type"))
    if kind is not None:
        section.remove(kind)  # "continuous" would run on from the list.
    numbering = section.find(qn("w:pgNumType"))
    if numbering is None:
        numbering = OxmlElement("w:pgNumType")
        _insert_before(section, numbering, (
            "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
            "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"))
    if numbering.get(qn("w:start")) is None:
        numbering.set(qn("w:start"), "1")


def _table(doc, width: int, shares: tuple[int, ...]):
    """An empty table with fixed columns, ``shares`` being percentages."""
    table = doc._body.add_table(0, len(shares), Twips(width))
    table.autofit = False
    for column, share in zip(table.columns, shares):
        column.width = Twips(width * share // 100)
    _grid(table)
    return table


def _shade(cell) -> None:
    shade = OxmlElement("w:shd")
    for name, value in (("val", "clear"), ("color", "auto"), ("fill", "D9D9D9")):
        shade.set(qn(f"w:{name}"), value)
    _insert_before(cell._tc.get_or_add_tcPr(), shade, (
        "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark"))


def _grid(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        for name, value in (("val", "single"), ("sz", "4"), ("space", "0"),
                            ("color", "A6A6A6")):
            node.set(qn(f"w:{name}"), value)
        borders.append(node)
    # tblBorders sits after tblStyle/tblpPr/tblOverlap/bidiVisual/tblStyleRowBandSize/
    # tblStyleColBandSize/tblW/jc/tblCellSpacing/tblInd, before tblShd/tblLayout/...
    _insert_before(tbl_pr, borders, ("tblShd", "tblLayout", "tblCellMar",
                                     "tblLook", "tblCaption", "tblDescription",
                                     "tblPrChange"))
