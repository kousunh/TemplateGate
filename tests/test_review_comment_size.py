"""Check saved Excel note geometry. Reloading with openpyxl loses the dimensions."""

from math import ceil, isfinite
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font

from templategate.core.messages import Translator
from templategate.core.model import Change
from templategate.review.excel import _wrapped_lines, write_review


def _box(tmp_path, old=1, new=2, *, attribute="value", note="", count=1, font_size=None):
    baseline = tmp_path / "before.xlsx"
    candidate = tmp_path / "after.xlsx"
    output = tmp_path / "review.xlsx"
    wb = Workbook()
    if font_size:
        wb._named_styles["Normal"].font = Font(name="Calibri", size=font_size)
    cell = wb.active["A1"]
    cell.value = old
    if note:
        cell.comment = Comment(note, "Author")
    wb.save(baseline)
    cell.value = new
    wb.save(candidate)
    changes = [Change("Sheet!A1", attribute, old, new) for _ in range(count)]
    write_review(baseline, candidate, output, changes=changes, mark="fill",
                 t=Translator("ja"), overwrite=True)

    with ZipFile(output) as archive:
        drawing, = [name for name in archive.namelist() if name.endswith(".vml")]
        root = ET.fromstring(archive.read(drawing))
        shape, = root.findall("{urn:schemas-microsoft-com:vml}shape")
        if note:
            comments, = [n for n in archive.namelist() if n.startswith("xl/comments/")
                         and n.endswith(".xml")]
            assert note in "".join(ET.fromstring(archive.read(comments)).itertext())
    style = dict(item.split(":", 1) for item in shape.attrib["style"].split(";") if item)
    assert style["width"].endswith("px") and style["height"].endswith("px")
    return float(style["width"][:-2]), float(style["height"][:-2])


# At 96 dpi a 10 pt glyph is about 13 px high. Allow just 12 px per line,
# 6 px per ASCII character and 12 per CJK glyph, ignoring padding and labels.
def test_long_formula_wraps(tmp_path):
    old = "=" + "B1+" * 64 + "1"
    new = old[:-1] + "2"
    width, height = _box(tmp_path, old, new, attribute="formula")
    assert height > 100
    assert height >= 12 * (1 + ceil(6 * (len(old) + len(new)) / width))


def test_unbroken_text_grows_taller(tmp_path):
    _, short = _box(tmp_path, note="x" * 50)
    width, tall = _box(tmp_path, note="x" * 1200)
    assert tall > short
    assert tall >= 12 * ceil(6 * 1200 / width)


def test_fullwidth_needs_more_area(tmp_path):
    w1, h1 = _box(tmp_path, note="x" * 800)
    w2, h2 = _box(tmp_path, note="水" * 800)
    assert w2 * h2 > w1 * h1
    assert h2 >= 12 * ceil(12 * 800 / w2)


def test_many_changes_in_one_cell(tmp_path):
    _, height = _box(tmp_path, count=45)
    assert height >= 12 * (1 + 45)


def test_preserved_note_exceeds_old_cap(tmp_path):
    _, height = _box(tmp_path, note="\n".join(["既存の注記"] * 50))
    assert height >= 12 * 50


def test_short_edit_stays_compact(tmp_path):
    width, height = _box(tmp_path)
    assert 0 < width <= 500
    assert 24 <= height <= 150


def test_extreme_note_has_finite_dimensions(tmp_path):
    width, height = _box(tmp_path, note="水\n" * 16000 + "末")
    assert isfinite(width) and width > 0
    assert isfinite(height) and height > 0


def test_untouched_note_is_sized_too(tmp_path):
    baseline, candidate, output = (tmp_path / n for n in ("a.xlsx", "b.xlsx", "r.xlsx"))
    wb = Workbook()
    wb.active["A1"] = 1
    wb.active["C5"].comment = Comment("x" * 1200, "Author")
    wb.save(baseline)
    wb.active["A1"] = 2
    wb.save(candidate)
    write_review(baseline, candidate, output, changes=[Change("Sheet!A1", "value", 1, 2)],
                 mark="fill", t=Translator("en"))
    with ZipFile(output) as archive:
        drawing, = [name for name in archive.namelist() if name.endswith(".vml")]
        root = ET.fromstring(archive.read(drawing))
    row = "{urn:schemas-microsoft-com:office:excel}ClientData/" \
          "{urn:schemas-microsoft-com:office:excel}Row"
    shape, = [shape for shape in root.findall("{urn:schemas-microsoft-com:vml}shape")
              if shape.findtext(row) == "4"]
    style = dict(i.split(":", 1) for i in shape.attrib["style"].split(";") if i)
    assert float(style["width"][:-2]) * float(style["height"][:-2]) >= 6 * 12 * 1200


def test_larger_normal_font_gets_more_room(tmp_path):
    # Excel shows notes in the workbook's Normal font.
    w1, h1 = _box(tmp_path, note="x" * 400)
    w2, h2 = _box(tmp_path, note="x" * 400, font_size=20)
    assert w2 * h2 > 2 * w1 * h1


def test_words_break_after_a_hyphen(tmp_path):
    # Two of these never share a line, so breaking anywhere would take fewer.
    text = "-".join(["水" * 12] * 10)
    w1, h1 = _box(tmp_path, note=text.replace("-", "x"))
    w2, h2 = _box(tmp_path, note=text)
    assert (w2, h2) > (w1, h1)


def test_formula_wider_than_a_line_starts_on_its_own():
    formula = "=" + "A1+" * 40 + "1"
    assert _wrapped_lines("Formula: " + formula, 20) == 1 + _wrapped_lines(formula, 20)
