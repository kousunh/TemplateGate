"""Losses are measured against the edited workbook, by sheet title."""

from hashlib import sha256
from zipfile import ZipFile

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image

from templategate.core.messages import Translator
from templategate.review.excel import write_review


def _book(path, *, chart=False, image=False, comment=False):
    wb = Workbook()
    wb.active.title = "First"
    ws = wb.create_sheet("Summary")
    ws.append([1])
    ws.append([2])
    if chart:
        bar = BarChart()
        bar.add_data(Reference(ws, min_col=1, min_row=1, max_row=2))
        ws.add_chart(bar, "D4")
    if image:
        pil = pytest.importorskip("PIL.Image")
        png = path.with_suffix(".png")
        pil.new("RGB", (4, 4)).save(png)
        ws.add_image(Image(png), "B2")
    if comment:
        ws["A1"].comment = Comment("Original", "A")
    wb.save(path)


def _patch(path, transform):
    with ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    transform(parts)
    with ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)


def test_chart_after_list_insertion(tmp_path):
    from templategate.review.fidelity import compare, inventory

    src, dst = tmp_path / "edit.xlsx", tmp_path / "copy.xlsx"
    _book(src, chart=True)
    wb = load_workbook(src)
    wb.create_sheet("List", 0)
    wb.save(dst)
    for path in (src, dst):
        assert [(p.kind, p.sheet) for p in inventory(path) if p.kind == "chart"] == [
            ("chart", "Summary")]
    assert not compare(src, dst)


def _shape(parts):
    name = "xl/drawings/drawing1.xml"
    shape = b"""<oneCellAnchor><from><col>3</col><colOff>0</colOff>
    <row>3</row><rowOff>0</rowOff></from><ext cx="5000" cy="5000"/>
    <sp><nvSpPr><cNvPr id="99" name="Box"/><cNvSpPr txBox="1"/></nvSpPr>
    <spPr/></sp><clientData/></oneCellAnchor>"""
    parts[name] = parts[name].replace(b"</wsDr>", shape + b"</wsDr>")


def test_shape_in_surviving_drawing(tmp_path):
    from templategate.review.fidelity import compare

    src, dst = tmp_path / "edit.xlsx", tmp_path / "copy.xlsx"
    _book(src, chart=True)
    _patch(src, _shape)
    load_workbook(src).save(dst)
    report = compare(src, dst)
    assert [(m.kind, m.sheet, m.count) for m in report.missing] == [
        ("shape", "Summary", 1)]
    for lang, word in (("en", "shape"), ("ja", "図形")):
        line, = report.lines(Translator(lang))
        assert word in line and "Summary" in line


def test_comment_vml_and_control(tmp_path):
    from templategate.review.fidelity import compare

    src, dst = tmp_path / "edit.xlsx", tmp_path / "copy.xlsx"
    _book(src, comment=True)
    _book(dst)
    assert not compare(src, dst)

    def control(parts):
        name = next(n for n in parts if n.endswith(".vml"))
        parts[name] = parts[name].replace(b'ObjectType="Note"', b'ObjectType="Button"')

    _patch(src, control)
    assert [(m.kind, m.sheet) for m in compare(src, dst).missing] == [("vml", "Summary")]


def test_media_survives_or_drops(tmp_path):
    from templategate.review.fidelity import compare

    src, dst = tmp_path / "edit.xlsx", tmp_path / "copy.xlsx"
    _book(src, image=True)
    load_workbook(src).save(dst)
    assert not compare(src, dst)
    _book(dst)
    assert ("image", "Summary", 1) in [
        (m.kind, m.sheet, m.count) for m in compare(src, dst).missing]


def test_unknown_and_custom_xml(tmp_path):
    from templategate.review.fidelity import compare

    src, dst = tmp_path / "edit.xlsx", tmp_path / "copy.xlsx"
    _book(src)
    _book(dst)
    with ZipFile(src, "a") as archive:
        archive.writestr("customXml/item1.xml", "<data/>")
        archive.writestr("xl/unusual/item.bin", b"data")
    assert {(m.kind, m.sheet) for m in compare(src, dst).missing} == {
        ("customXml", None), ("other", None)}


def _write(paths, report, lang="en", overwrite=False):
    from templategate.core.model import ATTR_VALUE, Change

    return write_review(*paths, changes=[Change("Summary!A1", ATTR_VALUE, 0, 1)],
                        mark="fill", t=Translator(lang), report=report, overwrite=overwrite)


@pytest.fixture
def paths(tmp_path):
    base, src, dst = (tmp_path / f"{name}.xlsx" for name in ("base", "edit", "copy"))
    _book(base)
    _book(src)
    return base, src, dst


def _hashes(paths):
    return [sha256(p.read_bytes()).digest() for p in paths[:2]]


@pytest.mark.parametrize("lang", ["en", "ja"])
def test_section_and_second_save(paths, lang):
    from templategate.review.fidelity import compare

    base, src, dst = paths
    _book(src, chart=True, image=True)
    _patch(src, _shape)
    before = _hashes(paths)
    report = {}
    assert _write(paths, report, lang)
    assert _hashes(paths) == before
    result = report["fidelity"]
    assert result == compare(src, dst)
    assert [m.kind for m in result.missing] == ["shape"]
    wb = load_workbook(dst)
    assert wb["Summary"]["A1"].comment
    ws = wb.worksheets[0]
    row = ws.max_row
    t = Translator(lang)
    assert row > 10
    assert ws.cell(row - 1, 1).value == t("review.fidelity.title")
    assert ws.cell(row, 1).value == result.lines(t)[0]
    assert ws.cell(row, 1).alignment.wrap_text
    assert f"A{row}:F{row}" in ws.merged_cells


def test_plain_single_save(paths, monkeypatch):
    save = Workbook.save
    snapshots = []

    def record(wb, filename):
        save(wb, filename)
        with ZipFile(filename) as archive:
            snapshots.append({n: archive.read(n) for n in archive.namelist()})

    monkeypatch.setattr(Workbook, "save", record)
    report = {}
    _write(paths, report)
    assert not report["fidelity"]
    with ZipFile(paths[-1]) as archive:
        assert snapshots == [{n: archive.read(n) for n in archive.namelist()}]
    ws = load_workbook(paths[-1]).worksheets[0]
    assert Translator()("review.fidelity.title") not in [c.value for c in ws["A"]]


@pytest.mark.parametrize("fail_at", [1, 2])
def test_failure_cleanup(paths, monkeypatch, fail_at):
    base, src, dst = paths
    _book(src, chart=True)
    _patch(src, _shape)
    before = _hashes(paths)
    save = Workbook.save
    calls = 0

    def fail(wb, filename):
        nonlocal calls
        calls += 1
        save(wb, filename)
        if calls == fail_at:
            raise OSError("save failed")

    monkeypatch.setattr(Workbook, "save", fail)
    report = {}
    with pytest.raises(OSError, match="save failed"):
        _write(paths, report)
    assert _hashes(paths) == before
    assert set(src.parent.iterdir()) == {base, src}
    assert not report


def test_no_clobber(paths):
    base, src, dst = paths
    dst.write_bytes(b"existing")
    before = _hashes(paths)
    report = {}
    with pytest.raises(FileExistsError):
        _write(paths, report)
    assert not report
    assert dst.read_bytes() == b"existing"
    assert set(src.parent.iterdir()) == set(paths)
    _write(paths, report, overwrite=True)
    assert load_workbook(dst)["Summary"]["A1"].comment
    assert _hashes(paths) == before


def test_chart_frame_replaced_by_another_graphic(tmp_path):
    from templategate.review.fidelity import compare

    src, dst = tmp_path / "edit.xlsx", tmp_path / "copy.xlsx"
    _book(src, chart=True)
    dst.write_bytes(src.read_bytes())

    def replace_chart(parts):
        name = "xl/drawings/drawing1.xml"
        parts[name] = parts[name].replace(b"<c:chart ", b"<c:other ")

    _patch(dst, replace_chart)
    assert [(m.kind, m.sheet) for m in compare(src, dst).missing] == [
        ("chartFrame", "Summary")]


def test_lossy_note_size_and_one_real_save(paths, monkeypatch):
    base, src, dst = paths
    _book(src, chart=True)
    _patch(src, _shape)
    save = Workbook.save
    saves = []

    def record(wb, filename):
        saves.append(wb["Summary"]["A1"].comment is not None)
        save(wb, filename)

    monkeypatch.setattr(Workbook, "save", record)
    _write(paths, {})
    with ZipFile(dst) as archive:
        vml = next(n for n in archive.namelist() if n.endswith(".vml"))
        assert b"width:300px" in archive.read(vml)
    assert saves == [False, True]
    assert set(src.parent.iterdir()) == set(paths)


def test_probe_disagreement_cleans_up(paths, monkeypatch):
    from templategate.review import fidelity

    base, src, dst = paths
    _book(src, chart=True)
    results = iter([fidelity.FidelityReport(),
                    fidelity.FidelityReport([fidelity.Loss("chart", "Summary", 1)])])
    monkeypatch.setattr(fidelity, "compare", lambda *_: next(results))
    with pytest.raises(ValueError, match=Translator()("review.fidelity.changed")):
        _write(paths, {})
    assert set(src.parent.iterdir()) == {base, src}


def test_printer_and_document_metadata_are_excluded(paths):
    from templategate.review.fidelity import inventory

    _, src, dst = paths
    with ZipFile(src, "a") as archive:
        archive.writestr("xl/printerSettings/printerSettings1.bin", b"device")
        archive.writestr("docProps/thumbnail.jpeg", b"preview")
        archive.writestr("docProps/custom.xml", "<Properties/>")
    assert inventory(src) == []
    report = {}
    _write(paths, report)
    assert not report["fidelity"]


def test_nonstandard_workbook_part(paths):
    from templategate.review.fidelity import inventory

    _, src, dst = paths
    _book(src, chart=True)

    def rename(parts):
        for name in ("_rels/.rels", "[Content_Types].xml"):
            parts[name] = parts[name].replace(b"xl/workbook.xml", b"xl/plan.xml")
        for name in ("xl/workbook.xml", "xl/_rels/workbook.xml.rels"):
            parts[name.replace("workbook", "plan")] = parts.pop(name)

    _patch(src, rename)
    report = {}
    _write(paths, report)
    assert not report["fidelity"]
    assert [p.sheet for p in inventory(src) if p.kind == "chart"] == ["Summary"]
    assert load_workbook(dst)["Summary"]["A1"].comment


@pytest.mark.parametrize("filename,kind", [("legacy.vml", "vml"), ("drawing9.xml", "drawing")])
def test_unreadable_drawing_still_counted(paths, filename, kind):
    _, src, dst = paths
    with ZipFile(src, "a") as archive:
        archive.writestr("xl/drawings/" + filename, b"<broken")
    report = {}
    _write(paths, report)
    assert [loss.kind for loss in report["fidelity"].missing] == [kind]
    assert load_workbook(dst)["Summary"]["A1"].comment


def test_pointer_only_for_missing_items(paths):
    _, src, dst = paths
    _write(paths, {})
    plain = load_workbook(dst).worksheets[0]["G2"]
    assert plain.value is None and plain.hyperlink is None

    _book(src, chart=True)
    _patch(src, _shape)
    _write(paths, {}, overwrite=True)
    ws = load_workbook(dst).worksheets[0]
    pointer = ws["G2"]
    assert pointer.value == Translator()("review.fidelity.title")
    assert pointer.font.bold
    assert pointer.hyperlink.location == f"'{ws.title}'!A{ws.max_row - 1}"


def test_unreadable_zip_member_does_not_block_copy(paths, monkeypatch):
    _, src, dst = paths
    name = "xl/drawings/legacy.vml"
    with ZipFile(src, "a") as archive:
        archive.writestr(name, b"<xml/>")
    read = ZipFile.read

    def unsupported(archive, member, *args, **kwargs):
        if member == name:
            raise NotImplementedError("unsupported compression")
        return read(archive, member, *args, **kwargs)

    monkeypatch.setattr(ZipFile, "read", unsupported)
    report = {}
    _write(paths, report)
    assert [loss.kind for loss in report["fidelity"].missing] == ["vml"]
    assert dst.is_file()
