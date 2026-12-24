"""Follow external references in the saved review package, in formula index order."""

import posixpath
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import pytest
from openpyxl import Workbook

from templategate.core.messages import Translator
from templategate.core.model import Change
from templategate.review.excel import write_review

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
ID = f"{{{REL}}}id"
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def _primary(number):
    return dict(Target=f"file:///synthetic/source{number}.xlsx", TargetMode="External",
                Type=f"{REL}/externalLinkPath")


def _workbook(path, order, alternate, value):
    wb = Workbook()
    wb.active["A1"] = value
    for index in range(1, len(order) + 1):
        wb.active[f"B{index}"] = f"=[{index}]Data!A1"
    stream = BytesIO()
    wb.save(stream)
    with ZipFile(stream) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}

    book = ET.fromstring(parts["xl/workbook.xml"])
    rels = ET.fromstring(parts["xl/_rels/workbook.xml.rels"])
    types = ET.fromstring(parts["[Content_Types].xml"])
    if path.suffix == ".xlsm":
        types.find("*[@PartName='/xl/workbook.xml']").set(
            "ContentType", "application/vnd.ms-excel.sheet.macroEnabled.main+xml")
    refs = ET.Element(f"{{{MAIN}}}externalReferences")
    book.insert(list(book).index(book.find("{*}sheets")) + 1, refs)
    for number in order:
        ET.SubElement(refs, f"{{{MAIN}}}externalReference", {ID: f"link{number}"})

    # Physical part order deliberately need not match the formula indexes.
    for number in sorted(order):
        name = f"externalLink{number}.xml"
        target = f"externalLinks/{name}"
        ET.SubElement(rels, f"{{{PKG}}}Relationship", Id=f"link{number}",
                      Type=f"{REL}/externalLink", Target=target)
        ET.SubElement(types, f"{{{CT}}}Override", PartName=f"/xl/{target}",
                      ContentType=MIME + "externalLink+xml")
        links = ET.Element(f"{{{PKG}}}Relationships")
        extra = ""
        if alternate:
            ET.SubElement(links, f"{{{PKG}}}Relationship", Id="rId2",
                          Target=f"source{number}.xlsx", TargetMode="External",
                          Type=f"{REL}/externalLinkPath")
            extra = '<x:alternateUrls><x:relativeUrl r:id="rId2"/></x:alternateUrls>'
        ET.SubElement(links, f"{{{PKG}}}Relationship", Id="rId1", **_primary(number))
        parts[f"xl/externalLinks/_rels/{name}.rels"] = ET.tostring(links)
        parts[f"xl/{target}"] = f"""
        <externalLink xmlns="{MAIN}" xmlns:r="{REL}"
          xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021">
          <externalBook r:id="rId1">{extra}
            <sheetNames><sheetName val="Data"/></sheetNames>
            <sheetDataSet><sheetData sheetId="0"><row r="1">
              <cell r="A1" t="n"><v>{100 + number}</v></cell>
            </row></sheetData></sheetDataSet>
          </externalBook>
        </externalLink>"""
    parts["xl/workbook.xml"] = ET.tostring(book)
    parts["xl/_rels/workbook.xml.rels"] = ET.tostring(rels)
    parts["[Content_Types].xml"] = ET.tostring(types)
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)


def _relationships(archive, part):
    folder, name = posixpath.split(part)
    root = ET.fromstring(archive.read(f"{folder}/_rels/{name}.rels"))
    return {rel.get("Id"): rel for rel in root}


@pytest.mark.parametrize("suffix,order,alternate", [
    (".xlsx", (1,), True),
    (".xlsx", (2, 1), True),
    (".xlsx", (2, 1), False),
    (".xlsm", (1,), True),
])
def test_review_keeps_external_book_targets(tmp_path, suffix, order, alternate):
    before, after, output = (tmp_path / (name + suffix) for name in ("a", "b", "review"))
    _workbook(before, order, alternate, 1)
    _workbook(after, order, alternate, 2)
    write_review(before, after, output, changes=[Change("Sheet!A1", "value", 1, 2)],
                 mark="fill", t=Translator("en"))

    with ZipFile(output) as archive:
        book = ET.fromstring(archive.read("xl/workbook.xml"))
        rels = _relationships(archive, "xl/workbook.xml")
        original = book.find(".//{*}sheet[@name='Sheet']")
        sheet_target = rels[original.attrib[ID]].attrib["Target"]
        sheet = ET.fromstring(archive.read(posixpath.join("xl", sheet_target).lstrip("/")))
        refs = book.findall("{*}externalReferences/{*}externalReference")
        assert len(refs) == len(order)
        for index, (ref, number) in enumerate(zip(refs, order), 1):
            formula = sheet.find(f".//{{*}}c[@r='B{index}']/{{*}}f")
            assert formula.text == f"[{index}]Data!A1"
            target = rels[ref.attrib[ID]].attrib["Target"]
            part = posixpath.normpath(posixpath.join("xl", target)).lstrip("/")
            external = ET.fromstring(archive.read(part)).find("{*}externalBook")
            assert external.findtext(".//{*}cell[@r='A1']/{*}v") == str(100 + number)
            links = _relationships(archive, part)
            key = external.attrib[ID]
            assert key in links
            for attr, expected in _primary(number).items():
                assert links[key].get(attr) == expected


def test_review_keeps_link_parts_unchanged(tmp_path):
    """An OLE link has no externalBook, and openpyxl writes it back empty."""
    before, after, output = (tmp_path / (name + ".xlsx") for name in ("a", "b", "review"))
    _workbook(before, (1, 2), True, 1)
    ole = f"""<externalLink xmlns="{MAIN}" xmlns:r="{REL}"><oleLink r:id="rId1"
        progId="Synthetic"><oleItems><oleItem name="x"/></oleItems></oleLink></externalLink>"""
    with ZipFile(before) as source, ZipFile(after, "w", ZIP_DEFLATED) as target:
        for name in source.namelist():
            target.writestr(name, ole if name.endswith("externalLink1.xml")
                            else source.read(name))
    write_review(before, after, output, changes=[Change("Sheet!A1", "value", 1, 2)],
                 mark="fill", t=Translator("en"))

    with ZipFile(after) as source, ZipFile(output) as copy:
        assert copy.testzip() is None
        assert len(copy.namelist()) == len(set(copy.namelist()))
        parts = [name for name in source.namelist() if "externalLinks/" in name]
        assert len(parts) == 4
        for name in parts:
            assert copy.read(name) == source.read(name)
    assert [path.name for path in tmp_path.iterdir() if path.name.startswith(".")] == []


def test_failed_restore_leaves_nothing_behind(tmp_path, monkeypatch):
    before, after, output = (tmp_path / (name + ".xlsx") for name in ("a", "b", "review"))
    _workbook(before, (1,), True, 1)
    _workbook(after, (1,), True, 2)

    def refuse(self, target):
        raise PermissionError("in use")

    monkeypatch.setattr(type(tmp_path), "replace", refuse)
    with pytest.raises(PermissionError):
        write_review(before, after, output, changes=[Change("Sheet!A1", "value", 1, 2)],
                     mark="fill", t=Translator("en"))
    assert sorted(path.name for path in tmp_path.iterdir()) == ["a.xlsx", "b.xlsx"]
