"""Values stored under a merge must survive the worksheet reader."""

import zipfile

import pytest
from openpyxl import Workbook

from templategate import check, diff, snapshot


def _book(path, contents="", anchor='<c r="A1" t="n"><v>1</v></c>'):
    book = Workbook()
    sheet = book.active
    sheet.title = "S"
    sheet.merge_cells("A1:C1")
    book.save(path)
    with zipfile.ZipFile(path) as archive:
        parts = {part: archive.read(part) for part in archive.namelist()}
    key = "xl/worksheets/sheet1.xml"
    parts[key] = parts[key].replace(b"</row>", (anchor + contents + "</row>").encode())
    if 't="s"' in contents:
        parts["xl/sharedStrings.xml"] = (
            b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            b'<si><t>stored</t></si></sst>')
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
            b"</Types>", b'<Override PartName="/xl/sharedStrings.xml" '
            b'ContentType="application/vnd.openxmlformats-officedocument.'
            b'spreadsheetml.sharedStrings+xml"/></Types>')
    with zipfile.ZipFile(path, "w") as archive:
        for part, data in parts.items():
            archive.writestr(part, data)
    return path


@pytest.mark.parametrize("kind, xml, expected", [
    ("n", "<v>42</v>", 42),
    ("b", "<v>0</v>", False),
    ("e", "<v>#DIV/0!</v>", "#DIV/0!"),
    ("s", "<v>0</v>", "stored"),
    ("inlineStr", "<is><r><t>=lit</t></r><r><t>eral</t></r></is>", "=literal"),
])
def test_hidden_value_loss(tmp_path, kind, xml, expected):
    before = _book(tmp_path / "before.xlsx", f'<c r="B1" t="{kind}">{xml}</c>')
    after = _book(tmp_path / "after.xlsx")
    changes = [c for c in diff(before, after) if c.location == "S!B1"]
    assert [(c.attribute, c.old, c.new) for c in changes] == [("value", expected, None)]
    assert type(changes[0].old) is type(expected)


def test_hidden_formula_change_and_loss(tmp_path):
    before = _book(tmp_path / "before.xlsx", '<c r="B1"><f>6*7</f><v>42</v></c>')
    after = _book(tmp_path / "after.xlsx", '<c r="B1"><f>6*8</f><v>48</v></c>')
    policy = tmp_path / "policy.yml"
    policy.write_text('version: 1\nallow:\n  - selector: "*"\n    attributes: [value]\n')
    result = check(before, after, policy)
    assert not result.passed
    assert {(c.attribute, c.old, c.new) for c in result.changes} == {
        ("value", 42, 48), ("formula", "=6*7", "=6*8")}
    assert not check(before, _book(tmp_path / "empty.xlsx"), policy).passed


def test_hidden_shared_formula(tmp_path):
    path = _book(tmp_path / "shared.xlsx",
                 '<c r="B1"><f t="shared" si="0"/></c>',
                 '<c r="A1"><f t="shared" ref="A1:B1" si="0">A2+$D$3</f></c>')
    cells = snapshot(path)["sheets"]["S"]["cells"]
    assert cells["B1"]["formula"] == "=B2+$D$3"
    assert "C1" not in cells


def test_hidden_shared_master_and_change(tmp_path):
    def book(name, expression):
        return _book(tmp_path / name,
                     f'<c r="B1"><f t="shared" ref="B1:C1" si="2">{expression}</f></c>'
                     '<c r="C1"><f t="shared" si="2"/></c>')

    changes = diff(book("before.xlsx", "B2"), book("after.xlsx", "B3"))
    assert {(c.location, c.attribute, c.old, c.new) for c in changes} == {
        ("S!B1", "formula", "=B2", "=B3"),
        ("S!C1", "formula", "=C2", "=C3"),
    }


def test_missing_shared_master_degrades_snapshot(tmp_path):
    path = _book(tmp_path / "broken.xlsx", '<c r="B1"><f t="shared" si="2"/></c>')
    assert snapshot(path).get("degraded")


def test_hidden_value_change(tmp_path):
    before = _book(tmp_path / "before.xlsx", '<c r="B1"><v>12</v></c>')
    after = _book(tmp_path / "after.xlsx", '<c r="B1"><v>0</v></c>')
    assert [(c.attribute, c.old, c.new) for c in diff(before, after)] == [
        ("value", 12, 0)]
