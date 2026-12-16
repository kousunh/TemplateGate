"""Legacy .xls (Excel 97-2003, BIFF8) support.

Fixtures are written with xlwt at test time — small, synthetic, fictional
data only — and read back through the same public API as .xlsx.
"""

from __future__ import annotations

import datetime
import struct

import pytest

xlrd = pytest.importorskip("xlrd")
xlwt = pytest.importorskip("xlwt")

from openpyxl import Workbook  # noqa: E402

from templategate import check, diff, snapshot  # noqa: E402
from templategate.api import DocumentError, detect_target  # noqa: E402
from templategate.cli import main  # noqa: E402
from templategate.core.model import (  # noqa: E402
    ATTR_FORMAT,
    ATTR_FORMULA,
    ATTR_HEADER_FOOTER,
    ATTR_LAYOUT,
    ATTR_MERGE,
    ATTR_PARTS,
    ATTR_PROTECTION,
    ATTR_SHEET_SETTINGS,
    ATTR_SHEET_STRUCTURE,
    ATTR_VALUE,
)
from templategate.excel import legacy  # noqa: E402

POLICY = """\
version: 1
target: excel
mode: normal_input
allow:
  - selector: "Plan!B2:B4"
    attributes: [value]
protect:
  - selector: "*"
    attributes: [formula, vba]
semantic:
  mode: "off"
"""

ITEMS = [("Pipe A", 100, 5000), ("Pipe B", 250, 3200), ("Valve", 12, 45000)]


def write_plan(path, *, quantities=(100, 250, 12), hardcode_total=False,
               bold_header=True, extra_sheet=False, hide_notes=False,
               merge_title=True, protect=False, header="&LDraft&CPage &P",
               column_width=6000, frozen=False, workbook_protect=False,
               memo="Internal memo"):
    """A tiny fictional quantity sheet, with knobs for each kind of edit."""
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("Plan")
    header_style = xlwt.easyxf(
        f"font: bold {'on' if bold_header else 'off'};"
        " pattern: pattern solid, fore_colour gray25; borders: bottom thin")
    ws.write(0, 0, "Sample estimate (fictional)")
    if merge_title:
        ws.merge(0, 0, 0, 3)
    for col, title in enumerate(("Item", "Qty", "Unit price", "Amount")):
        ws.write(6, col, title, header_style)
    for row, ((name, _qty, price), qty) in enumerate(zip(ITEMS, quantities), start=1):
        ws.write(row, 0, name)
        ws.write(row, 1, qty)
        ws.write(row, 2, price)
        ws.write(row, 3, xlwt.Formula(f"B{row + 1}*C{row + 1}"))
    if hardcode_total:
        ws.write(4, 3, 1734400)
    else:
        ws.write(4, 3, xlwt.Formula("SUM(D2:D4)"))
    ws.write(5, 0, datetime.date(2026, 7, 1), xlwt.easyxf(num_format_str="yyyy-mm-dd"))
    ws.write(5, 1, 0.125, xlwt.easyxf(num_format_str="0.0%"))
    ws.col(0).width = column_width
    ws.header_str = header.encode() if isinstance(header, str) else header
    ws.protect = protect
    if frozen:
        ws.panes_frozen = True
        ws.horz_split_pos = 1
    notes = wb.add_sheet("Notes")
    notes.write(0, 0, memo)
    if hide_notes:
        notes.visibility = 1
    if extra_sheet:
        wb.add_sheet("Scratch").write(0, 0, "added by the editor")
    wb.protect = workbook_protect
    wb.save(str(path))
    return path


@pytest.fixture
def plan(tmp_path):
    def make(name="plan.xls", **kwargs):
        return write_plan(tmp_path / name, **kwargs)
    return make


@pytest.fixture
def policy(tmp_path):
    path = tmp_path / "xls.policy.yaml"
    path.write_text(POLICY, encoding="utf-8")
    return path


def _changes(base, cand):
    return {(c.location, c.attribute): c for c in diff(base, cand)}


# -- reading ---------------------------------------------------------------

def test_xls_is_an_excel_target():
    assert detect_target("estimate.xls") == "excel"
    assert detect_target("ESTIMATE.XLS") == "excel"


def test_snapshot_reads_values_formulas_and_formats(plan):
    snap = snapshot(plan())
    assert snap["target"] == "excel"
    assert snap["format"] == "xls"
    assert list(snap["sheets"]) == ["Plan", "Notes"]
    cells = snap["sheets"]["Plan"]["cells"]
    assert cells["A2"]["value"] == "Pipe A"
    assert cells["B2"]["value"] == 100  # integral floats read back as int
    assert cells["D2"]["formula"] == "=B2*C2"
    assert cells["D5"]["formula"] == "=SUM(D2:D4)"
    assert cells["A6"]["value"] == "2026-07-01T00:00:00"
    fmt = dict(cells["A7"]["format"])
    assert fmt["font.bold"] is True
    assert fmt["fill.pattern"] == "solid"
    assert fmt["border.bottom"] == ("thin", None)
    assert dict(cells["B6"]["format"])["numfmt"] == "0.0%"
    sheet = snap["sheets"]["Plan"]
    assert sheet["merges"] == ["A1:D1"]
    assert sheet["header_footer"]["oddHeader"] == {"left": "Draft", "center": "Page &P"}
    assert sheet["layout"]["A:A"] == (("hidden", False), ("column width", 23.4375))


def test_identical_files_have_no_changes(plan):
    assert diff(plan("a.xls"), plan("b.xls")) == []


def test_snapshot_is_deterministic(plan):
    path = plan()
    assert snapshot(path) == snapshot(path)


# -- what a gate has to catch ----------------------------------------------

def test_allowed_value_edit_passes(plan, policy):
    result = check(plan("base.xls"), plan("cand.xls", quantities=(120, 250, 12)),
                   policy)
    assert result.passed, [v.message for v in result.violations]
    assert {c.location for c in result.allowed} == {"Plan!B2"}


def test_formula_replaced_by_its_value_fails(plan, policy):
    result = check(plan("base.xls"), plan("cand.xls", hardcode_total=True), policy)
    assert not result.passed
    by_key = {(v.change.location, v.change.attribute): v for v in result.violations}
    violation = by_key[("Plan!D5", ATTR_FORMULA)]
    assert violation.rule == "protected"
    assert violation.change.old == "=SUM(D2:D4)"
    assert violation.change.new is None


def test_value_outside_the_allowed_range_fails(plan, policy):
    result = check(plan("base.xls"), plan("cand.xls", memo="Edited memo"), policy)
    assert not result.passed
    by_key = {(v.change.location, v.change.attribute): v for v in result.violations}
    assert by_key[("Notes!A1", ATTR_VALUE)].rule == "not_allowed"


@pytest.mark.parametrize("kwargs, key", [
    ({"bold_header": False}, ("Plan!A7", ATTR_FORMAT)),
    ({"merge_title": False}, ("Plan!A1:D1", ATTR_MERGE)),
    ({"extra_sheet": True}, ("sheet:Scratch", ATTR_SHEET_STRUCTURE)),
    ({"hide_notes": True}, ("sheet:Notes", ATTR_SHEET_STRUCTURE)),
    ({"protect": True}, ("Plan#protection", ATTR_PROTECTION)),
    ({"header": "&CFinal"}, ("Plan#header_footer", ATTR_HEADER_FOOTER)),
    ({"column_width": 9000}, ("Plan!A:A", ATTR_LAYOUT)),
    ({"frozen": True}, ("Plan#settings", ATTR_SHEET_SETTINGS)),
])
def test_each_kind_of_edit_is_reported(plan, kwargs, key):
    changes = _changes(plan("base.xls"), plan("cand.xls", **kwargs))
    assert key in changes, sorted(changes)


def test_unmodelled_records_are_still_compared(plan):
    """Default-deny: workbook protection is not modelled, but not ignored."""
    changes = _changes(plan("base.xls"), plan("cand.xls", workbook_protect=True))
    assert ("package#parts:Workbook#records", ATTR_PARTS) in changes


def test_protection_is_reported_field_by_field(plan):
    change = _changes(plan("base.xls"), plan("cand.xls", protect=True))[
        ("Plan#protection", ATTR_PROTECTION)]
    assert change.old == {"sheet": False}
    assert change.new == {"sheet": True}


def test_xls_saved_as_xlsx_reports_the_format_change(plan, tmp_path):
    base = plan()
    wb = Workbook()
    wb.active.title = "Plan"
    xlsx = tmp_path / "plan.xlsx"
    wb.save(xlsx)
    changes = _changes(base, xlsx)
    change = changes[("workbook#format", ATTR_SHEET_SETTINGS)]
    assert (change.old, change.new) == ("xls", "xlsx")


# -- record-level parsing --------------------------------------------------

def _xl_string(text: str) -> bytes:
    """An XLUnicodeString (compressed), as BIFF8 writes short ASCII text."""
    return struct.pack("<HB", len(text), 0) + text.encode("latin-1")


def _ref8(first_row, last_row, first_col, last_col) -> bytes:
    return struct.pack("<HHHH", first_row, last_row, first_col, last_col)


def _book(plan):
    book, _compound, _stream = legacy._open(plan())
    return book


def test_shared_formulas_resolve_per_cell(plan):
    """A filled-down formula is stored once (SHRFMLA) and pointed at."""
    book = _book(plan)
    # =A{row}*2 relative to each cell: tRefN with row offset 0, column -3.
    column = ((-3) & 0x3FFF) | 0xC000
    shared = bytes([0x2C]) + struct.pack("<hH", 0, column) + bytes([0x1E]) \
        + struct.pack("<H", 2) + bytes([0x05])
    pointer = bytes([0x01]) + struct.pack("<HH", 1, 3)

    def formula_record(row, col):
        return (legacy.FORMULA,
                struct.pack("<HHH", row, col, 15) + b"\0" * 8
                + struct.pack("<HI", 0, 0) + struct.pack("<H", len(pointer)) + pointer,
                0)

    records = [
        formula_record(1, 3),
        (legacy.SHRFMLA, struct.pack("<HHBBBB", 1, 3, 3, 3, 0, 3)
         + struct.pack("<H", len(shared)) + shared, 0),
        formula_record(2, 3),
        formula_record(3, 3),
    ]
    cells = legacy._FormulaReader(book, records).cells
    assert cells == {(1, 3): "=A2*2", (2, 3): "=A3*2", (3, 3): "=A4*2"}


def test_formula_numbers_are_written_the_way_excel_shows_them():
    assert legacy._tidy("A2*2.0+0.5") == "A2*2+0.5"
    assert legacy._tidy('IF(A1="2.0",1.0,\'Sheet 3.0\'!B2)') == \
        'IF(A1="2.0",1,\'Sheet 3.0\'!B2)'
    assert legacy._tidy("1e+20*B1") == "1e+20*B1"


def test_unreadable_formula_is_fingerprinted_not_dropped(plan):
    book = _book(plan)
    garbage = bytes([0xFF, 0xFF, 0xFF])
    record = (legacy.FORMULA,
              struct.pack("<HHH", 0, 0, 15) + b"\0" * 8 + struct.pack("<HI", 0, 0)
              + struct.pack("<H", len(garbage)) + garbage, 0)
    text = legacy._FormulaReader(book, [record]).cells[(0, 0)]
    assert text.startswith("=<unreadable formula ")


def test_data_validation_record_is_decoded(plan):
    book = _book(plan)
    # A list validation (type 3) with an error message, on B2:B4 and D2.
    flags = 3 | (0 << 4) | 0x100 | 0x80000 | 0x40000
    body = (struct.pack("<I", flags) + _xl_string("Quantity") + _xl_string("Invalid")
            + _xl_string("Pick one") + _xl_string("Not on the list")
            + struct.pack("<HH", 0, 0) + struct.pack("<HH", 0, 0)
            + struct.pack("<H", 2) + _ref8(1, 3, 1, 1) + _ref8(1, 1, 3, 3))
    parsed = legacy._SheetRecords(book, [(legacy.DV, body, 0)])
    rule = parsed.data_validation["B2:B4 D2"]
    assert rule[0] == "list"
    assert rule[4] is True  # allow blank
    assert rule[6] == "stop"
    assert rule[9:13] == ("Invalid", "Not on the list", "Quantity", "Pick one")


def test_conditional_formatting_is_keyed_by_range(plan):
    book = _book(plan)
    condfmt = (struct.pack("<HH", 1, 0) + _ref8(1, 3, 1, 1)
               + struct.pack("<H", 1) + _ref8(1, 3, 1, 1))
    rule_a = (legacy.CF, b"\x01\x05rule-a", 0)
    rule_b = (legacy.CF, b"\x01\x05rule-b", 0)
    first = legacy._SheetRecords(book, [(legacy.CONDFMT, condfmt, 0), rule_a])
    second = legacy._SheetRecords(book, [(legacy.CONDFMT, condfmt, 0), rule_b])
    assert set(first.conditional_formatting) == {"B2:B4"}
    assert first.conditional_formatting != second.conditional_formatting


def test_embedded_chart_substream_is_fingerprinted_as_a_chart(plan):
    book = _book(plan)
    parsed = legacy._SheetRecords(book, [(0x1001, b"\x00\x00", 1)])
    assert parsed.families["charts"]
    assert not parsed.families["records"]


def test_header_sections_split_like_excel():
    assert legacy._split_sections("Page &P") == {"center": "Page &P"}
    assert legacy._split_sections("&LA&CB&RC") == {"left": "A", "center": "B", "right": "C"}
    assert legacy._split_sections("&L&&L&C") == {"left": "&&L"}


# -- errors ----------------------------------------------------------------

def test_xlsx_renamed_to_xls_is_a_clear_error(tmp_path):
    wb = Workbook()
    path = tmp_path / "renamed.xls"
    wb.save(path)
    with pytest.raises(DocumentError, match="rename it"):
        snapshot(path)


def test_not_a_workbook_is_a_clear_error(tmp_path):
    path = tmp_path / "notes.xls"
    path.write_text("not a workbook", encoding="utf-8")
    with pytest.raises(DocumentError, match="Excel 97-2003"):
        snapshot(path)


def test_missing_xlrd_names_the_extra(plan, monkeypatch):
    path = plan()
    import builtins

    real_import = builtins.__import__

    def no_xlrd(name, *args, **kwargs):
        if name == "xlrd" or name.startswith("xlrd."):
            raise ImportError(name)
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", no_xlrd)
    with pytest.raises(DocumentError, match=r"templategate\[xls\]"):
        snapshot(path)


def test_cli_check_exit_codes(plan, policy, capsys, tmp_path):
    base = plan("base.xls")
    assert main(["check", "--baseline", str(base),
                 "--candidate", str(plan("good.xls", quantities=(120, 250, 12))),
                 "--policy", str(policy)]) == 0
    assert main(["check", "--baseline", str(base),
                 "--candidate", str(plan("bad.xls", hardcode_total=True)),
                 "--policy", str(policy)]) == 1
    broken = tmp_path / "broken.xls"
    broken.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 100)
    assert main(["check", "--baseline", str(base), "--candidate", str(broken),
                 "--policy", str(policy)]) == 2
    err = capsys.readouterr().err
    assert "Traceback" not in err


def test_cli_snapshot_prints_clean_json(plan, capsys):
    import json

    assert main(["snapshot", str(plan())]) == 0
    out = capsys.readouterr().out
    assert json.loads(out)["format"] == "xls"


@pytest.mark.parametrize("before,after", [(True, 1), (False, 0), (None, "#N/A")])
def test_xls_value_types(tmp_path, before, after):
    def save(name, value):
        wb = xlwt.Workbook()
        sheet = wb.add_sheet("Plan")
        if value is None:
            sheet.row(0).set_cell_error(0, 42)
        else:
            sheet.write(0, 0, value)
        wb.save(str(tmp_path / name))
        return tmp_path / name

    assert ("Plan!A1", ATTR_VALUE) in _changes(save("a.xls", before), save("b.xls", after))


def test_password_change(tmp_path):
    def save(password):
        wb = xlwt.Workbook()
        sheet = wb.add_sheet("Plan")
        sheet.protect = True
        sheet.password = password
        path = tmp_path / (password + ".xls")
        wb.save(str(path))
        return path

    assert ("Plan#protection", ATTR_PROTECTION) in _changes(save("first"), save("second"))


@pytest.mark.parametrize("swap", [True, False])
def test_link_destination(plan, swap):
    sheet = _book(plan).sheet_by_index(0)
    links = []
    for row in range(2):
        link = xlrd.sheet.Hyperlink()
        link.frowx = link.lrowx = row
        link.fcolx = link.lcolx = 0
        link.url_or_path = f"https://example.org/{row}"
        link.textmark = "start"
        links.append(link)
    sheet.hyperlink_list = links
    before = legacy._hyperlinks(sheet, "Plan")
    if swap:
        a, b = links
        a.url_or_path, b.url_or_path = b.url_or_path, a.url_or_path
    else:
        links[0].textmark = "end"
    assert before != legacy._hyperlinks(sheet, "Plan")


def _formula(tokens, extra=b""):
    return legacy.FORMULA, bytes(20) + struct.pack("<H", len(tokens)) + tokens + extra, 0


@pytest.mark.parametrize("array", [False, True])
def test_constant_array_payload(plan, array):
    book = _book(plan)
    tokens = b"\x20" + bytes(7) + b"\x42\x01\x04\x00"  # SUM({x,y})

    def read(x, y):
        extra = struct.pack("<BHBdBd", 1, 0, 1, x, 1, y)
        records = [_formula(tokens, extra)]
        if array:
            records = [_formula(b"\x01" + bytes(4)),
                       (legacy.ARRAY, bytes(12) + struct.pack("<H", len(tokens))
                        + tokens + extra, 0)]
        return legacy._FormulaReader(book, records).cells

    assert read(1, 2) != read(2, 1)


def test_table_input(plan):
    book = _book(plan)

    def read(row):
        records = [_formula(b"\x02" + bytes(4)),
                   (legacy.TABLE, bytes(8) + struct.pack("<4H", row, 1, 0, 0), 0)]
        return legacy._FormulaReader(book, records).cells

    assert read(2) != read(3)


def test_shared_pointer_mismatch(plan):
    book = _book(plan)

    def read(anchor):
        records = [_formula(struct.pack("<BHH", 1, anchor, 0)),
                   (legacy.SHRFMLA, struct.pack("<HHBBBBH", 0, 1, 0, 0, 0, 2, 3)
                    + b"\x1e\x02\x00", 0)]
        return legacy._FormulaReader(book, records).cells

    assert read(0)
    with pytest.raises(ValueError, match="shared formula"):
        read(9)


@pytest.mark.parametrize("body", [struct.pack("<HH", legacy.DV, 10) + b"x",
                                  bytes(4) + struct.pack("<HH", legacy.EOF, 0)])
def test_invalid_record_boundary(body):
    with pytest.raises(ValueError):
        list(legacy._records(struct.pack("<HH", legacy.BOF, 0) + body))


@pytest.mark.parametrize("rid", [legacy.DV, legacy.CONDFMT, legacy.CF])
def test_rule_continuation(plan, rid):
    book = _book(plan)

    def read(tail):
        records = [(legacy.CONDFMT, bytes(14), 0)] if rid == legacy.CF else []
        records.extend([(rid, b"part", 0), (legacy.CONTINUE, tail, 0)])
        parsed = legacy._SheetRecords(book, records)
        return parsed.families, parsed.conditional_formatting, parsed.data_validation

    assert read(b"a") != read(b"b")


def test_continued_array_constant(plan):
    book = _book(plan)

    def read(value):
        tokens = b"\x20" + bytes(7)
        records = [_formula(tokens, struct.pack("<BHBd", 1, 0, 1, 2)),
                   (legacy.CONTINUE, struct.pack("<Bd", 1, value), 0)]
        return legacy._FormulaReader(book, records).cells

    assert read(1) != read(3)
