"""Print scaling and fit-to-page regressions in synthetic Excel files."""

import pytest
from openpyxl import Workbook

from templategate import diff, snapshot
from templategate.core.messages import Translator


def _write(path, *, fit, scale=86, width=1):
    if path.suffix == ".xls":
        pytest.importorskip("xlrd")
        xlwt = pytest.importorskip("xlwt")
        wb = xlwt.Workbook()
        ws = wb.add_sheet("Plan")
        ws.write(0, 0, "Sample")
        ws.fit_num_pages = fit
        ws.print_scaling = scale
        ws.fit_width_to_pages = width
        ws.fit_height_to_pages = 2
        wb.save(str(path))
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Plan"
        ws["A1"] = "Sample"
        if fit is None:
            ws.sheet_properties.pageSetUpPr = None
        else:
            ws.sheet_properties.pageSetUpPr.fitToPage = fit
        ws.page_setup.scale = scale
        ws.page_setup.fitToWidth = width
        ws.page_setup.fitToHeight = 2
        wb.save(path)
    return path


def _settings(path):
    return snapshot(path)["sheets"]["Plan"]["print"]


@pytest.fixture(params=["xlsx", "xls"])
def pair(tmp_path, request):
    return tuple(tmp_path / f"{name}.{request.param}" for name in ("before", "after"))


def _print_change(pair, old, new):
    change, = diff(*pair)
    assert change.location == "Plan#print"
    assert change.attribute == "print_settings"
    assert change.old == old
    assert change.new == new
    return change


@pytest.mark.parametrize("fit", [True, False])
@pytest.mark.parametrize("scale", [86, 83])
def test_switch_fit_mode(pair, fit, scale):
    before, after = pair
    _write(before, fit=fit)
    _write(after, fit=not fit, scale=scale)
    assert _settings(before)["fit_to_page"] is fit
    assert _settings(after)["fit_to_page"] is (not fit)
    old, new = {"fit_to_page": fit}, {"fit_to_page": not fit}
    if scale != 86:
        old["scale"], new["scale"] = 86, scale
    _print_change(pair, old, new)


def test_fit_ignores_scale_only_change(pair):
    _write(pair[0], fit=True)
    _write(pair[1], fit=True, scale=83)
    assert diff(*pair) == []


def test_manual_scale_change(pair):
    _write(pair[0], fit=False)
    _write(pair[1], fit=False, scale=83)
    change = _print_change(pair, {"scale": 86}, {"scale": 83})
    assert change.detail.render(Translator("en")) == "print settings changed: scale 86 -> 83"
    assert change.detail.render(Translator("ja")) == "印刷設定が変更されています: scale 86 → 83"


def test_fit_reports_width_without_scale(pair):
    _write(pair[0], fit=True)
    _write(pair[1], fit=True, width=3, scale=83)
    change = _print_change(pair, {"fit_to_width": 1}, {"fit_to_width": 3})
    assert change.detail.render(Translator("en")) == "print settings changed: fit_to_width 1 -> 3"


def test_missing_page_setup_properties_mean_fit_disabled(tmp_path):
    missing = _write(tmp_path / "missing.xlsx", fit=None)
    disabled = _write(tmp_path / "disabled.xlsx", fit=False)
    assert _settings(missing)["fit_to_page"] is False
    assert diff(missing, disabled) == []


def test_xls_fit_dimensions_survive_no_printer_settings(tmp_path):
    path = _write(tmp_path / "no-printer.xls", fit=True, width=3)
    # xlwt always clears fNoPls. Set it in the sole BIFF8 SETUP record
    # (id 0x00A1, length 34, flags at offset 10 in the record body).
    data = bytearray(path.read_bytes())
    header = b"\xa1\x00\x22\x00"
    assert data.count(header) == 1
    data[data.index(header) + len(header) + 10] |= 0x04
    path.write_bytes(data)
    settings = _settings(path)
    assert settings["fit_to_width"] == 3
    assert settings["fit_to_height"] == 2


def test_one_changed_margin_is_named(pair):
    """Long decimals must not be cut until both sides read the same."""
    for path, header in zip(pair, (0.3149606299212598, 0.5118110236220472)):
        _write(path, fit=False)
        if path.suffix == ".xls":
            import xlwt

            wb = xlwt.Workbook()
            ws = wb.add_sheet("Plan")
            ws.write(0, 0, "Sample")
            ws.header_margin = header
            wb.save(str(path))
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Plan"
            ws["A1"] = "Sample"
            ws.page_margins.header = header
            wb.save(path)
    change = _print_change(pair, {"margin_header": 0.3149606299212598},
                           {"margin_header": 0.5118110236220472})
    assert str(change.detail) == ("print settings changed: margin_header "
                                  "0.3149606299212598 -> 0.5118110236220472")


def test_every_changed_setting_is_named(tmp_path):
    before, after = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    _write(before, fit=False)
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan"
    ws["A1"] = "Sample"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.scale = 50
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 8
    ws.page_setup.fitToWidth = 3
    ws.page_setup.fitToHeight = 4
    ws.print_area = "A1:B2"
    ws.print_title_rows = "1:1"
    wb.save(after)
    change, = [c for c in diff(before, after) if c.location == "Plan#print"]
    assert len(change.new) == 8
    for name in change.new:
        assert f"{name} " in str(change.detail)


def test_unset_fit_dimensions_mean_one_page(tmp_path):
    unset, one, auto = (tmp_path / f"{n}.xlsx" for n in ("unset", "one", "auto"))
    for path, width in ((unset, None), (one, 1), (auto, 0)):
        _write(path, fit=True, width=width)
    assert diff(unset, one) == []
    change, = diff(unset, auto)
    assert (change.old, change.new) == ({"fit_to_width": 1}, {"fit_to_width": 0})


def test_xls_printer_driver_data_is_not_compared():
    """PLS and its CONTINUEs go; what surrounds them stays, in order."""
    legacy = pytest.importorskip("templategate.excel.legacy")
    pls, cont, setup, unknown = legacy.PLS, legacy.CONTINUE, legacy.SETUP, 0x0999
    records = [(unknown, b"a", 0), (cont, b"b", 0), (pls, b"printer", 0),
               (cont, b"more", 0), (cont, b"more", 0), (setup, b"c", 0),
               (unknown, b"d", 1), (pls, b"printer", 1), (unknown, b"e", 1),
               (cont, b"f", 1)]
    kept = [body for _rid, body, _depth in legacy._without_printer_data(records)]
    assert kept == [b"a", b"b", b"c", b"d", b"e", b"f"]


@pytest.mark.parametrize("printer", [b"\0\0one", b"\0\0another printer"])
def test_xls_printer_change_alone_is_no_change(tmp_path, monkeypatch, printer):
    legacy = pytest.importorskip("templategate.excel.legacy")
    path = _write(tmp_path / "book.xls", fit=False)
    plain = snapshot(path)
    real = legacy._substream

    def with_printer(stream, offset):
        for record in real(stream, offset):
            if record[0] == legacy.SETUP:
                yield (legacy.PLS, printer, *record[2:])
                yield (legacy.CONTINUE, printer, *record[2:])
            yield record

    monkeypatch.setattr(legacy, "_substream", with_printer)
    assert snapshot(path) == plain


@pytest.mark.parametrize("record_id,compared", [(0x01C2, False), (0x0999, True)])
def test_xls_excel_cache_is_not_compared(tmp_path, monkeypatch, record_id, compared):
    """EntExU2 is a cache Excel rebuilds; an unknown record still counts."""
    legacy = pytest.importorskip("templategate.excel.legacy")
    path = _write(tmp_path / "book.xls", fit=False)
    real = legacy._substream
    snapshots = []
    for cache in (b"\0" * 12, b"\1" * 24):
        def with_cache(stream, offset, cache=cache):
            for record in real(stream, offset):
                if record[0] == legacy.SETUP:
                    yield (record_id, cache, *record[2:])
                yield record

        monkeypatch.setattr(legacy, "_substream", with_cache)
        snapshots.append(snapshot(path))
    assert (snapshots[0] != snapshots[1]) is compared
