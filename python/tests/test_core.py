"""The core of the package against the fixtures the crate commits."""

import datetime
from pathlib import Path

import pytest

import excelerate
from excelerate import CellError

FIXTURES = Path(__file__).resolve().parents[2] / "tests" / "fixtures"


def test_a_new_workbook_round_trips_through_every_writable_format(tmp_path):
    wb = excelerate.Workbook()
    ws = wb.active
    ws["A1"] = 2.5
    ws["A2"] = True
    ws["A3"] = "привет"
    ws["A4"] = "=A1*2"
    ws["A5"] = CellError("#N/A")
    ws["A6"] = datetime.datetime(2026, 12, 12, 10, 30)
    ws["A7"] = datetime.date(2024, 2, 29)
    wb.recalculate()
    for ext in ["xlsx", "xlsb", "xls", "ods"]:
        back = excelerate.open(_save(wb, tmp_path / f"out.{ext}"))
        values = back.active.values("A1:A7")
        assert [row[0] for row in values] == [
            2.5,
            True,
            "привет",
            5.0,
            # ODF has no error value outside a formula: the text is kept.
            "#N/A" if ext == "ods" else CellError("#N/A"),
            datetime.datetime(2026, 12, 12, 10, 30),
            datetime.datetime(2024, 2, 29),
        ], ext
        assert back.active["A4"].formula == "=A1*2", ext


def _save(wb, path):
    wb.save(path)
    return path


def test_cells_ranges_and_sheets():
    wb = excelerate.Workbook()
    data = wb.create_sheet("Данные")
    data["B2:C3"] = [[1, 2], [3, "=B2+C2+B3"]]
    assert data.dimension == (2, 2, 3, 3)
    assert data.cell(3, 3).formula == "=B2+C2+B3"
    assert wb.recalculate() == 1
    assert data["C3"].value == 6.0
    assert data.iter_rows() is not None
    data.append(["x", None, 7])
    assert data.values("A4:C4") == [["x", None, 7.0]]
    assert wb["данные"].title == "Данные"
    assert wb[-1].index == 1
    assert "Данные" in wb and "Нет" not in wb
    with pytest.raises(KeyError):
        wb["Нет"]


def test_a_fixture_reads_with_its_formatted_text():
    wb = excelerate.open(FIXTURES / "sample.xlsx")
    assert len(wb) >= 1
    ws = wb.active
    assert ws.dimension is not None
    for row in ws.iter_rows(values_only=False):
        for cell in row:
            assert isinstance(cell.text, str)


def test_bytes_in_and_out():
    wb = excelerate.Workbook()
    wb.active["A1"] = "a,b"
    csv = wb.to_bytes("csv")
    assert csv.strip() == b'"a,b"'
    assert excelerate.load(csv, "x.csv").active["A1"].value == "a,b"
    with pytest.raises(ValueError):
        wb.to_bytes("pdf")


def test_errors_are_python_errors():
    with pytest.raises(excelerate.ExcelerateError):
        excelerate.load(b"PK\x03\x04 not a zip")
    with pytest.raises(ValueError):
        excelerate.Workbook().active["A1"] = object()
    with pytest.raises(ValueError):
        CellError("#NOPE")


def test_a_frame_for_pandas():
    pd = pytest.importorskip("pandas")
    wb = excelerate.Workbook()
    wb.active["A1:B3"] = [["name", "qty"], ["a", 1], ["b", 2]]
    frame = wb.active.to_pandas()
    assert isinstance(frame, pd.DataFrame)
    assert list(frame.columns) == ["name", "qty"]
    assert frame["qty"].sum() == 3


def test_an_excel_95_workbook_reads_in_the_code_page_given():
    # One cell, the byte 0xC0, and no CODEPAGE record: À in 1252, А in 1251.
    path = FIXTURES / "biff5_no_codepage.xls"
    assert excelerate.open(path)["S"]["A1"].value == "À"
    assert excelerate.open(path, codepage=1251)["S"]["A1"].value == "А"
    data = path.read_bytes()
    assert excelerate.load(data, "old.xls", codepage=1251)["S"]["A1"].value == "А"


def test_max_expanded_caps_how_far_a_package_may_unpack():
    # sample.xlsx with 20 MB of zeros beside it, over 800 to one. A package
    # that compresses like an ordinary one is read past the cap; this one is
    # stopped by it.
    path = FIXTURES / "highly_compressed.xlsx"
    with pytest.raises(excelerate.ExcelerateError):
        excelerate.open(path, max_expanded=1 << 20)
    assert excelerate.open(path).sheetnames
    assert excelerate.load(path.read_bytes(), max_expanded=64 << 20).sheetnames
