"""Numeric XML spellings must survive all XLSX load modes."""

from datetime import timedelta
from io import BytesIO

import openpyxl
import pytest

import wolfxl
from tests.test_indexer_read_contract import _package
from wolfxl import _streaming


@pytest.fixture(params=["normal", "read-only", "auto-stream"])
def mode(request, monkeypatch):
    if request.param == "auto-stream":
        monkeypatch.setattr(_streaming, "AUTO_STREAM_ROW_THRESHOLD", 0)
    return request.param


def _typed(values):
    return [(type(value), value) for value in values]


@pytest.mark.parametrize("data_only", [False, True])
def test_integer_literals_and_numeric_formula_caches(mode, data_only):
    # Build the XML directly: saving these numbers through a spreadsheet writer
    # can round them before either reader sees them.
    data = _package(
        '<row r="1">'
        '<c r="A1"><v>9007199254740993</v></c>'
        '<c r="B1" t="n"><v>-9007199254740993</v></c>'
        '<c r="C1"><v>9223372036854775807</v></c>'
        '<c r="D1"><v>9223372036854775808</v></c>'
        '<c r="E1"><v>-9223372036854775809</v></c>'
        '<c r="F1"><v> +0018446744073709551617 </v></c>'
        '<c r="G1"><v>18446744073709551617.0</v></c>'
        '<c r="H1"><v>18446744073709551617E-1</v></c>'
        '<c r="I1"><v>0.125</v></c>'
        '<c r="J1"><f>D1+1</f><v>9223372036854775809</v></c>'
        '</row>',
        dimension="A1:J1",
    )
    options = {"read_only": mode == "read-only", "data_only": data_only}
    reference = openpyxl.load_workbook(BytesIO(data), **options)
    actual = wolfxl.load_workbook(BytesIO(data), **options)
    try:
        expected = next(reference.active.iter_rows())
        values = _typed(cell.value for cell in expected)
        sheet = actual.active
        if mode == "normal":
            assert _typed(sheet[cell.coordinate].value for cell in expected) == values
            records = list(sheet.iter_cell_records(include_cached_formula_value=True))
            assert _typed(record["value"] for record in records) == values
            assert records[-1]["cached_value"] == 9223372036854775809
        assert _typed(next(sheet.iter_rows(values_only=True))) == values
        cells = next(sheet.iter_rows())
        assert _typed(cell.value for cell in cells) == values
        assert [cell.data_type for cell in cells] == [cell.data_type for cell in expected]
    finally:
        actual.close()
        reference.close()


def test_duration_and_out_of_range_serials_keep_numeric_precision(mode):
    # Style 3 is [h]:mm:ss and style 2 is a date. Out-of-range serials retain
    # WolfXL's numeric fallback, even when the integer cannot fit in a float.
    huge = 10**350 + 1
    data = _package(
        '<row r="1">'
        '<c r="A1" s="3"><v>1.25</v></c>'
        '<c r="B1" s="3"><v>00000000000000001</v></c>'
        '<c r="C1" s="3"><v>-9007199254740993</v></c>'
        f'<c r="D1" s="2"><v>{huge}</v></c>'
        '</row>',
        dimension="A1:D1",
    )
    expected = _typed((timedelta(hours=30), timedelta(days=1), -9007199254740993, huge))
    book = wolfxl.load_workbook(BytesIO(data), read_only=mode == "read-only")
    try:
        assert _typed(next(book.active.iter_rows(values_only=True))) == expected
        cells = next(book.active.iter_rows())
        assert _typed(cell.value for cell in cells) == expected
        assert [cell.data_type for cell in cells] == ["d", "d", "n", "n"]
    finally:
        book.close()
