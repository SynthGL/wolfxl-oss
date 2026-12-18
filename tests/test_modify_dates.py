"""Dates written in modify mode save as Excel serials with a date number format.

The workbook comes from openpyxl, which writes an empty ``<numFmts count="0"/>``
collection, so the date formats must be added to that self-closing section.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl
import pytest

import wolfxl


def _make_workbook(path: Path, *, epoch_1904: bool = False) -> None:
    wb = openpyxl.Workbook()
    if epoch_1904:
        wb.epoch = openpyxl.utils.datetime.MAC_EPOCH
    wb.active.title = "Here"
    wb.active["A1"] = "when"
    wb.create_sheet("Keep")["A1"] = "keep me"
    wb.save(path)


@pytest.mark.parametrize("epoch_1904", [False, True], ids=["epoch-1900", "epoch-1904"])
def test_dates_round_trip_with_date_formats(tmp_path: Path, epoch_1904: bool) -> None:
    path = tmp_path / "dates.xlsx"
    _make_workbook(path, epoch_1904=epoch_1904)

    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb["Here"]
    ws["A2"] = dt.date(2004, 4, 30)
    ws["A3"] = dt.datetime(2004, 5, 31, 13, 45, 10)
    ws.cell(row=4, column=1, value=dt.date(1904, 3, 1))
    ws.cell(row=5, column=1, value=dt.datetime(2026, 10, 25, 9, 0))
    wb.save(path)
    wb.close()

    back = openpyxl.load_workbook(path)
    cells = [row[0] for row in back["Here"]["A2:A5"]]
    assert [cell.value for cell in cells] == [
        dt.datetime(2004, 4, 30),
        dt.datetime(2004, 5, 31, 13, 45, 10),
        dt.datetime(1904, 3, 1),
        dt.datetime(2026, 10, 25, 9, 0),
    ]
    assert [cell.number_format for cell in cells] == [
        "yyyy-mm-dd",
        "yyyy-mm-dd h:mm:ss",
        "yyyy-mm-dd",
        "yyyy-mm-dd h:mm:ss",
    ]
    assert back["Keep"]["A1"].value == "keep me"


def test_timezone_aware_datetime_is_rejected(tmp_path: Path) -> None:
    path = tmp_path / "tz.xlsx"
    _make_workbook(path)

    wb = wolfxl.load_workbook(path, modify=True)
    wb["Here"]["A2"] = dt.datetime(2026, 1, 1, tzinfo=dt.timezone.utc)
    with pytest.raises(TypeError, match="timezones"):
        wb.save(path)
    wb.close()


def _make_styled_workbook(path: Path) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Here"
    cell = ws["A1"]
    cell.value = "placeholder"
    cell.font = Font(name="Arial", bold=True, color="FFFF0000")
    cell.fill = PatternFill(fill_type="solid", fgColor="FFFFFF00")
    cell.border = Border(
        left=Side(style="thin", color="FF000000"),
        top=Side(style="thin", color="FF000000"),
    )
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.protection = Protection(locked=False, hidden=True)
    wb.save(path)


def _assert_styled(path: Path, number_format: str) -> None:
    back = openpyxl.load_workbook(path)
    cell = back["Here"]["A1"]
    assert cell.number_format == number_format
    assert cell.font.name == "Arial"
    assert cell.font.bold is True
    assert cell.font.color.rgb == "FFFF0000"
    assert cell.fill.fill_type == "solid"
    assert cell.fill.fgColor.rgb == "FFFFFF00"
    assert cell.border.left.style == "thin"
    assert cell.border.top.style == "thin"
    assert cell.alignment.horizontal == "center"
    assert cell.alignment.vertical == "center"
    assert cell.protection.locked is False
    assert cell.protection.hidden is True


def test_modified_date_write_preserves_cell_styles(tmp_path: Path) -> None:
    path = tmp_path / "styled-dates.xlsx"
    _make_styled_workbook(path)

    wb = wolfxl.load_workbook(path, modify=True)
    wb["Here"]["A1"] = dt.date(2026, 12, 17)
    wb.save(path)
    wb.close()

    _assert_styled(path, "yyyy-mm-dd")


def test_modified_number_format_edit_preserves_cell_styles(tmp_path: Path) -> None:
    path = tmp_path / "styled-format.xlsx"
    _make_styled_workbook(path)

    wb = wolfxl.load_workbook(path, modify=True)
    wb["Here"]["A1"].number_format = "0.00"
    wb.save(path)
    wb.close()

    _assert_styled(path, "0.00")


def test_modified_date_write_keeps_unfilled_cell_unfilled(tmp_path: Path) -> None:
    from openpyxl.styles import Border, Side

    path = tmp_path / "unfilled-date.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Here"
    ws["A1"] = "placeholder"
    ws["A1"].border = Border(left=Side(style="thin"), bottom=Side(style="thin"))
    wb.save(path)

    wb = wolfxl.load_workbook(path, modify=True)
    wb["Here"]["A1"] = dt.date(2026, 12, 17)
    wb.save(path)
    wb.close()

    back = openpyxl.load_workbook(path)
    cell = back["Here"]["A1"]
    assert cell.number_format == "yyyy-mm-dd"
    assert cell.fill.fill_type is None
    assert cell.border.left.style == "thin"
    assert cell.border.bottom.style == "thin"
