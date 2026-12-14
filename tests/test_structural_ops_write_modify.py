"""Regression tests: writes and structural ops in modify mode.

Guards the bug where writes issued after ``delete_rows`` / ``insert_rows`` /
``move_range`` were lost on save (cell patches ran before structural ops on
the Rust side and Python-side cells kept pre-shift coordinates).
"""
from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

import wolfxl


@pytest.fixture(autouse=True)
def _force_test_epoch(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("WOLFXL_TEST_EPOCH", "0")


def _build(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for row in range(1, 6):
        ws.cell(row=row, column=1, value=f"A{row}")
        ws.cell(row=row, column=2, value=f"B{row}")
        ws.cell(row=row, column=3, value=f"C{row}")
    ws["D2"] = 42
    wb.save(path)


def _grid(ws) -> dict[str, object]:
    return {
        cell.coordinate: cell.value
        for row in ws.iter_rows()
        for cell in row
        if cell.value is not None
    }


def _edited_grid(edit) -> dict[str, object]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for row in range(1, 6):
        ws.cell(row=row, column=1, value=f"A{row}")
        ws.cell(row=row, column=2, value=f"B{row}")
        ws.cell(row=row, column=3, value=f"C{row}")
    ws["D2"] = 42
    edit(ws)
    return _grid(ws)


def _wolfxl_run(path: Path, edit) -> dict[str, object]:
    wb = wolfxl.load_workbook(path, modify=True)
    edit(wb["Sheet1"])
    wb.save(path)
    wb.close()
    ws = openpyxl.load_workbook(path)["Sheet1"]
    return _grid(ws)


def test_delete_rows_then_writes_persist(tmp_path: Path) -> None:
    def edit(ws):
        ws.delete_rows(1)
        ws["B1"] = "WRITE_AT_ROW1"
        ws["B3"] = "WRITE_AT_ROW3"
        ws.cell(row=4, column=2).value = "WRITE_AT_ROW4"

    expected = _edited_grid(edit)
    path = tmp_path / "case.xlsx"
    _build(path)
    got = _wolfxl_run(path, edit)
    assert got == expected
    assert got["B1"] == "WRITE_AT_ROW1"
    assert got["B3"] == "WRITE_AT_ROW3"
    assert got["B4"] == "WRITE_AT_ROW4"


def test_insert_rows_then_writes_persist(tmp_path: Path) -> None:
    def edit(ws):
        ws.insert_rows(2, 2)
        ws["A2"] = "NEW1"
        ws["C3"] = "NEW2"
        ws["A1"] = "TOP"

    expected = _edited_grid(edit)
    path = tmp_path / "case.xlsx"
    _build(path)
    got = _wolfxl_run(path, edit)
    assert got == expected


def test_delete_cols_then_writes_persist(tmp_path: Path) -> None:
    def edit(ws):
        ws.delete_cols(1)
        ws["A1"] = "NEW_A1"
        ws["C5"] = "NEW_C5"

    expected = _edited_grid(edit)
    path = tmp_path / "case.xlsx"
    _build(path)
    got = _wolfxl_run(path, edit)
    assert got == expected


def test_insert_cols_then_writes_persist(tmp_path: Path) -> None:
    def edit(ws):
        ws.insert_cols(2)
        ws["B1"] = "NEW_B1"
        ws["D4"] = "NEW_D4"

    expected = _edited_grid(edit)
    path = tmp_path / "case.xlsx"
    _build(path)
    got = _wolfxl_run(path, edit)
    assert got == expected


def test_write_then_delete_rows_then_write_aliases_correctly(tmp_path: Path) -> None:
    def edit(ws):
        ws["B5"] = "BEFORE"
        ws.delete_rows(1)
        ws["B4"] = "AFTER"
        ws["A1"] = "REPLACED"

    expected = _edited_grid(edit)
    path = tmp_path / "case.xlsx"
    _build(path)
    got = _wolfxl_run(path, edit)
    assert got == expected


def test_mixed_shift_and_move_compose_in_call_order(tmp_path: Path) -> None:
    def edit(ws):
        ws.delete_rows(1)
        ws.move_range("B2:C3", rows=1, cols=0)
        ws["B1"] = "AFTER_MOVE"
        ws.insert_rows(5)
        ws["A5"] = "AT_FIVE"

    expected = _edited_grid(edit)
    path = tmp_path / "case.xlsx"
    _build(path)
    got = _wolfxl_run(path, edit)
    assert got == expected


def test_reads_after_delete_rows_map_view_to_source(tmp_path: Path) -> None:
    path = tmp_path / "case.xlsx"
    _build(path)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb["Sheet1"]
    ws.delete_rows(1)
    assert ws["A1"].value == "A2"
    assert ws["A4"].value == "A5"
    assert ws["A5"].value is None
    assert ws["D1"].value == 42
    wb.close()


def test_reads_after_insert_rows_map_view_to_source(tmp_path: Path) -> None:
    path = tmp_path / "case.xlsx"
    _build(path)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb["Sheet1"]
    ws.insert_rows(1)
    assert ws["A1"].value is None
    assert ws["A2"].value == "A1"
    assert ws["A3"].value == "A2"
    wb.close()


def test_rename_sheet_then_structural_writes(tmp_path: Path) -> None:
    path = tmp_path / "case.xlsx"
    _build(path)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb["Sheet1"]
    ws.title = "Renamed"
    ws.delete_rows(1)
    ws["B1"] = "RENAMED"
    wb.save(path)
    wb.close()
    ws2 = openpyxl.load_workbook(path)["Renamed"]
    assert ws2["A1"].value == "A2"
    assert ws2["B1"].value == "RENAMED"


def test_repeated_saves_do_not_reapply_structural_ops(tmp_path: Path) -> None:
    path = tmp_path / "case.xlsx"
    _build(path)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb["Sheet1"]
    ws.delete_rows(1)
    ws["B1"] = "AFTER_DELETE"
    wb.save(path)
    first = _grid(openpyxl.load_workbook(path)["Sheet1"])
    assert first["A1"] == "A2"
    assert first["B1"] == "AFTER_DELETE"
    wb.save(path)
    wb.save(tmp_path / "copy.xlsx")
    wb.close()
    assert _grid(openpyxl.load_workbook(path)["Sheet1"]) == first
    assert _grid(openpyxl.load_workbook(tmp_path / "copy.xlsx")["Sheet1"]) == first
