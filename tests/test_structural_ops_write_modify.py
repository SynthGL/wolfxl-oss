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


def _seed_column(path: Path, rows: int, cols: int = 1) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in range(1, rows + 1):
        for col in range(1, cols + 1):
            ws.cell(row, col, f"{openpyxl.utils.get_column_letter(col)}{row}")
    wb.save(path)
    return path


def _column(path: Path, rows: int, col: str = "A") -> list[object]:
    ws = openpyxl.load_workbook(path).active
    return [ws[f"{col}{row}"].value for row in range(1, rows + 1)]


def test_formula_written_before_insert_is_shifted(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 6)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    ws["D1"] = "=A5"
    ws.insert_rows(2)
    wb.save(path)
    assert openpyxl.load_workbook(path).active["D1"].value == "=A6"


def test_formula_written_before_delete_of_its_reference(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 6)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    ws["D1"] = "=A5+A6"
    ws.delete_rows(5)
    wb.save(path)
    assert openpyxl.load_workbook(path).active["D1"].value == "=#REF!+A5"


def test_move_range_translates_pending_formula(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 0)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    ws["A1"] = 10
    ws["B1"] = "=A1"
    ws.move_range("A1:B1", rows=1, translate=True)
    assert ws["B2"].value == "=A2"
    wb.save(path)
    assert _column(path, 2, "B") == [None, "=A2"]


def test_sheet_rename_rewrites_pending_formula(tmp_path: Path) -> None:
    path = tmp_path / "case.xlsx"
    source = openpyxl.Workbook()
    source.active.title = "Data"
    source["Data"]["A1"] = 1
    source.create_sheet("Summary")
    source.save(path)
    wb = wolfxl.load_workbook(path, modify=True)
    wb["Summary"]["A1"] = "=Data!A1"
    wb["Data"].title = "Sales"
    wb.save(path)
    assert openpyxl.load_workbook(path)["Summary"]["A1"].value == "=Sales!A1"


def test_hyperlink_set_before_insert_shifts_once(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 3, 2)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    ws["B2"].hyperlink = "https://example.com"
    ws.insert_rows(1)
    wb.save(path)
    saved = openpyxl.load_workbook(path).active
    linked = [cell.coordinate for row in saved.iter_rows() for cell in row if cell.hyperlink]
    assert linked == ["B3"]


def test_in_place_save_then_shift_does_not_reapply_old_patches(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 3)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    ws["A2"] = "edited"
    wb.save(path)
    ws.insert_rows(1)
    wb.save(path)
    assert _column(path, 5) == [None, "A1", "edited", "A3", None]


def test_save_as_then_append_keeps_shifted_rows(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 2)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    ws.insert_rows(1)
    wb.save(tmp_path / "first.xlsx")
    ws.append(["new"])
    wb.save(tmp_path / "second.xlsx")
    assert _column(tmp_path / "second.xlsx", 5) == [None, "A1", "A2", "new", None]


def test_delete_last_row_then_append(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 3)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    ws.delete_rows(3)
    ws.append(["new"])
    wb.save(path)
    assert _column(path, 4) == ["A1", "A2", "new", None]


def test_append_delete_append_leaves_no_gap(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 2)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    ws.append(["x"])
    ws.delete_rows(1)
    ws.append(["y"])
    wb.save(path)
    assert _column(path, 4) == ["A2", "x", "y", None]


def test_move_then_insert_maps_reads_in_call_order(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 1)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    ws.move_range("A1", rows=1)
    ws.insert_rows(2)
    assert [ws["A2"].value, ws["A3"].value, ws.max_row] == [None, "A1", 3]
    ws.append(["new"])
    wb.save(path)
    assert _column(path, 5) == [None, None, "A1", "new", None]


def test_data_only_iter_rows_after_delete_returns_values(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 3)
    wb = wolfxl.load_workbook(path, modify=True, data_only=True)
    ws = wb.active
    ws.delete_rows(1)
    assert list(ws.iter_rows(values_only=True)) == [("A2",), ("A3",)]


def test_new_sheet_iter_cols_reads_pending_writes(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 1)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.create_sheet("T")
    ws["A1"] = "new"
    assert list(ws.iter_cols(values_only=True)) == [("new",)]


def test_merge_moves_with_insert_before_writes(tmp_path: Path) -> None:
    path = tmp_path / "case.xlsx"
    source = openpyxl.Workbook()
    source.active["A1"] = "m"
    source.active.merge_cells("A1:B1")
    source.save(path)
    wb = wolfxl.load_workbook(path, modify=True)
    ws = wb.active
    _ = ws["B1"]
    ws.insert_rows(1)
    ws.write_rows([["keep"]], start_row=1, start_col=2)
    wb.save(path)
    saved = openpyxl.load_workbook(path).active
    assert [saved["B1"].value, saved["A2"].value] == ["keep", "m"]
    assert [str(r) for r in saved.merged_cells.ranges] == ["A2:B2"]


def test_read_only_workbook_rejects_structural_ops(tmp_path: Path) -> None:
    path = _seed_column(tmp_path / "case.xlsx", 2)
    wb = wolfxl.load_workbook(path, read_only=True)
    with pytest.raises(RuntimeError, match="editable workbook"):
        wb.active.insert_rows(1)
