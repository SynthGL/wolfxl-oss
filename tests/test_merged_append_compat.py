"""Compat tests: merged ranges vs buffered writes, MergedCell styles, append rows."""

from __future__ import annotations

from copy import copy
from pathlib import Path

import openpyxl

from wolfxl import Workbook, load_workbook
from wolfxl.cell import MergedCell
from wolfxl.styles import Font, PatternFill


def test_append_then_merge_then_cell_access_matches_openpyxl(tmp_path: Path) -> None:
    """Appending before merging must not crash when the buffer materialises."""
    wb = Workbook()
    ws = wb.active
    ws.append(["h1a", "h1b", "h1c", "h1d"])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    cell = ws.cell(row=2, column=1)
    assert cell.value is None
    assert isinstance(ws.cell(row=1, column=2), MergedCell)

    out = tmp_path / "append_then_merge.xlsx"
    wb.save(str(out))

    check = openpyxl.load_workbook(out)
    assert check.active["A1"].value == "h1a"
    assert str(next(iter(check.active.merged_cells.ranges))) == "A1:D1"
    check.close()


def test_append_then_merge_then_iterate_merged_cells(tmp_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.append(["h1a", "h1b", "h1c"])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
    ranges = list(ws.merged_cells)
    assert [str(r) for r in ranges] == ["A1:C1"]


def test_write_rows_then_merge_then_cell_access(tmp_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.write_rows([["h1a", "h1b", "h1c"]], start_row=1, start_col=1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
    assert ws.cell(row=2, column=1).value is None
    out = tmp_path / "write_rows_then_merge.xlsx"
    wb.save(str(out))
    check = openpyxl.load_workbook(out)
    assert check.active["A1"].value == "h1a"
    check.close()


def test_merged_cell_style_assignment_allowed_and_reads_back(tmp_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.append(["a", "b", "c"])
    ws.cell(row=1, column=1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)

    cell = ws.cell(row=1, column=2)
    assert isinstance(cell, MergedCell)
    cell.font = Font(bold=True, color="FF00B050")
    cell.fill = PatternFill("solid", fgColor="FFFF0000")

    again = ws.cell(row=1, column=2)
    assert again.font.bold is True
    assert again.fill.patternType == "solid"

    out = tmp_path / "merged_style.xlsx"
    wb.save(str(out))
    check = openpyxl.load_workbook(out)
    assert str(next(iter(check.active.merged_cells.ranges))) == "A1:C1"
    check.close()


def test_merged_cell_parentless_style_assignment_noop() -> None:
    cell = MergedCell(parent=None, row=1, column=2)
    cell.font = Font(bold=True)
    cell.fill = PatternFill()
    cell.border = None
    cell.alignment = None
    cell.protection = None
    cell.number_format = "0.00"
    cell.style = "Normal"
    assert cell.value is None


def test_modify_mode_new_sheet_append_starts_at_row_1(tmp_path: Path) -> None:
    base = tmp_path / "base.xlsx"
    Workbook().save(str(base))
    wb = load_workbook(base)
    ws = wb.create_sheet("T")
    ws.append(["h1"])
    ws.append(["h2"])
    out = tmp_path / "modified.xlsx"
    wb.save(str(out))

    check = openpyxl.load_workbook(out)
    assert [check["T"].cell(r, 1).value for r in range(1, 3)] == ["h1", "h2"]
    check.close()


def test_modify_mode_delete_rows_then_append_starts_at_row_1(tmp_path: Path) -> None:
    base = tmp_path / "base.xlsx"
    wb0 = Workbook()
    ws0 = wb0.active
    for value in ("a", "b", "c"):
        ws0.append([value])
    wb0.save(str(base))

    wb = load_workbook(base)
    ws = wb.active
    ws.delete_rows(1, 3)
    ws.append(["x1"])
    ws.append(["x2"])
    out = tmp_path / "modified.xlsx"
    wb.save(str(out))

    check = openpyxl.load_workbook(out)
    assert [check.active.cell(r, 1).value for r in range(1, 3)] == ["x1", "x2"]
    check.close()


def test_modify_mode_format_patch_accepts_float_font_size(tmp_path: Path) -> None:
    base = tmp_path / "base.xlsx"
    wb0 = Workbook()
    ws0 = wb0.active
    ws0["A1"] = "style"
    ws0["A1"].font = Font(name="等线", size=11)
    wb0.save(str(base))

    wb = load_workbook(base)
    ws = wb.active
    ws["A2"] = "added"
    ws["A2"].font = copy(ws["A1"].font)
    out = tmp_path / "modified.xlsx"
    wb.save(str(out))

    check = openpyxl.load_workbook(out)
    assert check.active["A2"].value == "added"
    assert check.active["A2"].font.sz == 11
    check.close()


def test_modify_mode_format_patch_keeps_fractional_font_size(tmp_path: Path) -> None:
    base = tmp_path / "base.xlsx"
    wb0 = Workbook()
    wb0.active["A1"] = "style"
    wb0.save(str(base))

    wb = load_workbook(base)
    ws = wb.active
    ws["A2"] = "half point"
    ws["A2"].font = Font(name="Calibri", size=10.5)
    out = tmp_path / "modified.xlsx"
    wb.save(str(out))

    check = openpyxl.load_workbook(out)
    assert check.active["A2"].font.sz == 10.5
    check.close()
