"""Editing one part of a cell's style in modify mode keeps the other parts.

The source cells use formatting WolfXL's style objects do not carry in full
(theme colors, pattern fills, double underlines, shrink to fit), so a save that
rewrote an untouched part from those objects would change it.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.styles.colors import Color

import wolfxl
import wolfxl.styles as wxs

PARTS = ("font", "fill", "border", "alignment", "protection", "number_format")

EDITS = {
    "font": wxs.Font(name="Arial", size=9, bold=True),
    "fill": wxs.PatternFill(fill_type="solid", fgColor="FF00FF00"),
    "border": wxs.Border(top=wxs.Side(style="thick")),
    "alignment": wxs.Alignment(horizontal="left"),
    "protection": wxs.Protection(locked=True, hidden=False),
    "number_format": "0.0000",
}
CLEARED = {
    "font": wxs.Font(),
    "fill": wxs.PatternFill(),
    "border": wxs.Border(),
    "alignment": wxs.Alignment(),
    "number_format": None,
}


def _style(cell: object) -> None:
    cell.font = Font(name="Georgia", size=13, italic=True, underline="double", color=Color(theme=4))
    cell.fill = PatternFill("lightGrid", fgColor=Color(theme=5, tint=0.4), bgColor="FFFFEE00")
    cell.border = Border(left=Side(style="double", color=Color(theme=6)), bottom=Side(style="hair"))
    cell.alignment = Alignment(horizontal="right", vertical="top", shrink_to_fit=True, indent=2)
    cell.protection = Protection(locked=False, hidden=True)
    cell.number_format = '#,##0.0_);[Red]"("#,##0.0")"'


@pytest.fixture
def book(tmp_path: Path) -> Path:
    path = tmp_path / "book.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for row in range(1, 5):
        ws.cell(row, 1, row * 1.5)
        _style(ws.cell(row, 1))
        ws.cell(row, 2, row)
    wb.save(path)
    return path


def _parts(path: Path, ref: str = "A1") -> dict[str, object]:
    cell = openpyxl.load_workbook(path)["S"][ref]
    return {part: repr(getattr(cell, part)) for part in PARTS}


def _edit(path: Path, change) -> None:
    wb = wolfxl.load_workbook(path, modify=True)
    change(wb["S"])
    wb.save(path)
    wb.close()


def _changed(before: dict, after: dict) -> set[str]:
    return {part for part in PARTS if before[part] != after[part]}


@pytest.mark.parametrize("part", PARTS)
def test_editing_one_part_keeps_the_others(book: Path, part: str) -> None:
    before = _parts(book)
    _edit(book, lambda ws: setattr(ws["A1"], part, EDITS[part]))
    assert _changed(before, _parts(book)) == {part}
    assert _parts(book, "A2") == before


@pytest.mark.parametrize("part", PARTS)
def test_reading_the_style_first_does_not_rewrite_it(book: Path, part: str) -> None:
    before = _parts(book)

    def change(ws) -> None:
        for name in PARTS:
            getattr(ws["A1"], name)
        setattr(ws["A1"], part, EDITS[part])

    _edit(book, change)
    assert _changed(before, _parts(book)) == {part}


@pytest.mark.parametrize("part", CLEARED)
def test_assigning_an_empty_part_clears_only_that_part(book: Path, part: str) -> None:
    before = _parts(book)
    default = _parts(book, "B1")
    _edit(book, lambda ws: setattr(ws["A1"], part, CLEARED[part]))
    after = _parts(book)
    assert _changed(before, after) == {part}
    if part not in ("font", "border"):
        assert after[part] == default[part]
    cell = openpyxl.load_workbook(book)["S"]["A1"]
    assert not cell.font.i or part != "font"
    assert cell.border.left.style is None or part != "border"


def test_writing_a_date_changes_only_the_number_format(book: Path) -> None:
    before = _parts(book)
    _edit(book, lambda ws: setattr(ws["A1"], "value", dt.date(2026, 12, 17)))
    assert _changed(before, _parts(book)) == {"number_format"}


def test_value_and_format_edits_combine(book: Path) -> None:
    before = _parts(book)

    def change(ws) -> None:
        ws["A1"] = 42
        ws["A1"].number_format = "0.00"
        ws["A1"].fill = EDITS["fill"]

    _edit(book, change)
    assert _changed(before, _parts(book)) == {"number_format", "fill"}
    assert openpyxl.load_workbook(book)["S"]["A1"].value == 42


def test_format_edits_around_a_row_insert_follow_the_cell(book: Path) -> None:
    before = _parts(book, "A2")

    def change(ws) -> None:
        ws["A2"].number_format = "0.00"
        ws.insert_rows(2)
        ws["A3"].fill = EDITS["fill"]

    _edit(book, change)
    after = _parts(book, "A3")
    assert _changed(before, after) == {"number_format", "fill"}
    assert after["number_format"] == repr("0.00")
    assert _parts(book, "A4") == before


def test_second_save_keeps_the_first_edit(book: Path) -> None:
    before = _parts(book)
    _edit(book, lambda ws: setattr(ws["A1"], "number_format", "0.00"))
    _edit(book, lambda ws: setattr(ws["A1"], "alignment", EDITS["alignment"]))
    after = _parts(book)
    assert _changed(before, after) == {"number_format", "alignment"}
    assert after["number_format"] == repr("0.00")


def test_new_cell_starts_from_its_row_or_column_style(tmp_path: Path) -> None:
    path = tmp_path / "book.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = 1
    ws.row_dimensions[5].font = Font(bold=True)
    ws.column_dimensions["D"].font = Font(italic=True)
    wb.save(path)

    def change(ws) -> None:
        ws["B5"].number_format = "0.00"
        ws["D7"].number_format = "0.00"
        ws["C9"].number_format = "0.00"

    _edit(path, change)
    ws = openpyxl.load_workbook(path)["S"]
    assert ws["B5"].font.b and ws["B5"].number_format == "0.00"
    assert ws["D7"].font.i and ws["D7"].number_format == "0.00"
    assert not ws["C9"].font.b and ws["C9"].number_format == "0.00"


def test_cells_with_the_same_edit_share_one_style(book: Path) -> None:
    def count() -> int:
        styles = zipfile.ZipFile(book).read("xl/styles.xml").decode()
        cell_xfs = re.search(r"<cellXfs.*?</cellXfs>", styles, re.S)
        assert cell_xfs is not None
        return len(re.findall(r"<xf\b", cell_xfs.group()))

    before = count()

    def change(ws) -> None:
        for row in range(1, 5):
            ws.cell(row, 1).number_format = "0.00"

    _edit(book, change)
    assert count() == before + 1


def _rewrite(path: Path, change) -> None:
    """Pass every package part through ``change(name, text)``; ``None`` drops it."""
    with zipfile.ZipFile(path) as source:
        parts = {name: source.read(name).decode() for name in source.namelist()}
    with zipfile.ZipFile(path, "w") as out:
        for name, text in parts.items():
            if (text := change(name, text)) is not None:
                out.writestr(name, text)


@pytest.mark.parametrize("part", PARTS)
def test_edits_work_when_the_stylesheet_uses_a_namespace_prefix(book: Path, part: str) -> None:
    def add_prefix(name: str, text: str) -> str:
        if name != "xl/styles.xml":
            return text
        return re.sub(r"<(/?)(?=\w)", r"<\1x:", text).replace(" xmlns=", " xmlns:x=", 1)

    _rewrite(book, add_prefix)
    before = _parts(book)
    _edit(book, lambda ws: setattr(ws["A1"], part, EDITS[part]))
    assert _changed(before, _parts(book)) == {part}
    if part in CLEARED:
        before = _parts(book, "A2")
        _edit(book, lambda ws: setattr(ws["A2"], part, CLEARED[part]))
        assert _changed(before, _parts(book, "A2")) == {part}


def test_edits_work_when_styles_use_another_prefix_than_their_section(book: Path) -> None:
    def add_prefixes(name: str, text: str) -> str:
        if name != "xl/styles.xml":
            return text
        text = re.sub(r"<(/?)(?=\w)", r"<\1x:", text)
        main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        text = text.replace(" xmlns=", f' xmlns:y="{main}" xmlns:x=', 1)
        return re.sub(r"<(/?)x:xf\b", r"<\1y:xf", text)

    _rewrite(book, add_prefixes)
    before = _parts(book)
    _edit(book, lambda ws: setattr(ws["A1"], "number_format", "0.0000"))
    assert _changed(before, _parts(book)) == {"number_format"}


def test_edits_use_the_stylesheet_the_workbook_points_to(book: Path) -> None:
    def move_stylesheet(old: str, new: str) -> None:
        with zipfile.ZipFile(book) as source:
            parts = {name: source.read(name) for name in source.namelist()}
        parts[f"xl/{new}"] = parts.pop(f"xl/{old}")
        for name in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
            assert parts[name].count(old.encode()) == 1
            parts[name] = parts[name].replace(old.encode(), new.encode())
        with zipfile.ZipFile(book, "w") as out:
            for name, data in parts.items():
                out.writestr(name, data)

    before = _parts(book)
    move_stylesheet("styles.xml", "styles/custom.xml")
    _edit(book, lambda ws: setattr(ws["A1"], "number_format", "0.0000"))
    with zipfile.ZipFile(book) as saved:
        assert "xl/styles.xml" not in saved.namelist()
        assert saved.read("xl/_rels/workbook.xml.rels").count(b"/relationships/styles") == 1
    # openpyxl only reads the conventional name.
    move_stylesheet("styles/custom.xml", "styles.xml")
    assert _changed(before, _parts(book)) == {"number_format"}


def test_edits_ignore_a_vendor_relationship_that_resembles_the_stylesheet(book: Path) -> None:
    vendor = (
        '<Relationship Id="rIdV" Type="https://example.org/relationships/styles"'
        ' Target="vendorStyles.xml"/>'
    )

    def add_vendor(name: str, text: str) -> str:
        if name != "xl/_rels/workbook.xml.rels":
            return text
        return re.sub(r"(<Relationships\b[^>]*>)", rf"\1{vendor}", text)

    _rewrite(book, add_vendor)
    with zipfile.ZipFile(book, "a") as out:
        out.writestr("xl/vendorStyles.xml", "<vendor/>")
    before = _parts(book)
    _edit(book, lambda ws: setattr(ws["A1"], "number_format", "0.0000"))
    assert _changed(before, _parts(book)) == {"number_format"}
    with zipfile.ZipFile(book) as saved:
        assert saved.read("xl/vendorStyles.xml") == b"<vendor/>"


@pytest.mark.parametrize("value", [None, "0.0000"])
def test_edit_adds_a_stylesheet_when_the_workbook_has_none(tmp_path: Path, value) -> None:
    path = tmp_path / "plain.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "S"
    wb.active["A1"] = 1
    wb.save(path)

    def drop_styles(name: str, text: str) -> str | None:
        if name == "xl/styles.xml":
            return None
        return re.sub(r"<(Override|Relationship)\b[^>]*styles\.xml[^>]*/>", "", text)

    _rewrite(path, drop_styles)
    for _ in range(2):
        _edit(path, lambda ws: setattr(ws["A1"], "number_format", value))
        assert openpyxl.load_workbook(path)["S"]["A1"].number_format == (value or "General")
    names = zipfile.ZipFile(path).namelist()
    assert names.count("xl/styles.xml") == 1


def test_out_of_range_style_does_not_pick_up_another_cells_edit(tmp_path: Path) -> None:
    path = tmp_path / "bad-index.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "S"
    wb.active["A1"] = wb.active["A2"] = 1
    wb.save(path)
    _rewrite(path, lambda _name, text: text.replace('<c r="A2"', '<c r="A2" s="1"'))

    def change(ws) -> None:
        ws["A1"].protection = wxs.Protection(locked=False)
        ws["A2"].font = wxs.Font(bold=True)

    _edit(path, change)
    ws = openpyxl.load_workbook(path)["S"]
    assert ws["A1"].protection.locked is False
    assert ws["A2"].protection.locked is True
    assert ws["A2"].font.b


@pytest.mark.parametrize("color", ["000000", "FF000000"])
def test_black_fill_is_kept(book: Path, color: str) -> None:
    fill = wxs.PatternFill(fill_type="solid", fgColor=wxs.Color(rgb=color))
    _edit(book, lambda ws: setattr(ws["A1"], "fill", fill))
    saved = openpyxl.load_workbook(book)["S"]["A1"].fill
    assert (saved.fill_type, saved.fgColor.rgb[-6:]) == ("solid", "000000")

    new = wolfxl.Workbook()
    new.active["A1"].fill = fill
    new.save(book)
    saved = openpyxl.load_workbook(book).active["A1"].fill
    assert (saved.fill_type, saved.fgColor.rgb[-6:]) == ("solid", "000000")


def test_named_style_replaces_formatting_read_or_set_before_it(book: Path) -> None:
    def change(ws) -> None:
        assert ws["A1"].font.i
        ws["A1"].protection = wxs.Protection(locked=False)
        ws["A1"].style = "Normal"
        ws["A1"].number_format = "0.0000"

    _edit(book, change)
    cell = openpyxl.load_workbook(book)["S"]["A1"]
    assert not cell.font.i
    assert cell.protection.locked is True
    assert cell.fill.fill_type is None
    assert cell.number_format == "0.0000"


@pytest.mark.parametrize("first", [None, "General"])
def test_named_style_drops_the_old_number_format(book: Path, first: str | None) -> None:
    def change(ws) -> None:
        for name in ("A1", "A2"):
            if first:
                ws[name].number_format = first
            ws[name].style = "Normal"
        assert ws["A1"].number_format == "General"
        ws["A2"].value = dt.date(2026, 1, 2)

    _edit(book, lambda ws: setattr(ws["A1"], "number_format", "hh:mm:ss"))
    _edit(book, lambda ws: setattr(ws["A2"], "number_format", "hh:mm:ss"))
    _edit(book, change)
    ws = openpyxl.load_workbook(book)["S"]
    assert ws["A1"].number_format == "General"
    assert ws["A2"].number_format == "yyyy-mm-dd"


def test_copied_style_replaces_the_whole_target_style(book: Path) -> None:
    from copy import copy

    def change(ws) -> None:
        ws["B1"].fill = EDITS["fill"]
        ws["A1"]._style = copy(ws["B1"]._style)

    _edit(book, change)
    cell = openpyxl.load_workbook(book)["S"]["A1"]
    assert cell.fill.fgColor.rgb == "FF00FF00"
    assert cell.number_format == "General"
    assert cell.border.left.style is None
    assert not cell.font.i
