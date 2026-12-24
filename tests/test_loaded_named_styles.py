"""Named cell styles on a workbook opened with ``load_workbook``."""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from copy import copy
from pathlib import Path

import openpyxl
import pytest
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    NamedStyle,
    PatternFill,
    Protection,
    Side,
)
from openpyxl.styles.colors import Color

import wolfxl
import wolfxl.styles as wxs

MODES = pytest.mark.parametrize("modify", [False, True], ids=["default", "modify"])


@pytest.fixture
def book(tmp_path: Path) -> Path:
    """A1 is plain, A2 uses the style "House", A3 has formatting of its own."""
    path = tmp_path / "book.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    house = NamedStyle(
        name="House",
        font=Font(name="Georgia", size=13, underline="double", color=Color(theme=4)),
        fill=PatternFill("lightGrid", fgColor=Color(theme=5, tint=0.4)),
        border=Border(left=Side(style="double", color=Color(theme=6))),
        alignment=Alignment(horizontal="right", shrink_to_fit=True),
        protection=Protection(locked=False),
        number_format="0.000",
    )
    wb.add_named_style(house)
    ws["A1"], ws["A2"], ws["A3"] = 1, 2, 3
    ws["A2"].style = "House"
    ws["A3"].font = Font(italic=True)
    ws["A3"].number_format = "h:mm"
    wb.save(path)
    return path


def _look(cell: object) -> list[str]:
    # openpyxl style proxies never compare equal, so compare what they print.
    parts = (
        cell.font,
        cell.fill,
        cell.border,
        cell.alignment,
        cell.protection,
        cell.number_format,
    )
    return [repr(part) for part in parts]


def _mine() -> wxs.NamedStyle:
    return wxs.NamedStyle(
        name="R&D <mine>",
        font=wxs.Font(name="Arial", size=9, bold=True),
        fill=wxs.PatternFill(fill_type="solid", fgColor="FF00FF00"),
        border=wxs.Border(top=wxs.Side(style="thick")),
        alignment=wxs.Alignment(horizontal="center"),
        number_format="0.00",
    )


@MODES
def test_new_style_is_applied_and_saved(book: Path, tmp_path: Path, modify: bool) -> None:
    out = tmp_path / "out.xlsx"
    wb = wolfxl.load_workbook(book, modify=modify)
    wb.add_named_style(_mine())
    assert wb.named_styles == ["Normal", "House", "R&D <mine>"]
    for ref in ("A1", "A3"):
        wb.active[ref].style = "R&D <mine>"
    wb.save(out)

    saved = openpyxl.load_workbook(out)
    assert saved.named_styles == ["Normal", "House", "R&D <mine>"]
    for ref in ("A1", "A3"):
        cell = saved.active[ref]
        assert cell.style == "R&D <mine>"
        assert (cell.font.name, cell.font.b, cell.font.i) == ("Arial", True, False)
        assert cell.fill.fgColor.rgb == "FF00FF00"
        assert cell.border.top.style == "thick"
        assert cell.alignment.horizontal == "center"
        assert cell.number_format == "0.00"
    assert _look(saved.active["A2"]) == _look(openpyxl.load_workbook(book).active["A2"])
    assert wolfxl.load_workbook(out).active["A1"].style == "R&D <mine>"


@MODES
def test_style_from_the_file_is_copied_exactly(book: Path, tmp_path: Path, modify: bool) -> None:
    out = tmp_path / "out.xlsx"
    wb = wolfxl.load_workbook(book, modify=modify)
    wb.active["A3"].style = "House"
    wb.save(out)

    ws = openpyxl.load_workbook(out).active
    assert ws["A3"].style == "House"
    assert _look(ws["A3"]) == _look(ws["A2"])


@MODES
def test_edits_after_the_style_win(book: Path, tmp_path: Path, modify: bool) -> None:
    out = tmp_path / "out.xlsx"
    ws = wolfxl.load_workbook(book, modify=modify).active
    ws["A1"].style = "House"
    ws["A1"].font = wxs.Font(name="Arial", bold=True)
    ws["A3"].style = "House"
    ws["A3"].fill = wxs.PatternFill()
    ws._workbook.save(out)

    ws = openpyxl.load_workbook(out).active
    house = _look(ws["A2"])
    assert ws["A1"].style == ws["A3"].style == "House"
    assert (ws["A1"].font.name, ws["A1"].font.b) == ("Arial", True)
    assert _look(ws["A1"])[1:] == house[1:]
    assert ws["A3"].fill.fill_type is None
    assert _look(ws["A3"])[2:] == house[2:]


def test_copied_style_keeps_an_override(book: Path, tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    wb = wolfxl.load_workbook(book, modify=True)
    ws = wb.active
    ws["A1"].style = "House"
    ws["A1"].fill = wxs.PatternFill(fill_type="solid", fgColor="FF00FF00")
    ws["A3"]._style = copy(ws["A1"]._style)
    wb.save(out)

    saved = openpyxl.load_workbook(out).active["A3"]
    assert saved.style == "House"
    assert saved.fill.fgColor.rgb == "FF00FF00"
    assert saved.font.name == "Georgia"


@pytest.mark.parametrize("underline", ["single", "double", "singleAccounting"])
def test_font_name_and_underline_survive(book: Path, tmp_path: Path, underline: str) -> None:
    out = tmp_path / "out.xlsx"
    font = wxs.Font(name='A&B "<C>"', underline=underline)
    wb = wolfxl.load_workbook(book, modify=True)
    wb.add_named_style(wxs.NamedStyle(name="Mine", font=font))
    wb.active["A1"].style = "Mine"
    wb.active["A3"].font = font
    wb.save(out)

    ws = openpyxl.load_workbook(out).active
    for ref in ("A1", "A3"):
        assert (ws[ref].font.name, ws[ref].font.u) == ('A&B "<C>"', underline)


@MODES
def test_normal_then_a_date_uses_a_date_format(book: Path, tmp_path: Path, modify: bool) -> None:
    out = tmp_path / "out.xlsx"
    wb = wolfxl.load_workbook(book, modify=modify)
    cell = wb.active["A3"]
    assert cell.number_format == "h:mm"
    cell.style = "Normal"
    cell.value = dt.date(2026, 1, 2)
    wb.save(out)

    saved = openpyxl.load_workbook(out).active["A3"]
    assert saved.style == "Normal"
    assert saved.number_format == "yyyy-mm-dd"
    assert not saved.font.i


def test_unused_new_style_is_saved_once(book: Path) -> None:
    wb = wolfxl.load_workbook(book, modify=True)
    wb.add_named_style(_mine())
    wb.save(book)
    wb.active["A1"].style = "R&D <mine>"
    wb.save(book)

    saved = openpyxl.load_workbook(book)
    assert saved.named_styles == ["Normal", "House", "R&D <mine>"]
    assert saved.active["A1"].style == "R&D <mine>"
    assert saved.active["A1"].font.b


_FULL_PARTS = {
    "pattern-fill": lambda s, color: (
        "fill",
        s.PatternFill("lightGrid", fgColor=color(theme=5, tint=0.4), bgColor=color(indexed=10)),
    ),
    "automatic-fill": lambda s, color: ("fill", s.PatternFill("gray125")),
    "gradient-fill": lambda s, color: (
        "fill",
        s.GradientFill(degree=45, stop=(color(theme=4), color(rgb="FF0000FF"))),
    ),
    "font": lambda s, color: (
        "font",
        s.Font(
            name="A&B",
            size=10.5,
            charset=238,
            family=10,
            outline=True,
            shadow=True,
            condense=True,
            extend=True,
            vertAlign="superscript",
            scheme="minor",
            color=color(theme=4, tint=-0.25),
        ),
    ),
    "border": lambda s, color: (
        "border",
        s.Border(
            left=s.Side("thin", color=color(theme=6, tint=0.5)),
            right=s.Side(),
            top=s.Side(),
            bottom=s.Side(),
            diagonal=s.Side("dashed", color=color(indexed=12)),
            diagonalUp=True,
            outline=False,
        ),
    ),
    "shrink": lambda s, color: ("alignment", s.Alignment(shrink_to_fit=True)),
    "text-direction": lambda s, color: (
        "alignment",
        s.Alignment(horizontal="distributed", readingOrder=2, justifyLastLine=True),
    ),
}


@pytest.mark.parametrize("build", _FULL_PARTS.values(), ids=_FULL_PARTS)
def test_every_property_of_a_part_survives(book: Path, tmp_path: Path, build: object) -> None:
    out, expected = tmp_path / "out.xlsx", tmp_path / "expected.xlsx"
    part, value = build(wxs, wxs.Color)
    wb = wolfxl.load_workbook(book, modify=True)
    wb.add_named_style(wxs.NamedStyle(name="Mine", **{part: value}))
    ws = wb.active
    ws["A1"].style = "Mine"
    ws["A2"].style = "House"
    setattr(ws["A2"], part, value)
    setattr(ws["A3"], part, value)
    wb.save(out)
    reference = openpyxl.Workbook()
    setattr(reference.active["A1"], *build(openpyxl.styles, Color))
    reference.save(expected)

    want = repr(getattr(openpyxl.load_workbook(expected).active["A1"], part))
    saved = openpyxl.load_workbook(out).active
    for coord in ("A1", "A2", "A3"):
        assert repr(getattr(saved[coord], part)) == want, coord


@MODES
def test_style_changed_after_a_save_over_the_source(book: Path, modify: bool) -> None:
    def style_tables() -> list[int]:
        with zipfile.ZipFile(book) as package:
            xml = package.read("xl/styles.xml").decode()
        return [xml.count(tag) for tag in ("<font>", "<fill>", "<cellStyle ")]

    wb = wolfxl.load_workbook(book, modify=modify)
    style = _mine()
    wb.add_named_style(style)
    wb.active["A1"].style = style.name
    wb.save(book)
    before = style_tables()
    wb.save(book)
    assert style_tables() == before

    style.font = wxs.Font(name="Courier", italic=True)
    wb.active["A3"].style = style.name
    wb.save(book)
    saved = openpyxl.load_workbook(book)
    assert saved.named_styles == ["Normal", "House", style.name]
    assert (saved.active["A3"].font.name, saved.active["A3"].font.i) == ("Courier", True)
    assert saved.active["A3"].number_format == "0.00"
    assert saved.active["A1"].font.name == "Arial"


@MODES
def test_unknown_and_duplicate_names_are_rejected(book: Path, modify: bool) -> None:
    wb = wolfxl.load_workbook(book, modify=modify)
    with pytest.raises(ValueError, match="not registered"):
        wb.active["A1"].style = "Nope"
    assert wb.active["A1"].style is None
    with pytest.raises(ValueError, match="exists already"):
        wb.add_named_style(wxs.NamedStyle(name="House"))


@pytest.mark.parametrize("prefix", ["", "x:"], ids=["plain", "prefixed"])
def test_style_tables_are_created_when_missing(book: Path, tmp_path: Path, prefix: str) -> None:
    source, out = tmp_path / "bare.xlsx", tmp_path / "out.xlsx"
    with zipfile.ZipFile(book) as old, zipfile.ZipFile(source, "w") as new:
        for name in old.namelist():
            data = old.read(name)
            if name == "xl/styles.xml":
                xml = data.decode()
                for table in ("cellStyleXfs", "cellStyles"):
                    xml = re.sub(rf"<{table}.*?</{table}>", "", xml, flags=re.S)
                if prefix:
                    xml = re.sub(r"<(/?)(?=\w)", rf"<\1{prefix}", xml)
                    xml = xml.replace("xmlns=", "xmlns:x=")
                data = xml.encode()
            new.writestr(name, data)
    wb = wolfxl.load_workbook(source, modify=True)
    wb.add_named_style(_mine())
    wb.active["A1"].style = "R&D <mine>"
    wb.save(out)

    saved = openpyxl.load_workbook(out)
    assert saved.named_styles == ["Normal", "R&D <mine>"]
    assert saved.active["A1"].style == "R&D <mine>"
    assert saved.active["A1"].font.b
    assert saved.active["A3"].font.i


def test_loading_and_saving_adds_no_styles(book: Path, tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    wolfxl.load_workbook(book, modify=True).save(out)
    with zipfile.ZipFile(book) as before, zipfile.ZipFile(out) as after:
        assert before.read("xl/styles.xml") == after.read("xl/styles.xml")
