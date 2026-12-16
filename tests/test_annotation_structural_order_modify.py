"""Modify-mode annotation edits preserve structural operation call order."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

import openpyxl
import pytest

from wolfxl import load_workbook
from wolfxl.comments import Comment


Operation = Callable[[object], None]
_CASES: tuple[tuple[str, str, str, Operation], ...] = (
    ("insert_rows", "A5", "A6", lambda ws: ws.insert_rows(1)),
    ("delete_rows", "A5", "A4", lambda ws: ws.delete_rows(1)),
    ("insert_cols", "C3", "D3", lambda ws: ws.insert_cols(1)),
    ("delete_cols", "C3", "B3", lambda ws: ws.delete_cols(1)),
    ("move_range", "B2", "D6", lambda ws: ws.move_range("A1:C3", rows=4, cols=2)),
)


def _make_fixture(path: Path, *, existing_comment: bool = False) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for row in range(1, 11):
        for col in range(1, 7):
            ws.cell(row, col, f"{row},{col}")
    if existing_comment:
        ws["F10"].comment = openpyxl.comments.Comment("existing", "author")
    wb.save(path)


def _set_annotation(ws: object, kind: str, coordinate: str, marker: str) -> None:
    cell = ws[coordinate]
    if kind == "hyperlink":
        cell.hyperlink = f"https://example.com/{marker}"
    else:
        cell.comment = Comment(marker, "author")


def _annotation_coordinates(path: Path, kind: str, marker: str) -> list[str]:
    wb = openpyxl.load_workbook(path)
    ws = wb["Sheet1"]
    found: list[str] = []
    for row in ws.iter_rows():
        for cell in row:
            if kind == "hyperlink":
                if cell.hyperlink is not None and cell.hyperlink.target.endswith(marker):
                    found.append(cell.coordinate)
            elif cell.comment is not None and cell.comment.text == marker:
                found.append(cell.coordinate)
    wb.close()
    return found


@pytest.mark.parametrize("kind", ("hyperlink", "comment"))
@pytest.mark.parametrize("case_name,target,before_expected,operation", _CASES)
@pytest.mark.parametrize("set_before", (True, False), ids=("set-before", "set-after"))
def test_annotation_respects_structural_call_order(
    tmp_path: Path,
    kind: str,
    case_name: str,
    target: str,
    before_expected: str,
    operation: Operation,
    set_before: bool,
) -> None:
    src = tmp_path / f"{case_name}-{kind}-src.xlsx"
    out = tmp_path / f"{case_name}-{kind}-out.xlsx"
    _make_fixture(src)

    wb = load_workbook(src, modify=True)
    ws = wb["Sheet1"]
    marker = f"{case_name}-{kind}"
    if set_before:
        _set_annotation(ws, kind, target, marker)
        operation(ws)
    else:
        operation(ws)
        _set_annotation(ws, kind, target, marker)
    wb.save(out)
    wb.close()

    expected = before_expected if set_before else target
    assert _annotation_coordinates(out, kind, marker) == [expected]


@pytest.mark.parametrize("set_before", (True, False), ids=("set-before", "set-after"))
def test_comment_order_with_existing_comments_part(tmp_path: Path, set_before: bool) -> None:
    src = tmp_path / "existing-src.xlsx"
    out = tmp_path / "existing-out.xlsx"
    _make_fixture(src, existing_comment=True)

    wb = load_workbook(src, modify=True)
    ws = wb["Sheet1"]
    if set_before:
        _set_annotation(ws, "comment", "C3", "new")
        ws.insert_rows(1)
    else:
        ws.insert_rows(1)
        _set_annotation(ws, "comment", "C3", "new")
    wb.save(out)
    wb.close()

    assert _annotation_coordinates(out, "comment", "new") == ["C4" if set_before else "C3"]


@pytest.mark.parametrize("kind", ("hyperlink", "comment"))
def test_same_coordinate_on_each_side_of_insert_keeps_both_edits(
    tmp_path: Path,
    kind: str,
) -> None:
    src = tmp_path / f"two-{kind}-src.xlsx"
    out = tmp_path / f"two-{kind}-out.xlsx"
    _make_fixture(src)

    wb = load_workbook(src, modify=True)
    ws = wb["Sheet1"]
    _set_annotation(ws, kind, "A5", "before")
    ws.insert_rows(1)
    _set_annotation(ws, kind, "A5", "after")
    wb.save(out)
    wb.close()

    assert _annotation_coordinates(out, kind, "before") == ["A6"]
    assert _annotation_coordinates(out, kind, "after") == ["A5"]
