"""Regression tests for the cached merged-range index."""

from __future__ import annotations

import pytest

from wolfxl import Workbook
from wolfxl.cell import MergedCell
from wolfxl.worksheet.merge import MergeCells


def test_merge_and_unmerge_update_cached_index() -> None:
    wb = Workbook()
    ws = wb.active
    ws.merge_cells("A1:B2")
    ws.merge_cells("C1:D2")

    assert isinstance(ws["B1"], MergedCell)
    assert isinstance(ws["D2"], MergedCell)
    assert ws._is_merged_subordinate(1, 2) is True

    ws.unmerge_cells("A1:B2")

    assert not isinstance(ws["B1"], MergedCell)
    assert isinstance(ws["D2"], MergedCell)
    assert ws._is_merged_subordinate(1, 2) is False


def test_merged_cells_collection_mutations_update_cached_index() -> None:
    wb = Workbook()
    ws = wb.active
    ws.merge_cells("A1:B2")
    assert ws._is_merged_subordinate(1, 2) is True

    # openpyxl's ``merged_cells.add`` records the range without creating
    # MergedCell objects, so only the index (not ``ws[...]``) is checked.
    ws.merged_cells.add("C1:D2")
    assert ws._is_merged_subordinate(2, 4) is True

    ws.merged_cells.remove("A1:B2")
    assert ws._is_merged_subordinate(1, 2) is False
    assert ws._is_merged_subordinate(2, 4) is True


def test_merge_cells_container_mutations_update_cached_index() -> None:
    wb = Workbook()
    ws = wb.active
    ws.merge_cells("A1:B2")
    assert isinstance(ws["B1"], MergedCell)

    merges = MergeCells(ws)
    merges.append("C1:D2")
    assert isinstance(ws["D2"], MergedCell)

    merges.remove("C1:D2")
    assert not isinstance(ws["D2"], MergedCell)
    assert isinstance(ws["B1"], MergedCell)


def test_cached_index_avoids_rebuilding_merge_refs(monkeypatch: pytest.MonkeyPatch) -> None:
    wb = Workbook()
    ws = wb.active
    ws.merge_cells("A1:B2")
    assert isinstance(ws["B1"], MergedCell)

    def fail_refs(_ws: object) -> set[str]:
        raise AssertionError("cached index must not rebuild merge refs")

    monkeypatch.setattr(
        "wolfxl._worksheet_collections._loaded_merged_range_refs", fail_refs
    )

    assert isinstance(ws["B2"], MergedCell)
    assert not isinstance(ws["C1"], MergedCell)
