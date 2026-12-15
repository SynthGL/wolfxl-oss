"""Worksheet used-range and dimension helpers."""

from __future__ import annotations

from typing import TYPE_CHECKING

from wolfxl._utils import rowcol_to_a1
from wolfxl._worksheet_pending import pending_writes_bounds

if TYPE_CHECKING:
    from wolfxl._worksheet import Worksheet


def _is_pending_created_sheet(ws: Worksheet) -> bool:
    """True while a sheet exists only as a queued create_sheet operation.

    Such sheets have no part on disk yet, so the Rust reader cannot answer
    dimension/bounds queries for them and would raise ``Unknown sheet``.
    """
    titles = getattr(ws._workbook, "_patcher_pending_created_titles", None)  # noqa: SLF001
    return bool(titles) and ws._title in titles  # noqa: SLF001


def calculate_dimension(ws: Worksheet) -> str:
    """Return the used worksheet range in openpyxl's A1 range form."""
    bounds = read_dimension_bounds(ws)
    if bounds is None:
        return "A1:A1"
    min_row, min_col, max_row, max_col = bounds
    return f"{rowcol_to_a1(min_row, min_col)}:{rowcol_to_a1(max_row, max_col)}"


def read_dimension_bounds(ws: Worksheet) -> tuple[int, int, int, int] | None:
    """Return 1-based ``(min_row, min_col, max_row, max_col)`` bounds."""
    workbook = ws._workbook  # noqa: SLF001
    rust_bounds: tuple[int, int, int, int] | None = None
    if (
        getattr(workbook, "_rust_reader", None) is not None
        and not _is_pending_created_sheet(ws)
    ):
        raw = workbook._rust_reader.read_sheet_bounds(ws._title)  # noqa: SLF001
        if isinstance(raw, tuple) and len(raw) == 4:
            rust_bounds = tuple(int(value) for value in raw)  # type: ignore[assignment]
    if rust_bounds is not None:
        from wolfxl._worksheet_structural import transform_bounds_to_view

        rust_bounds = transform_bounds_to_view(ws, rust_bounds)

    pending = pending_writes_bounds(ws)
    if rust_bounds is None and pending is None:
        return None
    if pending is None:
        return rust_bounds
    if rust_bounds is None:
        return pending
    return (
        min(rust_bounds[0], pending[0]),
        min(rust_bounds[1], pending[1]),
        max(rust_bounds[2], pending[2]),
        max(rust_bounds[3], pending[3]),
    )


def read_dimensions(ws: Worksheet) -> tuple[int, int]:
    """Discover sheet dimensions from the Rust backend in read mode."""
    if ws._dimensions is not None:  # noqa: SLF001
        return ws._dimensions  # noqa: SLF001
    workbook = ws._workbook  # noqa: SLF001
    if getattr(workbook, "_rust_reader", None) is None:
        ws._dimensions = (1, 1)  # noqa: SLF001
        return ws._dimensions  # noqa: SLF001
    if _is_pending_created_sheet(ws):
        # No sheet part on disk yet; report an empty footprint without
        # querying the reader (it would raise ``Unknown sheet``).
        return (0, 0)
    xml_dims = workbook._rust_reader.read_sheet_dimensions(ws._title)  # noqa: SLF001
    if isinstance(xml_dims, tuple) and len(xml_dims) == 2:
        ws._dimensions = (int(xml_dims[0]), int(xml_dims[1]))  # noqa: SLF001
        return ws._dimensions  # noqa: SLF001
    rows = workbook._rust_reader.read_sheet_values(ws._title, None, False)  # noqa: SLF001
    if not rows or not isinstance(rows, list):
        ws._dimensions = (1, 1)  # noqa: SLF001
        return ws._dimensions  # noqa: SLF001
    max_row = len(rows)
    max_col = max((len(row) for row in rows), default=1)
    ws._dimensions = (max_row, max_col)  # noqa: SLF001
    return ws._dimensions  # noqa: SLF001


def _disk_dimensions(ws: Worksheet) -> tuple[int, int]:
    if (
        getattr(ws._workbook, "_rust_reader", None) is None
        or _is_pending_created_sheet(ws)
    ):
        return (0, 0)
    dims = read_dimensions(ws)
    from wolfxl._worksheet_structural import has_pending_structure, transform_bounds_to_view

    if has_pending_structure(ws):
        adjusted = transform_bounds_to_view(ws, (1, 1, dims[0], dims[1]))
        if adjusted is None:
            return (0, 0)
        return (adjusted[2], adjusted[3])
    return dims


def max_row(ws: Worksheet) -> int:
    """Return the largest row index visible to openpyxl-style callers."""
    if getattr(ws._workbook, "_rust_reader", None) is not None:
        disk_max_row = _disk_dimensions(ws)[0]
    else:
        disk_max_row = max((key[0] for key in ws._cells), default=0)  # noqa: SLF001
    pending = pending_writes_bounds(ws)
    if pending is None:
        return disk_max_row if disk_max_row else 1
    return max(disk_max_row, pending[2])


def max_col(ws: Worksheet) -> int:
    """Return the largest column index visible to openpyxl-style callers."""
    if getattr(ws._workbook, "_rust_reader", None) is not None:
        disk_max_col = _disk_dimensions(ws)[1]
    else:
        disk_max_col = max((key[1] for key in ws._cells), default=0)  # noqa: SLF001
    pending = pending_writes_bounds(ws)
    if pending is None:
        return disk_max_col if disk_max_col else 1
    return max(disk_max_col, pending[3])
