"""Worksheet structural operation queueing helpers."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from wolfxl.utils.cell import column_index_from_string, range_boundaries

if TYPE_CHECKING:
    from wolfxl._worksheet import Worksheet


def coerce_col_idx(idx: int | str, op: str) -> int:
    """Accept either a 1-based int or an Excel column letter for col ops."""
    if isinstance(idx, str):
        try:
            col_idx = column_index_from_string(idx)
        except Exception as exc:
            raise ValueError(
                f"{op}: idx {idx!r} is not a valid column letter"
            ) from exc
    elif isinstance(idx, int) and not isinstance(idx, bool):
        col_idx = idx
    else:
        raise ValueError(f"{op}: idx must be int or str, got {idx!r}")
    if col_idx < 1:
        raise ValueError(f"{op}: idx must be >= 1, got {idx!r}")
    return col_idx


def insert_rows(ws: Worksheet, idx: int, amount: int = 1) -> None:
    """Queue an insert-rows operation for modify-mode save processing."""
    if not isinstance(idx, int) or idx < 1:
        raise ValueError(
            f"insert_rows: idx must be a positive integer (>=1), got {idx!r}"
        )
    if not isinstance(amount, int) or amount < 1:
        raise ValueError(
            f"insert_rows: amount must be a positive integer (>=1), got {amount!r}"
        )
    if _is_write_mode(ws):
        _shift_in_memory_cells(ws, axis="row", idx=idx, amount=amount)
        return
    _queue_axis_shift(ws, "row", idx, amount)


def delete_rows(ws: Worksheet, idx: int, amount: int = 1) -> None:
    """Queue a delete-rows operation for modify-mode save processing."""
    if not isinstance(idx, int) or idx < 1:
        raise ValueError(
            f"delete_rows: idx must be a positive integer (>=1), got {idx!r}"
        )
    if not isinstance(amount, int) or amount < 1:
        raise ValueError(
            f"delete_rows: amount must be a positive integer (>=1), got {amount!r}"
        )
    if _is_write_mode(ws):
        _shift_in_memory_cells(ws, axis="row", idx=idx, amount=-amount)
        return
    _queue_axis_shift(ws, "row", idx, -amount)


def insert_cols(ws: Worksheet, idx: int | str, amount: int = 1) -> None:
    """Queue an insert-columns operation for modify-mode save processing."""
    col_idx = coerce_col_idx(idx, "insert_cols")
    if not isinstance(amount, int) or amount < 0:
        raise ValueError(
            f"insert_cols: amount must be an integer >= 0, got {amount!r}"
        )
    if amount == 0:
        return
    if _is_write_mode(ws):
        _shift_in_memory_cells(ws, axis="col", idx=col_idx, amount=amount)
        return
    _queue_axis_shift(ws, "col", col_idx, amount)


def delete_cols(ws: Worksheet, idx: int | str, amount: int = 1) -> None:
    """Queue a delete-columns operation for modify-mode save processing."""
    col_idx = coerce_col_idx(idx, "delete_cols")
    if not isinstance(amount, int) or amount < 0:
        raise ValueError(
            f"delete_cols: amount must be an integer >= 0, got {amount!r}"
        )
    if amount == 0:
        return
    if _is_write_mode(ws):
        _shift_in_memory_cells(ws, axis="col", idx=col_idx, amount=-amount)
        return
    _queue_axis_shift(ws, "col", col_idx, -amount)


def move_range(
    ws: Worksheet,
    cell_range: Any,
    rows: int = 0,
    cols: int = 0,
    translate: bool = False,
) -> None:
    """Queue a rectangular range move operation for modify-mode save processing."""
    if not isinstance(rows, int) or isinstance(rows, bool):
        raise TypeError(
            f"move_range: rows must be an int, got {type(rows).__name__}"
        )
    if not isinstance(cols, int) or isinstance(cols, bool):
        raise TypeError(
            f"move_range: cols must be an int, got {type(cols).__name__}"
        )
    range_obj = None if isinstance(cell_range, str) else cell_range
    if range_obj is not None:
        cell_range = str(cell_range)
    try:
        min_col, min_row, max_col, max_row = range_boundaries(cell_range)
    except Exception as exc:
        raise ValueError(
            f"move_range: cell_range must be a valid A1 range string, "
            f"got {cell_range!r}: {exc}"
        ) from exc
    if min_col is None or min_row is None or max_col is None or max_row is None:
        raise ValueError(
            f"move_range: cell_range must have all four corners "
            f"(rows + cols), got {cell_range!r}"
        )
    if rows == 0 and cols == 0:
        return

    dst_min_row = min_row + rows
    dst_max_row = max_row + rows
    dst_min_col = min_col + cols
    dst_max_col = max_col + cols
    if dst_min_row < 1 or dst_max_row > 1_048_576:
        raise ValueError(
            f"move_range: destination row range "
            f"[{dst_min_row}, {dst_max_row}] is out of bounds "
            f"(must be in [1, 1048576])"
        )
    if dst_min_col < 1 or dst_max_col > 16_384:
        raise ValueError(
            f"move_range: destination column range "
            f"[{dst_min_col}, {dst_max_col}] is out of bounds "
            f"(must be in [1, 16384])"
        )
    if _is_write_mode(ws):
        _move_in_memory_range(
            ws,
            int(min_row),
            int(min_col),
            int(max_row),
            int(max_col),
            int(rows),
            int(cols),
            bool(translate),
        )
        if range_obj is not None and hasattr(range_obj, "shift"):
            range_obj.shift(col_shift=int(cols), row_shift=int(rows))
        return
    _queue_range_move(
        ws,
        int(min_row),
        int(min_col),
        int(max_row),
        int(max_col),
        int(rows),
        int(cols),
        bool(translate),
    )
    if range_obj is not None and hasattr(range_obj, "shift"):
        range_obj.shift(col_shift=int(cols), row_shift=int(rows))


def _is_write_mode(ws: Worksheet) -> bool:
    wb = ws._workbook  # noqa: SLF001
    if getattr(wb, "_rust_reader", None) is None and getattr(wb, "_rust_patcher", None) is None:
        return True
    return getattr(wb, "_rust_writer", None) is not None and getattr(wb, "_rust_patcher", None) is None


def move_cell(
    ws: Worksheet,
    row: int,
    column: int,
    row_offset: int,
    col_offset: int,
    translate: bool = False,
) -> None:
    """Move one materialized cell in memory using openpyxl's private helper shape."""
    _move_in_memory_range(
        ws,
        int(row),
        int(column),
        int(row),
        int(column),
        int(row_offset),
        int(col_offset),
        bool(translate),
    )


def gutter(idx: int, offset: int, max_val: int) -> range:
    """Return the indexes left behind by an in-memory row/column delete."""
    return range(max(max_val + 1 - offset, idx), min(idx + offset, max_val) + 1)


def _materialize_pending_write_buffers(ws: Worksheet) -> None:
    if ws._append_buffer:  # noqa: SLF001
        ws._materialize_append_buffer()  # noqa: SLF001
    if ws._bulk_writes:  # noqa: SLF001
        ws._materialize_bulk_writes()  # noqa: SLF001


def _shift_in_memory_cells(ws: Worksheet, *, axis: str, idx: int, amount: int) -> None:
    _materialize_pending_write_buffers(ws)
    if amount == 0:
        return

    new_cells: dict[tuple[int, int], Any] = {}
    deleted_start = idx
    deleted_end = idx + abs(amount) - 1
    for (row, col), cell in list(ws._cells.items()):  # noqa: SLF001
        coordinate = row if axis == "row" else col
        if amount > 0:
            if coordinate >= idx:
                row, col = _offset_coordinate(row, col, axis, amount)
        elif deleted_start <= coordinate <= deleted_end:
            continue
        elif coordinate > deleted_end:
            row, col = _offset_coordinate(row, col, axis, amount)
        cell._row = row  # noqa: SLF001
        cell._col = col  # noqa: SLF001
        cell._value_dirty = True  # noqa: SLF001
        if _cell_has_format(cell):
            cell._format_dirty = True  # noqa: SLF001
        new_cells[(row, col)] = cell
    ws._cells = new_cells  # noqa: SLF001
    _mark_all_materialized_cells_dirty(ws)
    _recompute_write_bounds(ws)


def _offset_coordinate(row: int, col: int, axis: str, amount: int) -> tuple[int, int]:
    if axis == "row":
        return row + amount, col
    return row, col + amount


def _move_in_memory_range(
    ws: Worksheet,
    min_row: int,
    min_col: int,
    max_row: int,
    max_col: int,
    rows: int,
    cols: int,
    translate: bool,
) -> None:
    from wolfxl._cell import STYLE_REPLACED

    _materialize_pending_write_buffers(ws)
    source: dict[tuple[int, int], Any] = {}
    for key, cell in list(ws._cells.items()):  # noqa: SLF001
        row, col = key
        if min_row <= row <= max_row and min_col <= col <= max_col:
            source[key] = cell
            del ws._cells[key]  # noqa: SLF001

    dst_min_row = min_row + rows
    dst_max_row = max_row + rows
    dst_min_col = min_col + cols
    dst_max_col = max_col + cols
    for key in list(ws._cells):  # noqa: SLF001
        row, col = key
        if dst_min_row <= row <= dst_max_row and dst_min_col <= col <= dst_max_col:
            del ws._cells[key]  # noqa: SLF001

    for (row, col), cell in source.items():
        new_row = row + rows
        new_col = col + cols
        if translate:
            _translate_cell_formula(cell, row, col, rows, cols)
        cell._row = new_row  # noqa: SLF001
        cell._col = new_col  # noqa: SLF001
        cell._value_dirty = True  # noqa: SLF001
        if _cell_has_format(cell):
            cell._format_dirty = True  # noqa: SLF001
            # The destination's own style must not show through.
            cell._style_edits = STYLE_REPLACED  # noqa: SLF001
        ws._cells[(new_row, new_col)] = cell  # noqa: SLF001

    _mark_all_materialized_cells_dirty(ws)
    _recompute_write_bounds(ws)


def _translate_cell_formula(cell: Any, row: int, col: int, rows: int, cols: int) -> None:
    value = getattr(cell, "_value", None)
    if not isinstance(value, str) or not value.startswith("="):
        return
    try:
        from openpyxl.formula.translate import Translator

        from wolfxl._utils import rowcol_to_a1

        origin = rowcol_to_a1(row, col)
        cell._value = Translator(value, origin=origin).translate_formula(  # noqa: SLF001
            row_delta=rows,
            col_delta=cols,
        )
    except Exception:
        return


def _cell_has_format(cell: Any) -> bool:
    from wolfxl._cell import _UNSET

    return any(
        getattr(cell, attr, _UNSET) is not _UNSET
        for attr in (
            "_font",
            "_fill",
            "_border",
            "_alignment",
            "_number_format",
            "_protection",
            "_named_style",
        )
    )


def _mark_all_materialized_cells_dirty(ws: Worksheet) -> None:
    ws._dirty = set(ws._cells.keys())  # noqa: SLF001
    ws._dirty_values.clear()  # noqa: SLF001
    ws._format_dirty_cells = {  # noqa: SLF001
        key
        for key, cell in ws._cells.items()  # noqa: SLF001
        if getattr(cell, "_format_dirty", False)
    }


def _recompute_write_bounds(ws: Worksheet) -> None:
    if not ws._cells:  # noqa: SLF001
        ws._max_col_idx = 0  # noqa: SLF001
        ws._next_append_row = 1  # noqa: SLF001
        ws._current_row = 0  # noqa: SLF001
        return
    ws._max_col_idx = max(col for _row, col in ws._cells)  # noqa: SLF001
    ws._current_row = max(row for row, _col in ws._cells)  # noqa: SLF001
    ws._next_append_row = ws._current_row + 1  # noqa: SLF001


# ---------------------------------------------------------------------------
# Modify mode
#
# Each op goes to the Rust patcher as soon as it is called, after the sheet's
# pending cell writes. The patcher writes those earlier edits before the op, so
# the op shifts them like content already on disk, and writes later edits in
# the coordinates the caller used. ``ws._structural_log`` records every op in
# call order. The Rust reader keeps serving the source package, so reads map
# view coordinates back through the log. The log is never cleared: the reader
# still reads the original source after any save.
# ---------------------------------------------------------------------------


def _queue_axis_shift(ws: Worksheet, axis: str, idx: int, amount: int) -> None:
    patcher = _modify_patcher(ws)
    ws._flush()  # noqa: SLF001
    patcher.queue_axis_shift(ws.title, axis, idx, amount)
    entry = ("axis", axis, idx, amount)
    transform = _shift_transform(axis, idx, amount)
    ws._cells = _remap_cells(ws._cells, transform)  # noqa: SLF001
    _rebase_view_state(ws, entry, transform)
    if axis == "row":
        ws._next_append_row = _shift_row_cursor(ws._next_append_row - 1, idx, amount) + 1  # noqa: SLF001
        ws._current_row = _shift_row_cursor(ws._current_row, idx, amount)  # noqa: SLF001


def _queue_range_move(
    ws: Worksheet,
    min_row: int,
    min_col: int,
    max_row: int,
    max_col: int,
    rows: int,
    cols: int,
    translate: bool,
) -> None:
    patcher = _modify_patcher(ws)
    ws._flush()  # noqa: SLF001
    patcher.queue_range_move(ws.title, min_col, min_row, max_col, max_row, rows, cols, translate)
    entry = ("move", min_col, min_row, max_col, max_row, rows, cols)
    transform = _move_transform(entry)
    moved: dict[tuple[int, int], Any] = {}
    kept: dict[tuple[int, int], Any] = {}
    for (row, col), cell in ws._cells.items():  # noqa: SLF001
        if min_row <= row <= max_row and min_col <= col <= max_col:
            # The patcher paste-translates formulas inside the moved block
            # whatever ``translate`` says, so the view does too.
            _translate_cell_formula(cell, row, col, rows, cols)
            moved[(row + rows, col + cols)] = cell
        elif transform(row, col) is not None:
            kept[(row, col)] = cell
    kept.update(moved)
    for (row, col), cell in kept.items():
        cell._row, cell._col = row, col  # noqa: SLF001
    ws._cells = kept  # noqa: SLF001
    _rebase_view_state(ws, entry, transform)


def _modify_patcher(ws: Worksheet) -> Any:
    """Return the patcher for a structural op, opening it for a read workbook."""
    wb = ws._workbook  # noqa: SLF001
    if wb._rust_patcher is None:  # noqa: SLF001
        from wolfxl._workbook_sheets import _promote_source_backed_read_workbook

        _promote_source_backed_read_workbook(wb)
    if wb._rust_patcher is None:  # noqa: SLF001
        raise RuntimeError(
            "row, column, and range moves need an editable workbook; "
            "reopen with modify=True (read_only=True workbooks cannot be edited)"
        )
    return wb._rust_patcher  # noqa: SLF001


def _rebase_view_state(ws: Worksheet, entry: tuple, transform: Any) -> None:
    """Move per-cell view state and merges to the coordinates after ``entry``."""
    from wolfxl._worksheet_merged_index import invalidate_merged_range_index

    ws._structural_log.append(entry)  # noqa: SLF001
    ws._workbook._cells_relocated_on_save = True  # noqa: SLF001
    _disable_style_cache(ws)
    for attr in ("_pending_rich_text", "_pending_array_formulas"):
        mapping = getattr(ws, attr)
        if mapping:
            setattr(ws, attr, _remap_cells(mapping, transform))
    # Merges loaded later are mapped through the whole log on load. Unmerges
    # are applied to the saved package, so they use final coordinates too.
    attrs = [
        "_collection_merged_ranges",
        "_pending_collection_merged_ranges",
        "_pending_unmerged_ranges",
    ]
    if ws._merged_ranges_loaded:  # noqa: SLF001
        attrs.append("_merged_ranges")
    for attr in attrs:
        refs = getattr(ws, attr)
        if refs:
            setattr(ws, attr, _ranges_through(refs, (entry,)))
    invalidate_merged_range_index(ws)


def _remap_cells(mapping: dict[tuple[int, int], Any], transform: Any) -> dict[tuple[int, int], Any]:
    remapped: dict[tuple[int, int], Any] = {}
    for (row, col), value in mapping.items():
        new_key = transform(row, col)
        if new_key is None:
            continue
        if hasattr(value, "_row") and hasattr(value, "_col"):
            value._row, value._col = new_key  # noqa: SLF001
        remapped[new_key] = value
    return remapped


def _shift_row_cursor(row: int, idx: int, amount: int) -> int:
    """Return where the last used row ``row`` lands after a row shift."""
    if row < idx:
        return row
    if amount > 0:
        return row + amount
    if row <= idx - amount - 1:
        return idx - 1
    return row + amount


def _disable_style_cache(ws: Worksheet) -> None:
    from wolfxl._cell import _STYLE_PAYLOAD_CACHE_DISABLED

    if getattr(ws, "_style_payload_cache", None) is not None:
        ws._style_payload_cache = _STYLE_PAYLOAD_CACHE_DISABLED  # noqa: SLF001


def _shift_transform(axis: str, idx: int, amount: int) -> Any:
    deleted_end = idx - amount - 1

    def transform(row: int, col: int) -> tuple[int, int] | None:
        coord = row if axis == "row" else col
        if coord >= idx:
            if amount < 0 and coord <= deleted_end:
                return None
            coord += amount
        return (coord, col) if axis == "row" else (row, coord)

    return transform


def _move_transform(entry: tuple) -> Any:
    _, min_col, min_row, max_col, max_row, rows, cols = entry

    def transform(row: int, col: int) -> tuple[int, int] | None:
        if min_row <= row <= max_row and min_col <= col <= max_col:
            return (row + rows, col + cols)
        if (
            min_row + rows <= row <= max_row + rows
            and min_col + cols <= col <= max_col + cols
        ):
            return None
        return (row, col)

    return transform


def has_pending_structure(ws: Worksheet) -> bool:
    """Return whether the reader's coordinates differ from this sheet's view."""
    return bool(getattr(ws, "_structural_log", None))


def reader_serves_view(ws: Worksheet) -> bool:
    """Return whether bulk reader paths can answer view-coordinate reads.

    They cannot after a structural op, which the reader has not applied, or
    for a sheet queued by ``create_sheet`` that has no source part yet.
    """
    if getattr(ws._workbook, "_rust_reader", None) is None:  # noqa: SLF001
        return False
    if has_pending_structure(ws):
        return False
    titles = getattr(ws._workbook, "_patcher_pending_created_titles", None)  # noqa: SLF001
    return not (titles and ws._title in titles)  # noqa: SLF001


def view_to_source_coord(ws: Worksheet, row: int, col: int) -> tuple[int, int] | None:
    """Map a view cell to the source cell the reader knows, or ``None`` if new."""
    for entry in reversed(getattr(ws, "_structural_log", ())):
        if entry[0] == "axis":
            _, axis, idx, n = entry
            coord = row if axis == "row" else col
            if coord >= idx:
                if 0 < n and coord < idx + n:
                    return None
                coord -= n
            if axis == "row":
                row = coord
            else:
                col = coord
            continue
        _, min_col, min_row, max_col, max_row, rows, cols = entry
        if (
            min_row + rows <= row <= max_row + rows
            and min_col + cols <= col <= max_col + cols
        ):
            row -= rows
            col -= cols
        elif min_row <= row <= max_row and min_col <= col <= max_col:
            return None
    return (row, col)


def _shift_interval(lo: int, hi: int, idx: int, n: int) -> tuple[int, int] | None:
    """Shift the inclusive interval ``lo..hi``; ``None`` when all of it is deleted."""
    if hi < idx:
        return lo, hi
    if n > 0:
        return (lo + n if lo >= idx else lo), hi + n
    deleted_end = idx - n - 1
    new_lo = lo if lo < idx else max(idx, lo + n)
    new_hi = idx - 1 if hi <= deleted_end else hi + n
    if new_lo > new_hi:
        return None
    return new_lo, new_hi


def _bounds_through(
    bounds: tuple[int, int, int, int], entry: tuple
) -> tuple[int, int, int, int] | None:
    """Apply one log entry to ``(min_row, min_col, max_row, max_col)`` bounds."""
    min_row, min_col, max_row, max_col = bounds
    if entry[0] == "axis":
        _, axis, idx, n = entry
        if axis == "row":
            shifted = _shift_interval(min_row, max_row, idx, n)
            if shifted is None:
                return None
            return (shifted[0], min_col, shifted[1], max_col)
        shifted = _shift_interval(min_col, max_col, idx, n)
        if shifted is None:
            return None
        return (min_row, shifted[0], max_row, shifted[1])
    _, m_min_col, m_min_row, m_max_col, m_max_row, rows, cols = entry
    if (
        min_row > m_max_row
        or max_row < m_min_row
        or min_col > m_max_col
        or max_col < m_min_col
    ):
        return bounds
    return (
        min(min_row, m_min_row + rows),
        min(min_col, m_min_col + cols),
        max(max_row, m_max_row + rows),
        max(max_col, m_max_col + cols),
    )


def transform_bounds_to_view(
    ws: Worksheet, bounds: tuple[int, int, int, int] | None
) -> tuple[int, int, int, int] | None:
    """Map reader bounds through every structural op, in call order."""
    for entry in getattr(ws, "_structural_log", ()):
        if bounds is None:
            return None
        bounds = _bounds_through(bounds, entry)
    return bounds


def _ranges_through(refs: Any, entries: Any) -> set[str]:
    """Map A1 range refs through log entries, dropping ranges that vanish."""
    from wolfxl._utils import rowcol_to_a1

    mapped: set[str] = set()
    for ref in refs:
        try:
            min_col, min_row, max_col, max_row = range_boundaries(str(ref))
        except Exception:
            mapped.add(ref)
            continue
        if None in (min_col, min_row, max_col, max_row):
            mapped.add(ref)
            continue
        bounds: tuple[int, int, int, int] | None = (min_row, min_col, max_row, max_col)
        for entry in entries:
            if bounds is None:
                break
            if entry[0] == "axis":
                bounds = _bounds_through(bounds, entry)
                continue
            _, m_min_col, m_min_row, m_max_col, m_max_row, rows, cols = entry
            r0, c0, r1, c1 = bounds
            if m_min_row <= r0 and r1 <= m_max_row and m_min_col <= c0 and c1 <= m_max_col:
                bounds = (r0 + rows, c0 + cols, r1 + rows, c1 + cols)
        if bounds is None:
            continue
        r0, c0, r1, c1 = bounds
        mapped.add(f"{rowcol_to_a1(r0, c0)}:{rowcol_to_a1(r1, c1)}")
    return mapped


def source_ranges_to_view(ws: Worksheet, refs: Any) -> set[str]:
    """Map merge refs read from the source package into this sheet's view."""
    log = getattr(ws, "_structural_log", None)
    if not log:
        return {str(ref) for ref in refs}
    return _ranges_through((str(ref) for ref in refs), log)
