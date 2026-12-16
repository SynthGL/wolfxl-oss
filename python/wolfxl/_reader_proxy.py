# -*- coding: utf-8 -*-
"""Reader proxy that shields queries about pending-created sheets.

Sheets created via ``create_sheet`` on a workbook loaded from an existing
file have no part on disk yet; the Rust reader answers queries about them
with ``ValueError: Unknown sheet``. The proxy swallows that error for
pending-created titles and returns method-appropriate empty results so
lazy getters behave like they would for an empty sheet.
"""

from typing import Any

_EMPTY_LIST_METHODS = frozenset(
    {
        "read_merged_ranges",
        "read_charts",
        "read_images",
        "read_comments",
        "read_threaded_comments",
        "read_hyperlinks",
        "read_tables",
        "read_data_validations",
        "read_conditional_formats",
        "read_named_ranges",
        "read_row_breaks",
        "read_column_breaks",
        "read_sheet_array_formulas",
    }
)


def _empty_result(method_name: str) -> Any:
    if method_name in _EMPTY_LIST_METHODS:
        return []
    if method_name == "read_cached_formula_values":
        return {}
    if method_name == "read_sheet_dimensions":
        return (0, 0)
    return None


class PendingSheetReaderProxy:
    """Delegating wrapper around the Rust reader.

    Only ``ValueError("Unknown sheet: ...")`` raised for titles that are
    still queued as pending creates is intercepted; every other call is
    forwarded to the underlying reader unchanged.
    """

    __slots__ = ("_inner", "_workbook")

    def __init__(self, inner: Any, workbook: Any) -> None:
        self._inner = inner
        self._workbook = workbook

    def __getattr__(self, name: str) -> Any:
        attr = getattr(self._inner, name)
        if not name.startswith("read_") or not callable(attr):
            return attr

        def wrapper(*args: Any, **kwargs: Any) -> Any:
            try:
                return attr(*args, **kwargs)
            except ValueError as exc:
                if "Unknown sheet" not in str(exc):
                    raise
                title = args[0] if args else kwargs.get("sheet")
                if not self._is_pending(title):
                    raise
                return _empty_result(name)

        return wrapper

    def _is_pending(self, title: Any) -> bool:
        if title is None:
            return False
        titles = getattr(self._workbook, "_patcher_pending_created_titles", None)
        return bool(titles) and title in titles


def ensure_reader_proxy(workbook: Any) -> None:
    """Wrap ``workbook._rust_reader`` once so pending creates are shielded."""
    reader = getattr(workbook, "_rust_reader", None)
    if reader is None or isinstance(reader, PendingSheetReaderProxy):
        return
    try:
        workbook._rust_reader = PendingSheetReaderProxy(reader, workbook)  # noqa: SLF001
    except Exception:
        pass
