"""Explicit pandas Excel engine for MIT WolfXL (pandas >=2.2,<3.1).

Call ``register_pandas_engine()`` once to use ``engine="wolfxl"`` for reading,
new workbooks, or append/overlay. No openpyxl alias or fallback is installed.
"""

from __future__ import annotations

import io
import os
import sys
import tempfile
from collections.abc import MutableMapping
from pathlib import Path
from typing import Any

ENGINE_NAME = "wolfxl"
_ENGINE_MARKER = "_wolfxl_pandas_engine"
_PANDAS_PROTOCOL_MIN = (2, 2)
_PANDAS_PROTOCOL_MAX = (3, 1)


def _require_pandas() -> Any:
    try:
        import pandas  # type: ignore[import-not-found]
    except ImportError as exc:
        raise ImportError(
            "register_pandas_engine requires pandas; install it with `pip install pandas`."
        ) from exc
    _require_supported_pandas(pandas)
    return pandas


def _require_supported_pandas(pandas: Any) -> None:
    """Reject pandas releases outside the reader/writer protocol window."""
    version = str(getattr(pandas, "__version__", ""))
    pieces = version.split(".", 2)
    try:
        protocol_version = (int(pieces[0]), int(pieces[1]))
    except (IndexError, ValueError) as exc:
        raise RuntimeError(
            f"unable to determine whether pandas {version!r} supports the WolfXL Excel "
            "reader/writer protocol (supported: >=2.2,<3.1)"
        ) from exc
    if not (_PANDAS_PROTOCOL_MIN <= protocol_version < _PANDAS_PROTOCOL_MAX):
        raise RuntimeError(
            f"pandas {version} is outside the WolfXL Excel reader/writer protocol range >=2.2,<3.1"
        )


def _unsupported_pandas(pandas: Any, detail: str) -> str:
    version = getattr(pandas, "__version__", "unknown")
    return (
        f"pandas {version} does not expose the Excel registry WolfXL registers into "
        f"({detail}); upgrade or pin a supported pandas release (>=2.2,<3.1)."
    )


def _engine_registry(pandas: Any) -> MutableMapping[str, Any]:
    """Return the mutable pandas Excel-reader registry, or explain why not."""
    try:
        from pandas.io.excel._base import ExcelFile  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError(
            _unsupported_pandas(pandas, "pandas.io.excel._base.ExcelFile is missing")
        ) from exc
    registry = getattr(ExcelFile, "_engines", None)
    if not isinstance(registry, MutableMapping):
        raise RuntimeError(
            _unsupported_pandas(pandas, f"ExcelFile._engines is {type(registry).__name__}")
        )
    return registry


def _writer_registry(pandas: Any) -> MutableMapping[str, Any]:
    """Return pandas' writer registry without mutating it."""
    try:
        from pandas.io.excel import _util  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError(_unsupported_pandas(pandas, "pandas.io.excel._util is missing")) from exc
    registry = getattr(_util, "_writers", None)
    if not isinstance(registry, MutableMapping):
        raise RuntimeError(
            _unsupported_pandas(
                pandas, f"pandas.io.excel._util._writers is {type(registry).__name__}"
            )
        )
    return registry


def _read_source(source: Any, *, rewind: bool = False) -> Any:
    """Read from the caller's cursor, or from the start for whole-file append."""
    if isinstance(source, os.PathLike):
        source = os.fspath(source)
        if not isinstance(source, str):
            raise TypeError("the 'wolfxl' pandas reader requires a str or PathLike[str] path")
    if isinstance(source, str):
        if "://" in source:
            raise ValueError("the 'wolfxl' pandas engine supports local paths only")
        return os.path.expanduser(source)
    if isinstance(source, (bytes, bytearray, memoryview)):
        return bytes(source)
    if not callable(getattr(source, "read", None)) or not callable(getattr(source, "seek", None)):
        raise TypeError(
            "the 'wolfxl' pandas reader requires a local path, bytes or seekable binary stream"
        )
    position = source.tell()
    try:
        if rewind:
            source.seek(0)
        content = source.read()
    finally:
        source.seek(position)
    if not isinstance(content, bytes):
        raise TypeError("the 'wolfxl' pandas reader requires a binary stream")
    return content


def _cell_value(cell: Any) -> Any:
    value = cell.value
    if value is None:
        return ""
    if cell.data_type == "e":
        return float("nan")
    if cell.data_type == "n" and isinstance(value, (int, float)):
        integer = int(value)
        return integer if integer == value else float(value)
    return value


def _reader_class(pandas: Any) -> type[Any]:
    from pandas.io.excel._base import BaseExcelReader

    class WolfxlReader(BaseExcelReader):
        _wolfxl_pandas_engine = True

        def __init__(
            self, filepath_or_buffer: Any, storage_options: Any = None, engine_kwargs: Any = None
        ) -> None:
            if storage_options:
                raise ValueError("the 'wolfxl' pandas reader does not support storage_options")
            options = {} if engine_kwargs is None else dict(engine_kwargs)
            unknown = set(options) - {"strict"}
            if unknown:
                raise ValueError(f"unsupported 'wolfxl' reader engine_kwargs: {sorted(unknown)}")
            if "strict" in options and not isinstance(options["strict"], bool):
                raise TypeError("strict must be a bool")
            self._permissive = not options.get("strict", True)
            self._source = _read_source(filepath_or_buffer)
            super().__init__(io.BytesIO(), storage_options=None, engine_kwargs={})

        @property
        def _workbook_class(self) -> type[Any]:
            from wolfxl import Workbook

            return Workbook

        def load_workbook(self, filepath_or_buffer: Any, engine_kwargs: Any = None) -> Any:
            from wolfxl import load_workbook

            return load_workbook(
                self._source, read_only=True, data_only=True, permissive=self._permissive
            )

        @property
        def sheet_names(self) -> list[str]:
            return [sheet.title for sheet in self.book.worksheets]

        def get_sheet_by_name(self, name: str) -> Any:
            self.raise_if_bad_sheet_by_name(name)
            return self.book[name]

        def get_sheet_by_index(self, index: int) -> Any:
            self.raise_if_bad_sheet_by_index(index)
            return self.book[self.sheet_names[index]]

        def get_sheet_data(
            self, sheet: Any, file_rows_needed: int | None = None
        ) -> list[list[Any]]:
            sheet.reset_dimensions()
            rows = []
            width = 0
            for cells in sheet.iter_rows():
                row = [_cell_value(cell) for cell in cells]
                while row and row[-1] == "":
                    row.pop()
                width = max(width, len(row))
                rows.append(row)
                if file_rows_needed is not None and len(rows) >= file_rows_needed:
                    break
            while rows and not rows[-1]:
                rows.pop()
            for row in rows:
                row.extend([""] * (width - len(row)))
            return rows

    return WolfxlReader


def _registered_by_wolfxl(entry: Any) -> bool:
    return bool(getattr(entry, _ENGINE_MARKER, False))


def _foreign_registration(kind: str, registered: Any) -> RuntimeError:
    return RuntimeError(
        f"pandas already has a different {ENGINE_NAME!r} Excel {kind} registered: {registered!r}"
    )


def register_pandas_engine() -> str:
    """Register the paired ``"wolfxl"`` pandas reader and writer atomically.

    Calling this repeatedly is a no-op after the first successful call. A
    foreign reader or writer named ``"wolfxl"`` is never replaced. If either
    registry collides, neither registry is changed.
    """
    pandas = _require_pandas()
    reader_registry = _engine_registry(pandas)
    writer_registry = _writer_registry(pandas)
    registered_reader = reader_registry.get(ENGINE_NAME)
    registered_writer = writer_registry.get(ENGINE_NAME)

    if registered_reader is not None and not _registered_by_wolfxl(registered_reader):
        raise _foreign_registration("reader", registered_reader)
    if registered_writer is not None and not _registered_by_wolfxl(registered_writer):
        raise _foreign_registration("writer", registered_writer)
    if registered_reader is not None and registered_writer is not None:
        return ENGINE_NAME

    reader = registered_reader or _reader_class(pandas)
    writer = registered_writer or _writer_class()
    try:
        if registered_writer is None:
            # pandas provides no collision-aware writer API. We checked the
            # registry first, then use its required registration function.
            from pandas.io.excel._util import register_writer  # type: ignore[import-not-found]

            register_writer(writer)
        if registered_reader is None:
            reader_registry[ENGINE_NAME] = reader
    except Exception:
        if registered_reader is None:
            reader_registry.pop(ENGINE_NAME, None)
        if registered_writer is None:
            writer_registry.pop(ENGINE_NAME, None)
        raise
    return ENGINE_NAME


def pandas_engine_registered() -> bool:
    """Return whether both WolfXL pandas engine registrations are present.

    The query never imports pandas: an unimported pandas cannot hold a
    registration.
    """
    if "pandas" not in sys.modules:
        return False
    pandas = sys.modules["pandas"]
    try:
        reader = _engine_registry(pandas).get(ENGINE_NAME)
        writer = _writer_registry(pandas).get(ENGINE_NAME)
    except (ImportError, RuntimeError):
        return False
    return _registered_by_wolfxl(reader) and _registered_by_wolfxl(writer)


def _writer_destination(path: Any) -> tuple[str | None, Any | None]:
    """Validate a new-workbook destination without interpreting bytes as paths."""
    if isinstance(path, (bytes, bytearray, memoryview)):
        raise TypeError(
            "the 'wolfxl' pandas writer does not accept bytes-like destinations; "
            "pass a .xlsx path or a writable binary stream"
        )
    if isinstance(path, os.PathLike):
        path = os.fspath(path)
        if not isinstance(path, str):
            raise TypeError(
                "the 'wolfxl' pandas writer requires a str or PathLike[str] destination"
            )
    if isinstance(path, str):
        if "://" in path or Path(path).suffix.lower() != ".xlsx":
            raise ValueError("the 'wolfxl' pandas writer requires a local .xlsx path")
        return os.path.expanduser(path), None
    if isinstance(path, io.TextIOBase):
        raise TypeError("the 'wolfxl' pandas writer requires a writable binary stream")
    if callable(getattr(path, "write", None)):
        return None, path
    raise TypeError("the 'wolfxl' pandas writer requires a .xlsx path or writable binary stream")


def _stream_staging_path() -> str:
    descriptor, path = tempfile.mkstemp(prefix=".wolfxl-pandas-", suffix=".xlsx")
    os.close(descriptor)
    return path


def _style_mapping(value: Any, label: str) -> dict[str, Any]:
    if not isinstance(value, dict):
        raise ValueError(f"the 'wolfxl' pandas writer requires {label} styles to be dicts")
    return dict(value)


def _color(value: Any) -> Any:
    from wolfxl.styles import Color

    if isinstance(value, str):
        return Color(value)
    if isinstance(value, dict):
        return Color(**value)
    raise ValueError("the 'wolfxl' pandas writer requires colors to be strings or dicts")


def _font(value: Any) -> Any:
    from wolfxl.styles import Font

    aliases = {
        "sz": "size",
        "b": "bold",
        "i": "italic",
        "u": "underline",
        "strike": "strikethrough",
        "vertalign": "vertAlign",
    }
    kwargs = {aliases.get(key, key): item for key, item in _style_mapping(value, "font").items()}
    if "color" in kwargs:
        kwargs["color"] = _color(kwargs["color"])
    try:
        return Font(**kwargs)
    except (TypeError, ValueError) as exc:
        raise ValueError("unsupported pandas font style for the 'wolfxl' writer") from exc


def _fill(value: Any) -> Any:
    from wolfxl.styles import PatternFill

    aliases = {
        "patternType": "fill_type",
        "patterntype": "fill_type",
        "fgColor": "start_color",
        "fgcolor": "start_color",
        "bgColor": "end_color",
        "bgcolor": "end_color",
    }
    raw = _style_mapping(value, "fill")
    unsupported = set(raw) - set(aliases) - {"fill_type", "start_color", "end_color"}
    if unsupported:
        raise ValueError(
            f"unsupported pandas fill style for the 'wolfxl' writer: {sorted(unsupported)!r}"
        )
    kwargs = {aliases.get(key, key): item for key, item in raw.items()}
    for key in ("start_color", "end_color"):
        if key in kwargs:
            kwargs[key] = _color(kwargs[key])
    try:
        return PatternFill(**kwargs)
    except (TypeError, ValueError) as exc:
        raise ValueError("unsupported pandas fill style for the 'wolfxl' writer") from exc


def _side(value: Any) -> Any:
    from wolfxl.styles import Side

    if isinstance(value, str):
        return Side(style=value)
    raw = _style_mapping(value, "border side")
    aliases = {"border_style": "style"}
    kwargs = {aliases.get(key, key): item for key, item in raw.items()}
    if "color" in kwargs:
        kwargs["color"] = _color(kwargs["color"])
    try:
        return Side(**kwargs)
    except (TypeError, ValueError) as exc:
        raise ValueError("unsupported pandas border style for the 'wolfxl' writer") from exc


def _border(value: Any) -> Any:
    from wolfxl.styles import Border

    raw = _style_mapping(value, "border")
    aliases = {"diagonalup": "diagonalUp", "diagonaldown": "diagonalDown"}
    kwargs = {aliases.get(key, key): item for key, item in raw.items()}
    for key in ("left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"):
        if key in kwargs:
            kwargs[key] = _side(kwargs[key])
    try:
        return Border(**kwargs)
    except (TypeError, ValueError) as exc:
        raise ValueError("unsupported pandas border style for the 'wolfxl' writer") from exc


def _alignment(value: Any) -> Any:
    from wolfxl.styles import Alignment

    try:
        return Alignment(**_style_mapping(value, "alignment"))
    except (TypeError, ValueError) as exc:
        raise ValueError("unsupported pandas alignment style for the 'wolfxl' writer") from exc


def _protection(value: Any) -> Any:
    from wolfxl.styles import Protection

    try:
        return Protection(**_style_mapping(value, "protection"))
    except (TypeError, ValueError) as exc:
        raise ValueError("unsupported pandas protection style for the 'wolfxl' writer") from exc


def _apply_style(cell: Any, style: Any) -> None:
    """Apply the stable pandas ExcelCell style dictionary to one WolfXL cell."""
    if style is None:
        return
    style_dict = _style_mapping(style, "cell")
    unsupported = set(style_dict) - {
        "font",
        "fill",
        "border",
        "borders",
        "alignment",
        "number_format",
        "protection",
    }
    if unsupported:
        raise ValueError(
            "unsupported pandas cell style for the 'wolfxl' writer: "
            f"{sorted(unsupported)!r}; arbitrary Styler styles are unsupported"
        )
    if "font" in style_dict:
        cell.font = _font(style_dict["font"])
    if "fill" in style_dict:
        cell.fill = _fill(style_dict["fill"])
    border = style_dict.get("border", style_dict.get("borders"))
    if border is not None:
        cell.border = _border(border)
    if "alignment" in style_dict:
        cell.alignment = _alignment(style_dict["alignment"])
    if "number_format" in style_dict:
        number_format = _style_mapping(style_dict["number_format"], "number format").get(
            "format_code"
        )
        if not isinstance(number_format, str):
            raise ValueError("the 'wolfxl' pandas writer requires a string number format")
        cell.number_format = number_format
    if "protection" in style_dict:
        cell.protection = _protection(style_dict["protection"])


def _write_stream(source_path: str, destination: Any) -> None:
    """Copy a completed staged workbook without taking ownership of the stream."""
    seek = getattr(destination, "seek", None)
    truncate = getattr(destination, "truncate", None)
    seekable = getattr(destination, "seekable", None)
    if callable(seek) and callable(truncate) and (not callable(seekable) or seekable()):
        seek(0)
        truncate(0)
    with open(source_path, "rb") as source:
        while chunk := source.read(1024 * 1024):
            written = destination.write(chunk)
            if written is not None and written != len(chunk):
                raise OSError("failed to write the complete staged workbook to the output stream")


def _writer_class() -> type[Any]:
    """Build the pandas writer class only after explicit engine registration."""
    try:
        from pandas.io.excel._base import ExcelWriter
        from pandas.io.excel._util import validate_freeze_panes
    except ImportError as exc:
        raise RuntimeError(
            "the installed pandas release does not expose the WolfXL ExcelWriter protocol"
        ) from exc

    class WolfxlWriter(ExcelWriter):  # type: ignore[misc, valid-type]
        """Stage a bounded pandas table export through a new WolfXL workbook."""

        _engine = ENGINE_NAME
        _supported_extensions = (".xlsx",)
        _wolfxl_pandas_engine = True

        def __init__(
            self,
            path: Any,
            engine: str | None = None,
            date_format: str | None = None,
            datetime_format: str | None = None,
            mode: str = "w",
            storage_options: Any = None,
            if_sheet_exists: Any = None,
            engine_kwargs: Any = None,
            **kwargs: Any,
        ) -> None:
            if kwargs:
                raise TypeError(
                    "the 'wolfxl' pandas writer does not accept additional writer options: "
                    f"{sorted(kwargs)!r}"
                )
            if mode not in {"w", "wb", "a", "ab"}:
                raise ValueError("the 'wolfxl' pandas writer supports mode='w' or mode='a'")
            append = mode in {"a", "ab"}
            if if_sheet_exists is not None and not append:
                raise ValueError("if_sheet_exists is only valid in append mode (mode='a')")
            if if_sheet_exists not in {None, "error", "new", "replace", "overlay"}:
                raise ValueError("if_sheet_exists must be 'error', 'new', 'replace' or 'overlay'")
            self._append = append
            if storage_options:
                raise ValueError(
                    "the 'wolfxl' pandas writer supports local paths and writable binary "
                    "streams; storage_options are unsupported"
                )
            if engine_kwargs not in (None, {}):
                raise ValueError("the 'wolfxl' pandas writer does not support engine_kwargs")

            destination_path, destination_stream = _writer_destination(path)
            if destination_path is None:
                staging_path = _stream_staging_path()
            else:
                descriptor, staging_path = tempfile.mkstemp(
                    prefix=".wolfxl-records-",
                    suffix=".xlsx",
                    dir=Path(destination_path).absolute().parent,
                )
                os.close(descriptor)

            self._destination_path = destination_path
            self._destination_stream = destination_stream
            self._staging_path: str | None = staging_path
            self._book: Any = None
            self._used_sheets: set[str] = set()
            self._failed = False
            self._closed = False
            self._published = False
            try:
                super().__init__(
                    staging_path,
                    engine=engine,
                    date_format=date_format,
                    datetime_format=datetime_format,
                    mode="w",
                    storage_options=None,
                    if_sheet_exists=None,
                    engine_kwargs={},
                )
                self._if_sheet_exists = if_sheet_exists or "error"
                from wolfxl import Workbook, load_workbook

                if append:
                    source = destination_path
                    if source is None:
                        source = _read_source(destination_stream, rewind=True)
                    self._book = load_workbook(source, modify=True)
                else:
                    self._book = Workbook()
            except Exception:
                handles = getattr(self, "_handles", None)
                if handles is not None:
                    handles.close()
                self._cleanup_staging()
                raise

        @property
        def book(self) -> Any:
            return self._book

        @property
        def sheets(self) -> dict[str, Any]:
            return {sheet.title: sheet for sheet in self.book.worksheets}

        def _worksheet(self, sheet_name: str) -> Any:
            existing = self.sheets.get(sheet_name)
            if existing is not None:
                if not self._append or self.if_sheet_exists == "overlay":
                    return existing
                if self.if_sheet_exists == "error":
                    raise ValueError(
                        f"Sheet '{sheet_name}' already exists and if_sheet_exists is set to 'error'."
                    )
                if self.if_sheet_exists == "replace":
                    index = self.book.sheetnames.index(sheet_name)
                    self.book.remove(existing)
                    return self.book.create_sheet(sheet_name, index)
                return self.book.create_sheet(sheet_name)
            if self._append:
                return self.book.create_sheet(sheet_name)
            active = self.book.active
            if not self._used_sheets and self.book.sheetnames == ["Sheet"] and active is not None:
                active.title = sheet_name
                return active
            return self.book.create_sheet(sheet_name)

        def _write_cells(
            self,
            cells: Any,
            sheet_name: str | None = None,
            startrow: int = 0,
            startcol: int = 0,
            freeze_panes: tuple[int, int] | None = None,
            autofilter_range: str | None = None,
        ) -> None:
            try:
                if autofilter_range is not None:
                    raise ValueError(
                        "the 'wolfxl' pandas writer does not support pandas autofilter_range"
                    )
                if freeze_panes is not None:
                    validate_freeze_panes(freeze_panes)
                    if any(item < 0 for item in freeze_panes):
                        raise ValueError(
                            "freeze_panes must be a tuple of two non-negative integers"
                        )
                name = self._get_sheet_name(sheet_name)
                worksheet = self._worksheet(name)
                self._cur_sheet = name
                self._used_sheets.add(name)
                if freeze_panes is not None:
                    from wolfxl.utils.cell import get_column_letter

                    worksheet.freeze_panes = (
                        f"{get_column_letter(freeze_panes[1] + 1)}{freeze_panes[0] + 1}"
                    )

                for pandas_cell in cells:
                    row = startrow + pandas_cell.row + 1
                    column = startcol + pandas_cell.col + 1
                    target = worksheet.cell(row=row, column=column)
                    value, number_format = self._value_with_fmt(pandas_cell.val)
                    # pandas represents its default missing-value output as
                    # ``""``. openpyxl serializes that as an empty OOXML cell,
                    # which independently reopens as ``None``. Mirror that
                    # writer protocol without touching any non-empty ``na_rep``.
                    target.value = None if value == "" else value
                    if number_format is not None:
                        target.number_format = number_format
                    _apply_style(target, pandas_cell.style)
                    if pandas_cell.mergestart is not None and pandas_cell.mergeend is not None:
                        for merge_row in range(row, startrow + pandas_cell.mergestart + 2):
                            for merge_column in range(column, startcol + pandas_cell.mergeend + 2):
                                if merge_row == row and merge_column == column:
                                    continue
                                _apply_style(
                                    worksheet.cell(row=merge_row, column=merge_column),
                                    pandas_cell.style,
                                )
                        from wolfxl.utils.cell import get_column_letter

                        worksheet.merge_cells(
                            f"{get_column_letter(column)}{row}:"
                            f"{get_column_letter(startcol + pandas_cell.mergeend + 1)}"
                            f"{startrow + pandas_cell.mergestart + 1}"
                        )
            except Exception:
                self._failed = True
                raise

        def _save(self) -> None:
            if self._failed:
                return
            if self._published:
                return
            staging_path = self._staging_path
            if staging_path is None:
                raise RuntimeError("the 'wolfxl' pandas writer staging artifact is unavailable")
            try:
                # pandas owns only the private staging handle. Release it before
                # the native save/replace so publication also works on Windows.
                self._handles.close()
                self.book.save(staging_path)
                if self._destination_path is not None:
                    os.replace(staging_path, self._destination_path)
                    self._staging_path = None
                else:
                    _write_stream(staging_path, self._destination_stream)
                self._published = True
            except Exception:
                self._failed = True
                raise

        def _cleanup_staging(self) -> None:
            if self._staging_path is None:
                return
            try:
                os.unlink(self._staging_path)
            except FileNotFoundError:
                pass
            finally:
                self._staging_path = None

        def close(self) -> None:
            """Publish only a successful staged workbook and never close caller streams."""
            if self._closed:
                return
            self._closed = True
            try:
                if not self._failed:
                    self._save()
            finally:
                try:
                    handles = getattr(self, "_handles", None)
                    if handles is not None:
                        handles.close()
                finally:
                    if self.book is not None:
                        try:
                            self.book.close()
                        finally:
                            self._cleanup_staging()
                    else:
                        self._cleanup_staging()

        def __exit__(
            self,
            exc_type: type[BaseException] | None,
            exc_value: BaseException | None,
            traceback: Any,
        ) -> None:
            if exc_type is not None:
                self._failed = True
            self.close()

    return WolfxlWriter


__all__ = ["ENGINE_NAME", "pandas_engine_registered", "register_pandas_engine"]
