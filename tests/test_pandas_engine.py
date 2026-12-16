"""The MIT engine uses pandas registries, never an openpyxl module alias."""

from __future__ import annotations

import io
import os
import stat
import subprocess
import sys
from datetime import datetime
from zipfile import ZipFile

import openpyxl
import pytest
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image
from PIL import Image as PILImage

from wolfxl.pandas_engine import register_pandas_engine

pd = pytest.importorskip("pandas", minversion="2.2")

from pandas.io.excel._base import ExcelFile
from pandas.io.excel._util import _writers


def test_adapter_import_without_pandas():
    script = """
import sys
sys.modules["pandas"] = None
from wolfxl.pandas_engine import pandas_engine_registered, register_pandas_engine
assert not pandas_engine_registered()
try:
    register_pandas_engine()
except ImportError as exc:
    assert "requires pandas" in str(exc)
else:
    raise AssertionError("registration must require pandas")
"""
    subprocess.run([sys.executable, "-c", script], check=True)


def test_explicit_registration_and_community_only_install(tmp_path):
    script = """
import importlib.util
import sys
import pandas as pd
from pandas.io.excel._base import ExcelFile
from pandas.io.excel._util import _writers
from wolfxl.pandas_engine import pandas_engine_registered, register_pandas_engine
assert importlib.util.find_spec("wolfxl_pro") is None
assert "wolfxl" not in ExcelFile._engines
assert not pandas_engine_registered()
before = {k: v for k, v in sys.modules.items() if k == "openpyxl" or k.startswith("openpyxl.")}
assert register_pandas_engine() == "wolfxl"
assert pandas_engine_registered()
reader, writer = ExcelFile._engines["wolfxl"], _writers["wolfxl"]
assert register_pandas_engine() == "wolfxl"
assert (reader, writer) == (ExcelFile._engines["wolfxl"], _writers["wolfxl"])
after = {k: v for k, v in sys.modules.items() if k == "openpyxl" or k.startswith("openpyxl.")}
assert before == after
assert "wolfxl_pro" not in sys.modules
frame = pd.DataFrame({"n": [1, 2], "label": ["a", "b"]})
frame.to_excel(sys.argv[1], engine="wolfxl", index=False)
pd.testing.assert_frame_equal(frame, pd.read_excel(sys.argv[1], engine="wolfxl"))
with pd.ExcelWriter(sys.argv[2], engine="wolfxl") as writer:
    frame.to_excel(writer, sheet_name="Data", index=False)
assert pd.read_excel(sys.argv[2], engine="wolfxl").shape == (2, 2)
assert "wolfxl_pro" not in sys.modules
"""
    result = subprocess.run(
        [sys.executable, "-c", script, str(tmp_path / "one.xlsx"), str(tmp_path / "two.xlsx")],
        capture_output=True,
        text=True,
    )
    assert result.returncode == 0, result.stderr


def test_registration_collision_is_atomic(monkeypatch):
    before = dict(ExcelFile._engines)
    monkeypatch.setitem(_writers, "wolfxl", object())
    with pytest.raises(RuntimeError, match="different 'wolfxl' Excel writer"):
        register_pandas_engine()
    assert ExcelFile._engines == before


def _template(path):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Data"
    sheet.append(["old", "keep", "tail"])
    sheet.append([1, 2, 3])
    sheet.append([4, 5, 6])
    untouched = book.create_sheet("Other")
    untouched["A1"] = "untouched"
    chart = BarChart()
    chart.add_data(Reference(sheet, min_col=1, min_row=2, max_row=3))
    untouched.add_chart(chart, "F1")
    image = io.BytesIO()
    PILImage.new("RGB", (2, 2), "red").save(image, format="PNG")
    image.seek(0)
    untouched.add_image(Image(image), "F8")
    book.save(path)
    with ZipFile(path, "a") as package:
        # Opaque payloads must survive whether or not the facade recognizes them.
        package.writestr("xl/vbaProject.bin", b"opaque macro bytes\x00\xff")
        package.writestr("xl/pivotCache/custom.bin", b"opaque pivot cache")
        package.writestr(
            "customXml/extension.xml", b'<vendor:state xmlns:vendor="urn:test">keep</vendor:state>'
        )


def _parts(path):
    with ZipFile(path) as package:
        return {name: package.read(name) for name in package.namelist()}


def _cells(path):
    book = openpyxl.load_workbook(path)
    try:
        return {sheet.title: list(sheet.values) for sheet in book}
    finally:
        book.close()


@pytest.mark.skipif(os.name != "posix", reason="POSIX file permissions")
def test_new_workbook_respects_umask(tmp_path):
    path = tmp_path / "new.xlsx"
    script = """
import sys
import pandas as pd
from wolfxl.pandas_engine import register_pandas_engine
register_pandas_engine()
pd.DataFrame({"n": [42]}).to_excel(sys.argv[1], engine="wolfxl", index=False)
"""
    subprocess.run([sys.executable, "-c", script, str(path)], umask=0o027, check=True)
    assert stat.S_IMODE(path.stat().st_mode) == 0o640


@pytest.mark.skipif(os.name != "posix", reason="POSIX file permissions")
@pytest.mark.parametrize("mode", ["w", "a"])
def test_replacing_workbook_preserves_permissions(tmp_path, mode):
    register_pandas_engine()
    path = tmp_path / "shared.xlsx"
    openpyxl.Workbook().save(path)
    path.chmod(0o660)
    with pd.ExcelWriter(path, engine="wolfxl", mode=mode) as writer:
        pd.DataFrame({"n": [42]}).to_excel(writer, sheet_name="Data", index=False)
    assert stat.S_IMODE(path.stat().st_mode) == 0o660
    assert _cells(path)["Data"] == [("n",), (42,)]


@pytest.mark.parametrize("policy", ["error", "new", "replace", "overlay"])
def test_append_matches_openpyxl_and_preserves_opaque_parts(tmp_path, policy):
    register_pandas_engine()
    wolf = tmp_path / "wolf.xlsx"
    oracle = tmp_path / "oracle.xlsx"
    _template(wolf)
    oracle.write_bytes(wolf.read_bytes())
    before = _parts(wolf)
    original = wolf.read_bytes()
    frame = pd.DataFrame([["updated", 12], ["second", 24]])
    for engine, path in [("openpyxl", oracle), ("wolfxl", wolf)]:
        if policy == "error":
            with pytest.raises(ValueError, match="already exists"):
                with pd.ExcelWriter(
                    path, engine=engine, mode="a", if_sheet_exists=policy
                ) as writer:
                    frame.to_excel(
                        writer, sheet_name="Data", startrow=1, startcol=1, index=False, header=False
                    )
        else:
            with pd.ExcelWriter(path, engine=engine, mode="a", if_sheet_exists=policy) as writer:
                frame.to_excel(
                    writer, sheet_name="Data", startrow=1, startcol=1, index=False, header=False
                )
    assert _cells(wolf) == _cells(oracle)
    if policy == "error":
        assert wolf.read_bytes() == original
        return
    after = _parts(wolf)
    preserved = [
        name
        for name in before
        if name.startswith(("xl/charts/", "xl/media/", "xl/pivotCache/", "customXml/"))
        or name == "xl/vbaProject.bin"
    ]
    assert preserved
    assert all(after[name] == before[name] for name in preserved)
    assert "customXml/extension.xml" not in _parts(oracle)
    if policy == "overlay":
        changed = {name for name in before if after.get(name) != before[name]}
        assert changed <= {"xl/worksheets/sheet1.xml", "xl/styles.xml"}


def test_append_stream_overlay_and_missing_sheet(tmp_path):
    register_pandas_engine()
    path = tmp_path / "template.xlsx"
    _template(path)
    stream = io.BytesIO(path.read_bytes())
    stream.seek(0, io.SEEK_END)
    with pd.ExcelWriter(stream, engine="wolfxl", mode="a", if_sheet_exists="overlay") as writer:
        assert writer.if_sheet_exists == "overlay"
        pd.DataFrame({"n": [9]}).to_excel(writer, sheet_name="Data", index=False)
        pd.DataFrame({"n": [10]}).to_excel(writer, sheet_name="Added", index=False)
    assert not stream.closed
    assert openpyxl.load_workbook(stream)["Data"]["A2"].value == 9
    stream.seek(0)
    assert openpyxl.load_workbook(stream)["Added"]["A2"].value == 10


def test_reader_preserves_headers_types_offsets_and_stream_cursor(tmp_path):
    register_pandas_engine()
    path = tmp_path / "types.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append([7, "date", "error", "missing"])
    sheet.append([3, datetime(2026, 10, 31), "#DIV/0!", None])
    sheet.append([4, None, None, "last"])
    book.save(path)
    expected = pd.read_excel(path, engine="openpyxl", header=None)
    pd.testing.assert_frame_equal(pd.read_excel(path, engine="wolfxl", header=None), expected)
    stream = io.BytesIO(b"prefix" + path.read_bytes())
    stream.seek(6)
    result = pd.read_excel(stream, engine="wolfxl", nrows=1)
    assert stream.tell() == 6 and not stream.closed
    assert result.shape == (1, 4)


def test_reader_excludes_chartsheets_from_names_and_indices(tmp_path):
    register_pandas_engine()
    path = tmp_path / "chartsheet.xlsx"
    book = openpyxl.Workbook()
    book.active.append(["number"])
    book.active.append([7])
    chart = BarChart()
    chart.add_data(Reference(book.active, min_col=1, min_row=1, max_row=2))
    book.create_chartsheet("Chart", 0).add_chart(chart)
    book.save(path)
    expected = pd.read_excel(path, engine="openpyxl")
    pd.testing.assert_frame_equal(pd.read_excel(path, engine="wolfxl"), expected)
    assert list(pd.read_excel(path, engine="wolfxl", sheet_name=None)) == ["Sheet"]
    with pytest.raises(ValueError, match="not found"):
        pd.read_excel(path, engine="wolfxl", sheet_name="Chart")


@pytest.mark.parametrize(
    "options",
    [{"mode": "w", "if_sheet_exists": "overlay"}, {"mode": "a", "if_sheet_exists": "invalid"}],
)
def test_invalid_append_options_do_not_touch_destination(tmp_path, options):
    register_pandas_engine()
    path = tmp_path / "unchanged.xlsx"
    original = b"prior artifact"
    path.write_bytes(original)
    with pytest.raises(ValueError, match="if_sheet_exists"):
        pd.ExcelWriter(path, engine="wolfxl", **options)
    assert path.read_bytes() == original


def test_append_exception_discards_staged_changes(tmp_path):
    register_pandas_engine()
    path = tmp_path / "template.xlsx"
    _template(path)
    original = path.read_bytes()
    with pytest.raises(RuntimeError, match="cancel"):
        with pd.ExcelWriter(path, engine="wolfxl", mode="a", if_sheet_exists="overlay") as writer:
            pd.DataFrame({"n": [99]}).to_excel(writer, sheet_name="Data", index=False)
            raise RuntimeError("cancel")
    assert path.read_bytes() == original
    assert list(tmp_path.iterdir()) == [path]


def test_home_relative_path(tmp_path, monkeypatch):
    monkeypatch.setenv("HOME", str(tmp_path))
    monkeypatch.setenv("USERPROFILE", str(tmp_path))
    register_pandas_engine()
    frame = pd.DataFrame({"n": [42]})
    frame.to_excel("~/sales.xlsx", engine="wolfxl", index=False)
    assert (tmp_path / "sales.xlsx").is_file()
    pd.testing.assert_frame_equal(frame, pd.read_excel("~/sales.xlsx", engine="wolfxl"))


def test_write_to_forward_only_stream():
    class ForwardOnly(io.BytesIO):
        def seekable(self):
            return False

        def seek(self, *args):
            raise io.UnsupportedOperation("not seekable")

    register_pandas_engine()
    stream = ForwardOnly()
    pd.DataFrame({"n": [42]}).to_excel(stream, engine="wolfxl", index=False)
    assert openpyxl.load_workbook(io.BytesIO(stream.getvalue())).active["A2"].value == 42
