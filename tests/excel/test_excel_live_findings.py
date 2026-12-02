"""Fixes for what live agent testing found (evals/live/REPORT.md, F1-F4 and F6).

COM objects are faked with plain classes; the real Excel behaviour behind each
fix was confirmed live before the fix was written.
"""

from __future__ import annotations

from types import SimpleNamespace
from typing import Any

import pytest

from office_mcp.comthread import InlineRunner
from office_mcp.excel import dispatch, service
from office_mcp.excel.controller import ExcelController, ExcelError, _untext
from office_mcp.excel.service import ExcelService


def _controller(app_api: Any = None) -> ExcelController:
    ctrl = object.__new__(ExcelController)
    ctrl._app = SimpleNamespace(api=app_api or SimpleNamespace())
    return ctrl


class _ComError(Exception):
    """Looks like pywintypes.com_error: Excel's text in args[2][2]."""


_ComError.__name__ = "com_error"


# -- F1: calculate with no sheet --------------------------------------------------


def test_workbook_calculate_uses_the_application():
    calls = []
    ctrl = _controller(SimpleNamespace(Calculate=lambda: calls.append("app")))
    ctrl._book = SimpleNamespace(api=SimpleNamespace())  # Workbook has no Calculate
    assert ctrl.calc_calculate("workbook") == {"success": True}
    assert calls == ["app"]


# -- F3: formulas into Text-formatted cells -----------------------------------------


class _Cell:
    def __init__(self, fmt: str) -> None:
        self.NumberFormat = fmt


class _Range:
    def __init__(self, formats: list[str]) -> None:
        self.Cells = [_Cell(f) for f in formats]
        self.Count = len(formats)

    @property
    def NumberFormat(self) -> Any:
        fmts = {c.NumberFormat for c in self.Cells}
        return fmts.pop() if len(fmts) == 1 else None

    @NumberFormat.setter
    def NumberFormat(self, value: str) -> None:
        for c in self.Cells:
            c.NumberFormat = value


def test_text_cells_become_general_before_a_formula():
    rng = _Range(["@", "@", "@"])
    assert _untext(rng) == 3
    assert rng.NumberFormat == "General"


def test_only_the_text_cells_of_a_mixed_range_change():
    rng = _Range(["@", "0.00", "@"])
    assert _untext(rng) == 2
    assert [c.NumberFormat for c in rng.Cells] == ["General", "0.00", "General"]


def test_cells_that_are_not_text_are_left_alone():
    rng = _Range(["0.00", "0.00"])
    assert _untext(rng) == 0
    assert rng.NumberFormat == "0.00"


# -- F2: charts never leave an empty chart behind ------------------------------------


class _Shape:
    def __init__(self, fail: bool) -> None:
        self.deleted = False
        self.Name = "Chart 1"
        self.Chart = SimpleNamespace(SetSourceData=self._set, PivotLayout=None)
        self._fail = fail

    def _set(self, source: Any) -> None:
        if self._fail:
            raise _ComError(-2147352567, "Exception occurred.", (0, None, None, None, 0, 0))

    def Delete(self) -> None:
        self.deleted = True


def _chart_sheet(shape: _Shape, log: list[str]) -> Any:
    sheet = SimpleNamespace(Name="Summary", Parent=SimpleNamespace(Name="Book1"))
    sheet.Activate = lambda: log.append("activate Summary")
    sheet.Shapes = SimpleNamespace(AddChart=lambda **kw: log.append("add") or shape)
    return sheet


def test_a_failed_chart_is_deleted_and_the_error_names_the_source():
    log: list[str] = []
    shape = _Shape(fail=True)
    sheet = _chart_sheet(shape, log)
    source = SimpleNamespace(Worksheet=sheet, Select=lambda: log.append("select source"))
    prev_sel = SimpleNamespace(Select=lambda: log.append("reselect"))
    prev_sheet = SimpleNamespace(Activate=lambda: log.append("back to Data"))
    ctrl = _controller(SimpleNamespace(ActiveSheet=prev_sheet, Selection=prev_sel))
    with pytest.raises(ExcelError, match="could not chart 'Summary'!G1:H4: Exception occurred"):
        ctrl._add_chart(sheet, 51, (0, 0, 400, 300), source, "'Summary'!G1:H4")
    assert shape.deleted
    # selection moved to the source before AddChart (not left inside a pivot), then put back
    assert log == ["activate Summary", "select source", "add", "back to Data", "reselect"]


def test_a_good_chart_is_kept():
    log: list[str] = []
    shape = _Shape(fail=False)
    sheet = _chart_sheet(shape, log)
    source = SimpleNamespace(Worksheet=sheet, Select=lambda: None)
    ctrl = _controller(SimpleNamespace(ActiveSheet=None, Selection=None))
    assert ctrl._add_chart(sheet, 51, (0, 0, 400, 300), source, "x") is shape
    assert not shape.deleted


def test_setting_the_source_of_a_pivot_chart_explains_why_not(monkeypatch):
    shape = _Shape(fail=True)
    shape.Chart.PivotLayout = SimpleNamespace(PivotTable=SimpleNamespace(Name="RevenuePivot"))
    ctrl = _controller(SimpleNamespace(Range=lambda addr: addr))
    monkeypatch.setattr(ctrl, "_find_chart_shape", lambda name: (None, shape), raising=False)
    with pytest.raises(ExcelError, match="PivotChart of pivot table 'RevenuePivot'"):
        ctrl.chart_set_source("Chart 1", "Summary", "G1:H4")


# -- F6: status with nothing open ---------------------------------------------------


def test_status_with_excel_closed_is_an_answer(monkeypatch):
    monkeypatch.setattr(service, "open_books", lambda: [])
    monkeypatch.setattr(service, "running_apps", lambda: [])
    out = ExcelService(runner=InlineRunner()).read("status")
    assert out["workbooks"] == [] and out["excel_running"] is False
    assert 'excel_write(command="new")' in out["next"]


def test_status_with_excel_open_but_empty(monkeypatch):
    monkeypatch.setattr(service, "open_books", lambda: [])
    monkeypatch.setattr(service, "running_apps", lambda: ["xl"])
    assert ExcelService(runner=InlineRunner()).read("status")["excel_running"] is True


# -- F4: format read ---------------------------------------------------------------


class _Display:
    def __init__(self, bold: Any = False, fill: Any = None, numfmt: Any = "General") -> None:
        self.Font = SimpleNamespace(Bold=bold, Italic=False, Name="Aptos", Size=11.0, Color=0)
        if fill is _MIX:
            self.Interior = SimpleNamespace(ColorIndex=None, Color=0)
        elif fill is None:
            self.Interior = SimpleNamespace(ColorIndex=-4142, Color=0xFFFFFF)
        else:
            self.Interior = SimpleNamespace(ColorIndex=20, Color=fill)
        self.NumberFormat = numfmt
        self.HorizontalAlignment = 1
        self.VerticalAlignment = -4107
        self.WrapText = False


_MIX = object()


class _Grid:
    """A range of rows x cols, each cell with its own _Display."""

    def __init__(self, cells: list[list[_Display]], whole: _Display) -> None:
        self._cells = cells
        self.DisplayFormat = whole
        self.Row, self.Column = 1, 1
        self.Rows = SimpleNamespace(Count=len(cells))
        self.Columns = SimpleNamespace(Count=len(cells[0]))
        self.Count = len(cells) * len(cells[0])
        self.Address = "$A$1:$" + "ABCDEFGH"[len(cells[0]) - 1] + f"${len(cells)}"
        self.Worksheet = SimpleNamespace(Cells=lambda r, c: (r, c), Range=self._range)

    def Cells(self, r: int, c: int) -> Any:
        return SimpleNamespace(DisplayFormat=self._cells[r - 1][c - 1])

    @staticmethod
    def _range(a: tuple, b: tuple) -> Any:
        def name(rc: tuple) -> str:
            return f"${'ABCDEFGH'[rc[1] - 1]}${rc[0]}"

        return SimpleNamespace(Address=name(a) if a == b else f"{name(a)}:{name(b)}")


def _read_format(monkeypatch, grid: _Grid) -> dict:
    ctrl = SimpleNamespace(_resolve_range=lambda s, a, clip_to_used: SimpleNamespace(api=grid))
    monkeypatch.setattr(dispatch, "controller_for", lambda book: ctrl)
    monkeypatch.setattr(dispatch, "_sheet_name", lambda c, s: "Raw")
    normal = SimpleNamespace(Name="Aptos", Size=11.0)
    book = SimpleNamespace(api=SimpleNamespace(Styles=lambda n: SimpleNamespace(Font=normal)))
    return dispatch.dispatch_read(book, "format", {"range": "A1:C3"})


def test_uniform_formatting_is_one_entry(monkeypatch):
    whole = _Display(bold=True, numfmt="0.00")
    out = _read_format(monkeypatch, _Grid([[whole]], whole))
    assert out["all"] == {"bold": True, "number_format": "0.00"}
    assert out["cells"] == []


def test_mixed_formatting_is_grouped_into_blocks(monkeypatch):
    head, plain, filled = _Display(bold=True), _Display(), _Display(fill=0xF7EAD9)
    cells = [[head, head, head], [plain, filled, plain], [plain, filled, plain]]
    whole = _Display(bold=None, fill=_MIX)
    out = _read_format(monkeypatch, _Grid(cells, whole))
    assert out["all"] == {}
    assert out["cells"] == [
        {"range": "A1:C1", "bold": True},
        {"range": "B2:B3", "fill": "#D9EAF7"},
    ]


def test_format_needs_a_range():
    with pytest.raises(Exception, match="needs range"):
        dispatch.dispatch_read(SimpleNamespace(), "format", {})


def test_past_the_limit_the_first_rows_come_back_with_the_rest_named(monkeypatch):
    monkeypatch.setattr(dispatch, "_MAX_FORMAT_CELLS", 4)  # 2 columns -> 2 rows per call
    bold, plain = _Display(bold=True), _Display()
    cells = [[bold, plain], [bold, plain], [plain, plain], [plain, bold]]
    out = _read_format(monkeypatch, _Grid(cells, _Display(bold=None)))
    assert out["cells"] == [{"range": "A1:A2", "bold": True}]
    assert out["truncated"]["read"] == "A1:B2"
    assert out["truncated"]["rest"] == "A3:B4"


def test_within_the_limit_nothing_is_truncated(monkeypatch):
    bold, plain = _Display(bold=True), _Display()
    out = _read_format(monkeypatch, _Grid([[bold, plain]], _Display(bold=None)))
    assert "truncated" not in out
