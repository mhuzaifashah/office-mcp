"""Restore points: put a workbook back the way it was before a failed batch.

Excel can't undo automation, so before each `excel_exec` batch the service
saves a copy of the workbook (`SaveCopyAs`: a temp file, unsaved edits
included; the workbook itself and its file are untouched). A batch that
succeeds deletes the copy. A batch that fails keeps it, and
`excel_write(command="restore")` puts the open workbook back in place:

- sheets the batch added are deleted, renamed sheets get their names back,
  deleted sheets are copied back from the copy;
- each sheet the batch touched is cleared and its cells copied back from the
  copy (`Range.Copy(Destination)`, no clipboard): values, formulas, formats,
  merges, validation, conditional formats, tables, charts and pivot tables;
- copied formulas and charts point at the copy, so those links are changed
  back to the workbook itself; pivot tables are reconnected to their source;
- workbook names, sheet order, visibility and tab colors, the calculation
  mode and the saved flag are set back.

Structural ops (rows, columns, sheets, tables) can change formulas on any
sheet, so after one of them every sheet is restored.

TODO(live-test): verified against real Excel with cells, formats, a table, a
chart, a pivot table, validation and names. Not yet exercised by an agent
through an MCP client; when that happens, watch which ops agents fail on most
and whether restore handles the leftovers (protected sheets, slicers, form
controls, external-data pivots are the likeliest gaps).
"""

from __future__ import annotations

import contextlib
import os
import shutil
import tempfile
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

__all__ = ["RestorePoint", "create", "discard", "note_op", "restore"]

# Ops whose effect can reach formulas, names or charts on other sheets.
_STRUCTURAL = frozenset(
    {
        "insert_rows",
        "delete_rows",
        "insert_columns",
        "delete_columns",
        "delete_sheet",
        "rename_sheet",
        "move_sheet",
        "create_table",
        "delete_table",
        "rename_table",
        "resize_table",
        "table_add_column",
        "table_add_row",
    }
)
_COPY_EXTENSIONS = (".xlsx", ".xlsm", ".xlsb", ".xls")
_XL_NONE = -4142


@dataclass
class RestorePoint:
    """A workbook's state just before a batch, kept as a temp copy."""

    book_key: str
    path: str
    sheets: list[str]
    active_sheet: str | None
    saved: bool
    calc_mode: int | None
    touched: set[str] = field(default_factory=set)
    all_sheets: bool = False
    renames: dict[str, str] = field(default_factory=dict)  # current name -> name before

    def original(self, name: str) -> str:
        return self.renames.get(name, name)


def _pivot_tables(ws: Any) -> Any:
    """`ws.PivotTables`: a method under late binding, a collection under xlwings' makepy."""
    pivots = ws.PivotTables
    try:
        return pivots()
    except TypeError:
        return pivots


def _worksheets(wb: Any) -> list[Any]:
    sheets = wb.Worksheets
    return [sheets.Item(i) for i in range(1, int(sheets.Count) + 1)]


def create(book: Any) -> RestorePoint:
    """Save a temp copy of `book` as it is now."""
    wb = book.api
    suffix = Path(str(wb.FullName)).suffix.lower()
    ext = suffix if suffix in _COPY_EXTENSIONS else ".xlsx"
    folder = tempfile.mkdtemp(prefix="office-mcp-xl-restore-")
    # A unique name: Excel can't open two workbooks with the same name.
    path = os.path.join(folder, f"office-mcp-before-{uuid.uuid4().hex[:8]}{ext}")
    saved = bool(wb.Saved)
    wb.SaveCopyAs(path)
    if saved:
        wb.Saved = True
    try:
        active = str(wb.ActiveSheet.Name)
    except Exception:  # noqa: BLE001 - a chart sheet, or no window
        active = None
    try:
        calc = int(book.app.api.Calculation)
    except Exception:  # noqa: BLE001
        calc = None
    return RestorePoint(
        book_key=str(wb.FullName),
        path=path,
        sheets=[str(ws.Name) for ws in _worksheets(wb)],
        active_sheet=active,
        saved=saved,
        calc_mode=calc,
    )


def discard(point: RestorePoint | None) -> None:
    if point is not None:
        shutil.rmtree(os.path.dirname(point.path), ignore_errors=True)


def note_op(point: RestorePoint, ctrl: Any, op: dict[str, Any], sheet_of: Any) -> None:
    """Record which sheets `op` may change, before it runs.

    `sheet_of(ctrl, op)` returns the sheet names the op works on; any error
    there means "can't tell", and every sheet is restored.
    """
    if op.get("op") in _STRUCTURAL:
        point.all_sheets = True
    if point.all_sheets:
        return
    try:
        names = sheet_of(ctrl, op)
    except Exception:  # noqa: BLE001
        point.all_sheets = True
        return
    point.touched.update(point.original(n) for n in names)


def note_rename(point: RestorePoint, old: str, new: str) -> None:
    point.renames[new] = point.renames.pop(old, old)


# -- restoring -------------------------------------------------------------------


def restore(book: Any, point: RestorePoint) -> dict[str, Any]:
    """Put `book` back to `point`, in place. Returns what was restored."""
    wb = book.api
    app = book.app.api
    alerts, screen = app.DisplayAlerts, app.ScreenUpdating
    app.DisplayAlerts = False
    app.ScreenUpdating = False
    problems: list[str] = []
    report: dict[str, Any] = {"ok": True, "command": "restore"}
    # Excel closes a pristine new workbook (Book1, no changes) when it opens
    # another file. Marking it changed keeps it open; the saved flag is set
    # back at the end.
    wb.Saved = False
    copy = app.Workbooks.Open(point.path, 0, True)  # UpdateLinks=0, ReadOnly
    if os.path.normcase(str(copy.FullName)) != os.path.normcase(point.path):
        app.ScreenUpdating, app.DisplayAlerts = screen, alerts
        raise RuntimeError(f"opened {copy.FullName!r} instead of the restore copy")
    try:
        # The copy's window stays as it is: hiding it made Excel close the
        # user's workbook along with the copy. ScreenUpdating is off, so it
        # doesn't flash. Opening the copy made it active; give the user's
        # workbook the focus back.
        wb.Activate()
        removed, recreated = _restore_sheet_set(wb, copy, point, problems)
        targets = (
            point.sheets if point.all_sheets else [s for s in point.sheets if s in point.touched]
        )
        restored = []
        for name in targets:
            if name in recreated:
                continue
            if _restore_sheet(wb.Worksheets(name), copy.Worksheets(name), problems):
                restored.append(name)
        for name in restored + recreated:
            _reconnect_pivots(wb.Worksheets(name), copy.Worksheets(name), problems)
        _restore_names(wb, copy, problems)
        _restore_sheet_props(wb, copy, point, problems)
        with contextlib.suppress(Exception):
            wb.ChangeLink(str(copy.FullName), str(wb.FullName), 1)  # xlLinkTypeExcelLinks
    finally:
        _close_copy(app, point.path, problems)
        _drop_links_to(wb, point.path)
        if point.calc_mode is not None:
            with contextlib.suppress(Exception):
                if int(app.Calculation) != point.calc_mode:
                    app.Calculation = point.calc_mode
        if point.active_sheet:
            with contextlib.suppress(Exception):
                wb.Worksheets(point.active_sheet).Activate()
        app.ScreenUpdating = screen
        app.DisplayAlerts = alerts
    with contextlib.suppress(Exception):
        wb.Saved = point.saved
    report["restored_sheets"] = restored
    if removed:
        report["removed_sheets"] = removed
    if recreated:
        report["recreated_sheets"] = recreated
    if problems:
        report["problems"] = problems
    return report


def _restore_sheet_set(
    wb: Any, copy: Any, point: RestorePoint, problems: list[str]
) -> tuple[list[str], list[str]]:
    """Delete added sheets, undo renames, copy back deleted sheets."""
    removed: list[str] = []
    for ws in _worksheets(wb):
        name = str(ws.Name)
        if point.original(name) not in point.sheets:
            try:
                ws.Delete()
                removed.append(name)
            except Exception as exc:  # noqa: BLE001
                problems.append(f"couldn't delete added sheet {name!r}: {exc}")
    renamed = [
        (ws, point.original(str(ws.Name)))
        for ws in _worksheets(wb)
        if point.original(str(ws.Name)) != str(ws.Name)
    ]
    # Two passes, so swapping two names can't collide.
    for i, (ws, _) in enumerate(renamed):
        with contextlib.suppress(Exception):
            ws.Name = f"~omcp{i}"
    for ws, name in renamed:
        try:
            ws.Name = name
        except Exception as exc:  # noqa: BLE001
            problems.append(f"couldn't rename a sheet back to {name!r}: {exc}")
    present = {str(ws.Name) for ws in _worksheets(wb)}
    recreated: list[str] = []
    for name in point.sheets:
        if name in present:
            continue
        try:
            last = wb.Worksheets(int(wb.Worksheets.Count))
            copy.Worksheets(name).Copy(After=last)
            recreated.append(name)
        except Exception as exc:  # noqa: BLE001
            problems.append(f"couldn't copy back deleted sheet {name!r}: {exc}")
    return removed, recreated


def _restore_sheet(ws: Any, src: Any, problems: list[str]) -> bool:
    name = str(ws.Name)
    try:
        if ws.ProtectContents:
            problems.append(f"sheet {name!r} is protected; its cells were not restored")
            return False
        pivots = _pivot_tables(ws)
        for i in range(int(pivots.Count), 0, -1):
            pivots.Item(i).TableRange2.Clear()
        tables = ws.ListObjects
        for i in range(int(tables.Count), 0, -1):
            tables.Item(i).Unlist()  # keeps references from other sheets valid
        shapes = ws.Shapes
        for i in range(int(shapes.Count), 0, -1):
            shapes.Item(i).Delete()
        ws.Cells.Clear()
        src.Cells.Copy(ws.Cells)
    except Exception as exc:  # noqa: BLE001
        problems.append(f"sheet {name!r}: {exc}")
        return False
    _rename_like(ws.ListObjects, src.ListObjects, lambda t: t.Range, problems, name)
    return True


def _rename_like(items: Any, originals: Any, area: Any, problems: list[str], sheet: str) -> None:
    """Copies get fresh names (`Table1_`); give them the originals', by position."""
    by_cell = {}
    for i in range(1, int(originals.Count) + 1):
        o = originals.Item(i)
        by_cell[str(area(o).Cells(1, 1).Address)] = str(o.Name)
    for i in range(1, int(items.Count) + 1):
        item = items.Item(i)
        want = by_cell.get(str(area(item).Cells(1, 1).Address))
        if want and str(item.Name) != want:
            try:
                item.Name = want
            except Exception as exc:  # noqa: BLE001
                problems.append(
                    f"sheet {sheet!r}: couldn't rename {item.Name!r} to {want!r}: {exc}"
                )


def _reconnect_pivots(ws: Any, src: Any, problems: list[str]) -> None:
    """A copied pivot table reads from the temp copy; point it back at its source."""
    originals = _pivot_tables(src)
    by_cell = {}
    for i in range(1, int(originals.Count) + 1):
        p = originals.Item(i)
        by_cell[str(p.TableRange1.Cells(1, 1).Address)] = (str(p.Name), p.SourceData)
    pivots = _pivot_tables(ws)
    for i in range(1, int(pivots.Count) + 1):
        pt = pivots.Item(i)
        found = by_cell.get(str(pt.TableRange1.Cells(1, 1).Address))
        if not found:
            continue
        name, source = str(found[0]), str(found[1])
        wb = ws.Parent
        try:
            pt.Name = name
        except Exception as exc:  # noqa: BLE001
            problems.append(f"pivot table on {ws.Name!r} couldn't be renamed to {name!r}: {exc}")
        error = None
        for attempt in (source, _in_workbook(source, str(wb.Name))):
            try:
                pt.SourceData = attempt
                if _local_source(pt):
                    break
            except Exception as exc:  # noqa: BLE001
                error = exc
        else:
            try:
                pt.ChangePivotCache(wb.PivotCaches().Create(1, _in_workbook(source, str(wb.Name))))
            except Exception as exc:  # noqa: BLE001
                error = exc
            if not _local_source(pt):
                problems.append(
                    f"pivot table {name!r} on {ws.Name!r} still reads from the restore copy; "
                    f"change its source back to {source!r}" + (f" ({error})" if error else "")
                )


def _local_source(pt: Any) -> bool:
    try:
        source = str(pt.SourceData)
    except Exception:  # noqa: BLE001
        return False
    return "office-mcp-before-" not in source


def _in_workbook(source: str, book: str) -> str:
    """Qualify a pivot source with the workbook: `'Book1'!Table1`,
    `'[Book1]Sheet1'!R1C1:R9C3`. Unqualified, Excel reads it from the active
    workbook, which during a restore can be the copy."""
    if "!" not in source:
        return f"'{book}'!{source}"
    sheet, ref = source.rsplit("!", 1)
    return f"'[{book}]{sheet.strip(chr(39))}'!{ref}"


def _restore_names(wb: Any, copy: Any, problems: list[str]) -> None:
    before = {}
    names = copy.Names
    for i in range(1, int(names.Count) + 1):
        n = names.Item(i)
        before[str(n.Name)] = str(n.RefersTo)
    now = wb.Names
    for i in range(int(now.Count), 0, -1):
        n = now.Item(i)
        if str(n.Name) not in before:
            with contextlib.suppress(Exception):
                n.Delete()
    current = {
        str(now.Item(i).Name): str(now.Item(i).RefersTo) for i in range(1, int(now.Count) + 1)
    }
    for name, refers_to in before.items():
        if current.get(name) == refers_to:
            continue
        try:
            if "!" in name:
                sheet, local = name.rsplit("!", 1)
                wb.Worksheets(sheet.strip("'")).Names.Add(local, refers_to)
            else:
                wb.Names.Add(name, refers_to)
        except Exception as exc:  # noqa: BLE001
            problems.append(f"couldn't restore name {name!r}: {exc}")


def _restore_sheet_props(wb: Any, copy: Any, point: RestorePoint, problems: list[str]) -> None:
    """Sheet order, visibility and tab color."""
    for pos, name in enumerate(point.sheets, start=1):
        try:
            ws, src = wb.Worksheets(name), copy.Worksheets(name)
            if str(wb.Worksheets(pos).Name) != name:
                ws.Move(Before=wb.Worksheets(pos))
            if int(src.Tab.ColorIndex) == _XL_NONE:
                if int(ws.Tab.ColorIndex) != _XL_NONE:
                    ws.Tab.ColorIndex = _XL_NONE
            elif ws.Tab.Color != src.Tab.Color:
                ws.Tab.Color = src.Tab.Color
        except Exception as exc:  # noqa: BLE001
            problems.append(f"sheet {name!r} order or tab color: {exc}")
    # Show sheets before hiding others: the last visible sheet can't be hidden.
    pairs = []
    for name in point.sheets:
        with contextlib.suppress(Exception):
            pairs.append((wb.Worksheets(name), int(copy.Worksheets(name).Visible)))
    for ws, visible in sorted(pairs, key=lambda p: p[1] != -1):  # xlSheetVisible first
        try:
            if int(ws.Visible) != visible:
                ws.Visible = visible
        except Exception as exc:  # noqa: BLE001
            problems.append(f"sheet {ws.Name!r} visibility: {exc}")


def _close_copy(app: Any, path: str, problems: list[str]) -> None:
    """Close the temp copy, found by its path at close time.

    Found by path rather than through the reference `Open` returned, so only
    a workbook at the copy's own path is ever closed.
    """
    books = app.Workbooks
    for i in range(int(books.Count), 0, -1):
        candidate = books.Item(i)
        if os.path.normcase(str(candidate.FullName)) == os.path.normcase(path):
            candidate.Close(False)
            return
    problems.append("the restore copy was already closed")


def _drop_links_to(wb: Any, path: str) -> None:
    """Remove any link still pointing at the temp copy (an orphaned pivot cache)."""
    try:
        links = wb.LinkSources(1) or ()
    except Exception:  # noqa: BLE001
        return
    for link in links:
        if os.path.normcase(str(link)) == os.path.normcase(path):
            with contextlib.suppress(Exception):
                wb.BreakLink(link, 1)
