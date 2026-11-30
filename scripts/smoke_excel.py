"""Live smoke test of the Excel tools' backend against real Excel.

Starts its own hidden Excel (never touches the user's workbooks), runs every
area once (cells, formulas, formatting, tables, charts, pivots, reads, a failed
batch and restore, snapshot, save_as, export_pdf), then closes it.

    uv run python scripts/smoke_excel.py

The snapshot is written next to the temp output folder it prints.
"""

import json
import os
import tempfile
import time

import xlwings as xw

from office_mcp.excel import service as svc_mod
from office_mcp.excel.service import ExcelService

state = {}


def find_book(name=None):
    if "book" not in state:
        app = xw.App(visible=False, add_book=False)
        state["app"] = app
        state["book"] = app.books.add()
        state["book"].sheets[0].name = "Sales"
    return state["book"]


svc_mod.find_book = find_book
out_dir = tempfile.mkdtemp(prefix="omcp-xl-live-")
s = ExcelService(save_dirs=(out_dir,))
results = []


def step(name, fn):
    t0 = time.perf_counter()
    try:
        r = fn()
        ok = True
    except Exception as e:  # noqa: BLE001
        r = f"{type(e).__name__}: {e} | {getattr(e, 'details', '')}"
        ok = False
    dt = time.perf_counter() - t0
    short = r if isinstance(r, str) else json.dumps(r, default=str)[:300]
    print(f"[{'OK ' if ok else 'ERR'}] {name} ({dt:.2f}s): {short}")
    results.append(ok)
    return r


try:
    step(
        "write+formula+format+chart",
        lambda: s.exec(
            [
                {
                    "op": "write",
                    "range": "A1",
                    "values": [
                        ["Region", "Q1", "Q2"],
                        ["North", 120, 135],
                        ["South", 98, 110],
                        ["East", 143, 150],
                    ],
                },
                {"op": "write", "range": "D1", "values": "Total"},
                {"op": "fill_formula", "range": "D2:D4", "formula": "=B2+C2"},
                {
                    "op": "format",
                    "range": "A1:D1",
                    "bold": True,
                    "fill": "#DDEBF7",
                    "align": "center",
                },
                {"op": "format", "range": "B2:D4", "number_format": "#,##0"},
                {"op": "autofit", "range": "A:D"},
                {
                    "op": "create_chart",
                    "range": "A1:C4",
                    "type": "column_clustered",
                    "title": "Sales by region",
                    "at": "F2:L16",
                    "name": "SalesChart",
                },
            ]
        ),
    )
    step("read with formulas", lambda: s.read("read", range="A1:D4", formulas=True))
    step("read used range (no range)", lambda: s.read("read"))
    step("status", lambda: s.read("status"))
    step("sheets", lambda: s.read("sheets"))
    step("find", lambda: s.read("find", text="South"))
    step("summary", lambda: s.read("summary", range="D2:D4"))
    step("charts", lambda: s.read("charts"))
    step(
        "table + pivot",
        lambda: s.exec(
            [
                {
                    "op": "create_table",
                    "range": "A1:D4",
                    "name": "SalesTbl",
                    "style": "TableStyleMedium2",
                },
                {"op": "add_sheet", "name": "Pivot"},
                {
                    "op": "create_pivot",
                    "name": "SalesPivot",
                    "table": "SalesTbl",
                    "dest_sheet": "Pivot",
                    "dest_cell": "A3",
                },
                {"op": "pivot_add_field", "pivot": "SalesPivot", "field": "Region", "area": "row"},
                {
                    "op": "pivot_add_field",
                    "pivot": "SalesPivot",
                    "field": "Q1",
                    "area": "value",
                    "function": "sum",
                },
            ]
        ),
    )
    step("tables", lambda: s.read("tables"))
    step("table_data", lambda: s.read("table_data", table="SalesTbl"))
    step("pivots", lambda: s.read("pivots"))
    step("pivot_fields", lambda: s.read("pivot_fields", pivot="SalesPivot"))
    # restore: a failed batch that changes cells, formats, rows, sheets, a chart
    # and a name, then excel_write(command="restore") puts it all back.
    step(
        "setup for restore",
        lambda: s.exec(
            [
                {"op": "add_sheet", "name": "Calc"},
                {"op": "write", "sheet": "Calc", "range": "A1", "values": "=Sales!B3*2"},
                {"op": "add_name", "name": "Rate", "refers_to": "=Sales!$B$2"},
            ]
        ),
    )

    def snapshot_state():
        def raw():
            wb = state["book"].api
            return {
                "saved": bool(wb.Saved),
                "fill_A1": wb.Worksheets("Sales").Range("A1").Interior.ColorIndex,
                "bold_B2": wb.Worksheets("Sales").Range("B2").Font.Bold,
                "links": wb.LinkSources(1),
            }

        sheets = [x["name"] for x in s.read("sheets")]
        return {
            "sheets": sheets,
            "cells": {n: s.read("read", sheet=n, formulas=True) for n in sheets},
            "tables": s.read("tables"),
            "charts": s.read("charts"),
            "pivots": s.read("pivots"),
            "names": s.read("names"),
            "raw": s._run(raw),
        }

    s._run(lambda: setattr(state["book"].api, "Saved", True))
    before = snapshot_state()
    chart = before["charts"][0]["name"]
    err = step(
        "failing batch (expected ERR)",
        lambda: s.exec(
            [
                {"op": "write", "sheet": "Sales", "range": "B2", "values": 999},
                {"op": "format", "sheet": "Sales", "range": "A1:D1", "fill": "#FF0000"},
                {"op": "insert_rows", "sheet": "Sales", "range": "3:3"},
                {"op": "add_sheet", "name": "Extra"},
                {"op": "rename_sheet", "sheet": "Pivot", "name": "PivotX"},
                {"op": "delete_chart", "chart": chart},
                {"op": "update_name", "name": "Rate", "refers_to": "=Sales!$C$2"},
                {"op": "table_style", "table": "Nope", "style": "TableStyleLight1"},
            ]
        ),
    )
    results[-1] = "restore_available': True" in str(err)
    print("   restore offered:", results[-1])
    step("restore", lambda: s.write("restore"))
    after = snapshot_state()
    same = {k: before[k] == after[k] for k in before}
    results.append(all(same.values()))
    print("   identical after restore:", same)
    if not all(same.values()):
        for k, ok in same.items():
            if not ok:
                print(f"   {k}: before={before[k]}\n   {k}: after ={after[k]}")
    r = step("restore twice is refused (expected ERR)", lambda: s.write("restore"))
    results[-1] = "nothing to restore" in str(r)
    shots = step(
        "snapshot",
        lambda: [
            (p, open(os.path.join(out_dir, f"snapshot_{p}.png"), "wb").write(b))
            for p, b in s.snapshot(sheet="Sales", address="A1:L18")
        ],
    )
    step("save_as", lambda: s.write("save_as", path=os.path.join(out_dir, "live.xlsx")))
    step(
        "export_pdf",
        lambda: s.write("export_pdf", path=os.path.join(out_dir, "live.pdf"), sheet="Sales"),
    )
    step("save", lambda: s.write("save"))
    r = step(
        "snapshot keeps Saved",
        lambda: (
            s.snapshot(sheet="Sales", address="A1:D4"),
            s._run(lambda: bool(state["book"].api.Saved)),
        )[1],
    )
    results.append(r is True)
    step(
        "save_as outside dir (expected ERR)",
        lambda: s.write("save_as", path="C:\\Windows\\Temp\\x.xlsx"),
    )
    print("files:", os.listdir(out_dir))
finally:

    def cleanup():
        if "book" in state:
            state["book"].close()
            state["app"].quit()

    s._run(cleanup)
    s.close()
print("output folder:", out_dir)
# Two steps fail on purpose (the rollback batch and the save outside the folder).
print("unexpected failures:", results.count(False) - 1)  # save_as outside dir
