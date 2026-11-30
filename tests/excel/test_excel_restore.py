"""Restore points: kept when a batch fails, dropped when it succeeds."""

from __future__ import annotations

import pytest

from office_mcp.comthread import InlineRunner
from office_mcp.excel import dispatch, restore, service
from office_mcp.excel.dispatch import OpSpec
from office_mcp.excel.errors import ExcelError, ExcelOpError
from office_mcp.excel.service import ExcelService


@pytest.fixture
def points(monkeypatch, book):
    """Fake restore points: record creates, discards and restores."""
    book.api.FullName = book.fullname
    log: list[tuple[str, int]] = []
    made: list[restore.RestorePoint] = []

    def create(b):
        point = restore.RestorePoint(
            b.fullname, f"C:\\tmp\\{len(made)}.xlsx", ["Data"], None, True, None
        )
        made.append(point)
        log.append(("create", len(made) - 1))
        return point

    monkeypatch.setattr(restore, "create", create)
    monkeypatch.setattr(restore, "discard", lambda p: p and log.append(("discard", made.index(p))))
    monkeypatch.setattr(
        restore,
        "restore",
        lambda b, p: log.append(("restore", made.index(p))) or {"ok": True, "command": "restore"},
    )
    monkeypatch.setattr(service, "find_book", lambda name=None: book)
    monkeypatch.setitem(dispatch.OPS, "fine", OpSpec(lambda c, o: None))
    monkeypatch.setitem(
        dispatch.OPS, "boom", OpSpec(lambda c, o: (_ for _ in ()).throw(ExcelError("no")))
    )
    return log


def _svc() -> ExcelService:
    return ExcelService(runner=InlineRunner())


def test_a_successful_batch_drops_its_restore_point(points):
    _svc().exec([{"op": "fine"}])
    assert points == [("create", 0), ("discard", 0)]


def test_a_failed_batch_keeps_it_and_says_so(points):
    svc = _svc()
    with pytest.raises(ExcelError) as info:
        svc.exec([{"op": "fine"}, {"op": "boom"}])
    assert info.value.details["restore_available"] is True
    assert info.value.details["applied"] == [0]
    assert points == [("create", 0)]
    assert svc.write("restore") == {"ok": True, "command": "restore"}
    assert points[-2:] == [("restore", 0), ("discard", 0)]


def test_restore_works_once(points):
    svc = _svc()
    with pytest.raises(ExcelError):
        svc.exec([{"op": "boom"}])
    svc.write("restore")
    with pytest.raises(ExcelOpError, match="nothing to restore"):
        svc.write("restore")


def test_the_next_batch_replaces_the_restore_point(points):
    svc = _svc()
    with pytest.raises(ExcelError):
        svc.exec([{"op": "boom"}])
    svc.exec([{"op": "fine"}])
    assert points == [("create", 0), ("discard", 0), ("create", 1), ("discard", 1)]
    with pytest.raises(ExcelOpError, match="nothing to restore"):
        svc.write("restore")


def test_a_malformed_batch_makes_no_copy(points):
    with pytest.raises(ExcelOpError):
        _svc().exec([{"op": "nope"}])
    assert points == []
