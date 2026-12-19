from pathlib import Path

import pytest

from expense_bot.last_op import load_last_op
from expense_bot.recording import NothingToUndoError, RecordingService
from expense_bot.store import LocalFileStore


def make_service(sample_xlsx: Path, tmp_path: Path) -> RecordingService:
    return RecordingService(
        store=LocalFileStore(sample_xlsx),
        sheet="Доходы и Расходы 2026",
        last_op_path=tmp_path / "last_op.json",
        month=1,
    )


def test_record_add_and_undo(sample_xlsx, tmp_path):
    svc = make_service(sample_xlsx, tmp_path)
    result = svc.record(6, 250, month=1)
    assert result.op == "add"
    assert result.new_total == 1250.0
    assert "Зарплата" in result.label
    op = load_last_op(tmp_path / "last_op.json")
    assert op is not None and op.amount == 250.0
    undone = svc.undo()
    assert undone.new_total == 1000.0
    assert load_last_op(tmp_path / "last_op.json") is None


def test_record_set_capital_and_undo(sample_xlsx, tmp_path):
    svc = make_service(sample_xlsx, tmp_path)
    result = svc.record(118, 1500, month=1)
    assert result.op == "set"
    assert result.new_total == 1500.0
    op = load_last_op(tmp_path / "last_op.json")
    assert op is not None and op.previous == 1000.0
    undone = svc.undo()
    assert undone.new_total == 1000.0
    assert undone.amount == 1000.0


def test_undo_without_last_op(sample_xlsx, tmp_path):
    svc = make_service(sample_xlsx, tmp_path)
    with pytest.raises(NothingToUndoError):
        svc.undo()


def test_unknown_row(sample_xlsx, tmp_path):
    svc = make_service(sample_xlsx, tmp_path)
    with pytest.raises(ValueError):
        svc.record(999, 10, month=1)
