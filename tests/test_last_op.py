from pathlib import Path

from expense_bot.last_op import LastOp, clear_last_op, load_last_op, save_last_op


def test_save_load_clear_add(tmp_path: Path):
    path = tmp_path / "last_op.json"
    assert load_last_op(path) is None
    op = LastOp(
        op="add",
        row=6,
        month=9,
        block="income",
        amount=250.0,
        previous=None,
        sheet="Доходы и Расходы 2026",
        label="Активный доход / Зарплата",
    )
    save_last_op(path, op)
    assert load_last_op(path) == op
    clear_last_op(path)
    assert load_last_op(path) is None


def test_save_load_set_with_previous(tmp_path: Path):
    path = tmp_path / "last_op.json"
    op = LastOp(
        op="set",
        row=118,
        month=9,
        block="capital",
        amount=1500.0,
        previous=1000.0,
        sheet="Доходы и Расходы 2026",
        label="CS 2 / Кейсы",
    )
    save_last_op(path, op)
    loaded = load_last_op(path)
    assert loaded == op
    assert loaded.previous == 1000.0
