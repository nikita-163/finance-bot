from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import threading

from expense_bot.last_op import LastOp, clear_last_op, load_last_op, save_last_op
from expense_bot.store import WorkbookStore
from expense_bot.workbook import (
    Block,
    Subcategory,
    add_to_cell,
    block_total,
    current_month,
    list_subcategories,
    read_cell_number,
    set_to_cell,
)


class NothingToUndoError(RuntimeError):
    pass


@dataclass(frozen=True)
class RecordResult:
    label: str
    month: int
    amount: float
    new_total: float
    op: str  # "add" | "set"


class RecordingService:
    def __init__(
        self,
        store: WorkbookStore,
        sheet: str,
        last_op_path: Path,
        month: int | None = None,
    ):
        self.store = store
        self.sheet = sheet
        self.last_op_path = last_op_path
        self._month = month
        self._lock = threading.Lock()

    def _month_now(self) -> int:
        return self._month if self._month is not None else current_month()

    def list_block(self, block: Block) -> list[Subcategory]:
        path = self.store.download()
        return list_subcategories(path, self.sheet, block)

    def totals(self, month: int) -> dict[str, float]:
        path = self.store.download()
        result: dict[str, float] = {}
        for block in ("income", "expense", "savings", "capital"):
            result[block] = block_total(path, self.sheet, block, month)
        return result

    def _find(self, path: Path, row: int) -> Subcategory:
        for block in ("income", "expense", "savings", "capital"):
            for item in list_subcategories(path, self.sheet, block):
                if item.row == row:
                    return item
        raise ValueError(f"unknown row {row}")

    def record(self, row: int, amount: float, month: int | None = None) -> RecordResult:
        with self._lock:
            path = self.store.download()
            item = self._find(path, row)
            month = month if month is not None else self._month_now()
            if item.block == "capital":
                previous = read_cell_number(path, self.sheet, row, month, item.block)
                new_total = set_to_cell(path, self.sheet, row, month, amount, item.block)
                op = "set"
                previous_value: float | None = previous
            else:
                new_total = add_to_cell(path, self.sheet, row, month, amount, item.block)
                op = "add"
                previous_value = None
            self.store.upload(path)
            label = f"{item.category} / {item.name}" if item.category else item.name
            save_last_op(
                self.last_op_path,
                LastOp(
                    op=op,
                    row=row,
                    month=month,
                    block=item.block,
                    amount=amount,
                    previous=previous_value,
                    sheet=self.sheet,
                    label=label,
                ),
            )
            return RecordResult(
                label=label, month=month, amount=amount, new_total=new_total, op=op
            )

    def undo(self) -> RecordResult:
        with self._lock:
            op = load_last_op(self.last_op_path)
            if op is None:
                raise NothingToUndoError("nothing to undo")
            path = self.store.download()
            if op.op == "add":
                total = add_to_cell(path, op.sheet, op.row, op.month, -op.amount, op.block)
                amount = -op.amount
            else:
                total = set_to_cell(
                    path, op.sheet, op.row, op.month, op.previous or 0.0, op.block
                )
                amount = op.previous or 0.0
            self.store.upload(path)
            clear_last_op(self.last_op_path)
            return RecordResult(
                label=op.label, month=op.month, amount=amount, new_total=total, op=op.op
            )
