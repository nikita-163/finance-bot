from __future__ import annotations

from dataclasses import asdict, dataclass
from pathlib import Path
import json
from typing import Literal

OpType = Literal["add", "set"]


@dataclass(frozen=True)
class LastOp:
    """A single recorded change, persisted so it can be undone once.

    - op == "add": `amount` was added to the cell; undo subtracts it.
    - op == "set": the cell was overwritten with `amount`; `previous` holds the
      value that was there before, so undo restores it.
    """

    op: OpType
    row: int
    month: int
    block: str
    amount: float
    previous: float | None
    sheet: str
    label: str


def save_last_op(path: Path, op: LastOp) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(asdict(op), ensure_ascii=False), encoding="utf-8")


def load_last_op(path: Path) -> LastOp | None:
    if not path.exists():
        return None
    data = json.loads(path.read_text(encoding="utf-8"))
    return LastOp(
        op=data["op"],
        row=int(data["row"]),
        month=int(data["month"]),
        block=str(data["block"]),
        amount=float(data["amount"]),
        previous=None if data.get("previous") is None else float(data["previous"]),
        sheet=str(data["sheet"]),
        label=str(data["label"]),
    )


def clear_last_op(path: Path) -> None:
    if path.exists():
        path.unlink()
