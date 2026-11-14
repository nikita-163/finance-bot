from __future__ import annotations

import ast
import operator
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Literal
from zoneinfo import ZoneInfo

import openpyxl

Block = Literal["income", "expense", "savings"]

_SECTION_TITLES = {
    "income": "доходы",
    "expense": "ежемесячные расходы",
    "savings": "накопления и инвестиции",
}
_STOP_TITLE = "капитал"
_SKIP_A = ("итог", "итого")


@dataclass(frozen=True)
class Subcategory:
    row: int
    block: Block
    category: str
    name: str


class WorkbookError(ValueError):
    pass


def _norm(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip().casefold()


def list_subcategories(path: Path, sheet: str, block: Block) -> list[Subcategory]:
    wb = openpyxl.load_workbook(path, data_only=False)
    if sheet not in wb.sheetnames:
        raise WorkbookError(f"sheet not found: {sheet}")
    ws = wb[sheet]
    start_row = _find_section_start(ws, block)
    header_row = _find_header_row(ws, start_row)
    end_row = _find_section_end(ws, start_row)
    current_category = ""
    result: list[Subcategory] = []
    for row in range(header_row + 1, end_row):
        a = ws.cell(row, 1).value
        b = ws.cell(row, 2).value
        a_text = "" if a is None else str(a).strip()
        b_text = "" if b is None else str(b).strip()
        if a_text and _norm(a_text).startswith(_SKIP_A):
            continue
        if a_text and not _norm(a_text).startswith(_SKIP_A):
            current_category = a_text.split("\n")[0].strip()
        if not b_text:
            continue
        result.append(
            Subcategory(row=row, block=block, category=current_category, name=b_text)
        )
    return result


def _find_section_start(ws, block: Block) -> int:
    needle = _SECTION_TITLES[block]
    for row in range(1, (ws.max_row or 1) + 1):
        if _norm(ws.cell(row, 1).value).startswith(needle):
            return row
    raise WorkbookError(f"section not found: {block}")


def _find_section_end(ws, start_row: int) -> int:
    for row in range(start_row + 1, (ws.max_row or 1) + 1):
        title = _norm(ws.cell(row, 1).value)
        if title.startswith(_STOP_TITLE):
            return row
        if row > start_row + 1 and title in _SECTION_TITLES.values():
            return row
        if title.startswith("ежемесячные расходы") or title.startswith(
            "накопления и инвестиции"
        ):
            if row != start_row:
                return row
    return (ws.max_row or start_row) + 1


def _find_header_row(ws, start_row: int) -> int:
    for row in range(start_row, start_row + 8):
        if _norm(ws.cell(row, 2).value) == "подкатегория":
            return row
    raise WorkbookError("header row with Подкатегория not found")


MOSCOW = ZoneInfo("Europe/Moscow")

_BIN_OPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
    ast.USub: operator.neg,
    ast.UAdd: operator.pos,
}


class UnevaluableCellError(WorkbookError):
    pass


def month_column(month: int) -> int:
    if month < 1 or month > 12:
        raise WorkbookError("month must be 1..12")
    return 2 + month


def current_month(now: datetime | None = None) -> int:
    current = now or datetime.now(MOSCOW)
    if current.tzinfo is None:
        current = current.replace(tzinfo=MOSCOW)
    return current.astimezone(MOSCOW).month


def parse_cell_number(value: object) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, bool):
        raise UnevaluableCellError(repr(value))
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        text = value.strip()
        if text.startswith("="):
            expr = text[1:].replace(",", ".")
            lowered = expr.casefold()
            if any(marker in lowered for marker in ("!", "[", "]", ":", "'")):
                raise UnevaluableCellError(text)
            return _eval_arith(expr)
        return float(text.replace(",", "."))
    raise UnevaluableCellError(repr(value))


def _eval_arith(expr: str) -> float:
    try:
        tree = ast.parse(expr, mode="eval")
    except SyntaxError as exc:
        raise UnevaluableCellError(expr) from exc

    def _eval(node: ast.AST) -> float:
        if isinstance(node, ast.Expression):
            return _eval(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return float(node.value)
        if isinstance(node, ast.UnaryOp) and type(node.op) in _BIN_OPS:
            return float(_BIN_OPS[type(node.op)](_eval(node.operand)))
        if isinstance(node, ast.BinOp) and type(node.op) in _BIN_OPS:
            return float(_BIN_OPS[type(node.op)](_eval(node.left), _eval(node.right)))
        raise UnevaluableCellError(expr)

    return _eval(tree)


def add_to_cell(
    path: Path, sheet: str, row: int, month: int, delta: float
) -> float:
    wb = openpyxl.load_workbook(path, data_only=False)
    if sheet not in wb.sheetnames:
        raise WorkbookError(f"sheet not found: {sheet}")
    ws = wb[sheet]
    col = month_column(month)
    cell = ws.cell(row, col)
    new_total = round(parse_cell_number(cell.value) + delta, 2)
    cell.value = new_total
    wb.save(path)
    return new_total
