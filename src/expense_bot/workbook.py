from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Literal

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
