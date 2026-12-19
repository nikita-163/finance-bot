# Telegram Expense Bot Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Personal Telegram bot that writes ruble amounts into the existing 2026 budget `.xlsx` (matching subcategory row and a selected month) via Yandex Disk, with last-operation undo. Four blocks — Доходы / Расходы / Накопления и инвестиции / Капитал. Доходы/расходы/накопления прибавляются к ячейке; Капитал перезаписывается как баланс. Кнопка и `/file` присылают актуальный `.xlsx` со сводом.

**Architecture:** One Python 3.12+ process on a VPS (aiogram 3 long polling). `RecordingService` downloads the workbook, adds to (доходы/расходы/накопления) or overwrites (Капитал) one data cell with openpyxl, uploads it, and stores `last_op.json`. Telegram handlers only drive FSM and buttons. `WorkbookStore` is either Yandex Disk or a local file fallback.

**Tech Stack:** Python 3.12+, aiogram 3.x, openpyxl 3.1+, requests, python-dotenv, pytest, pytest-asyncio.

**Spec:** `docs/superpowers/specs/2026-09-18-telegram-expense-bot-design.md`

## Global Constraints

- Python 3.12+
- aiogram 3.x (не 2.x)
- Сообщения бота на русском
- `Europe/Moscow` для месяца
- Личные `*.xlsx` в корне репозитория не коммитить
- Секреты только в `.env`, в git не попадают
- Запись только в лист `Доходы и Расходы 2026` (или значение `WORKBOOK_SHEET`)
- Идентификация подкатегории — номер строки листа
- Четыре блока: Доходы / Расходы / Накопления и инвестиции / Капитал
- Выбор месяца (январь–декабрь) во всех блоках
- Доходы/расходы/накопления — прибавить к ячейке; Капитал — перезаписать (баланс)
- Не писать: «Кредит», итоги, «Доля каждой категории (%)», цели, «Динамика м/м»
- Кнопка «📥 Скачать файл» и `/file` отдают актуальный `.xlsx` и свод по блокам

## File structure

| Path | Responsibility |
| --- | --- |
| `requirements.txt` | Runtime + test dependencies |
| `pytest.ini` | `pythonpath = src`, asyncio mode |
| `.gitignore` | `.env`, root xlsx, `__pycache__`, `data/` |
| `.env.example` | Names of secrets, no values |
| `src/expense_bot/config.py` | Load settings from env |
| `src/expense_bot/auth.py` | Allowlist check |
| `src/expense_bot/amounts.py` | Parse user amount text |
| `src/expense_bot/workbook.py` | Discover rows, month column, parse/add cell |
| `src/expense_bot/last_op.py` | Persist last successful write |
| `src/expense_bot/store.py` | Yandex Disk + local file backends |
| `src/expense_bot/recording.py` | Orchestrate store + workbook + last_op |
| `src/expense_bot/bot.py` | aiogram routers, FSM, copy |
| `src/expense_bot/main.py` | Entry: load settings, start polling |
| `tests/conftest.py` | Fixture workbook builder |
| `tests/test_*.py` | One test module per unit |
| `README.md` | VPS run instructions |
| `data/` | Runtime workbook + `last_op.json` (gitignored) |

Do not commit `Учёт_расходов_2 (1).xlsx`. Tests build a tiny fake workbook.

---

### Task 1: Repo, settings, gitignore

**Files:**
- Create: `.gitignore`
- Create: `requirements.txt`
- Create: `pytest.ini`
- Create: `.env.example`
- Create: `src/expense_bot/__init__.py`
- Create: `src/expense_bot/config.py`
- Create: `tests/test_config.py`

**Interfaces:**
- Consumes: environment variables
- Produces: `Settings` dataclass and `load_settings(environ: Mapping[str, str] | None = None) -> Settings`

- [ ] **Step 1: Write the failing test**

Create `tests/test_config.py`:

```python
import pytest

from expense_bot.config import SettingsError, load_settings


def test_load_settings_yandex():
    s = load_settings(
        {
            "TELEGRAM_BOT_TOKEN": "tok",
            "ALLOWED_USER_ID": "12345",
            "STORAGE_BACKEND": "yandex",
            "YANDEX_DISK_TOKEN": "yd",
            "YANDEX_DISK_PATH": "/budget.xlsx",
            "WORKBOOK_SHEET": "Доходы и Расходы 2026",
            "LOCAL_WORKBOOK_PATH": "data/workbook.xlsx",
            "LAST_OP_PATH": "data/last_op.json",
        }
    )
    assert s.telegram_bot_token == "tok"
    assert s.allowed_user_id == 12345
    assert s.storage_backend == "yandex"
    assert s.yandex_disk_token == "yd"
    assert s.yandex_disk_path == "/budget.xlsx"
    assert s.workbook_sheet == "Доходы и Расходы 2026"


def test_load_settings_local_does_not_need_yandex_token():
    s = load_settings(
        {
            "TELEGRAM_BOT_TOKEN": "tok",
            "ALLOWED_USER_ID": "1",
            "STORAGE_BACKEND": "local",
            "LOCAL_WORKBOOK_PATH": "data/workbook.xlsx",
            "LAST_OP_PATH": "data/last_op.json",
        }
    )
    assert s.storage_backend == "local"
    assert s.yandex_disk_token is None
    assert s.workbook_sheet == "Доходы и Расходы 2026"


def test_yandex_backend_requires_token():
    with pytest.raises(SettingsError):
        load_settings(
            {
                "TELEGRAM_BOT_TOKEN": "tok",
                "ALLOWED_USER_ID": "1",
                "STORAGE_BACKEND": "yandex",
            }
        )
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_config.py -v`

Expected: FAIL with `ModuleNotFoundError: No module named 'expense_bot'` (or missing `pytest` until deps are installed).

- [ ] **Step 3: Write minimal implementation**

`requirements.txt`:

```
aiogram>=3.15,<4
openpyxl>=3.1,<4
python-dotenv>=1.0
requests>=2.32
pytest>=8
pytest-asyncio>=0.24
```

`pytest.ini`:

```ini
[pytest]
pythonpath = src
asyncio_mode = auto
```

`.gitignore`:

```
.env
.venv/
venv/
__pycache__/
.pytest_cache/
data/
*.xlsx
!~$*.xlsx
.DS_Store
```

Keep `docs/` tracked. Root personal xlsx stays untracked because of `*.xlsx`.

`.env.example`:

```
TELEGRAM_BOT_TOKEN=
ALLOWED_USER_ID=
STORAGE_BACKEND=yandex
YANDEX_DISK_TOKEN=
YANDEX_DISK_PATH=/Учёт_расходов_2.xlsx
WORKBOOK_SHEET=Доходы и Расходы 2026
LOCAL_WORKBOOK_PATH=data/workbook.xlsx
LAST_OP_PATH=data/last_op.json
```

`src/expense_bot/__init__.py` empty.

`src/expense_bot/config.py`:

```python
from __future__ import annotations

from dataclasses import dataclass
from typing import Literal, Mapping
import os


class SettingsError(ValueError):
    pass


@dataclass(frozen=True)
class Settings:
    telegram_bot_token: str
    allowed_user_id: int
    storage_backend: Literal["yandex", "local"]
    yandex_disk_token: str | None
    yandex_disk_path: str
    workbook_sheet: str
    local_workbook_path: str
    last_op_path: str


def load_settings(environ: Mapping[str, str] | None = None) -> Settings:
    env = dict(os.environ if environ is None else environ)
    token = (env.get("TELEGRAM_BOT_TOKEN") or "").strip()
    if not token:
        raise SettingsError("TELEGRAM_BOT_TOKEN is required")
    try:
        allowed = int((env.get("ALLOWED_USER_ID") or "").strip())
    except ValueError as exc:
        raise SettingsError("ALLOWED_USER_ID must be an integer") from exc
    backend = (env.get("STORAGE_BACKEND") or "yandex").strip().lower()
    if backend not in ("yandex", "local"):
        raise SettingsError("STORAGE_BACKEND must be yandex or local")
    yd_token = (env.get("YANDEX_DISK_TOKEN") or "").strip() or None
    if backend == "yandex" and not yd_token:
        raise SettingsError("YANDEX_DISK_TOKEN is required for yandex backend")
    return Settings(
        telegram_bot_token=token,
        allowed_user_id=allowed,
        storage_backend=backend,  # type: ignore[arg-type]
        yandex_disk_token=yd_token,
        yandex_disk_path=(env.get("YANDEX_DISK_PATH") or "/budget.xlsx").strip(),
        workbook_sheet=(env.get("WORKBOOK_SHEET") or "Доходы и Расходы 2026").strip(),
        local_workbook_path=(env.get("LOCAL_WORKBOOK_PATH") or "data/workbook.xlsx").strip(),
        last_op_path=(env.get("LAST_OP_PATH") or "data/last_op.json").strip(),
    )
```

If git is not initialized: `git init`.

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pip install -r requirements.txt` then `python -m pytest tests/test_config.py -v`

Expected: PASS (3 tests)

- [ ] **Step 5: Commit**

```bash
git add .gitignore requirements.txt pytest.ini .env.example src/expense_bot/__init__.py src/expense_bot/config.py tests/test_config.py docs/superpowers/specs/2026-09-18-telegram-expense-bot-design.md docs/superpowers/plans/2026-09-18-telegram-expense-bot.md
git commit -m "feat: add settings loader and project skeleton"
```

---

### Task 2: Auth allowlist and amount parser

**Files:**
- Create: `src/expense_bot/auth.py`
- Create: `src/expense_bot/amounts.py`
- Create: `tests/test_auth.py`
- Create: `tests/test_amounts.py`

**Interfaces:**
- Consumes: `Settings.allowed_user_id`
- Produces: `is_allowed(user_id: int | None, allowed_user_id: int) -> bool`
- Produces: `parse_amount(text: str) -> float` raising `AmountError`

- [ ] **Step 1: Write the failing tests**

`tests/test_auth.py`:

```python
from expense_bot.auth import is_allowed


def test_allows_exact_id():
    assert is_allowed(42, 42) is True


def test_rejects_other_and_none():
    assert is_allowed(1, 42) is False
    assert is_allowed(None, 42) is False
```

`tests/test_amounts.py`:

```python
import pytest

from expense_bot.amounts import AmountError, parse_amount


@pytest.mark.parametrize(
    "text,expected",
    [
        ("100", 100.0),
        ("100.50", 100.5),
        ("100,50", 100.5),
        ("  20 ", 20.0),
    ],
)
def test_parse_amount_ok(text, expected):
    assert parse_amount(text) == expected


@pytest.mark.parametrize("text", ["", "abc", "-5", "0", "10000001", "1+1"])
def test_parse_amount_bad(text):
    with pytest.raises(AmountError):
        parse_amount(text)
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m pytest tests/test_auth.py tests/test_amounts.py -v`

Expected: FAIL, modules not found.

- [ ] **Step 3: Write minimal implementation**

`src/expense_bot/auth.py`:

```python
def is_allowed(user_id: int | None, allowed_user_id: int) -> bool:
    return user_id is not None and user_id == allowed_user_id
```

`src/expense_bot/amounts.py`:

```python
class AmountError(ValueError):
    pass


MAX_AMOUNT = 10_000_000


def parse_amount(text: str) -> float:
    raw = (text or "").strip().replace(" ", "").replace(",", ".")
    if not raw:
        raise AmountError("empty")
    try:
        value = float(raw)
    except ValueError as exc:
        raise AmountError("not a number") from exc
    if value != value or value in (float("inf"), float("-inf")):
        raise AmountError("not finite")
    if value <= 0 or value > MAX_AMOUNT:
        raise AmountError("out of range")
    return round(value, 2)
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_auth.py tests/test_amounts.py -v`

Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add src/expense_bot/auth.py src/expense_bot/amounts.py tests/test_auth.py tests/test_amounts.py
git commit -m "feat: add user allowlist and ruble amount parser"
```

---

### Task 3: Fixture workbook and subcategory discovery

**Files:**
- Create: `tests/conftest.py`
- Create: `src/expense_bot/workbook.py`
- Create: `tests/test_workbook.py` (discovery tests only in this task)

**Interfaces:**
- Consumes: openpyxl worksheet, `sheet_name: str`
- Produces: `Subcategory(row: int, block: Block, category: str, name: str)`
- Produces: `list_subcategories(path: Path, sheet: str, block: Block) -> list[Subcategory]`
- Produces: `Block = Literal["income", "expense", "savings", "capital"]`

- [ ] **Step 1: Write fixture builder and failing tests**

`tests/conftest.py`:

```python
from pathlib import Path

import openpyxl
import pytest


def build_sample_workbook(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Доходы и Расходы 2026"
    ws["A3"] = "Доходы"
    ws["A5"] = "Категория"
    ws["B5"] = "Подкатегория"
    months = [
        "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
        "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
    ]
    for i, name in enumerate(months, start=3):
        ws.cell(5, i, name)
    ws["A6"] = "Активный доход"
    ws["B6"] = "Зарплата"
    ws["C6"] = 1000
    ws["B7"] = "Прочие"
    ws["C7"] = 0
    ws["A8"] = "Пассивный доход"
    ws["B8"] = "Дивиденды"
    ws["A16"] = "ИТОГ месяц:"
    ws["B16"] = "общий активный доход"
    ws["A21"] = "Ежемесячные расходы "
    ws["A22"] = "Категория"
    ws["B22"] = "Подкатегория"
    for i, name in enumerate(months, start=3):
        ws.cell(22, i, name)
    ws["A23"] = "Постоянные расходы"
    ws["B23"] = "Подписки"
    ws["C23"] = 10
    ws["B24"] = None
    ws["A25"] = "Переменные расходы"
    ws["B25"] = "Продукты"
    ws["C25"] = "=50+25"
    ws["B26"] = "Прочие"
    ws["C26"] = "='[1]2 Расходы'!AG59"
    ws["A50"] = "ИТОГ месяц:"
    ws["B50"] = "итог постоянные расходы"
    ws["A95"] = "Накопления и инвестиции"
    ws["A97"] = "Категория"
    ws["B97"] = "Подкатегория"
    for i, name in enumerate(months, start=3):
        ws.cell(97, i, name)
    ws["A98"] = "Итого"
    ws["A99"] = "Деньги на накопления и инвестиции"
    ws["B99"] = "ИИС"
    ws["C99"] = 0
    ws["B100"] = "Брокерские счета"
    ws["A114"] = "Капитал"
    ws["B118"] = "Кейсы"
    ws["C118"] = 999
    wb.save(path)
    return path


@pytest.fixture
def sample_xlsx(tmp_path: Path) -> Path:
    return build_sample_workbook(tmp_path / "sample.xlsx")
```

Append to `tests/test_workbook.py`:

```python
from expense_bot.workbook import list_subcategories


def test_lists_income_skips_totals(sample_xlsx):
    rows = list_subcategories(sample_xlsx, "Доходы и Расходы 2026", "income")
    names = [(r.category, r.name, r.row) for r in rows]
    assert names == [
        ("Активный доход", "Зарплата", 6),
        ("Активный доход", "Прочие", 7),
        ("Пассивный доход", "Дивиденды", 8),
    ]


def test_lists_expense_skips_empty_b_and_totals(sample_xlsx):
    rows = list_subcategories(sample_xlsx, "Доходы и Расходы 2026", "expense")
    assert [(r.name, r.row) for r in rows] == [
        ("Подписки", 23),
        ("Продукты", 25),
        ("Прочие", 26),
    ]
    assert rows[0].category == "Постоянные расходы"
    assert rows[1].category == "Переменные расходы"


def test_lists_savings_skips_itogo_and_capital(sample_xlsx):
    rows = list_subcategories(sample_xlsx, "Доходы и Расходы 2026", "savings")
    assert [(r.name, r.row) for r in rows] == [
        ("ИИС", 99),
        ("Брокерские счета", 100),
    ]
    assert all(r.row < 114 for r in rows)
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m pytest tests/test_workbook.py -v`

Expected: FAIL, `list_subcategories` not defined.

- [ ] **Step 3: Write minimal implementation**

`src/expense_bot/workbook.py`:

```python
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
```

Leave `parse_cell_number` / `add_amount` for Task 4 in the same file.

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_workbook.py -v`

Expected: PASS. If expense/savings lists leak capital or totals, tighten `_find_section_end` and `_SKIP_A` (savings `Итого` is skipped because A starts with `итого`).

- [ ] **Step 5: Commit**

```bash
git add tests/conftest.py tests/test_workbook.py src/expense_bot/workbook.py
git commit -m "feat: discover budget subcategories from the 2026 sheet layout"
```

---

### Task 4: Month column, cell parse, add/subtract amount

**Files:**
- Modify: `src/expense_bot/workbook.py`
- Modify: `tests/test_workbook.py`

**Interfaces:**
- Consumes: `list_subcategories`, openpyxl cells
- Produces: `month_column(month: int, block: Block = "income") -> int` (January=1 → column 3; для «Капитала» +1: январь = 4 … декабрь = 15)
- Produces: `current_month(now=None) -> int` using `zoneinfo.ZoneInfo("Europe/Moscow")`
- Produces: `parse_cell_number(value: object) -> float` raising `UnevaluableCellError`
- Produces: `add_to_cell(path, sheet, row, month, delta, block="income") -> float` (new total)
- Produces: `set_to_cell(path, sheet, row, month, value, block="capital") -> float` (overwrite — для баланса Капитала)
- Produces: `read_cell_number(path, sheet, row, month, block) -> float` и `block_total(path, sheet, block, month) -> float`

- [ ] **Step 1: Write the failing tests**

Append to `tests/test_workbook.py`:

```python
from datetime import datetime
from zoneinfo import ZoneInfo

import openpyxl
import pytest

from expense_bot.workbook import (
    UnevaluableCellError,
    add_to_cell,
    current_month,
    month_column,
    parse_cell_number,
)


def test_month_column_january_is_c():
    assert month_column(1) == 3
    assert month_column(12) == 14


def test_current_month_moscow():
    now = datetime(2026, 9, 18, tzinfo=ZoneInfo("Europe/Moscow"))
    assert current_month(now) == 9


@pytest.mark.parametrize(
    "value,expected",
    [(None, 0.0), (10, 10.0), (10.5, 10.5), ("=80", 80.0), ("=47+281", 328.0)],
)
def test_parse_cell_number(value, expected):
    assert parse_cell_number(value) == expected


def test_parse_external_ref_raises():
    with pytest.raises(UnevaluableCellError):
        parse_cell_number("='[1]2 Расходы'!AG59")


def test_add_to_cell_sums_and_writes_number(sample_xlsx):
    total = add_to_cell(sample_xlsx, "Доходы и Расходы 2026", 6, 1, 250)
    assert total == 1250.0
    wb = openpyxl.load_workbook(sample_xlsx, data_only=False)
    cell = wb["Доходы и Расходы 2026"]["C6"]
    assert cell.value == 1250.0


def test_add_to_simple_formula(sample_xlsx):
    total = add_to_cell(sample_xlsx, "Доходы и Расходы 2026", 25, 1, 5)
    assert total == 80.0


def test_add_refuses_external_formula(sample_xlsx):
    with pytest.raises(UnevaluableCellError):
        add_to_cell(sample_xlsx, "Доходы и Расходы 2026", 26, 1, 5)
    wb = openpyxl.load_workbook(sample_xlsx, data_only=False)
    assert str(wb["Доходы и Расходы 2026"]["C26"].value).startswith("=")
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m pytest tests/test_workbook.py -v`

Expected: FAIL on missing names.

- [ ] **Step 3: Write minimal implementation**

Append to `src/expense_bot/workbook.py`:

```python
import ast
import operator
from datetime import datetime
from zoneinfo import ZoneInfo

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
```

Undo uses `add_to_cell(..., delta=-amount)` — no separate subtract function.

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_workbook.py -v`

Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add src/expense_bot/workbook.py tests/test_workbook.py
git commit -m "feat: add month mapping and safe numeric cell updates"
```

---

### Task 5: Last operation persistence

**Files:**
- Create: `src/expense_bot/last_op.py`
- Create: `tests/test_last_op.py`

**Interfaces:**
- Consumes: filesystem path from `Settings.last_op_path`
- Produces: `LastOp(op: "add"|"set", row: int, month: int, block: str, amount: float, previous: float | None, sheet: str, label: str)`
- Produces: `save_last_op(path: Path, op: LastOp) -> None`, `load_last_op(path: Path) -> LastOp | None`, `clear_last_op(path: Path) -> None`

- [ ] **Step 1: Write the failing test**

```python
from pathlib import Path

from expense_bot.last_op import LastOp, clear_last_op, load_last_op, save_last_op


def test_save_load_clear(tmp_path: Path):
    path = tmp_path / "last_op.json"
    assert load_last_op(path) is None
    op = LastOp(
        row=6,
        month=9,
        amount=250.0,
        sheet="Доходы и Расходы 2026",
        label="Активный доход / Зарплата",
    )
    save_last_op(path, op)
    loaded = load_last_op(path)
    assert loaded == op
    clear_last_op(path)
    assert load_last_op(path) is None
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_last_op.py -v`

Expected: FAIL, module not found.

- [ ] **Step 3: Write minimal implementation**

```python
from __future__ import annotations

from dataclasses import asdict, dataclass
from pathlib import Path
import json


@dataclass(frozen=True)
class LastOp:
    row: int
    month: int
    amount: float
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
        row=int(data["row"]),
        month=int(data["month"]),
        amount=float(data["amount"]),
        sheet=str(data["sheet"]),
        label=str(data["label"]),
    )


def clear_last_op(path: Path) -> None:
    if path.exists():
        path.unlink()
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_last_op.py -v`

Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add src/expense_bot/last_op.py tests/test_last_op.py
git commit -m "feat: persist last workbook write for undo"
```

---

### Task 6: WorkbookStore (local + Yandex Disk)

**Files:**
- Create: `src/expense_bot/store.py`
- Create: `tests/test_store.py`

**Interfaces:**
- Consumes: `Settings`, `requests`
- Produces: protocol `WorkbookStore` with `download() -> Path` and `upload(local_path: Path) -> None`
- Produces: `LocalFileStore(path: Path)`
- Produces: `YandexDiskStore(token: str, disk_path: str, cache_path: Path)` using
  `GET https://cloud-api.yandex.net/v1/disk/resources/download?path=`
  and `GET https://cloud-api.yandex.net/v1/disk/resources/upload?path=&overwrite=true`
  with header `Authorization: OAuth <token>` (not Bearer)

- [ ] **Step 1: Write the failing tests**

```python
from pathlib import Path
from unittest.mock import MagicMock

import pytest

from expense_bot.store import LocalFileStore, StoreError, YandexDiskStore


def test_local_store_roundtrip(tmp_path: Path, sample_xlsx: Path):
    dest = tmp_path / "book.xlsx"
    dest.write_bytes(sample_xlsx.read_bytes())
    store = LocalFileStore(dest)
    got = store.download()
    assert got == dest
    store.upload(got)


class FakeResp:
    def __init__(self, payload=None, content=b"", status=200):
        self._payload = payload or {}
        self.content = content
        self.status_code = status

    def json(self):
        return self._payload


def test_yandex_download_and_upload(tmp_path: Path, monkeypatch, sample_xlsx: Path):
    cache = tmp_path / "cache.xlsx"
    body = sample_xlsx.read_bytes()

    def fake_get(url, headers=None, timeout=None):
        if "resources/download" in url:
            return FakeResp({"href": "https://down.example/file"})
        if url == "https://down.example/file":
            return FakeResp(content=body)
        if "resources/upload" in url:
            return FakeResp({"href": "https://up.example/file"})
        raise AssertionError(url)

    def fake_put(url, data=None, timeout=None):
        assert url == "https://up.example/file"
        return FakeResp(status=201)

    import expense_bot.store as store_mod

    monkeypatch.setattr(store_mod.requests, "get", fake_get)
    monkeypatch.setattr(store_mod.requests, "put", fake_put)

    store = YandexDiskStore("token", "/budget.xlsx", cache)
    path = store.download()
    assert path.read_bytes() == body
    store.upload(path)


def test_yandex_http_error(tmp_path, monkeypatch):
    import expense_bot.store as store_mod

    monkeypatch.setattr(
        store_mod.requests,
        "get",
        lambda *a, **k: FakeResp(payload={}, status=409),
    )
    store = YandexDiskStore("t", "/p.xlsx", tmp_path / "c.xlsx")
    with pytest.raises(StoreError):
        store.download()
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m pytest tests/test_store.py -v`

Expected: FAIL, `store` module missing.

- [ ] **Step 3: Write minimal implementation**

`src/expense_bot/store.py`:

```python
from __future__ import annotations

from pathlib import Path
from typing import Protocol
from urllib.parse import quote

import requests

API = "https://cloud-api.yandex.net/v1/disk/resources"


class StoreError(RuntimeError):
    pass


class WorkbookStore(Protocol):
    def download(self) -> Path: ...
    def upload(self, local_path: Path) -> None: ...


class LocalFileStore:
    def __init__(self, path: Path):
        self.path = path

    def download(self) -> Path:
        if not self.path.exists():
            raise StoreError(f"local workbook missing: {self.path}")
        return self.path

    def upload(self, local_path: Path) -> None:
        if local_path.resolve() != self.path.resolve():
            self.path.write_bytes(local_path.read_bytes())


class YandexDiskStore:
    def __init__(self, token: str, disk_path: str, cache_path: Path):
        self.token = token
        self.disk_path = disk_path if disk_path.startswith("/") else f"/{disk_path}"
        self.cache_path = cache_path

    def _headers(self) -> dict[str, str]:
        return {"Authorization": f"OAuth {self.token}"}

    def download(self) -> Path:
        href = self._link("download")
        resp = requests.get(href, timeout=60)
        self._ok(resp, "download file")
        self.cache_path.parent.mkdir(parents=True, exist_ok=True)
        self.cache_path.write_bytes(resp.content)
        return self.cache_path

    def upload(self, local_path: Path) -> None:
        href = self._link("upload", extra={"overwrite": "true"})
        with local_path.open("rb") as fh:
            resp = requests.put(href, data=fh, timeout=60)
        self._ok(resp, "upload file")

    def _link(self, kind: str, extra: dict | None = None) -> str:
        params = {"path": self.disk_path}
        if extra:
            params.update(extra)
        query = "&".join(f"{k}={quote(str(v), safe='/')}" for k, v in params.items())
        url = f"{API}/{kind}?{query}"
        resp = requests.get(url, headers=self._headers(), timeout=30)
        self._ok(resp, f"{kind} href")
        href = resp.json().get("href")
        if not href:
            raise StoreError(f"no href in {kind} response")
        return href

    @staticmethod
    def _ok(resp: requests.Response, action: str) -> None:
        if resp.status_code >= 400:
            raise StoreError(f"Yandex Disk {action} failed: HTTP {resp.status_code}")
```

Rewrite `tests/test_store.py` yandex tests to patch `requests.get` / `requests.put` consistently with this code (download href GET, file GET, upload href GET, file PUT).

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_store.py tests/test_workbook.py -v`

Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add src/expense_bot/store.py tests/test_store.py
git commit -m "feat: add local and Yandex Disk workbook stores"
```

---

### Task 7: RecordingService (record + undo)

**Files:**
- Create: `src/expense_bot/recording.py`
- Create: `tests/test_recording.py`

**Interfaces:**
- Consumes: `WorkbookStore`, `list_subcategories`, `add_to_cell`, `current_month`, `LastOp` helpers
- Produces: `RecordResult(label: str, month: int, amount: float, new_total: float, op: str)`
- Produces: `RecordingService.list_block(block) -> list[Subcategory]`
- Produces: `RecordingService.record(row: int, amount: float, month: int | None = None) -> RecordResult`
- Produces: `RecordingService.undo() -> RecordResult` raising `NothingToUndoError`
- Produces: `RecordingService.totals(month: int) -> dict[str, float]` (свод по блокам)
- Uses `threading.Lock` so two Telegram updates cannot interleave download/save/upload

- [ ] **Step 1: Write the failing tests**

```python
from pathlib import Path

import pytest

from expense_bot.last_op import load_last_op
from expense_bot.recording import NothingToUndoError, RecordingService
from expense_bot.store import LocalFileStore
from expense_bot.workbook import add_to_cell


def make_service(sample_xlsx: Path, tmp_path: Path) -> RecordingService:
    return RecordingService(
        store=LocalFileStore(sample_xlsx),
        sheet="Доходы и Расходы 2026",
        last_op_path=tmp_path / "last_op.json",
        month=1,
    )


def test_record_adds_and_undo_reverts(sample_xlsx, tmp_path):
    svc = make_service(sample_xlsx, tmp_path)
    result = svc.record(6, 250)
    assert result.new_total == 1250.0
    assert "Зарплата" in result.label
    op = load_last_op(tmp_path / "last_op.json")
    assert op is not None and op.amount == 250.0
    undone = svc.undo()
    assert undone.new_total == 1000.0
    assert load_last_op(tmp_path / "last_op.json") is None


def test_undo_without_last_op(sample_xlsx, tmp_path):
    svc = make_service(sample_xlsx, tmp_path)
    with pytest.raises(NothingToUndoError):
        svc.undo()


def test_unknown_row(sample_xlsx, tmp_path):
    svc = make_service(sample_xlsx, tmp_path)
    with pytest.raises(ValueError):
        svc.record(999, 10)
```

Do not import unused `add_to_cell` in the test if unused after writing.

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m pytest tests/test_recording.py -v`

Expected: FAIL, module missing.

- [ ] **Step 3: Write minimal implementation**

```python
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
    current_month,
    list_subcategories,
)


class NothingToUndoError(RuntimeError):
    pass


@dataclass(frozen=True)
class RecordResult:
    label: str
    month: int
    amount: float
    new_total: float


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

    def _find(self, path: Path, row: int) -> Subcategory:
        for block in ("income", "expense", "savings"):
            for item in list_subcategories(path, self.sheet, block):
                if item.row == row:
                    return item
        raise ValueError(f"unknown row {row}")

    def record(self, row: int, amount: float) -> RecordResult:
        with self._lock:
            path = self.store.download()
            item = self._find(path, row)
            month = self._month_now()
            total = add_to_cell(path, self.sheet, row, month, amount)
            self.store.upload(path)
            label = f"{item.category} / {item.name}" if item.category else item.name
            save_last_op(
                self.last_op_path,
                LastOp(
                    row=row,
                    month=month,
                    amount=amount,
                    sheet=self.sheet,
                    label=label,
                ),
            )
            return RecordResult(label=label, month=month, amount=amount, new_total=total)

    def undo(self) -> RecordResult:
        with self._lock:
            op = load_last_op(self.last_op_path)
            if op is None:
                raise NothingToUndoError("nothing to undo")
            path = self.store.download()
            total = add_to_cell(path, op.sheet, op.row, op.month, -op.amount)
            self.store.upload(path)
            clear_last_op(self.last_op_path)
            return RecordResult(
                label=op.label,
                month=op.month,
                amount=-op.amount,
                new_total=total,
            )
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_recording.py tests/test_workbook.py -v`

Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add src/expense_bot/recording.py tests/test_recording.py
git commit -m "feat: orchestrate download, cell add, upload, and undo"
```

---

### Task 8: Telegram bot FSM and entrypoint

**Files:**
- Create: `src/expense_bot/bot.py`
- Create: `src/expense_bot/main.py`
- Create: `tests/test_bot_helpers.py`
- Create: `README.md`

**Interfaces:**
- Consumes: `Settings`, `RecordingService`, `is_allowed`, `parse_amount`
- Produces: `create_dispatcher(settings, service) -> Dispatcher`
- Produces: `format_result(prefix: str, result: RecordResult) -> str`
- Produces: `format_summary(month: int, totals: dict[str, float]) -> str`
- Produces: Russian copy only
- Меню из 4 блоков + кнопка «📥 Скачать файл»; FSM: блок → подкатегория → месяц → сумма

Month names for replies (index 1–12):

`("", "январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь")`

- [ ] **Step 1: Write failing helper tests**

`tests/test_bot_helpers.py`:

```python
from expense_bot.bot import MONTH_NAMES, format_result
from expense_bot.recording import RecordResult


def test_format_result():
    text = format_result(
        "Записал",
        RecordResult(label="Активный доход / Зарплата", month=9, amount=250.0, new_total=1250.0),
    )
    assert "Записал" in text
    assert "Зарплата" in text
    assert "250" in text
    assert "1250" in text
    assert MONTH_NAMES[9] in text
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_bot_helpers.py -v`

Expected: FAIL, `bot` module missing.

- [ ] **Step 3: Write bot, main, README**

`src/expense_bot/bot.py`:

```python
from __future__ import annotations

from aiogram import Bot, Dispatcher, F, Router
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import CallbackQuery, InlineKeyboardButton, InlineKeyboardMarkup, Message

from expense_bot.amounts import AmountError, parse_amount
from expense_bot.auth import is_allowed
from expense_bot.config import Settings
from expense_bot.recording import NothingToUndoError, RecordResult, RecordingService
from expense_bot.store import StoreError
from expense_bot.workbook import Block, UnevaluableCellError, WorkbookError

MONTH_NAMES = (
    "",
    "январь",
    "февраль",
    "март",
    "апрель",
    "май",
    "июнь",
    "июль",
    "август",
    "сентябрь",
    "октябрь",
    "ноябрь",
    "декабрь",
)

BLOCKS: list[tuple[str, Block, str]] = [
    ("income", "income", "Доходы"),
    ("expense", "expense", "Расходы"),
    ("savings", "savings", "Накопления и инвестиции"),
]


class Flow(StatesGroup):
    waiting_amount = State()


def format_result(prefix: str, result: RecordResult) -> str:
    month = MONTH_NAMES[result.month]
    amount = f"{result.amount:.2f}".rstrip("0").rstrip(".")
    total = f"{result.new_total:.2f}".rstrip("0").rstrip(".")
    return (
        f"{prefix}: {result.label}\n"
        f"Месяц: {month}\n"
        f"Сумма: {amount} ₽\n"
        f"Итого в ячейке: {total} ₽"
    )


def _blocks_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=title, callback_data=f"block:{key}")]
            for key, _block, title in BLOCKS
        ]
    )


def _subs_kb(items) -> InlineKeyboardMarkup:
    rows = []
    for item in items:
        title = f"{item.category} / {item.name}" if item.category else item.name
        rows.append([InlineKeyboardButton(text=title, callback_data=f"sub:{item.row}")])
    rows.append([InlineKeyboardButton(text="← Назад", callback_data="back")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def create_dispatcher(settings: Settings, service: RecordingService) -> Dispatcher:
    router = Router()

    def _ok(message: Message) -> bool:
        return is_allowed(message.from_user.id if message.from_user else None, settings.allowed_user_id)

    def _ok_cb(call: CallbackQuery) -> bool:
        return is_allowed(call.from_user.id if call.from_user else None, settings.allowed_user_id)

    @router.message(CommandStart())
    async def start(message: Message, state: FSMContext) -> None:
        if not _ok(message):
            await message.answer("Нет доступа.")
            return
        await state.clear()
        await message.answer("Что записываем?", reply_markup=_blocks_kb())

    @router.message(Command("cancel"))
    async def cancel(message: Message, state: FSMContext) -> None:
        if not _ok(message):
            return
        await state.clear()
        await message.answer("Ок, сбросил. /start — заново.")

    @router.message(Command("undo"))
    async def undo(message: Message, state: FSMContext) -> None:
        if not _ok(message):
            return
        try:
            result = service.undo()
        except NothingToUndoError:
            await message.answer("Нечего отменять.")
            return
        except (StoreError, UnevaluableCellError, WorkbookError) as exc:
            await message.answer(f"Не сохранил отмену: {exc}")
            return
        await state.clear()
        await message.answer(format_result("Отменил последнюю запись", result))

    @router.message(Command("file"))
    async def send_file(message: Message) -> None:
        if not _ok(message):
            return
        if settings.storage_backend != "local":
            await message.answer("Файл на Яндекс.Диске, команда /file только в режиме local.")
            return
        path = service.store.download()
        from aiogram.types import FSInputFile

        await message.answer_document(FSInputFile(path))

    @router.callback_query(F.data == "back")
    async def back(call: CallbackQuery, state: FSMContext) -> None:
        if not _ok_cb(call):
            await call.answer()
            return
        await state.clear()
        await call.message.answer("Что записываем?", reply_markup=_blocks_kb())
        await call.answer()

    @router.callback_query(F.data.startswith("block:"))
    async def pick_block(call: CallbackQuery, state: FSMContext) -> None:
        if not _ok_cb(call):
            await call.answer()
            return
        key = call.data.split(":", 1)[1]
        block: Block = key  # type: ignore[assignment]
        try:
            items = service.list_block(block)
        except (StoreError, WorkbookError) as exc:
            await call.message.answer(f"Не смог прочитать книгу: {exc}")
            await call.answer()
            return
        if not items:
            await call.message.answer("В этом блоке нет подписанных подкатегорий.")
            await call.answer()
            return
        await state.clear()
        await call.message.answer("Категория:", reply_markup=_subs_kb(items))
        await call.answer()

    @router.callback_query(F.data.startswith("sub:"))
    async def pick_sub(call: CallbackQuery, state: FSMContext) -> None:
        if not _ok_cb(call):
            await call.answer()
            return
        row = int(call.data.split(":", 1)[1])
        await state.set_state(Flow.waiting_amount)
        await state.update_data(row=row)
        await call.message.answer("Введи сумму в рублях (только плюс).")
        await call.answer()

    @router.message(Flow.waiting_amount)
    async def got_amount(message: Message, state: FSMContext) -> None:
        if not _ok(message):
            return
        try:
            amount = parse_amount(message.text or "")
        except AmountError:
            await message.answer("Нужно положительное число, например 350 или 350,50")
            return
        data = await state.get_data()
        row = int(data["row"])
        try:
            result = service.record(row, amount)
        except UnevaluableCellError:
            await message.answer(
                "В этой ячейке формула со ссылкой на другой лист. "
                "Замени её числом в Excel и повтори."
            )
            return
        except (StoreError, WorkbookError, ValueError) as exc:
            await message.answer(f"Не сохранил: {exc}")
            return
        await state.clear()
        await message.answer(format_result("Записал", result), reply_markup=_blocks_kb())

    dp = Dispatcher()
    dp.include_router(router)
    return dp
```

`src/expense_bot/main.py`:

```python
from pathlib import Path

from dotenv import load_dotenv
from aiogram import Bot

from expense_bot.config import load_settings
from expense_bot.bot import create_dispatcher
from expense_bot.recording import RecordingService
from expense_bot.store import LocalFileStore, YandexDiskStore


def build_service(settings):
    if settings.storage_backend == "local":
        store = LocalFileStore(Path(settings.local_workbook_path))
    else:
        store = YandexDiskStore(
            token=settings.yandex_disk_token or "",
            disk_path=settings.yandex_disk_path,
            cache_path=Path(settings.local_workbook_path),
        )
    return RecordingService(
        store=store,
        sheet=settings.workbook_sheet,
        last_op_path=Path(settings.last_op_path),
    )


async def run() -> None:
    load_dotenv()
    settings = load_settings()
    service = build_service(settings)
    bot = Bot(settings.telegram_bot_token)
    dp = create_dispatcher(settings, service)
    await dp.start_polling(bot)


def main() -> None:
    import asyncio

    asyncio.run(run())


if __name__ == "__main__":
    main()
```

Remove unused `Bot` import from `bot.py` if it is unused.

`README.md` (Russian): how to create a Telegram bot token; register Yandex OAuth app with Disk read/write; put the xlsx on Disk; copy `.env.example`; `python -m expense_bot.main` from repo with `PYTHONPATH=src`; systemd `ExecStart=/usr/bin/python3 -m expense_bot.main` `WorkingDirectory=` project; `Restart=always`. Document fallback `STORAGE_BACKEND=local` and `/file`.

- [ ] **Step 4: Run tests**

Run: `python -m pytest -v`

Expected: all PASS, including `test_format_result`.

- [ ] **Step 5: Commit**

```bash
git add src/expense_bot/bot.py src/expense_bot/main.py tests/test_bot_helpers.py README.md
git commit -m "feat: add Telegram FSM bot for budget cell updates"
```

---

## Self-review

**Spec coverage**

- VPS + polling + aiogram 3 → Task 8 `main.py` / README
- Yandex Disk download/modify/upload + local fallback → Task 6–8
- Month selection (Jan–Dec) in all blocks → Task 4 `month_column(month, block)`, Task 8 month keyboard
- Allowlist user id → Task 2 + Task 8 handlers
- Hide empty column B → Task 3
- Undo last only → Task 5 + Task 7 `undo` + `/undo`
- Capital writable (set), skip «Кредит»/totals/«Доля»/цели/«Динамика» → Task 3 section bounds + Task 4 `set_to_cell`
- Sum into cell, write number, refuse external refs → Task 4
- Russian copy → Task 8
- Personal xlsx not committed → Task 1 gitignore

**Placeholders:** none intended; Task 6 tests must be aligned with the actual `requests` calls when implementing (patch `get`/`put` to match `_link` + download/upload).

**Types:** `Block`, `Subcategory`, `LastOp`, `RecordResult`, `WorkbookStore`, `Settings` names are consistent across tasks.
