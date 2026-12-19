from __future__ import annotations

from aiogram import Dispatcher, F, Router
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    CallbackQuery,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)

from expense_bot.amounts import AmountError, parse_amount
from expense_bot.auth import is_allowed
from expense_bot.config import Settings
from expense_bot.recording import NothingToUndoError, RecordResult, RecordingService
from expense_bot.store import StoreError
from expense_bot.workbook import Block, UnevaluableCellError, WorkbookError, current_month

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
    ("capital", "capital", "Капитал"),
]

MENU_TEXT_TO_BLOCK: dict[str, Block] = {
    "Доходы": "income",
    "Расходы": "expense",
    "Накопления и инвестиции": "savings",
    "Капитал": "capital",
}
FILE_BUTTON = "📥 Скачать файл"


class Flow(StatesGroup):
    waiting_month = State()
    waiting_amount = State()


def _fmt(value: float) -> str:
    return f"{value:.2f}".rstrip("0").rstrip(".")


def format_result(prefix: str, result: RecordResult) -> str:
    month = MONTH_NAMES[result.month]
    amount = _fmt(result.amount)
    total = _fmt(result.new_total)
    return (
        f"{prefix}: {result.label}\n"
        f"Месяц: {month}\n"
        f"Сумма: {amount} ₽\n"
        f"Итого в ячейке: {total} ₽"
    )


def format_summary(month: int, totals: dict[str, float]) -> str:
    lines = [f"Свод за {MONTH_NAMES[month]}:"]
    for _key, _block, title in BLOCKS:
        lines.append(f"{title}: {_fmt(totals[_key])} ₽")
    return "\n".join(lines)


def _menu_kb() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="Доходы"), KeyboardButton(text="Расходы")],
            [
                KeyboardButton(text="Накопления и инвестиции"),
                KeyboardButton(text="Капитал"),
            ],
            [KeyboardButton(text=FILE_BUTTON)],
        ],
        resize_keyboard=True,
    )


def _subs_kb(items) -> InlineKeyboardMarkup:
    rows = []
    for item in items:
        title = f"{item.category} / {item.name}" if item.category else item.name
        rows.append([InlineKeyboardButton(text=title, callback_data=f"sub:{item.row}")])
    rows.append([InlineKeyboardButton(text="← Назад", callback_data="back")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def _months_kb() -> InlineKeyboardMarkup:
    rows: list[list[InlineKeyboardButton]] = []
    row: list[InlineKeyboardButton] = []
    for month in range(1, 13):
        row.append(
            InlineKeyboardButton(
                text=MONTH_NAMES[month].capitalize(), callback_data=f"month:{month}"
            )
        )
        if len(row) == 3:
            rows.append(row)
            row = []
    if row:
        rows.append(row)
    rows.append([InlineKeyboardButton(text="← Назад", callback_data="back")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def create_dispatcher(settings: Settings, service: RecordingService) -> Dispatcher:
    router = Router()

    def _ok(message: Message) -> bool:
        return is_allowed(
            message.from_user.id if message.from_user else None, settings.allowed_user_id
        )

    def _ok_cb(call: CallbackQuery) -> bool:
        return is_allowed(
            call.from_user.id if call.from_user else None, settings.allowed_user_id
        )

    async def _send_file(message: Message) -> None:
        try:
            path = service.store.download()
            month = current_month()
            totals = service.totals(month)
            await message.answer_document(FSInputFile(path))
            await message.answer(format_summary(month, totals))
        except StoreError as exc:
            await message.answer(f"Не смог получить файл: {exc}")

    async def _show_block(message: Message, block: Block) -> None:
        try:
            items = service.list_block(block)
        except (StoreError, WorkbookError) as exc:
            await message.answer(f"Не смог прочитать книгу: {exc}")
            return
        if not items:
            await message.answer("В этом блоке нет подписанных подкатегорий.")
            return
        await message.answer("Категория:", reply_markup=_subs_kb(items))

    # Persistent bottom-menu buttons (reply keyboard) — registered first so they
    # win over the amount-input handler in any FSM state.
    @router.message(F.text.in_(set(MENU_TEXT_TO_BLOCK)))
    async def menu_block(message: Message, state: FSMContext) -> None:
        if not _ok(message):
            return
        await state.clear()
        await _show_block(message, MENU_TEXT_TO_BLOCK[message.text])

    @router.message(F.text == FILE_BUTTON)
    async def menu_file(message: Message) -> None:
        if not _ok(message):
            return
        await _send_file(message)

    @router.message(CommandStart())
    async def start(message: Message, state: FSMContext) -> None:
        if not _ok(message):
            await message.answer("Нет доступа.")
            return
        await state.clear()
        await message.answer("Что записываем?", reply_markup=_menu_kb())

    @router.message(Command("cancel"))
    async def cancel(message: Message, state: FSMContext) -> None:
        if not _ok(message):
            return
        await state.clear()
        await message.answer("Ок, сбросил. Выбери кнопку ниже или /start.")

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
    async def send_file_command(message: Message) -> None:
        if not _ok(message):
            return
        await _send_file(message)

    @router.callback_query(F.data == "back")
    async def back(call: CallbackQuery, state: FSMContext) -> None:
        if not _ok_cb(call):
            await call.answer()
            return
        await state.clear()
        await call.message.answer("Что записываем?")
        await call.answer()

    @router.callback_query(F.data.startswith("sub:"))
    async def pick_sub(call: CallbackQuery, state: FSMContext) -> None:
        if not _ok_cb(call):
            await call.answer()
            return
        row = int(call.data.split(":", 1)[1])
        await state.update_data(row=row)
        await state.set_state(Flow.waiting_month)
        await call.message.answer("Месяц:", reply_markup=_months_kb())
        await call.answer()

    @router.callback_query(Flow.waiting_month, F.data.startswith("month:"))
    async def pick_month(call: CallbackQuery, state: FSMContext) -> None:
        if not _ok_cb(call):
            await call.answer()
            return
        month = int(call.data.split(":", 1)[1])
        await state.update_data(month=month)
        await state.set_state(Flow.waiting_amount)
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
        month = int(data["month"])
        try:
            result = service.record(row, amount, month=month)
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
        await message.answer(format_result("Записал", result))

    dp = Dispatcher()
    dp.include_router(router)
    return dp
