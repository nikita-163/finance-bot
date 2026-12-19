from datetime import datetime
from pathlib import Path

import openpyxl
import pytest
from aiogram import Bot
from aiogram.client.session.base import BaseSession
from aiogram.types import CallbackQuery, Chat, Message, ReplyKeyboardMarkup, Update, User

from expense_bot.bot import create_dispatcher
from expense_bot.config import Settings
from expense_bot.recording import RecordingService
from expense_bot.store import LocalFileStore

USER_ID = 42
SHEET = "Доходы и Расходы 2026"


class FakeSession(BaseSession):
    """Records outgoing API methods instead of calling the Telegram API."""

    def __init__(self):
        super().__init__()
        self.sent: list = []

    async def make_request(self, bot, method, timeout=None, **kwargs):
        self.sent.append(method)
        return None

    async def stream_content(self, url, headers=None, timeout=30, chunk_size=65536, raise_for_status=True):
        if False:
            yield b""
        return

    async def close(self):
        pass


@pytest.fixture
def settings():
    return Settings(
        telegram_bot_token="dummy",
        allowed_user_id=USER_ID,
        storage_backend="local",
        yandex_disk_token=None,
        yandex_disk_path="/budget.xlsx",
        workbook_sheet=SHEET,
        local_workbook_path="data/workbook.xlsx",
        last_op_path="data/last_op.json",
    )


@pytest.fixture
def service(sample_xlsx: Path, tmp_path: Path):
    return RecordingService(
        store=LocalFileStore(sample_xlsx),
        sheet=SHEET,
        last_op_path=tmp_path / "last_op.json",
        month=1,
    )


@pytest.fixture
def bot():
    return Bot(token="123456:TEST", session=FakeSession())


@pytest.fixture
def dp(settings, service):
    return create_dispatcher(settings, service)


def _user() -> User:
    return User(id=USER_ID, is_bot=False, first_name="T")


def _chat() -> Chat:
    return Chat(id=USER_ID, type="private")


def _message(text: str, msg_id: int = 1) -> Message:
    return Message(
        message_id=msg_id,
        date=datetime.now(),
        chat=_chat(),
        from_user=_user(),
        text=text,
    )


def _callback(data: str, msg_id: int = 10) -> CallbackQuery:
    return CallbackQuery(
        id=f"cb{msg_id}",
        from_user=_user(),
        chat_instance=str(USER_ID),
        message=_message("menu", msg_id=msg_id),
        data=data,
    )


def _cell(sample_xlsx: Path, coord: str):
    wb = openpyxl.load_workbook(sample_xlsx, data_only=False)
    return wb[SHEET][coord].value


async def test_fsm_flow_records_expense(dp, bot, sample_xlsx):
    # /start -> pick block (reply keyboard) -> pick subcategory -> month -> amount
    await dp.feed_update(bot, Update(update_id=1, message=_message("/start")))
    await dp.feed_update(bot, Update(update_id=2, message=_message("Расходы", msg_id=2)))
    await dp.feed_update(bot, Update(update_id=3, callback_query=_callback("sub:25", 3)))
    await dp.feed_update(bot, Update(update_id=4, callback_query=_callback("month:1", 4)))
    await dp.feed_update(bot, Update(update_id=5, message=_message("100", msg_id=5)))

    # Продукты (row 25) had "=50+25" (=75); +100 -> 175.0
    assert _cell(sample_xlsx, "C25") == 175.0
    sent_texts = [m.text for m in bot.session.sent if getattr(m, "__api_method__", "") == "sendMessage"]
    assert any("Записал" in t for t in sent_texts if t)


async def test_fsm_flow_records_capital_as_balance(dp, bot, sample_xlsx):
    # Капитал «Кейсы» (row 118), январь = колонка D; перезапись 1500 вместо 1000
    await dp.feed_update(bot, Update(update_id=1, message=_message("/start")))
    await dp.feed_update(bot, Update(update_id=2, message=_message("Капитал", msg_id=2)))
    await dp.feed_update(bot, Update(update_id=3, callback_query=_callback("sub:118", 3)))
    await dp.feed_update(bot, Update(update_id=4, callback_query=_callback("month:1", 4)))
    await dp.feed_update(bot, Update(update_id=5, message=_message("1500", msg_id=5)))

    assert _cell(sample_xlsx, "D118") == 1500.0


async def test_undo_after_record(dp, bot, sample_xlsx):
    await dp.feed_update(bot, Update(update_id=1, message=_message("/start")))
    await dp.feed_update(bot, Update(update_id=2, message=_message("Расходы", msg_id=2)))
    await dp.feed_update(bot, Update(update_id=3, callback_query=_callback("sub:25", 3)))
    await dp.feed_update(bot, Update(update_id=4, callback_query=_callback("month:1", 4)))
    await dp.feed_update(bot, Update(update_id=5, message=_message("100", msg_id=5)))
    assert _cell(sample_xlsx, "C25") == 175.0

    await dp.feed_update(bot, Update(update_id=6, message=_message("/undo", msg_id=6)))
    assert _cell(sample_xlsx, "C25") == 75.0


async def test_file_button_sends_document(dp, bot):
    await dp.feed_update(bot, Update(update_id=1, message=_message("📥 Скачать файл", msg_id=1)))
    methods = [getattr(m, "__api_method__", "") for m in bot.session.sent]
    assert "sendDocument" in methods


async def test_start_sends_reply_keyboard(dp, bot):
    await dp.feed_update(bot, Update(update_id=1, message=_message("/start")))
    kbs = [
        m.reply_markup
        for m in bot.session.sent
        if getattr(m, "__api_method__", "") == "sendMessage"
    ]
    assert any(isinstance(kb, ReplyKeyboardMarkup) for kb in kbs if kb is not None)
