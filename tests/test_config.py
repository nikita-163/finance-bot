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
