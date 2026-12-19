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
