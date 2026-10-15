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
