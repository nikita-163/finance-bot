# Telegram-бот учёта в Excel-бюджете

Личный Telegram-бот записывает суммы в существующую Excel-книгу бюджета на
2026 год: выбираешь блок → подкатегорию → месяц → сумму, и бот пишет её в
ячейку «подкатегория × месяц» на листе `Доходы и Расходы 2026`.

## Что умеет

- **4 блока**: Доходы, Расходы, Накопления и инвестиции, Капитал.
- **Выбор месяца** (январь–декабрь) для любого блока.
- Доходы/расходы/накопления — сумма **прибавляется** к ячейке.
- Капитал — это **баланс**, сумма **перезаписывает** ячейку.
- `/undo` — отмена последней записи.
- Кнопка **«📥 Скачать файл»** и команда `/file` — присылают актуальный
  `.xlsx` вместе с коротким сводом по блокам за текущий месяц.
- Доступ только одному Telegram-пользователю (`ALLOWED_USER_ID`).

## Хранение файла

Книга лежит на **Яндекс.Диске** (основной режим) или локально на сервере
(запасной `STORAGE_BACKEND=local`). Бот скачивает свежую копию перед каждой
записью и заливает изменённую обратно.

## Установка

Python 3.12+. Установить зависимости:

```bash
python -m pip install -r requirements.txt
```

Скопировать настройки и заполнить:

```bash
cp .env.example .env
```

| Переменная | Что указать |
|---|---|
| `TELEGRAM_BOT_TOKEN` | токен бота от [@BotFather](https://t.me/BotFather) |
| `ALLOWED_USER_ID` | свой Telegram `user_id` (например, через [@userinfobot](https://t.me/userinfobot)) |
| `STORAGE_BACKEND` | `yandex` или `local` |
| `YANDEX_DISK_TOKEN` | OAuth-токен Яндекс.Диска (приложение с правами на запись) |
| `YANDEX_DISK_PATH` | путь к книге на Диске, например `/Учёт_расходов_2.xlsx` |
| `WORKBOOK_SHEET` | `Доходы и Расходы 2026` |

## Запуск

Из корня репозитория:

```bash
PYTHONPATH=src python -m expense_bot.main
```

### Запасной локальный режим

Если Яндекс.Диск не настроен, положите книгу в `data/workbook.xlsx` и
поставьте `STORAGE_BACKEND=local`. Команда `/file` вернёт текущий файл.

### systemd (24/7 на VPS)

```ini
[Unit]
Description=Expense bot
After=network.target

[Service]
WorkingDirectory=/opt/finance_app
Environment=PYTHONPATH=/opt/finance_app/src
ExecStart=/usr/bin/python3 -m expense_bot.main
Restart=always
User=finance

[Install]
WantedBy=multi-user.target
```

## Команды бота

- `/start` — главное меню (блоки + скачать файл).
- `/undo` — отменить последнюю запись.
- `/cancel` — сбросить текущий ввод.
- `/file` — прислать актуальный `.xlsx` и свод.

## Тесты

```bash
python -m pytest
```

Тесты строят маленькую фиктивную книгу и не трогают личные данные.
