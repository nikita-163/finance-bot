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
