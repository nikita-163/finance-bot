from expense_bot.bot import MONTH_NAMES, format_result, format_summary
from expense_bot.recording import RecordResult


def test_format_result():
    text = format_result(
        "Записал",
        RecordResult(
            label="Активный доход / Зарплата",
            month=9,
            amount=250.0,
            new_total=1250.0,
            op="add",
        ),
    )
    assert "Записал" in text
    assert "Зарплата" in text
    assert "250" in text
    assert "1250" in text
    assert MONTH_NAMES[9] in text


def test_format_summary():
    totals = {
        "income": 120000.0,
        "expense": 80000.0,
        "savings": 30000.0,
        "capital": 1500000.0,
    }
    text = format_summary(9, totals)
    assert "сентябрь" in text
    assert "Доходы" in text
    assert "Капитал" in text
    assert "120000" in text
    assert "1500000" in text
