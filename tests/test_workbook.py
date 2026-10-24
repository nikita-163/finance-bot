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
