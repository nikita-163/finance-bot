from datetime import datetime
from zoneinfo import ZoneInfo

import openpyxl
import pytest

from expense_bot.workbook import (
    UnevaluableCellError,
    add_to_cell,
    current_month,
    list_subcategories,
    month_column,
    parse_cell_number,
    set_to_cell,
)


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


def test_month_column_capital_shifted():
    assert month_column(1, "capital") == 4
    assert month_column(12, "capital") == 15


def test_lists_capital_skips_kredit_and_dynamics(sample_xlsx):
    rows = list_subcategories(sample_xlsx, "Доходы и Расходы 2026", "capital")
    assert [(r.category, r.name, r.row) for r in rows] == [
        ("CS 2", "Кейсы", 118),
        ("Альфа-инвестиции", "Брокерский счёт", 119),
        ("Финуслуги", "Вклад 6 мес", 120),
        ("Финуслуги", "Акции", 121),
        ("Финуслуги", "ПИФ", 122),
        ("Яндекс Банк", "НС", 123),
    ]


def test_expense_excludes_dolya_section(sample_xlsx):
    rows = list_subcategories(sample_xlsx, "Доходы и Расходы 2026", "expense")
    names = {r.name for r in rows}
    assert "Аренда/ипотека" not in names


def test_set_to_cell_overwrites_capital_balance(sample_xlsx):
    total = set_to_cell(sample_xlsx, "Доходы и Расходы 2026", 118, 1, 1500)
    assert total == 1500.0
    wb = openpyxl.load_workbook(sample_xlsx, data_only=False)
    assert wb["Доходы и Расходы 2026"]["D118"].value == 1500.0


def _make_workbook_with_external_link(path):
    from openpyxl.packaging.relationship import Relationship
    from openpyxl.workbook.external_link.external import (
        ExternalBook,
        ExternalLink,
        ExternalSheetData,
        ExternalSheetDataSet,
        ExternalSheetNames,
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Доходы и Расходы 2026"
    ws["A1"] = "=[1]Other!A1"
    book = ExternalBook(
        sheetNames=ExternalSheetNames(sheetName=["Other"]),
        sheetDataSet=ExternalSheetDataSet(sheetData=[ExternalSheetData(sheetId=0)]),
        id="rId1",
    )
    link = ExternalLink(externalBook=book)
    link.file_link = Relationship(
        Id="rId2",
        Type=(
            "http://schemas.openxmlformats.org/officeDocument/2006/"
            "relationships/externalLinkPath"
        ),
        Target="other.xlsx",
        TargetMode="External",
    )
    wb._external_links.append(link)
    wb.save(path)
    return path


def _dangling_external_link_ids(path):
    import xml.etree.ElementTree as ET
    import zipfile

    rel_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("xl/externalLinks/externalLink1.xml"))
        ids = {
            v for el in root.iter() for k, v in el.attrib.items() if k.startswith(rel_attr)
        }
        rels = ET.fromstring(z.read("xl/externalLinks/_rels/externalLink1.xml.rels"))
    have = {r.get("Id") for r in rels}
    return ids - have


def test_save_keeps_external_link_relationship_consistent(tmp_path):
    path = _make_workbook_with_external_link(tmp_path / "ext.xlsx")
    # openpyxl reproduces the quirk: ref rId1, but only rId2 is in the rels
    assert _dangling_external_link_ids(path) == {"rId1"}

    add_to_cell(path, "Доходы и Расходы 2026", 1, 1, 5)

    assert _dangling_external_link_ids(path) == set()


def test_save_requests_full_recalculation(sample_xlsx):
    add_to_cell(sample_xlsx, "Доходы и Расходы 2026", 6, 1, 1)
    wb = openpyxl.load_workbook(sample_xlsx, data_only=False)
    assert wb.calculation.fullCalcOnLoad is True
