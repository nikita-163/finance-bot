import pytest

from expense_bot.amounts import AmountError, parse_amount


@pytest.mark.parametrize(
    "text,expected",
    [
        ("100", 100.0),
        ("100.50", 100.5),
        ("100,50", 100.5),
        ("  20 ", 20.0),
    ],
)
def test_parse_amount_ok(text, expected):
    assert parse_amount(text) == expected


@pytest.mark.parametrize("text", ["", "abc", "-5", "0", "10000001", "1+1"])
def test_parse_amount_bad(text):
    with pytest.raises(AmountError):
        parse_amount(text)
