from expense_bot.auth import is_allowed


def test_allows_exact_id():
    assert is_allowed(42, 42) is True


def test_rejects_other_and_none():
    assert is_allowed(1, 42) is False
    assert is_allowed(None, 42) is False
