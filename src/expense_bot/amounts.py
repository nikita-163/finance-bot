class AmountError(ValueError):
    pass


MAX_AMOUNT = 10_000_000


def parse_amount(text: str) -> float:
    raw = (text or "").strip().replace(" ", "").replace(",", ".")
    if not raw:
        raise AmountError("empty")
    try:
        value = float(raw)
    except ValueError as exc:
        raise AmountError("not a number") from exc
    if value != value or value in (float("inf"), float("-inf")):
        raise AmountError("not finite")
    if value <= 0 or value > MAX_AMOUNT:
        raise AmountError("out of range")
    return round(value, 2)
