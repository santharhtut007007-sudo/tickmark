import pytest

from tickmark.numbers import normalize_period, parse_numbers, scale_hint


def one(text, **kw):
    nums = parse_numbers(text, **kw)
    assert len(nums) == 1, nums
    return nums[0]


@pytest.mark.parametrize("text,value,tol", [
    ("$4.2bn", 4.2e9, 0.05e9),
    ("$4,213.5m", 4213.5e6, 0.05e6),
    ("€12 million", 12e6, 0.5e6),
    ("US$1.25B", 1.25e9, 0.005e9),
])
def test_currency_scale(text, value, tol):
    v, t = one(text).canonical()
    assert v == pytest.approx(value)
    assert t == pytest.approx(tol)


def test_percent_multiple_bps():
    assert one("23.5%").canonical() == pytest.approx((0.235, 0.0005))
    assert one("9.5x").canonical() == pytest.approx((9.5, 0.05))
    assert one("150bps").canonical() == pytest.approx((0.015, 0.00005))


def test_negative_in_brackets_and_minus():
    assert one("(446.1)", in_table=True).shown == -446.1
    assert one("-12.0%").shown == -12.0


def test_context_scale_applies_when_token_has_none():
    v, _ = one("4,213.5", in_table=True).canonical(1e6)
    assert v == pytest.approx(4213.5e6)


def test_skips_years_periods_footnotes_and_small_prose_ints():
    assert parse_numbers("Revenue in FY2025 and 2026E (1)") == []
    assert parse_numbers("Q3-26 results, 3 segments") == []
    assert parse_numbers("LTM Sep-25 vs 1H25") == []


def test_approx_doubles_tolerance():
    assert one("~$4.2bn").canonical()[1] == pytest.approx(0.1e9)


@pytest.mark.parametrize("text,expected", [
    ("FY2026E", "FY2026"), ("FY26", "FY2026"), ("2025A", "FY2025"), ("3Q26", "Q3 2026"),
    ("Q3-2026", "Q3 2026"), ("1H25", "H1 2025"), ("LTM", "LTM"), ("Sep-25", "Sep 2025"), ("Revenue", None),
])
def test_periods(text, expected):
    assert normalize_period(text) == expected


@pytest.mark.parametrize("text,expected", [
    ("($ in millions, except per share data)", 1e6), ("Revenue ($m)", 1e6),
    ("in thousands", 1e3), ("US$bn", 1e9), ("Revenue by segment", None),
])
def test_scale_hint(text, expected):
    assert scale_hint(text) == expected
