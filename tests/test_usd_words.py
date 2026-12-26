from decimal import Decimal
import pytest
from tpv_auto.usd_words import usd_to_say_total


def test_historical_say_totals():
    assert usd_to_say_total(Decimal("3225.30")) == (
        "SAY TOTAL: US DOLLAR THREE THOUSAND TWO HUNDRED TWENTY FIVE AND THIRTY CENTS"
    )
    assert usd_to_say_total(Decimal("18713.83")) == (
        "SAY TOTAL: US DOLLAR EIGHTEEN THOUSAND SEVEN HUNDRED THIRTEEN AND EIGHTY THREE CENTS"
    )
    assert usd_to_say_total(Decimal("21939.13")) == (
        "SAY TOTAL: US DOLLAR TWENTY ONE THOUSAND NINE HUNDRED THIRTY NINE AND THIRTEEN CENTS"
    )
    assert usd_to_say_total(Decimal("1857.24")) == (
        "SAY TOTAL: US DOLLAR ONE THOUSAND EIGHT HUNDRED FIFTY SEVEN AND TWENTY FOUR CENTS"
    )


def test_zero_and_single_cents_and_millions():
    assert usd_to_say_total(Decimal("1500.00")) == (
        "SAY TOTAL: US DOLLAR ONE THOUSAND FIVE HUNDRED ONLY"
    )
    assert usd_to_say_total(Decimal("100.01")) == (
        "SAY TOTAL: US DOLLAR ONE HUNDRED AND ONE CENT"
    )
    assert usd_to_say_total(Decimal("0.45")) == (
        "SAY TOTAL: US DOLLAR ZERO AND FORTY FIVE CENTS"
    )
    assert usd_to_say_total(Decimal("1020005.10")) == (
        "SAY TOTAL: US DOLLAR ONE MILLION TWENTY THOUSAND FIVE AND TEN CENTS"
    )


def test_negative_amount_rejected():
    with pytest.raises(ValueError):
        usd_to_say_total(Decimal("-1.00"))
