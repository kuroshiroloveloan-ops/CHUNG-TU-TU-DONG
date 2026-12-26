from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP

_ONES = (
    "",
    "ONE",
    "TWO",
    "THREE",
    "FOUR",
    "FIVE",
    "SIX",
    "SEVEN",
    "EIGHT",
    "NINE",
    "TEN",
    "ELEVEN",
    "TWELVE",
    "THIRTEEN",
    "FOURTEEN",
    "FIFTEEN",
    "SIXTEEN",
    "SEVENTEEN",
    "EIGHTEEN",
    "NINETEEN",
)

_TENS = (
    "",
    "",
    "TWENTY",
    "THIRTY",
    "FORTY",
    "FIFTY",
    "SIXTY",
    "SEVENTY",
    "EIGHTY",
    "NINETY",
)

_SCALES = (
    (1_000_000_000, "BILLION"),
    (1_000_000, "MILLION"),
    (1_000, "THOUSAND"),
)


def _under_thousand_to_words(n: int) -> str:
    parts: list[str] = []
    if n >= 100:
        parts.append(_ONES[n // 100])
        parts.append("HUNDRED")
        n %= 100
    if n >= 20:
        parts.append(_TENS[n // 10])
        if n % 10:
            parts.append(_ONES[n % 10])
    elif n > 0:
        parts.append(_ONES[n])
    return " ".join(parts)


def _int_to_words(n: int) -> str:
    if n == 0:
        return "ZERO"
    parts: list[str] = []
    rem = n
    for scale_val, scale_name in _SCALES:
        if rem >= scale_val:
            chunk = rem // scale_val
            parts.append(_under_thousand_to_words(chunk))
            parts.append(scale_name)
            rem %= scale_val
    if rem > 0:
        parts.append(_under_thousand_to_words(rem))
    return " ".join(parts)


def usd_to_say_total(amount: Decimal | float | int | str) -> str:
    dec = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    if dec < 0:
        raise ValueError(f"USD amount cannot be negative: {amount}")
    quantized = dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    dollars = int(quantized)
    cents = int(((quantized - Decimal(dollars)) * 100).to_integral_value(rounding=ROUND_HALF_UP))

    dollar_words = _int_to_words(dollars)
    if cents == 0:
        return f"SAY TOTAL: US DOLLAR {dollar_words} ONLY"
    cent_words = _int_to_words(cents)
    unit = "CENT" if cents == 1 else "CENTS"
    return f"SAY TOTAL: US DOLLAR {dollar_words} AND {cent_words} {unit}"
