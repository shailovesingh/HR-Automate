"""Deterministic formatting and parsing rules used by field_mapping.yaml's `format:` keys.

Unparseable input raises ValueError, which validate.py turns into a per-row
rejection reason. Nothing here guesses.
"""
from __future__ import annotations

import re
from datetime import date, datetime

LETTER_DATE_INPUT_FORMATS = ("%d-%b-%y", "%d %B %Y")


def clean_date_string(raw) -> str:
    """Dates in HR's sheets carry stray non-breaking spaces and uneven spacing."""
    cleaned = " ".join(str(raw or "").replace(" ", " ").split())
    if not cleaned:
        raise ValueError("date value is empty")
    return cleaned


def parse_effective_date(raw) -> str:
    """'\\xa001\\xa0April\\xa02026' -> '01 April 2026'. Impossible dates are rejected."""
    cleaned = clean_date_string(raw)
    try:
        return datetime.strptime(cleaned, "%d %B %Y").strftime("%d %B %Y")
    except ValueError:
        raise ValueError(f"Effective_From_Date {cleaned!r} is not a real date like '01 April 2026'") from None


def format_effective_date(value: str, style: str) -> str:
    """`value` is parse_effective_date's '01 April 2026'."""
    return datetime.strptime(value, "%d %B %Y").strftime(style)


def parse_letter_date(raw) -> date:
    """Accepts '27-Apr-26' or '12 March 2026'. Each letter prints it in its own style."""
    cleaned = clean_date_string(raw)
    for fmt in LETTER_DATE_INPUT_FORMATS:
        try:
            return datetime.strptime(cleaned, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Letter_on_Date {cleaned!r} is not a real date like '27-Apr-26' or '12 March 2026'")


def format_letter_date(value: date, style: str) -> str:
    return value.strftime(style)


def parse_money(raw) -> int:
    """'43200', 'INR1,345,645' or 150000 -> whole rupees. No fractions, no negatives."""
    s = re.sub(r"^INR\s*", "", str(raw if raw is not None else "").strip(), flags=re.IGNORECASE).replace(",", "")
    if not re.fullmatch(r"\d+(\.\d+)?", s):
        raise ValueError(f"cannot parse money value {raw!r}")
    value = float(s)
    if value != int(value):
        raise ValueError(f"money value {raw!r} is not a whole rupee amount")
    return int(value)


def format_currency_inr(amount: int) -> str:
    return f"INR{amount:,}"


def format_ctc(amount: int, style: str) -> str:
    """The CTC sentence differs by letter: plain digits, or comma-grouped."""
    if style == "plain":
        return str(int(amount))
    if style == "grouped":
        return f"{int(amount):,}"
    raise ValueError(f"unknown ctc_format {style!r}")


def clean_rating(raw) -> str:
    """Rating_Grade is natural language written by HR: print it as typed, tidying only spaces."""
    text = " ".join(str(raw or "").replace("\u00a0", " ").split())
    if not text:
        raise ValueError("Rating_Grade is empty")
    return text
