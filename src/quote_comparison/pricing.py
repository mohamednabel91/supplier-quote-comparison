# =============================================================================
# Project     : Supplier Quote Comparison
# File        : pricing.py
# Description : Calculates costs, applies exchange rates, and ranks offers.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Calculates costs, applies exchange rates, and ranks offers."""

import math
import re
from decimal import ROUND_HALF_UP, Decimal, DecimalException, InvalidOperation

from quote_comparison.config import BASE_CURRENCY, RATE_DECIMALS, SCORE_DECIMALS

KWD_STEP = Decimal("0.001")


def _money(value, name, positive=False):
    """Return value as a finite Decimal of 0 or more (above 0 when positive)."""
    try:
        amount = Decimal(str(value))
    except InvalidOperation:
        raise ValueError(f"{name} must be a number, got {value!r}") from None
    if not amount.is_finite() or amount < 0 or (positive and amount == 0):
        limit = "above 0" if positive else "of 0 or more"
        raise ValueError(f"{name} must be a finite number {limit}, got {value!r}")
    return amount


def calculate_total(quote, qty):
    """Total landed cost in KWD, rounded half-up to 3 decimals.

    Quotes without a rate are already in KWD.
    """
    unit_price = _money(quote["unit_price"], "Unit price")
    delivery = _money(quote["delivery_cost"], "Delivery cost")
    rate = _money(quote.get("rate", 1), "Exchange rate", positive=True)
    try:
        total = (unit_price * Decimal(str(qty)) + delivery) * rate
        return total.quantize(KWD_STEP, rounding=ROUND_HALF_UP)
    except DecimalException:
        raise OverflowError("Total exceeds the supported number range") from None


def normalize_currency(value):
    """Return a 3-letter upper-case code, KWD for blank, or None if invalid."""
    code = "" if value is None else str(value).strip().upper()
    if not code:
        return BASE_CURRENCY
    return code if re.fullmatch(r"[A-Z]{3}", code) else None


def currencies_in(quotes):
    """Currencies used by the quotes, base currency first, then A-Z."""
    codes = {q.get("currency", BASE_CURRENCY) for q in quotes}
    return sorted(codes, key=lambda code: (code != BASE_CURRENCY, code))


def apply_rates(quotes, rates):
    """Set each quote's rate (KWD per 1 unit of its currency)."""
    for q in quotes:
        currency = q.setdefault("currency", BASE_CURRENCY)
        q["rate"] = 1.0 if currency == BASE_CURRENCY else rates[currency]
    return quotes


def format_rates(quotes):
    """'1 USD = 0.3070 KWD | 1 EUR = 0.3330 KWD', or '' when all are in KWD."""
    seen = {}
    for q in quotes:
        currency = q.get("currency", BASE_CURRENCY)
        if currency != BASE_CURRENCY:
            seen.setdefault(currency, q["rate"])
    return " | ".join(
        f"1 {code} = {seen[code]:.{RATE_DECIMALS}f} {BASE_CURRENCY}"
        for code in sorted(seen)
    )


def _scale(value, best, worst):
    """Turn a value into 0-100, where the best value gets 100."""
    if best == worst:
        return 100.0  # everyone is equal on this point
    return float((worst - value) / (worst - best) * 100)


def score_quotes(quotes, price_weight):
    """Add cost_score, speed_score and score (all 0-100) to each quote.

    Needs total_cost on every quote. price_weight is a percentage (0-100),
    and lead time gets the rest. Lower cost and fewer days score higher.
    """
    speed_weight = 100 - price_weight
    costs = [q["total_cost"] for q in quotes]
    days = [q["lead_time_days"] for q in quotes]

    for q in quotes:
        cost_score = _scale(q["total_cost"], min(costs), max(costs))
        speed_score = _scale(q["lead_time_days"], min(days), max(days))
        score = (cost_score * price_weight + speed_score * speed_weight) / 100
        # Rounded once here, so ranking, ties and the printed table all agree
        q["cost_score"] = round(cost_score, SCORE_DECIMALS)
        q["speed_score"] = round(speed_score, SCORE_DECIMALS)
        q["score"] = round(score, SCORE_DECIMALS)
    return quotes


def rank_by_score(quotes):
    """Highest score first. Equal scores go to the cheaper, then faster quote."""
    return sorted(
        quotes,
        key=lambda q: (-q["score"], q["total_cost"], q["lead_time_days"]),
    )


def tied_with(quotes, key, value):
    """Return the suppliers whose quote[key] equals value."""
    if key == "total_cost":
        return [q["supplier"] for q in quotes if q[key] == value]
    return [q["supplier"] for q in quotes if math.isclose(q[key], value, abs_tol=1e-6)]


def _names(suppliers):
    """'A' for one supplier, 'A, B (tie)' when more than one share the spot."""
    text = ", ".join(suppliers)
    return f"{text} (tie)" if len(suppliers) > 1 else text
