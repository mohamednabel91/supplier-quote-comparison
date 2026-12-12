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

from quote_comparison.config import BASE_CURRENCY, RATE_DECIMALS, SCORE_DECIMALS


def calculate_total(quote, qty):
    """Total landed cost in KWD. Quotes without a rate are already in KWD."""
    return ((quote["unit_price"] * qty) + quote["delivery_cost"]) * quote.get(
        "rate", 1.0
    )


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
    if math.isclose(best, worst):
        return 100.0  # everyone is equal on this point
    return (worst - value) / (worst - best) * 100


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
    return [q["supplier"] for q in quotes if math.isclose(q[key], value, abs_tol=1e-6)]


def _names(suppliers):
    """'A' for one supplier, 'A, B (tie)' when more than one share the spot."""
    text = ", ".join(suppliers)
    return f"{text} (tie)" if len(suppliers) > 1 else text
