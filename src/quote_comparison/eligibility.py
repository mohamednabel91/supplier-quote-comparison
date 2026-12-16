# =============================================================================
# Project     : Supplier Quote Comparison
# File        : eligibility.py
# Description : Evaluates quote validity and lead-time requirements.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Evaluates quote validity and lead-time requirements."""

import math
import re
from dataclasses import dataclass
from datetime import date

from quote_comparison import pricing
from quote_comparison.config import BASE_CURRENCY


@dataclass
class EligibilityResult:
    quantity: int
    priority: str
    price_weight: int
    decision_date: date | None
    max_lead_days: int | None
    offers: list[dict]
    rates: dict[str, float]
    summary: list[tuple[str, str | int | float]]


def check_offer(quote, decision_date, max_lead_days):
    """Return every failing status and reason, without pricing the offer."""
    states, reasons = [], []
    expiry = quote.get("valid_until")
    if decision_date is not None:
        if expiry is None:
            states.append("Unconfirmed")
            reasons.append("Valid Until is missing")
        elif expiry < decision_date:
            states.append("Expired")
            reasons.append(f"Valid Until {expiry} is before the decision date")
    days = quote["lead_time_days"]
    if max_lead_days is not None and days > max_lead_days:
        states.append("Late")
        reasons.append(
            f"Lead time of {days} days exceeds the {max_lead_days}-day limit"
        )
    return states, reasons


def evaluate_eligibility(
    quotes, qty, priority, price_weight, decision_date, max_lead_days
):
    """Evaluate each original row and rank only offers meeting every active check."""
    eligible, excluded = [], []
    rates = {}
    for input_row, quote in enumerate(quotes, start=1):
        offer = dict(quote)
        offer["source_row"] = quote.get("source_row", input_row)
        offer["total_cost"] = pricing.calculate_total(quote, qty)
        offer["score"] = None
        offer["rank"] = None
        rates[quote.get("currency", BASE_CURRENCY)] = quote.get("rate", 1.0)

        states, reasons = check_offer(offer, decision_date, max_lead_days)
        offer["status"] = " / ".join(states) if states else "Eligible"
        offer["reasons"] = "; ".join(reasons)
        (excluded if states else eligible).append(offer)

    if len(eligible) > 1:
        pricing.score_quotes(eligible, price_weight)
        eligible = pricing.rank_by_score(eligible)
        for rank, offer in enumerate(eligible, start=1):
            offer["rank"] = rank

    return EligibilityResult(
        qty,
        priority,
        price_weight,
        decision_date,
        max_lead_days,
        eligible + excluded,
        rates,
        summarize_eligibility(eligible),
    )


def _offer_label(offer):
    return f"Row {offer['source_row']}: {offer['supplier']}"


def plain_name(name, offers):
    """Drop the "Row N:" prefix unless two offers share the supplier name."""
    match = re.fullmatch(r"Row \d+: (.+)", str(name))
    if match and sum(o["supplier"] == match.group(1) for o in offers) == 1:
        return match.group(1)
    return str(name)


def summarize_eligibility(eligible):
    if not eligible:
        return [("Outcome", "No eligible offers. No recommendation.")]
    if len(eligible) == 1:
        return [
            (
                "Outcome",
                "One eligible offer. Competitive score and savings are unavailable.",
            ),
            ("Eligible Offer", _offer_label(eligible[0])),
            ("Eligible Cost (KWD)", eligible[0]["total_cost"]),
        ]

    best_score = eligible[0]["score"]
    lowest_cost = min(offer["total_cost"] for offer in eligible)
    highest_cost = max(offer["total_cost"] for offer in eligible)
    shortest_lead = min(offer["lead_time_days"] for offer in eligible)
    return [
        (
            "Best Overall",
            pricing._names(
                [
                    _offer_label(offer)
                    for offer in eligible
                    if offer["score"] == best_score
                ]
            ),
        ),
        ("Best Score", best_score),
        (
            "Cheapest",
            pricing._names(
                [
                    _offer_label(offer)
                    for offer in eligible
                    if math.isclose(offer["total_cost"], lowest_cost, abs_tol=1e-6)
                ]
            ),
        ),
        ("Lowest Total Cost (KWD)", lowest_cost),
        (
            "Fastest",
            pricing._names(
                [
                    _offer_label(offer)
                    for offer in eligible
                    if offer["lead_time_days"] == shortest_lead
                ]
            ),
        ),
        ("Shortest Lead Time (Days)", shortest_lead),
        ("Max Savings vs. Highest (KWD)", highest_cost - lowest_cost),
    ]


def eligibility_conditions(result):
    return [
        (
            "Decision Date",
            result.decision_date.isoformat() if result.decision_date else "Off",
        ),
        ("Maximum Lead Time (Days)", result.max_lead_days or "Off"),
        ("Requested Quantity", result.quantity),
        ("Priority", result.priority),
        ("Price Weight %", result.price_weight),
        ("Lead Time Weight %", 100 - result.price_weight),
    ]
