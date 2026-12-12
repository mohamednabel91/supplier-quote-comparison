# =============================================================================
# Project     : Supplier Quote Comparison
# File        : config.py
# Description : Defines comparison settings, template layouts, and sample quotes.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Defines comparison settings, template layouts, and sample quotes."""

from datetime import timedelta

# Request priority presets: (name, price weight %). Lead time gets the rest.
PRIORITY_PRESETS = {
    "1": ("Normal", 70),
    "2": ("Urgent", 40),
}
SCORE_DECIMALS = 1
HEADER_COLOR = "DDEBF7"  # light blue, shared by the template and the report
BEST_COLOR = "C6EFCE"  # light green for the top-scoring supplier
LINE_WIDTH = 76

BASE_CURRENCY = "KWD"  # every total, score and saving is compared in this currency
# Offered in the template's Currency list; any other 3-letter code is accepted too
COMMON_CURRENCIES = [
    "KWD",
    "USD",
    "EUR",
    "GBP",
    "SAR",
    "AED",
    "QAR",
    "BHD",
    "OMR",
    "CNY",
]
RATE_DECIMALS = 4

CURRENCY_TEMPLATE_HEADERS = [
    "Supplier",
    "Unit Price",
    "Delivery Cost",
    "Lead Time (Days)",
    "Currency",
]
TEMPLATE_HEADERS = [*CURRENCY_TEMPLATE_HEADERS, "Valid Until"]
# Templates from v1.4 and v1.5 had no Currency column and were always in KWD
LEGACY_TEMPLATE_HEADERS = [
    "Supplier",
    "Unit Price (KWD)",
    "Delivery Cost (KWD)",
    "Lead Time (Days)",
]
TEMPLATE_LAYOUTS = {
    "v1.4/v1.5": LEGACY_TEMPLATE_HEADERS,
    "v1.6": CURRENCY_TEMPLATE_HEADERS,
    "v1.7": TEMPLATE_HEADERS,
}
TEMPLATE_ROWS = 200  # rows that get number validation in the template
RATES_SHEET = "Exchange Rates"

# Sample rates in KWD per unit. The user may replace them during the session.
SAMPLE_RATES = {"USD": 0.3070, "EUR": 0.3330, "SAR": 0.0818}
# Six offers in four currencies; C has no Valid Until and F has expired,
# so every eligibility status appears.
sample_quotes = [
    {
        "supplier": "Supplier A",
        "currency": "KWD",
        "unit_price": 2.500,
        "delivery_cost": 5.000,
        "lead_time_days": 3,
        "validity_days": 30,
    },
    {
        "supplier": "Supplier B",
        "currency": "USD",
        "unit_price": 7.800,
        "delivery_cost": 30.00,
        "lead_time_days": 6,
        "validity_days": 21,
    },
    {
        "supplier": "Supplier C",
        "currency": "EUR",
        "unit_price": 7.800,
        "delivery_cost": 0.00,
        "lead_time_days": 2,
        "validity_days": None,
    },
    {
        "supplier": "Supplier D",
        "currency": "SAR",
        "unit_price": 30.000,
        "delivery_cost": 180.00,
        "lead_time_days": 4,
        "validity_days": 14,
    },
    {
        "supplier": "Supplier E",
        "currency": "KWD",
        "unit_price": 2.700,
        "delivery_cost": 0.000,
        "lead_time_days": 1,
        "validity_days": 10,
    },
    {
        "supplier": "Supplier F",
        "currency": "USD",
        "unit_price": 7.000,
        "delivery_cost": 0.00,
        "lead_time_days": 5,
        "validity_days": -5,
    },
]


def load_sample_quotes(today):
    """Build fresh sample offers with expiration dates relative to today."""
    quotes = []
    for sample in sample_quotes:
        quote = sample.copy()
        days = quote.pop("validity_days")
        quote["valid_until"] = None if days is None else today + timedelta(days=days)
        quotes.append(quote)
    return quotes
