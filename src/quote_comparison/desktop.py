# =============================================================================
# Project     : Supplier Quote Comparison
# File        : desktop.py
# Description : Connects desktop workflows to the comparison and workbook modules.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Connects desktop workflows to the comparison and workbook modules."""

import math
from collections.abc import Mapping
from dataclasses import dataclass
from datetime import date
from enum import Enum
from pathlib import Path
from types import MappingProxyType
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from quote_comparison import (
    commercial_matrix,
    config,
    eligibility,
    excel_report,
    excel_template,
    pdf_report,
    pricing,
    workbook_io,
)


class InputError(ValueError):
    """One or more input issues that can be shown directly to the user."""

    def __init__(self, *issues):
        self.issues = issues
        super().__init__("\n".join(issues))


class StaleResultError(RuntimeError):
    """A fresh comparison is needed before exporting."""


class ReportFormat(str, Enum):
    INTERACTIVE = "Interactive"
    FIXED = "Fixed"


@dataclass(frozen=True)
class Quote:
    supplier: str = ""
    unit_price: float | str | None = None
    delivery_cost: float | str | None = None
    lead_time_days: int | str | None = None
    currency: str = config.BASE_CURRENCY
    valid_until: date | str | None = None
    source_row: int | None = None
    quote_reference: str = ""
    payment_terms: str = ""
    delivery_terms: str = ""
    warranty: str = ""
    notes: str = ""


@dataclass(frozen=True)
class Conditions:
    quantity: int = 1
    priority: str = "Normal"
    custom_price_weight: int | None = None
    decision_date: date | None = None
    max_lead_days: int | None = None

    @property
    def price_weight(self):
        for priority, weight in config.PRIORITY_PRESETS.values():
            if self.priority == priority:
                return weight
        weight = self.custom_price_weight
        if self.priority == "Custom" and type(weight) is int and 0 <= weight <= 100:
            return weight
        raise InputError(
            "Choose Normal, Urgent, or a Custom price weight from 0 to 100."
        )


@dataclass(frozen=True)
class ImportResult:
    quotes: tuple[Quote, ...] = ()
    errors: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()
    layout_version: str | None = None
    needs_recalculation: bool = False

    @property
    def legacy_without_expiry(self):
        return self.layout_version is not None and self.layout_version != "v1.7"


@dataclass(frozen=True)
class EligibilityCounts:
    eligible: int
    excluded: int


@dataclass(frozen=True)
class ComparisonSnapshot:
    conditions: Conditions
    price_weight: int
    offers: tuple[Mapping[str, object], ...]
    rates: Mapping[str, float]
    summary: Mapping[str, str | int | float]
    report_format: ReportFormat


def sample_quotes(today=None):
    """Return fresh copies of the engine's synthetic example."""
    return tuple(
        Quote(**row) for row in config.load_sample_quotes(today or date.today())
    )


def import_quotes(filename):
    """Return an editable quote batch only when the whole workbook is valid."""
    path = _xlsx_path(filename)
    try:
        result = excel_template.inspect_quote_workbook(path)
    except (BadZipFile, InvalidFileException, KeyError, SyntaxError, ValueError):
        return ImportResult(errors=("This file cannot be read as an Excel workbook.",))
    return ImportResult(
        quotes=tuple(Quote(**row) for row in result.quotes)
        if not result.errors
        else (),
        errors=tuple(result.errors),
        warnings=tuple(result.warnings),
        layout_version=result.layout_version,
        needs_recalculation=result.needs_recalculation,
    )


def save_template(filename):
    """Save a blank template to the exact selected path; never overwrite."""
    path = _xlsx_path(filename)
    workbook_io._save_workbook(
        excel_template.build_template_workbook(), path, unique=False
    )
    return path


def _xlsx_path(filename):
    path = Path(filename).absolute()
    if path.suffix.lower() != ".xlsx":
        raise InputError("Choose a file name ending in .xlsx.")
    return path


def _normalized_quotes(quotes):
    rows, issues = [], []
    for index, quote in enumerate(quotes, start=1):
        row, errors = excel_template.validate_quote_fields(
            quote.supplier,
            quote.unit_price,
            quote.delivery_cost,
            quote.lead_time_days,
            quote.currency,
            quote.valid_until,
        )
        label = (
            f"Excel row {quote.source_row}" if quote.source_row else f"Quote {index}"
        )
        if errors:
            issues.extend(f"{label}: {issue}" for issue in errors)
            continue
        row["excel_row"] = quote.source_row
        row["source_row"] = quote.source_row if quote.source_row is not None else index
        row.update(
            quote_reference=quote.quote_reference,
            payment_terms=quote.payment_terms,
            delivery_terms=quote.delivery_terms,
            warranty=quote.warranty,
            notes=quote.notes,
        )
        rows.append(row)
    if len(quotes) < 2:
        issues.append("Enter at least two quotes.")
    if issues:
        raise InputError(*issues)
    return rows


def _validate_checks(conditions):
    if (
        conditions.decision_date is not None
        and type(conditions.decision_date) is not date
    ):
        raise InputError("Enter a valid decision date.")
    days = conditions.max_lead_days
    if days is not None and (type(days) is not int or days < 1):
        raise InputError("Enter a maximum lead time of at least one whole day.")


def _exchange_rates(quotes, rate_inputs):
    rates, issues = {}, []
    for currency in pricing.currencies_in(quotes):
        if currency == config.BASE_CURRENCY:
            continue
        rate = excel_template._to_number(rate_inputs.get(currency))
        if rate is None or rate <= 0:
            issues.append(f"Enter a positive exchange rate to KWD for {currency}.")
        else:
            rates[currency] = rate
    if issues:
        raise InputError(*issues)
    return rates


class ComparisonSession:
    """Keep live inputs separate from the last successful comparison."""

    def __init__(self):
        self._quotes = ()
        self._conditions = Conditions()
        self._rates = MappingProxyType({})
        self._snapshot = None
        self._stale = False

    @property
    def quotes(self):
        return self._quotes

    @property
    def conditions(self):
        return self._conditions

    @property
    def rate_inputs(self):
        return self._rates

    @property
    def snapshot(self):
        return self._snapshot

    @property
    def is_stale(self):
        return self._stale

    @property
    def can_export(self):
        return self._snapshot is not None and not self._stale

    def set_quotes(self, quotes):
        quotes = tuple(quotes)
        if quotes != self._quotes:
            self._quotes = quotes
            self._stale = self._snapshot is not None

    def set_conditions(self, conditions):
        if conditions != self._conditions:
            self._conditions = conditions
            self._stale = self._snapshot is not None

    def set_rates(self, rates):
        if rates != self._rates:
            self._rates = MappingProxyType(dict(rates))
            self._stale = self._snapshot is not None

    def validate_quotes(self):
        """Raise InputError if the quote step is not ready to advance."""
        _normalized_quotes(self._quotes)

    def required_currencies(self):
        """List foreign currencies from the validated quotes, in display order."""
        quotes = _normalized_quotes(self._quotes)
        return tuple(
            code
            for code in pricing.currencies_in(quotes)
            if code != config.BASE_CURRENCY
        )

    def preview_counts(self):
        """Evaluate only the two eligibility checks, with no pricing."""
        conditions = self._conditions
        _validate_checks(conditions)
        quotes = _normalized_quotes(self._quotes)
        excluded = sum(
            bool(
                eligibility.check_offer(
                    quote, conditions.decision_date, conditions.max_lead_days
                )[0]
            )
            for quote in quotes
        )
        return EligibilityCounts(eligible=len(quotes) - excluded, excluded=excluded)

    def compare(self):
        """Validate the current inputs and store an immutable result for export."""
        conditions = self._conditions
        if type(conditions.quantity) is not int or conditions.quantity < 1:
            raise InputError("Enter a quantity of at least one whole unit.")
        _validate_checks(conditions)
        weight = conditions.price_weight
        quotes = _normalized_quotes(self._quotes)
        pricing.apply_rates(quotes, _exchange_rates(quotes, self._rates))
        try:
            result = eligibility.evaluate_eligibility(
                quotes,
                conditions.quantity,
                conditions.priority,
                weight,
                conditions.decision_date,
                conditions.max_lead_days,
            )
        except OverflowError as error:
            raise InputError(
                "One or more totals exceed the supported number range."
            ) from error
        if any(not math.isfinite(offer["total_cost"]) for offer in result.offers):
            raise InputError("One or more totals exceed the supported number range.")
        report_format = ReportFormat.INTERACTIVE
        if conditions.decision_date is not None or conditions.max_lead_days is not None:
            report_format = ReportFormat.FIXED
        self._snapshot = ComparisonSnapshot(
            conditions=conditions,
            price_weight=weight,
            offers=tuple(MappingProxyType(offer) for offer in result.offers),
            rates=MappingProxyType(result.rates),
            summary=MappingProxyType(dict(result.summary)),
            report_format=report_format,
        )
        self._stale = False
        return self._snapshot

    def export(self, filename):
        """Save the current result exactly where selected; never overwrite or open."""
        snapshot = self._snapshot
        if snapshot is None or self._stale:
            raise StaleResultError("Compare again before exporting.")
        path = _xlsx_path(filename)
        conditions = snapshot.conditions
        if snapshot.report_format is ReportFormat.FIXED:
            result = eligibility.EligibilityResult(
                conditions.quantity,
                conditions.priority,
                snapshot.price_weight,
                conditions.decision_date,
                conditions.max_lead_days,
                [dict(offer) for offer in snapshot.offers],
                dict(snapshot.rates),
                list(snapshot.summary.items()),
            )
            workbook = excel_report.build_eligibility_workbook(result)
        else:
            workbook = excel_report.build_comparison_workbook(
                snapshot.offers, conditions.quantity, snapshot.price_weight
            )
        workbook_io._save_workbook(workbook, path, unique=False)
        return path

    def export_commercial_matrix(self, filename):
        """Save the commercial matrix of the current comparison without overwriting."""
        snapshot = self._snapshot
        if snapshot is None or self._stale:
            raise StaleResultError("Compare again before exporting.")
        path = _xlsx_path(filename)
        commercial_matrix.save_commercial_matrix(snapshot, path)
        return path

    def export_pdf(self, filename):
        """Save the current result as a PDF where selected; never overwrite or open."""
        snapshot = self._snapshot
        if snapshot is None or self._stale:
            raise StaleResultError("Compare again before exporting.")
        path = Path(filename).absolute()
        if path.suffix.lower() != ".pdf":
            raise InputError("Choose a file name ending in .pdf.")
        pdf_report.save_pdf(pdf_report.build_pdf_report(snapshot), path, unique=False)
        return path
