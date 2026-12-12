"""Pure value parsing and missing-value handling for ticker metrics."""

import math
from datetime import datetime

import pandas as pd


def is_missing_value(value):
    """Return True for scalar nulls without evaluating array-like truthiness."""
    if value is None or value is pd.NA or value is pd.NaT:
        return True
    try:
        result = pd.isna(value)
        return bool(result) if isinstance(result, (bool,)) else False
    except (TypeError, ValueError):
        return False


def first_present(*values):
    for value in values:
        if not is_missing_value(value):
            if isinstance(value, str) and not value.strip():
                continue
            return value
    return pd.NA


def parse_percent(value):
    if is_missing_value(value):
        return pd.NA
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text.lower() in {'n/a', 'na', '-', '--', '—'}:
        return pd.NA
    text = text.replace('%', '').replace(',', '').replace('+', '').strip()
    try:
        return float(text)
    except ValueError:
        return pd.NA


def parse_number(value):
    if is_missing_value(value):
        return pd.NA
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text or text.lower() in {'n/a', 'na', '-', '--', '—'}:
        return pd.NA
    text = text.replace('$', '').replace(',', '').replace('+', '').strip()
    try:
        return float(text)
    except ValueError:
        return pd.NA


def parse_billions(value):
    if is_missing_value(value):
        return pd.NA
    text = str(value).strip()
    if not text or text.lower() in {'n/a', 'na', '-', '—'}:
        return pd.NA
    text = text.replace('$', '').replace(',', '').strip()
    suffix_multipliers = {'T': 1000.0, 'B': 1.0, 'M': 0.001, 'K': 0.000001}
    import re
    match = re.match(r'^(-?[\d.]+)\s*([TBMK])?$', text, re.IGNORECASE)
    if not match:
        return pd.NA
    number = float(match.group(1))
    suffix = match.group(2)
    if suffix:
        return number * suffix_multipliers[suffix.upper()]
    return number / 1_000_000_000


def parse_compact_number(value):
    if is_missing_value(value):
        return pd.NA
    text = str(value).strip()
    if not text or text.lower() in {'n/a', 'na', '-', '—'}:
        return pd.NA
    text = text.replace('$', '').replace(',', '').strip()
    multiplier = 1.0
    for suffix, factor in (
        ('T', 1_000_000_000_000),
        ('B', 1_000_000_000),
        ('M', 1_000_000),
        ('K', 1_000),
    ):
        if text.endswith(suffix):
            multiplier = factor
            text = text[:-1]
            break
    try:
        return float(text) * multiplier
    except ValueError:
        return pd.NA


def parse_date_to_timestamp(value):
    """Parse a source date while retaining day-level precision when available."""
    if is_missing_value(value):
        return pd.NaT
    if isinstance(value, pd.Timestamp):
        return value.tz_localize(None) if value.tzinfo is not None else value
    if isinstance(value, datetime):
        return pd.Timestamp(value.replace(tzinfo=None))
    if isinstance(value, (int, float)) and not pd.isna(value):
        try:
            return pd.Timestamp(datetime.fromtimestamp(float(value))).normalize()
        except (OverflowError, OSError, ValueError):
            return pd.NaT
    text = str(value).strip()
    if not text or text.lower() in {'n/a', 'na', '-', '—'}:
        return pd.NaT
    for fmt in (
        '%b %d, %Y', '%B %d, %Y', '%m/%d/%Y', '%m/%d/%y',
        '%Y-%m-%d', '%Y-%m-%dT%H:%M:%S%z', '%b-%Y', '%B-%Y',
    ):
        try:
            return pd.Timestamp(datetime.strptime(text, fmt)).normalize()
        except ValueError:
            continue
    try:
        parsed = pd.to_datetime(text, errors='coerce')
        if pd.isna(parsed):
            return pd.NaT
        parsed = pd.Timestamp(parsed)
        return parsed.tz_localize(None).normalize() if parsed.tzinfo is not None else parsed.normalize()
    except (TypeError, ValueError):
        return pd.NaT


def parse_date_to_mon_year(value):
    if is_missing_value(value):
        return pd.NA
    text = str(value).strip()
    if not text or text.lower() in {'n/a', 'na', '-', '—'}:
        return pd.NA
    parsed = parse_date_to_timestamp(value)
    if not pd.isna(parsed):
        return parsed.strftime('%b-%Y')
    return text


def safe_div(numerator, denominator):
    if is_missing_value(numerator) or is_missing_value(denominator):
        return pd.NA
    try:
        if denominator == 0:
            return pd.NA
        return numerator / denominator
    except (TypeError, ValueError, ZeroDivisionError):
        return pd.NA


def round_numeric_value(value, digits=0):
    if is_missing_value(value):
        return pd.NA
    try:
        return round(float(value), digits)
    except (TypeError, ValueError):
        return pd.NA


def sum_present(values):
    present = [value for value in values if not is_missing_value(value)]
    return sum(present) if present else pd.NA


def has_value(value):
    return not is_missing_value(value) and (not isinstance(value, str) or bool(value.strip()))


def text_or_empty(value):
    return '' if is_missing_value(value) else str(value)
