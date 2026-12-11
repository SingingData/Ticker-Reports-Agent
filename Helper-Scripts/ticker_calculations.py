"""Pure calculations used by the ticker metrics pipeline."""

import math

import pandas as pd


def compute_monthly_return_series(price_series):
    clean = price_series.dropna().sort_index()
    if len(clean) < 2:
        return pd.Series(dtype='float64')
    if getattr(clean.index, 'tz', None) is not None:
        clean.index = clean.index.tz_localize(None)
    returns = clean.pct_change().dropna()
    returns.index = returns.index.to_period('M').to_timestamp()
    return returns[~returns.index.duplicated(keep='last')]


def compute_max_drawdown_from_series(series):
    clean = series.dropna().sort_index()
    if clean.empty:
        return pd.NA
    running_max = clean.cummax()
    drawdown = (clean / running_max - 1.0) * 100.0
    return float(drawdown.min()) if not drawdown.empty else pd.NA


def compute_sharpe_ratio(monthly_returns, risk_free_monthly):
    overlap = pd.concat([monthly_returns, risk_free_monthly], axis=1, join='inner').dropna()
    if len(overlap) < 2:
        return pd.NA
    excess = overlap.iloc[:, 0] - overlap.iloc[:, 1]
    volatility = excess.std(ddof=1)
    if volatility == 0 or pd.isna(volatility):
        return pd.NA
    return float((excess.mean() / volatility) * math.sqrt(12))


def compute_sortino_ratio(monthly_returns, risk_free_monthly):
    overlap = pd.concat([monthly_returns, risk_free_monthly], axis=1, join='inner').dropna()
    if len(overlap) < 2:
        return pd.NA
    excess = overlap.iloc[:, 0] - overlap.iloc[:, 1]
    downside = excess[excess < 0]
    if downside.empty:
        return pd.NA
    downside_deviation = math.sqrt(downside.pow(2).mean())
    if downside_deviation == 0 or pd.isna(downside_deviation):
        return pd.NA
    return float((excess.mean() / downside_deviation) * math.sqrt(12))
