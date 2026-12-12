import gc
import csv
import hashlib
import html
import io
import json
import math
import os
import re
import threading
import time
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from contextlib import nullcontext
from datetime import datetime, timedelta, timezone
from urllib.parse import quote, urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup

try:
    import lxml  # noqa: F401
    DEFAULT_BS_PARSER = 'lxml'
except ImportError:  # pragma: no cover - optional dependency
    DEFAULT_BS_PARSER = 'html.parser'

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill

from email_notification import send_email
from transpose_workbook import transpose_workbook
from settings_loader import get_bool_setting, get_env_setting
import ticker_http
from ticker_http import get as http_get
from ticker_cache import PersistentMetricCache
import ticker_calculations
import ticker_manifest
from ticker_pipeline import run_pipeline
import ticker_sources
from ticker_storage import atomic_write_json, atomic_write_text
from ticker_source_health import PersistentSourceHealth
from ticker_values import (
    first_present,
    has_value,
    is_missing_value,
    parse_billions,
    parse_compact_number,
    parse_date_to_mon_year,
    parse_date_to_timestamp,
    parse_number,
    parse_percent,
    round_numeric_value,
    safe_div,
    sum_present,
    text_or_empty,
)
from ticker_workbook import format_workbook_sheet

# Paths
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_DIR = os.path.dirname(SCRIPT_DIR)
OUTPUT_DIR = os.path.join(REPO_DIR, 'Outputs')
CACHE_DIR = os.path.join(REPO_DIR, 'Cache_Storage')
OUTPUT_PATH = os.path.join(OUTPUT_DIR, 'Workbooks', f'Ticker-Metrics-{datetime.now().strftime("%Y-%m-%d")}.xlsx')
CSV_OUTPUT_DIR = os.path.join(OUTPUT_DIR, 'CSV')
CSV_DATE_SUFFIX = datetime.now().strftime('%Y-%m-%d')
CACHE_FILE = os.path.join(CACHE_DIR, '.key_metrics_cache')
CLASSIFICATION_CACHE_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'classification_cache.json')
FUND_EVERGREEN_CACHE_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'fund_evergreen_metrics_cache.json')
FUND_HOME_PAGE_CACHE_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'fund_home_page_cache.json')
FUND_HOME_PAGE_OVERRIDES_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'fund_home_page_overrides.json')
FUND_ISSUER_DOCUMENT_CACHE_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'fund_issuer_document_cache.json')
FUND_SOURCE_SNAPSHOT_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'fund_source_snapshots.json')
OFFICIAL_SOURCE_SNAPSHOT_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'official_source_snapshots.json')
YAHOO_HISTORY_CACHE_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'yahoo_history_cache.json')
FRED_SERIES_CACHE_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'fred_series_cache.json')
CONSTITUENT_METRIC_CACHE_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'constituent_metric_cache.json')
SOURCE_CALL_STATS_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'last_source_call_stats.json')
SOURCE_HEALTH_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'source_health.json')
SOURCE_TIMING_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'last_source_timing.json')
UNRESOLVED_FUND_SOURCES_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'last_unresolved_fund_sources.json')
METRIC_FILL_STATS_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'last_metric_fill_stats.json')
METRIC_QUALITY_REPORT_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'last_metric_quality_report.json')
METRIC_QUALITY_CSV_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'last_metric_quality.csv')
COMPLETENESS_STATS_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'last_completeness_report.json')
DELIVERY_QUALITY_WARNINGS_PATH = os.path.join(CACHE_DIR, 'Evergreen_Data_Cache', 'last_delivery_quality_warnings.json')
RUN_TIMING = None
TICKER_RUN_STATUS = {}
METRIC_PROVENANCE = {}
RISK_METRIC_PROVENANCE = {}
FUND_METRIC_SOURCE_PROVENANCE = {}

# Input file paths for ticker lists
INPUTS_DIR = os.path.join(REPO_DIR, 'Inputs')
EQUITY_INPUT_PATH = os.path.join(INPUTS_DIR, 'individual_equity_list.txt')
FUNDS_INPUT_PATH = os.path.join(INPUTS_DIR, 'funds_list.txt')

# Source unavailability skip-list (Tier 1 #1). Auto-managed; tracks per-(ticker, source)
# failures so we stop hammering endpoints that consistently 4xx for a given ticker.
SETTINGS_DIR = os.path.join(REPO_DIR, 'Settings')
SOURCE_SKIP_LIST_PATH = os.path.join(SETTINGS_DIR, 'source_unavailability.json')
SOURCE_SKIP_LIST_OVERRIDES_PATH = os.path.join(SETTINGS_DIR, 'source_unavailability_overrides.json')
SOURCE_SKIP_LIST_FAIL_THRESHOLD = 2  # consecutive failures before skipping
SOURCE_SKIP_LIST_TRANSIENT_COOLDOWN_SECONDS = 15 * 60
SOURCE_SKIP_LIST_TRANSIENT_MAX_COOLDOWN_SECONDS = 4 * 60 * 60
SOURCE_SKIP_LIST_DEFINITIVE_COOLDOWN_SECONDS = 7 * 86400
SOURCE_SKIP_LIST_JITTER_SECONDS = 30
SOURCE_SKIP_LIST_ELIGIBLE_SOURCES = {
    'Stock Analysis overview',
    'Stock Analysis holdings',
    'Yahoo quoteSummary',
    'Official issuer page',
    'Barchart overview',
    'Barchart performance',
}
SOURCE_HEALTH_ELIGIBLE_SOURCES = {
    'FRED',
    'U.S. Treasury',
    'Yahoo chart',
    'Yahoo quoteSummary',
    'Stock Analysis overview',
    'Stock Analysis holdings',
    'Official issuer page',
    'Barchart overview',
    'Barchart performance',
    'Morningstar fund page',
    'ETF Database ETF page',
    'CEFConnect',
    'SEC',
    'Alpha Vantage',
    'Finnhub',
}

YAHOO_CHART_HEADERS = {
    'User-Agent': 'Mozilla/5.0',
}
SEC_USER_AGENT = (
    get_env_setting('SEC_USER_AGENT')
    or get_env_setting('User_Agent')
    or 'Codeful/1.0 (local portfolio workbook automation)'
)
SEC_HEADERS = {
    'User-Agent': SEC_USER_AGENT,
    'Accept': 'application/json,text/plain,*/*',
    'Accept-Language': 'en-US,en;q=0.9',
}
YAHOO_ADJ_CLOSE_CACHE = {}
ALPHA_VANTAGE_ADJ_CLOSE_CACHE = {}
YAHOO_VOLUME_CACHE = {}
YAHOO_QUOTE_SUMMARY_CACHE = {}
FRED_SERIES_CACHE = {}
FRED_SERIES_FAILURES = set()
FRED_REQUEST_TIMEOUT = 10
FRED_CACHE_FRESH_DAYS = 7
FRED_CACHE_GRACE_DAYS = 30
TREASURY_FALLBACK_YEARS = 8
TREASURY_REQUEST_TIMEOUT = 15
FRED_SERIES_CACHE_DISK = None
FRED_SERIES_CACHE_DIRTY = False
FRED_SERIES_CACHE_METADATA = {}
CONSTITUENT_CACHE_FRESH_DAYS = 7
CONSTITUENT_CACHE_GRACE_DAYS = 30
CONSTITUENT_METRIC_CACHE = PersistentMetricCache(
    CONSTITUENT_METRIC_CACHE_PATH,
    atomic_write_json,
    fresh_days=CONSTITUENT_CACHE_FRESH_DAYS,
    grace_days=CONSTITUENT_CACHE_GRACE_DAYS,
)
YAHOO_HISTORY_CACHE_DISK = None
YAHOO_HISTORY_CACHE_DIRTY = False
FUND_SOURCE_SNAPSHOT_CACHE = None
FUND_SOURCE_SNAPSHOT_DIRTY = False
OFFICIAL_SOURCE_SNAPSHOT_CACHE = None
OFFICIAL_SOURCE_SNAPSHOT_DIRTY = False
SEC_COMPANYFACTS_CACHE = {}
SEC_TICKER_CIK_CACHE = None
ALPHA_VANTAGE_CACHE = {}
FINNHUB_CACHE = {}
OFFICIAL_FUND_SOURCE_CACHE = {}
MORNINGSTAR_SOURCE_CACHE = {}
ETFDB_SOURCE_CACHE = {}
INCEPTION_DATE_CACHE = {}
HOLDING_COUNTRY_CACHE = {}
FUND_EVERGREEN_CACHE = None
FUND_EVERGREEN_CACHE_DIRTY = False
FUND_HOME_PAGE_CACHE = None
FUND_HOME_PAGE_CACHE_DIRTY = False
FUND_HOME_PAGE_OVERRIDES = None
FUND_ISSUER_DOCUMENT_CACHE = None
FUND_ISSUER_DOCUMENT_CACHE_DIRTY = False
SOURCE_CALL_STATS = {}
SOURCE_CALL_STATS_LOCK = threading.RLock()
SINGLEFLIGHT_LOCKS = {}
SINGLEFLIGHT_LOCKS_GUARD = threading.Lock()
CONSTITUENT_LOOKUP_MAX_WORKERS = max(
    1,
    min(2, int(os.environ.get('TICKER_CONSTITUENT_WORKERS', '2'))),
)
SOURCE_HEALTH = PersistentSourceHealth(
    SOURCE_HEALTH_PATH,
    atomic_write_json,
    failure_threshold=3,
    cooldown_seconds=900,
    permanent_cooldown_seconds=3600,
)
MORNINGSTAR_SOURCE_NAME = 'Morningstar fund page'
ETFDB_SOURCE_NAME = 'ETF Database ETF page'

MORNINGSTAR_URL_OVERRIDES = {
    'BUI': 'https://www.morningstar.com/cefs/xnys/bui/quote',
}

# Deterministic issuer pages for Vanguard ETFs whose discovered cache entries
# have previously supplied stale or insufficiently attributed expense ratios.
OFFICIAL_FUND_HOME_PAGE_OVERRIDES = {
    'VDC': 'https://investor.vanguard.com/investment-products/etfs/profile/vdc',
    'VPU': 'https://investor.vanguard.com/investment-products/etfs/profile/vpu',
    'VTI': 'https://investor.vanguard.com/investment-products/etfs/profile/vti',
    'VOO': 'https://investor.vanguard.com/investment-products/etfs/profile/voo',
}

NET_EXPENSE_RATIO_CACHE_MAX_AGE_DAYS = 60
NET_EXPENSE_RATIO_METRIC = 'Net Expense Ratio (%)'
NET_EXPENSE_RATIO_CACHE_SCHEMA_VERSION = 2
CACHE_PROVENANCE_PLACEHOLDERS = {'', 'cache', 'persistent_cache', 'stockanalysis', 'unknown'}
NUMBER_OF_HOLDINGS_CACHE_FRESH_DAYS = 60
NUMBER_OF_HOLDINGS_CACHE_GRACE_DAYS = 120

YAHOO_TICKER_ALIASES = {
    'BRKB': 'BRK-B',
    'BRK.B': 'BRK-B',
}

BENCHMARK_PROXY_BY_TICKER = {
    'AVDV': 'VSS',
    'AVEM': 'IEMG',
    'AVXC': 'IEMG',
    'BBJP': 'EWJ',
    'BND': 'AGG',
    'BUG': 'CIBR',
    'BUI': 'XLU',
    'COLO': 'GXG',
    'EMBX': 'EMB',
    'EMXC': 'IEMG',
    'FLLA': 'ILF',
    'FNDE': 'VWO',
    'FRDM': 'IEMG',
    'GLD': 'IAU',
    'IBB': 'XBI',
    'IEF': 'VGIT',
    'IHAK': 'CIBR',
    'INCM': 'AGG',
    'OIH': 'IEZ',
    'PPH': 'XPH',
    'SCHD': 'VIG',
    'SGOV': 'BIL',
    'URA': 'NLR',
    'VCIT': 'IGIB',
    'VCSH': 'IGSB',
    'VEGI': 'MOO',
    'VEU': 'VXUS',
    'VGIT': 'IEF',
    'VOO': 'SPY',
    'VPU': 'XLU',
    'VTI': 'ITOT',
    'VWO': 'IEMG',
}

# Canonical primary tracking-index identities. These are deliberately separate
# from BENCHMARK_PROXY_BY_TICKER: an investable proxy is not the index itself.
PRIMARY_BENCHMARK_CANONICAL_BY_TICKER = {
    'AVDV': 'MSCI World ex-USA Small Cap Index',
    'AVEM': 'MSCI Emerging Markets Investable Market Index',
    'AVXC': 'MSCI Emerging Markets ex China IMI Index',
    'BBJP': 'Morningstar Japan Target Market Exposure Index',
    'BUG': 'Indxx Cybersecurity Index',
    'EMXC': 'MSCI Emerging Markets ex China Index',
    'FLLA': 'FTSE Latin America RIC Capped Index',
    'FRDM': 'Life + Liberty Freedom 100 Emerging Markets Index',
    'SCHD': 'Dow Jones U.S. Dividend 100 Index',
    'SGOV': 'ICE 0-3 Month US Treasury Securities Index',
    'VTI': 'CRSP US Total Market Index',
    'VOO': 'S&P 500 Index',
}
PRIMARY_BENCHMARK_SCHEMA_VERSION = 2
BENCHMARK_PROXY_EXACTNESS_BY_TICKER = {
    # These ETFs are comparison instruments, not the named primary indexes.
    'AVDV': 'non_exact',
    'AVEM': 'non_exact',
    'AVXC': 'non_exact',
    'BBJP': 'non_exact',
    'BUG': 'non_exact',
    'EMXC': 'non_exact',
    'FLLA': 'non_exact',
    'FRDM': 'non_exact',
    'SCHD': 'non_exact',
    'SGOV': 'non_exact',
    'VTI': 'non_exact',
    'VOO': 'non_exact',
}

BENCHMARK_PROXY_BY_LABEL = {
    'Bloomberg US Aggregate - Float Adjusted': 'AGG',
    'Bloomberg US Aggregate Credit - Corporate (5-10 Y)': 'IGIB',
    'Bloomberg US Corporate (1-5 Y)': 'IGSB',
    'Bloomberg US Treasury (3-10 Y)': 'IEF',
    'CRSP US Total Market': 'ITOT',
    'FTSE All-World x US': 'VXUS',
    'FTSE Custom Emerging Markets All Cap China A Inclusion Net Tax (US RIC) Index': 'IEMG',
    'FTSE Latin America RIC Capped Index': 'ILF',
    'ICE BofA US Treasury (7-10 Y)': 'VGIT',
    'Indxx Cybersecurity Index': 'CIBR',
    'Life + Liberty Freedom 100 Emerging Markets Index': 'IEMG',
    'LBMA Gold Price': 'IAU',
    'Morningstar Japan Target Market Exposure Index': 'EWJ',
    'MSCI ACWI Select Agriculture Producers IMI': 'MOO',
    'MSCI All Colombia Select 25/50': 'GXG',
    'MSCI Emerging Markets ex China': 'IEMG',
    'MSCI US IMI 25/50 Utilities': 'XLU',
    'MVIS US Listed Oil Services 25': 'IEZ',
    'MVIS US Listed Pharmaceutical 25': 'XPH',
    'NYSE Biotechnology': 'XBI',
    'NYSE FactSet Global Cyber Security Index': 'CIBR',
    'RAFI Fundamental High Liquidity Emerging Markets Index': 'VWO',
    'S&P 500': 'SPY',
    'Solactive Global Uranium & Nuclear Components Index': 'NLR',
}

RELATIVE_RETURN_LOOKBACK_YEARS = 5
RELATIVE_RETURN_MIN_YEARS = 1
TRAILING_RETURN_MIN_YEARS = 0.75
RISK_FREE_FRED_SERIES_ID = 'TB3MS'
PORTFOLIO_ROE_MIN_COVERAGE_PCT = 60.0
PORTFOLIO_PE_MIN_COVERAGE_PCT = 40.0

STOCKANALYSIS_TICKER_ALIASES = {
    'BRKB': 'BRK.B',
}

FINVIZ_TICKER_ALIASES = {
    'BRKB': 'BRK-B',
    'BRK.B': 'BRK-B',
}

VALIDATED_EQUITY_METRICS = (
    'Latest Stock Price',
    'EPS (Forward)',
    'Price-to-Earnings (Trailing)',
    'Price-to-Earnings (Forward)',
    'PEG Ratio',
    'Dividend Yield (%)',
)
EDGAR_PRIMARY_METRICS = (
    'Revenue (TTM, USD Billions)',
    'Gross Margin (%)',
    'EPS (Trailing)',
    'Free Cash Flow (TTM, USD Billions)',
    'Debt-to-Equity Ratio',
    'Return on Equity (%)',
)
EDGAR_FINVIZ_VALIDATION_METRICS = {
    'Revenue (TTM, USD Billions)',
    'Gross Margin (%)',
    'EPS (Trailing)',
    'Debt-to-Equity Ratio',
    'Return on Equity (%)',
}
YAHOO_FINVIZ_EDGAR_METRICS = {
    'Revenue Growth (YoY %)',
    'Operating Margin (%)',
    'Net Margin (%)',
}
YAHOO_FINVIZ_FINNHUB_METRICS = {
    'Sector / Industry',
    'Price-to-Earnings (Forward)',
    'EPS (Forward)',
    'PEG Ratio',
    'Consensus Analyst Rating',
}
YAHOO_FINVIZ_ALPHA_METRICS = {
    'Market Cap (USD Billions)',
    'Price-to-Earnings (Trailing)',
    'Price-to-Sales (TTM)',
    'Price-to-Book',
    'EV/EBITDA',
    'Free Cash Flow Yield (%)',
    'Free Cash Flow Growth (YoY %)',
    'Dividend Yield (%)',
    'Dividend Payout Ratio (%)',
    '52-Week High',
    '52-Week Low',
}
YAHOO_FINVIZ_NO_TERTIARY_METRICS = {
    'Analyst Upgrades (Last 7 Calendar Days)',
    'Analyst Downgrades (Last 7 Calendar Days)',
    'Analyst Upgrades (Last 30 Days)',
    'Analyst Downgrades (Last 30 Days)',
}
VALIDATION_DIFF_THRESHOLD = 0.15
SOURCE_INCONSISTENT_COMMENT = 'sources inconsistent'

# Metrics allowed for Individual Equities
EQUITY_METRICS = {
    'Sector / Industry',
    'Market Cap (USD Billions)',
    'Latest Stock Price',
    'Price-to-Earnings (Trailing)',
    'Price-to-Earnings (Forward)',
    'Price-to-Sales (TTM)',
    'Price-to-Book',
    'EV/EBITDA',
    'Revenue (TTM, USD Billions)',
    'Revenue Growth (YoY %)',
    'Gross Margin (%)',
    'Operating Margin (%)',
    'Net Margin (%)',
    'EPS (Trailing)',
    'EPS (Forward)',
    'Free Cash Flow (TTM, USD Billions)',
    'Free Cash Flow Yield (%)',
    'Free Cash Flow Growth (YoY %)',
    'PEG Ratio',
    'Debt-to-Equity Ratio',
    'Return on Equity (%)',
    'Dividend Yield (%)',
    'Dividend Payout Ratio (%)',
    'YTD Total Return (%)',
    'Trailing 1-Year Total Return (%)',
    'Last Calendar Year Total Return (%)',
    'Last 2 Calendar Years Annualized Total Return (%)',
    'Last 3 Calendar Years Annualized Total Return (%)',
    'Last 5 Calendar Years Annualized Total Return (%)',
    'Analyst Upgrades (Last 7 Calendar Days)',
    'Analyst Downgrades (Last 7 Calendar Days)',
    'Analyst Upgrades (Last 30 Days)',
    'Analyst Downgrades (Last 30 Days)',
    'Consensus Analyst Rating',
    '52-Week High',
    '52-Week Low',
}

EQUITY_METRIC_ORDER = [
    'Sector / Industry',
    'Market Cap (USD Billions)',
    'YTD Total Return (%)',
    'Trailing 1-Year Total Return (%)',
    'Last Calendar Year Total Return (%)',
    'Last 2 Calendar Years Annualized Total Return (%)',
    'Last 3 Calendar Years Annualized Total Return (%)',
    'Last 5 Calendar Years Annualized Total Return (%)',
    'Revenue (TTM, USD Billions)',
    'Revenue Growth (YoY %)',
    'Gross Margin (%)',
    'Operating Margin (%)',
    'Net Margin (%)',
    'EPS (Trailing)',
    'EPS (Forward)',
    'Price-to-Earnings (Trailing)',
    'Price-to-Earnings (Forward)',
    'PEG Ratio',
    'Dividend Yield (%)',
    'Dividend Payout Ratio (%)',
    'Consensus Analyst Rating',
    'Analyst Upgrades (Last 30 Days)',
    'Analyst Upgrades (Last 7 Calendar Days)',
    'Analyst Downgrades (Last 30 Days)',
    'Analyst Downgrades (Last 7 Calendar Days)',
    'Latest Stock Price',
    '52-Week High',
    '52-Week Low',
]

FUNDS_SUMMARY_CORE_ROWS = [
    'Fund Name',
    'Category',
    'Segment',
    'Net Expense Ratio (%)',
    'Assets Under Management (USD Billions)',
    'YTD Total Return (%)',
    '1-Year Total Return (%)',
    '2-Year Annualized Total Return (%)',
    '3-Year Annualized Total Return (%)',
    '5-Year Annualized Total Return (%)',
    '10-Year Annualized Total Return (%)',
    'Distribution Yield (%)',
    'SEC Yield (%)',
    '12-Month Yield (%)',
    'Tracking Difference vs Benchmark (1-Year, %)',
    'Primary Benchmark',
    'Benchmark Ticker',
    'Number of Holdings',
    'Top 10 Holdings (% of Net Assets)',
    'Sharpe Ratio',
    'Sortino Ratio',
    'Max Drawdown (%)',
    'Portfolio-Weighted P/E Ratio (Trailing)',
    'Portfolio Return on Equity (%)',
]

FUNDS_SUMMARY_TRAILING_ROWS = [
    'Distribution Frequency',
    'Geographic Exposure',
    'Sector Concentration',
    'Inception Date',
]

FUNDS_SUMMARY_ETF_ONLY_ROWS = [
    'Average Daily Volume (30-Day, k\'s)',
]

FUNDS_SUMMARY_PRICE_ROWS = [
    'Latest Price',
    '52-Week High',
    '52-Week Low',
]

FUNDS_SUMMARY_BOND_ROWS = [
    'Effective Duration',
    'Average Maturity',
    'Yield to Maturity (%)',
    'Credit Quality Mix',
]

FUND_EVERGREEN_METRICS = [
    'Fund Name',
    'Category',
    'Segment',
    'Net Expense Ratio (%)',
    'Inception Date',
    'Primary Benchmark',
    'Benchmark Ticker',
    'Number of Holdings',
]

TEXT_METRICS = {
    'Sector / Industry',
    'Inception Date',
    'Consensus Analyst Rating',
    'Fund Name',
    'Category',
    'Segment',
    'Primary Benchmark',
    'Benchmark Ticker',
    'Sector Concentration',
    'Geographic Exposure',
    'Market-Cap Breakdown',
    'Credit Quality Mix',
}

PERCENT_METRICS = {
    'Revenue Growth (YoY %)', 'Gross Margin (%)', 'Operating Margin (%)', 'Net Margin (%)',
    'Free Cash Flow Growth (YoY %)', 'Return on Equity (%)', 'Dividend Yield (%)',
    'Dividend Payout Ratio (%)', 'Free Cash Flow Yield (%)', 'Distribution Yield (%)',
    'SEC Yield (%)', '12-Month Yield (%)', 'YTD Total Return (%)', '1-Year Total Return (%)',
    'Trailing 1-Year Total Return (%)', 'Last Calendar Year Total Return (%)',
    'Last 2 Calendar Years Annualized Total Return (%)', 'Last 3 Calendar Years Annualized Total Return (%)',
    'Last 5 Calendar Years Annualized Total Return (%)',
    '2-Year Annualized Total Return (%)', '3-Year Annualized Total Return (%)', '5-Year Annualized Total Return (%)',
    '10-Year Annualized Total Return (%)', 'Relative Return vs Benchmark (%)',
    'Standard Deviation (5-Year, %)', 'Max Drawdown (%)',
    'Tracking Difference vs Benchmark (1-Year, %)',
    'Top 10 Holdings (% of Net Assets)', 'Yield to Maturity (%)',
}

TWO_DECIMAL_PERCENT_METRICS = {
    'Net Expense Ratio (%)',
    'Gross Expense Ratio (%)',
    'Bid-Ask Spread (30-Day, %)',
}

CURRENCY_METRICS = {
    'EPS (Trailing)',
    'EPS (Forward)',
    '52-Week High',
    '52-Week Low',
}

CURRENCY_WHOLE_METRICS = {
    'Market Cap (USD Billions)',
    'Revenue (TTM, USD Billions)',
    'Free Cash Flow (TTM, USD Billions)',
}

ONE_DECIMAL_NUMBER_METRICS = {
    'Assets Under Management (USD Billions)',
    'Price-to-Earnings (Trailing)',
    'Price-to-Earnings (Forward)',
    'PEG Ratio',
    'Portfolio-Weighted P/E Ratio (Trailing)',
    'Sharpe Ratio',
    'Sortino Ratio',
}

WHOLE_NUMBER_METRICS = set()

NOT_MEANINGFUL_VALUE = 'N/M'
VALUATION_METRICS = {
    'Price-to-Earnings (Trailing)',
    'Price-to-Earnings (Forward)',
    'PEG Ratio',
}

WHOLE_NUMBER_PERCENT_METRICS = {
    'Max Drawdown (%)',
    'Portfolio Return on Equity (%)',
}

CONDITIONAL_METRIC_RULES = {
    'Revenue Growth (YoY %)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    'EPS (Trailing)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    'EPS (Forward)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    'Price-to-Earnings (Trailing)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='F8696B'
    ),
    'Price-to-Earnings (Forward)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='F8696B'
    ),
    'PEG Ratio': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='F8696B'
    ),
    '1-Year Total Return (%)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    '2-Year Annualized Total Return (%)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    'YTD Total Return (%)': ColorScaleRule(
        start_type='min', start_color='F8696B', mid_type='num', mid_value=0, mid_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    'Last Calendar Year Total Return (%)': ColorScaleRule(
        start_type='min', start_color='F8696B', mid_type='num', mid_value=0, mid_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    '3-Year Annualized Total Return (%)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    '5-Year Annualized Total Return (%)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    'Relative Return vs Benchmark (%)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    '12-Month Yield (%)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    'Net Expense Ratio (%)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='F8696B'
    ),
    'Assets Under Management (USD Billions)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='5B9BD5'
    ),
    'Distribution Yield (%)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'
    ),
    'Sharpe Ratio': ColorScaleRule(
        start_type='min', start_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
    'Sortino Ratio': ColorScaleRule(
        start_type='min', start_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
    'Max Drawdown (%)': ColorScaleRule(
        start_type='min', start_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
    'Tracking Difference vs Benchmark (1-Year, %)': ColorScaleRule(
        start_type='min', start_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
    'Portfolio-Weighted P/E Ratio (Trailing)': ColorScaleRule(
        start_type='min', start_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
}

FUNDS_CONDITIONAL_METRIC_RULES = {
    '1-Year Total Return (%)': ColorScaleRule(
        start_type='min', start_color='FFF2F2', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='63BE7B'
    ),
    '2-Year Annualized Total Return (%)': ColorScaleRule(
        start_type='min', start_color='FFF2F2', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='63BE7B'
    ),
    'YTD Total Return (%)': ColorScaleRule(
        start_type='min', start_color='FFF2F2', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='63BE7B'
    ),
    '3-Year Annualized Total Return (%)': ColorScaleRule(
        start_type='min', start_color='FFF2F2', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='63BE7B'
    ),
    '5-Year Annualized Total Return (%)': ColorScaleRule(
        start_type='min', start_color='FFF2F2', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='63BE7B'
    ),
    'Relative Return vs Benchmark (%)': ColorScaleRule(
        start_type='min', start_color='FFF2F2', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='63BE7B'
    ),
    '12-Month Yield (%)': ColorScaleRule(
        start_type='min', start_color='FFF2F2', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='63BE7B'
    ),
    'Net Expense Ratio (%)': ColorScaleRule(
        start_type='min', start_color='FFFFFF', mid_type='percentile', mid_value=50, mid_color='F2F7FF', end_type='max', end_color='5B9BD5'
    ),
    'Assets Under Management (USD Billions)': ColorScaleRule(
        start_type='min', start_color='F2F7FF', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='5B9BD5'
    ),
    'Distribution Yield (%)': ColorScaleRule(
        start_type='min', start_color='FFF2F2', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='63BE7B'
    ),
    'Sharpe Ratio': ColorScaleRule(
        start_type='min', start_color='FFF8E8', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
    'Sortino Ratio': ColorScaleRule(
        start_type='min', start_color='FFF8E8', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
    'Max Drawdown (%)': ColorScaleRule(
        start_type='min', start_color='FFF8E8', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
    'Tracking Difference vs Benchmark (1-Year, %)': ColorScaleRule(
        start_type='min', start_color='FFF8E8', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
    'Portfolio-Weighted P/E Ratio (Trailing)': ColorScaleRule(
        start_type='min', start_color='FFF8E8', mid_type='percentile', mid_value=50, mid_color='FFFDF9', end_type='max', end_color='F2E6A7'
    ),
}

SOURCE_LOGIC_COLUMN = 'Source Logic'
SOURCE_LOGIC_COL_WIDTH = 28

EQUITY_SOURCE_LOGIC = {
    'Sector / Industry': 'Primary: Yahoo summary profile. Calc: direct sector and industry fields. Secondary: Finviz sector/industry. Tertiary validation: Finnhub profile when configured.',
    'Market Cap (USD Billions)': 'Primary: Yahoo live price plus shares outstanding / market cap fields. Calc: price × shares / 1B when available, else Yahoo market cap / 1B. Secondary: Finviz market cap. Tertiary validation: Alpha Vantage overview when configured.',
    'Revenue (TTM, USD Billions)': 'Primary: SEC EDGAR/XBRL revenue facts. Calc: latest TTM from four quarters when available, else latest annual, then divide by 1B. Secondary: Yahoo total revenue. Tertiary validation: Finviz Sales when available.',
    'Revenue Growth (YoY %)': 'Primary: Yahoo revenueGrowth. Calc: vendor-reported year-over-year revenue growth. Secondary: Finviz Sales Q/Q proxy when available. Tertiary validation: SEC EDGAR/XBRL revenue-based growth derivation.',
    'Gross Margin (%)': 'Primary: SEC EDGAR/XBRL revenue plus gross profit facts. Calc: gross profit / revenue. Secondary: Yahoo grossMargins. Tertiary validation: Finviz Gross Margin when available.',
    'Operating Margin (%)': 'Primary: Yahoo operatingMargins. Calc: vendor-reported operating margin. Secondary: Finviz Oper. Margin when available. Tertiary validation: SEC EDGAR/XBRL operating income divided by revenue.',
    'Net Margin (%)': 'Primary: Yahoo profitMargins. Calc: vendor-reported net margin. Secondary: Finviz Profit Margin when available. Tertiary validation: SEC EDGAR/XBRL net income divided by revenue.',
    'EPS (Trailing)': 'Primary: SEC EDGAR/XBRL diluted EPS facts. Calc: latest TTM from four quarters when available, else latest annual. Secondary: Yahoo trailing/current EPS. Tertiary validation: Finviz EPS (ttm) when available.',
    'EPS (Forward)': 'Primary: Yahoo forward EPS estimate. Secondary: Finviz-derived forward EPS from price and forward P/E. Tertiary validation: Finnhub annual EPS estimate when configured.',
    'Price-to-Earnings (Trailing)': 'Primary: Yahoo quote/valuation fields. Secondary: Finviz P/E. Tertiary validation: Alpha Vantage overview when configured.',
    'Price-to-Earnings (Forward)': 'Primary: Yahoo forward P/E. Secondary: Finviz forward P/E. Tertiary validation: Finnhub-derived forward P/E from price and EPS estimate when configured.',
    'PEG Ratio': 'Primary: Finnhub-derived forward P/E divided by annual EPS-estimate growth when configured; secondary Yahoo PEG ratio; tertiary Finviz PEG ratio. Negative or zero valuation inputs are reported as N/M; missing source data remains blank.',
    'Dividend Yield (%)': 'Primary: Yahoo dividend yield. Secondary: Finviz dividend yield. Tertiary validation: Alpha Vantage overview when configured.',
    'Dividend Payout Ratio (%)': 'Primary: Yahoo payoutRatio. Calc: decimal converted to percent display. Secondary: Finviz payout ratio. Tertiary validation: Alpha Vantage overview when configured.',
    'YTD Total Return (%)': 'Primary: Yahoo daily adjusted close. Calc: latest adjusted close versus the last trading day before Jan 1 of the current year. Fallback: Alpha Vantage daily adjusted close when configured.',
    'Trailing 1-Year Total Return (%)': 'Primary: Yahoo daily adjusted close. Calc: latest adjusted close versus the trading day on or before the same calendar date one year earlier. Fallback: Alpha Vantage daily adjusted close when configured.',
    'Last Calendar Year Total Return (%)': 'Primary: Yahoo daily adjusted close. Calc: most recent completed calendar year using last trading day before Jan 1 through last trading day on/before Dec 31. Fallback: Alpha Vantage daily adjusted close when configured.',
    'Last 2 Calendar Years Annualized Total Return (%)': 'Primary: Yahoo daily adjusted close. Calc: CAGR over the last two completed calendar years. Fallback: Alpha Vantage daily adjusted close when configured.',
    'Last 3 Calendar Years Annualized Total Return (%)': 'Primary: Yahoo daily adjusted close. Calc: CAGR over the last three completed calendar years. Fallback: Alpha Vantage daily adjusted close when configured.',
    'Last 5 Calendar Years Annualized Total Return (%)': 'Primary: Yahoo daily adjusted close. Calc: CAGR over the last five completed calendar years. Fallback: Alpha Vantage daily adjusted close when configured.',
    'Price-to-Sales (TTM)': 'Primary: Yahoo price-to-sales. Secondary: Finviz P/S. Tertiary validation: Alpha Vantage overview when configured.',
    'Price-to-Book': 'Primary: Yahoo price-to-book. Secondary: Finviz P/B. Tertiary validation: Alpha Vantage overview when configured.',
    'EV/EBITDA': 'Primary: Yahoo enterprise-to-EBITDA. Secondary: Finviz EV/EBITDA when available. Tertiary validation: Alpha Vantage overview when configured.',
    'Free Cash Flow (TTM, USD Billions)': 'Primary: SEC EDGAR/XBRL cash-from-operations minus capex facts. Calc: latest TTM/annual free cash flow divided by 1B. Secondary: Yahoo free cash flow. Tertiary validation: none.',
    'Free Cash Flow Yield (%)': 'Primary: Yahoo free cash flow plus computed market cap. Calc: FCF / market cap. Secondary: Finviz-derived FCF yield from P/FCF when available. Tertiary validation: Alpha Vantage cash-flow plus market-cap data when configured.',
    'Free Cash Flow Growth (YoY %)': 'Primary: Yahoo free cash flow trends when available. Calc: current free cash flow versus prior-year comparable period when derivable, else blank. Secondary: Finviz unavailable. Tertiary validation: Alpha Vantage cash-flow history when configured.',
    'Debt-to-Equity Ratio': 'Primary: SEC EDGAR/XBRL debt and equity facts. Calc: latest total debt divided by latest equity. Secondary: Yahoo debtToEquity. Tertiary validation: Finviz Debt/Eq when available.',
    'Return on Equity (%)': 'Primary: SEC EDGAR/XBRL net income plus equity facts. Calc: latest TTM/annual net income divided by average equity when available. Secondary: Yahoo returnOnEquity. Tertiary validation: Finviz ROE when available.',
    'Analyst Upgrades (Last 7 Calendar Days)': 'Primary: Yahoo upgrade/downgrade history. Calc: count upgrades in trailing 7 calendar days. Secondary: Finviz unavailable. Tertiary validation: none.',
    'Analyst Downgrades (Last 7 Calendar Days)': 'Primary: Yahoo upgrade/downgrade history. Calc: count downgrades in trailing 7 calendar days. Secondary: Finviz unavailable. Tertiary validation: none.',
    'Analyst Upgrades (Last 30 Days)': 'Primary: Yahoo upgrade/downgrade history. Calc: count upgrades in trailing 30 days. Secondary: Finviz unavailable. Tertiary validation: none.',
    'Analyst Downgrades (Last 30 Days)': 'Primary: Yahoo upgrade/downgrade history. Calc: count downgrades in trailing 30 days. Secondary: Finviz unavailable. Tertiary validation: none.',
    'Consensus Analyst Rating': 'Primary: Yahoo recommendation key. Calc: formatted text label. Secondary: Finviz recommendation score mapped to text. Tertiary validation: Finnhub recommendation trend when configured.',
    'Latest Stock Price': 'Primary: Yahoo regular-session price/previous close. Fallback: post-market or pre-market quote only when no regular-session value is available. Secondary: Finviz price. Final fallback: Stock Analysis price field.',
    '52-Week High': 'Primary: Yahoo 52-week high. Secondary: Finviz-derived 52-week high from price and percent-off-high. Tertiary validation: Alpha Vantage overview when configured.',
    '52-Week Low': 'Primary: Yahoo 52-week low. Secondary: Finviz-derived 52-week low from price and percent-off-low. Tertiary validation: Alpha Vantage overview when configured.',
}

FUNDS_SOURCE_LOGIC = {
    'Fund Name': 'Primary: evergreen fund-metric cache when populated; source lookups are used only when the cached value is missing. Fallback: Yahoo fund long/short name fields, then Stock Analysis overview title, then ticker.',
    'Category': 'Primary: evergreen fund-metric cache when populated; source lookups are used only when the cached value is missing. Fallback: Stock Analysis category for ETFs/funds; for CEFs, CEFConnect category is primary. Official issuer page/factsheet may fill gaps when cache is missing. Secondary fallback: Yahoo fund category when exposed. Final fallback: Morningstar category text when available.',
    'Segment': 'Primary: evergreen fund-metric cache when populated; source lookups are used only when the cached value is missing. Fallback: Stock Analysis segment/region label for ETFs/funds; for CEFs, CEFConnect segment split or geographic/focus label is primary. Official issuer page/factsheet may fill gaps when cache is missing. Final fallback: Yahoo segment/focus label when exposed.',
    'Primary Benchmark': 'Primary: evergreen fund-metric cache when populated; source lookups are used only when the cached value is missing. Fallback: official issuer page/factsheet benchmark or underlying-index text, then Yahoo benchmark/index field, Morningstar benchmark/category-index text, then Stock Analysis index tracked field.',
    'Net Expense Ratio (%)': 'Primary: evergreen fund-metric cache only when it is no older than 60 days and includes source/date provenance. Fallback: official issuer page/factsheet expense-ratio field, then Yahoo annual report expense ratio when exposed. For CEFs, CEFConnect expense ratio is used as an earlier fallback. Final fallback: Morningstar expense-ratio text when available; Barchart management fees are not treated as net expense ratios.',
    'Assets Under Management (USD Billions)': 'Primary: Yahoo total assets. Calc: reported total assets / 1B, preserving source precision to one decimal in workbook display. Secondary: CEFConnect total common assets / exposure. Tertiary fallback: Barchart or Stock Analysis assets.',
    'Latest Price': 'Primary: Yahoo regular-session price/previous close. Fallback: post-market or pre-market quote only when no regular-session value is available. Secondary: Stock Analysis price field. CEF fallback: CEFConnect market price or NAV when available.',
    '52-Week High': 'Primary: Yahoo 52-week high. Secondary: Stock Analysis 52-week range. Fallback: maximum Yahoo adjusted close over the latest 252 trading observations.',
    '52-Week Low': 'Primary: Yahoo 52-week low. Secondary: Stock Analysis 52-week range. Fallback: minimum Yahoo adjusted close over the latest 252 trading observations.',
    'Number of Holdings': 'Primary: evergreen fund-metric cache when populated and no older than 60 days; if older than 60 days, source lookups refresh it, with cached value retained as a fallback through 120 days when no source returns a value. Source fallback: official issuer holdings/factsheet holdings-count field, then Yahoo direct holdings-count field for ETFs or CEFConnect for CEF-like funds, then ETF Database ETF page, then Morningstar holdings-count text when available. Fallback: blank.',
    'Inception Date': 'Primary: evergreen fund-metric cache when populated; source lookups are used only when the cached value is missing. Fallback: official issuer page/factsheet inception date, then Yahoo fund inception date when exposed. For CEFs, CEFConnect inception date is used as an earlier fallback. Fallback: blank.',
    'Distribution Frequency': 'Primary: CEFConnect distribution frequency. Calc: direct text field. Secondary fallback: Stock Analysis payout frequency field when exposed. Fallback: blank.',
    'Distribution Yield (%)': 'Primary: official issuer fund page/factsheet distribution-yield labels when a current visible labeled value is present. Calc: parsed published distribution yield/rate percent from nearby label/value text, not buried stale blobs. If no explicit distribution-yield label is present but a current visible 12-month trailing yield is published, that may fill the ETF row. Secondary: CEFConnect distribution rate. Tertiary fallback: Barchart yield.',
    'SEC Yield (%)': 'Primary: official issuer fund page/factsheet labels (SEC yield and 30-day SEC yield variants) when a current visible labeled value is present. Calc: parsed published SEC yield percent from nearby label/value text. Fallback: blank when no official published value is available.',
    '12-Month Yield (%)': 'Primary: official issuer fund page/factsheet 12-month yield labels when a current visible labeled value is present. Calc: parsed published trailing 12-month yield/rate percent from nearby label/value text. Secondary: CEFConnect annualized distribution rate on NAV. Tertiary fallback: Barchart yield.',
    'YTD Total Return (%)': 'Primary: official issuer performance for ETFs only when a current visible YTD total-return figure is present on the issuer page/factsheet. Calc: parsed visible year-to-date total return label/value pair, not buried month-end or quarter-end JSON. Secondary: Yahoo adjusted close history using the last close before calendar-year start. Tertiary fallback: Barchart performance page.',
    '1-Year Total Return (%)': 'Primary: official issuer performance for ETFs when a current visible 1-year market-price total-return figure is published. Calc: parsed visible labeled 1-year value from issuer performance tables. Secondary: Yahoo adjusted close history trailing 1-year total return. For CEFs, CEFConnect 12-month NAV return is used as an earlier fallback. Tertiary fallback: Barchart 52-week/1-year return.',
    '2-Year Annualized Total Return (%)': 'Primary: official issuer performance for ETFs when a current visible 2-year market-price total-return figure is published. Calc: parsed visible labeled 2-year annualized value from issuer performance tables. Secondary: Yahoo adjusted close history annualized over the trailing 2-year window. Tertiary fallback: blank when no reliable value is available.',
    '3-Year Annualized Total Return (%)': 'Primary: official issuer performance for ETFs when a current visible 3-year market-price total-return figure is published. Calc: parsed visible labeled 3-year annualized value from issuer performance tables. Secondary: Yahoo adjusted close history annualized over the trailing 3-year window. Tertiary fallback: Barchart 3-year total return annualized.',
    '5-Year Annualized Total Return (%)': 'Primary: Yahoo adjusted close history. Calc: trailing 5-year annualized total return. Secondary fallback: Barchart 5-year total return annualized.',
    '10-Year Annualized Total Return (%)': 'Primary: Yahoo adjusted close history. Calc: trailing 10-year annualized total return. Secondary fallback: Barchart 10-year total return annualized.',
    'Relative Return vs Benchmark (%)': 'Primary: Yahoo adjusted close history for fund plus benchmark proxy. Calc: 5-year annualized return differential on overlapping history. Fallback: blank when benchmark proxy is unavailable.',
    'Sharpe Ratio': 'Primary: Yahoo adjusted close history plus FRED 3-month Treasury bill series. Calc: annualized Sharpe ratio from 5-year monthly excess returns. Fallback: blank when history is unavailable.',
    'Sortino Ratio': 'Primary: Yahoo adjusted close history plus FRED 3-month Treasury bill series. Calc: annualized Sortino ratio from 5-year monthly excess returns and downside deviation. Fallback: blank when history is unavailable.',
    'Max Drawdown (%)': 'Primary: Yahoo adjusted close history. Calc: worst peak-to-trough drawdown over the 5-year price history window. Fallback: blank when history is unavailable.',
    'Tracking Difference vs Benchmark (1-Year, %)': 'Primary: Yahoo adjusted close history for fund plus benchmark proxy. Calc: trailing 1-year total return differential on overlapping history. Fallback: blank when benchmark proxy is unavailable.',
    'Benchmark Ticker': 'Primary: evergreen fund-metric cache when populated. Otherwise: benchmark proxy mapping table keyed by fund ticker or benchmark label. Calc: resolved Yahoo proxy ticker used for benchmark-relative calculations. Fallback: blank when no proxy mapping is available.',
    'Top 10 Holdings (% of Net Assets)': 'Primary: Yahoo topHoldings list. Calc: sum top 10 holding weights. Secondary: Stock Analysis holdings table. Tertiary fallback: CEFConnect holdings.',
    'Sector Concentration': 'Primary: Yahoo sector weightings. Calc: top sector weights joined as text. Secondary: CEFConnect sector table. Fallback: blank.',
    'Geographic Exposure': 'Primary: official issuer geography table/chart or official document region/country allocation when published. Calc: descriptive regional/country summary using top reported official geography labels or clear official region focus. For CEFs, CEFConnect country data is the next fallback. Secondary: Yahoo region/country exposure fields when exposed. Last-resort: clearly defensible holdings-country inference only when official geography is unavailable. Fallback: blank.',
    'Portfolio-Weighted P/E Ratio (Trailing)': f'Primary: official issuer fund page/factsheet portfolio valuation labels when available. Secondary: holdings-weighted estimate using Yahoo constituent trailing P/E values with covered-weight normalization; requires at least {PORTFOLIO_PE_MIN_COVERAGE_PCT:.0f}% covered holding weight. Fallback: blank for bond/non-equity funds or insufficient coverage.',
    'Portfolio Return on Equity (%)': f'Primary: Stock Analysis holdings + Stock Analysis constituent Return on Equity (ROE). Calc: holdings-weighted estimate using full holdings when available, else top holdings; requires at least {PORTFOLIO_ROE_MIN_COVERAGE_PCT:.0f}% covered holding weight and uses covered-weight normalization. Fallback: blank for bond/non-equity funds or insufficient coverage.',
    'Average Daily Volume (30-Day, k\'s)': 'Primary: Yahoo daily volume history. Calc: mean of the most recent 30 trading days divided by 1,000 and rounded. Secondary: CEFConnect average daily volume shares. Tertiary fallback: Stock Analysis volume.',
    'Effective Duration': 'Primary: official issuer fund page/factsheet. Calc: parsed published effective duration for bond/bond-heavy funds only. Fallback: blank.',
    'Average Maturity': 'Primary: official issuer fund page/factsheet. Calc: parsed published average maturity for bond/bond-heavy funds only. Fallback: blank.',
    'Yield to Maturity (%)': 'Primary: official issuer fund page/factsheet. Calc: parsed published yield to maturity for bond/bond-heavy funds only. Fallback: blank.',
    'Credit Quality Mix': 'Primary: official issuer fund page/factsheet credit-quality table/text. Calc: normalized rating mix summary for bond/bond-heavy funds only. Fallback: blank.',
}


def fetch_html(url):
    return ticker_sources.fetch_html(url, http_get_func=http_get)


def load_classification_cache():
    if not os.path.exists(CLASSIFICATION_CACHE_PATH):
        return {}
    with open(CLASSIFICATION_CACHE_PATH, 'r', encoding='utf-8') as fh:
        return json.load(fh)


def load_tickers_from_file(path):
    """Load ticker symbols from a plain text file (one per line), normalized to uppercase."""
    if not os.path.exists(path):
        return []
    with open(path, 'r', encoding='utf-8') as fh:
        return [line.strip().upper() for line in fh if line.strip()]


def _timed_stage(name, **metadata):
    if RUN_TIMING is None:
        return nullcontext()
    return RUN_TIMING.stage(name, **metadata)


def json_safe_metric_value(value):
    if is_missing_value(value):
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return float(value)
    return str(value)


def utc_now_iso():
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def parse_iso_datetime(value):
    if not value:
        return None
    try:
        return datetime.fromisoformat(str(value).replace('Z', '+00:00'))
    except Exception:
        return None


def is_cache_value_fresh(updated_at, max_age_days):
    if max_age_days is None:
        return True
    parsed = parse_iso_datetime(updated_at)
    if parsed is None:
        return False
    age_seconds = (datetime.now(timezone.utc) - parsed).total_seconds()
    return age_seconds <= (max_age_days * 86400)


def _source_stats(source_name):
    return SOURCE_CALL_STATS.setdefault(source_name, {
        'attempts': 0,
        'failures': 0,
        'http_network_failures': 0,
        'blocked_or_not_found': 0,
        'field_absent': 0,
        'metric_found': 0,
        'not_attempted_no_mapping': 0,
        'cache_hits': 0,
    })


def _singleflight_lock(namespace, key):
    """Return one process-local lock for a normalized request/cache key."""
    lock_key = (str(namespace), str(key).upper().strip())
    with SINGLEFLIGHT_LOCKS_GUARD:
        return SINGLEFLIGHT_LOCKS.setdefault(lock_key, threading.Lock())


def parallel_map_ordered(function, values, *, max_workers=CONSTITUENT_LOOKUP_MAX_WORKERS):
    """Run independent lookups with bounded workers and preserve input order."""
    items = list(values)
    if max_workers <= 1 or len(items) <= 1:
        return [function(item) for item in items]
    with ThreadPoolExecutor(max_workers=min(max_workers, len(items))) as executor:
        return list(executor.map(function, items))


def classify_source_exception(exc):
    response = getattr(exc, 'response', None)
    status_code = getattr(response, 'status_code', None)
    if status_code in (404, 410):
        return 'not_found'
    if status_code == 403:
        return 'blocked'
    if status_code == 429:
        return 'rate_limited'
    if status_code is not None and int(status_code) >= 500:
        return 'http_5xx'
    if isinstance(exc, requests.RequestException):
        return 'http_network_failures'
    return 'parser_failure'


def is_definitive_source_failure(outcome):
    """Return True only for failures safe to negative-cache for a long TTL."""
    return outcome in {'not_found', 'unsupported', 'no_mapping'}


def _source_retry_jitter_seconds(ticker, source_name):
    """Spread re-probes deterministically without making tests nondeterministic."""
    key = f'{text_or_empty(ticker).upper()}:{source_name}'.encode('utf-8')
    digest = hashlib.sha256(key).digest()
    return int.from_bytes(digest[:2], 'big') % (SOURCE_SKIP_LIST_JITTER_SECONDS + 1)


def source_retry_cooldown_seconds(ticker, source_name, outcome, consecutive_failures):
    """Return a bounded cooldown; transient errors back off, definitive ones expire slowly."""
    if is_definitive_source_failure(outcome):
        return SOURCE_SKIP_LIST_DEFINITIVE_COOLDOWN_SECONDS
    exponent = max(0, int(consecutive_failures or 1) - SOURCE_SKIP_LIST_FAIL_THRESHOLD)
    base = min(
        SOURCE_SKIP_LIST_TRANSIENT_COOLDOWN_SECONDS * (2 ** exponent),
        SOURCE_SKIP_LIST_TRANSIENT_MAX_COOLDOWN_SECONDS,
    )
    return int(base + _source_retry_jitter_seconds(ticker, source_name))


# --- Source skip-list (Tier 1 #1) ---------------------------------------------

SOURCE_SKIP_LIST = None
SOURCE_SKIP_LIST_DIRTY = False
SOURCE_SKIP_LIST_OVERRIDES = None


def _load_json_file(path, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, 'r', encoding='utf-8') as fh:
            return json.load(fh)
    except Exception:
        return default


def should_attempt_global_source(source_name):
    if source_name not in SOURCE_HEALTH_ELIGIBLE_SOURCES:
        return True
    if SOURCE_HEALTH.should_attempt(source_name):
        return True
    SOURCE_HEALTH.record_skip(source_name)
    record_source_skipped('', source_name)
    return False


def record_global_source_success(source_name):
    if source_name in SOURCE_HEALTH_ELIGIBLE_SOURCES:
        SOURCE_HEALTH.record_success(source_name)


def record_global_source_failure(source_name, outcome='http_network_failures'):
    if source_name in SOURCE_HEALTH_ELIGIBLE_SOURCES:
        SOURCE_HEALTH.record_failure(source_name, outcome)


def _json_safe_nested(value):
    """Convert nested parser results into JSON-safe cache values."""
    if value is None or value is pd.NA:
        return None
    if isinstance(value, dict):
        return {str(key): _json_safe_nested(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_json_safe_nested(item) for item in value]
    if isinstance(value, (str, int, float, bool)):
        return value
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    return str(value)


FUND_SOURCE_SNAPSHOT_FRESH_DAYS = {
    'Stock Analysis overview': 7,
    'Stock Analysis holdings': 7,
    'Barchart overview': 1,
    'Barchart performance': 1,
    'CEFConnect': 1,
    'Yahoo quoteSummary': 1,
}


def load_fund_source_snapshots():
    global FUND_SOURCE_SNAPSHOT_CACHE
    if FUND_SOURCE_SNAPSHOT_CACHE is None:
        raw = _load_json_file(FUND_SOURCE_SNAPSHOT_PATH, {})
        FUND_SOURCE_SNAPSHOT_CACHE = raw if isinstance(raw, dict) else {}
    return FUND_SOURCE_SNAPSHOT_CACHE


def get_fund_source_snapshot(ticker, source_name, *, allow_stale=False):
    entry = load_fund_source_snapshots().get(text_or_empty(ticker).upper().strip(), {})
    if not isinstance(entry, dict):
        return None
    snapshot = entry.get(source_name)
    if not isinstance(snapshot, dict):
        return None
    max_age_days = FUND_SOURCE_SNAPSHOT_FRESH_DAYS.get(source_name)
    fresh = is_cache_value_fresh(snapshot.get('updated_at'), max_age_days)
    if not fresh and not allow_stale:
        return None
    record_source_cache_hit(source_name)
    if not fresh:
        with SOURCE_CALL_STATS_LOCK:
            stats = _source_stats(source_name)
            stats['stale_cache_hits'] = stats.get('stale_cache_hits', 0) + 1
    return snapshot.get('value')


def update_fund_source_snapshot(ticker, source_name, value):
    global FUND_SOURCE_SNAPSHOT_DIRTY
    ticker_key = text_or_empty(ticker).upper().strip()
    if not ticker_key or value is None:
        return
    cache = load_fund_source_snapshots()
    ticker_entry = dict(cache.get(ticker_key, {}))
    new_snapshot = {
        'updated_at': utc_now_iso(),
        'value': _json_safe_nested(value),
    }
    if ticker_entry.get(source_name) != new_snapshot:
        ticker_entry[source_name] = new_snapshot
        cache[ticker_key] = ticker_entry
        FUND_SOURCE_SNAPSHOT_DIRTY = True


def save_fund_source_snapshots():
    global FUND_SOURCE_SNAPSHOT_DIRTY
    if not FUND_SOURCE_SNAPSHOT_DIRTY:
        return
    atomic_write_json(FUND_SOURCE_SNAPSHOT_PATH, dict(sorted(load_fund_source_snapshots().items())))
    FUND_SOURCE_SNAPSHOT_DIRTY = False


def load_official_source_snapshots():
    global OFFICIAL_SOURCE_SNAPSHOT_CACHE
    if OFFICIAL_SOURCE_SNAPSHOT_CACHE is None:
        raw = _load_json_file(OFFICIAL_SOURCE_SNAPSHOT_PATH, {})
        OFFICIAL_SOURCE_SNAPSHOT_CACHE = raw if isinstance(raw, dict) else {}
    return OFFICIAL_SOURCE_SNAPSHOT_CACHE


def get_official_source_snapshot(home_page_url, *, allow_stale=False):
    cache_key = text_or_empty(home_page_url).strip()
    entry = load_official_source_snapshots().get(cache_key)
    if not isinstance(entry, dict):
        return None
    parsed = parse_iso_datetime(entry.get('updated_at'))
    if parsed is None:
        return None
    age_days = (datetime.now(timezone.utc) - parsed).total_seconds() / 86400
    if age_days > (30 if allow_stale else 7):
        return None
    record_source_cache_hit('Official issuer page')
    return entry.get('payload')


def update_official_source_snapshot(home_page_url, payload):
    global OFFICIAL_SOURCE_SNAPSHOT_DIRTY
    cache_key = text_or_empty(home_page_url).strip()
    if not cache_key or not isinstance(payload, dict) or not payload.get('text'):
        return
    cache = load_official_source_snapshots()
    new_entry = {
        'updated_at': utc_now_iso(),
        'payload': _json_safe_nested(payload),
    }
    if cache.get(cache_key) != new_entry:
        cache[cache_key] = new_entry
        OFFICIAL_SOURCE_SNAPSHOT_DIRTY = True


def save_official_source_snapshots():
    global OFFICIAL_SOURCE_SNAPSHOT_DIRTY
    if not OFFICIAL_SOURCE_SNAPSHOT_DIRTY:
        return
    atomic_write_json(OFFICIAL_SOURCE_SNAPSHOT_PATH, dict(sorted(load_official_source_snapshots().items())))
    OFFICIAL_SOURCE_SNAPSHOT_DIRTY = False


def load_fred_series_cache():
    global FRED_SERIES_CACHE_DISK
    if FRED_SERIES_CACHE_DISK is None:
        raw = _load_json_file(FRED_SERIES_CACHE_PATH, {})
        FRED_SERIES_CACHE_DISK = raw if isinstance(raw, dict) else {}
    return FRED_SERIES_CACHE_DISK


def _deserialize_fred_series(entry):
    if not isinstance(entry, dict):
        return None
    dates = entry.get('dates') or []
    values = entry.get('values') or []
    if len(dates) != len(values) or not dates:
        return None
    try:
        series = pd.Series(
            [float(value) for value in values],
            index=pd.to_datetime(dates, errors='coerce'),
            dtype='float64',
        ).dropna()
        series = series[~series.index.duplicated(keep='last')].sort_index()
        return series if not series.empty else None
    except (TypeError, ValueError):
        return None


def get_cached_fred_series(series_id):
    entry = load_fred_series_cache().get(series_id)
    if not isinstance(entry, dict):
        return None, False
    parsed = parse_iso_datetime(entry.get('updated_at'))
    if parsed is None:
        return None, False
    age_days = (datetime.now(timezone.utc) - parsed).total_seconds() / 86400
    if age_days > FRED_CACHE_GRACE_DAYS:
        return None, False
    series = _deserialize_fred_series(entry)
    return series, age_days > FRED_CACHE_FRESH_DAYS


def update_fred_series_cache(series_id, series, *, stale=False):
    global FRED_SERIES_CACHE_DIRTY
    if series is None or series.empty or stale:
        return
    cache = load_fred_series_cache()
    clean = series.dropna().sort_index()
    new_entry = {
        'updated_at': utc_now_iso(),
        'dates': [index.date().isoformat() for index in clean.index],
        'values': [float(value) for value in clean.tolist()],
    }
    if cache.get(series_id) != new_entry:
        cache[series_id] = new_entry
        FRED_SERIES_CACHE_DIRTY = True


def save_fred_series_cache():
    global FRED_SERIES_CACHE_DIRTY
    if not FRED_SERIES_CACHE_DIRTY:
        return
    atomic_write_json(FRED_SERIES_CACHE_PATH, dict(sorted(load_fred_series_cache().items())))
    FRED_SERIES_CACHE_DIRTY = False


YAHOO_HISTORY_CACHE_GRACE_DAYS = 14
YAHOO_HISTORY_CACHE_METADATA = {}


def load_yahoo_history_cache():
    global YAHOO_HISTORY_CACHE_DISK
    if YAHOO_HISTORY_CACHE_DISK is None:
        raw = _load_json_file(YAHOO_HISTORY_CACHE_PATH, {})
        YAHOO_HISTORY_CACHE_DISK = raw if isinstance(raw, dict) else {}
    return YAHOO_HISTORY_CACHE_DISK


def _yahoo_history_cache_key(symbol, interval):
    return f'{symbol}|{interval}'


def _deserialize_yahoo_history(entry):
    if not isinstance(entry, dict):
        return None
    dates = entry.get('dates') or []
    adjclose = entry.get('adjclose') or []
    volume = entry.get('volume') or []
    if not dates or len(dates) != len(adjclose) or len(dates) != len(volume):
        return None
    try:
        frame = pd.DataFrame({
            'adjclose': pd.to_numeric(adjclose, errors='coerce'),
            'volume': pd.to_numeric(volume, errors='coerce'),
        }, index=pd.to_datetime(dates, errors='coerce'))
        frame = frame[~frame.index.isna()]
        frame = frame[~frame.index.duplicated(keep='last')].sort_index()
        return frame if not frame.empty else None
    except (TypeError, ValueError):
        return None


def get_cached_yahoo_history(symbol, interval):
    entry = load_yahoo_history_cache().get(_yahoo_history_cache_key(symbol, interval))
    frame = _deserialize_yahoo_history(entry)
    if frame is None:
        return None
    updated_at = parse_iso_datetime(entry.get('updated_at')) if isinstance(entry, dict) else None
    stale = updated_at is None or (
        datetime.now(timezone.utc) - updated_at
    ).total_seconds() > (YAHOO_HISTORY_CACHE_GRACE_DAYS * 86400)
    YAHOO_HISTORY_CACHE_METADATA[_yahoo_history_cache_key(symbol, interval)] = {
        'stale': stale,
        'source': 'persistent_cache',
        'updated_at': entry.get('updated_at') if isinstance(entry, dict) else None,
        'observed_at': frame.index.max().date().isoformat() if not frame.empty else None,
    }
    record_source_cache_hit('Yahoo chart')
    return frame


def update_yahoo_history_cache(symbol, interval, frame):
    global YAHOO_HISTORY_CACHE_DIRTY
    if frame is None or frame.empty:
        return
    clean = frame.copy().sort_index()
    cache = load_yahoo_history_cache()
    entry = {
        'updated_at': utc_now_iso(),
        'dates': [index.date().isoformat() for index in clean.index],
        'adjclose': [None if pd.isna(value) else float(value) for value in clean['adjclose']],
        'volume': [None if pd.isna(value) else float(value) for value in clean['volume']],
    }
    key = _yahoo_history_cache_key(symbol, interval)
    if cache.get(key) != entry:
        cache[key] = entry
        YAHOO_HISTORY_CACHE_DIRTY = True


def save_yahoo_history_cache():
    global YAHOO_HISTORY_CACHE_DIRTY
    if not YAHOO_HISTORY_CACHE_DIRTY:
        return
    atomic_write_json(YAHOO_HISTORY_CACHE_PATH, dict(sorted(load_yahoo_history_cache().items())))
    YAHOO_HISTORY_CACHE_DIRTY = False


def load_source_skip_list():
    global SOURCE_SKIP_LIST
    if SOURCE_SKIP_LIST is None:
        SOURCE_SKIP_LIST = _load_json_file(SOURCE_SKIP_LIST_PATH, {})
        if not isinstance(SOURCE_SKIP_LIST, dict):
            SOURCE_SKIP_LIST = {}
    return SOURCE_SKIP_LIST


def load_source_skip_list_overrides():
    global SOURCE_SKIP_LIST_OVERRIDES
    if SOURCE_SKIP_LIST_OVERRIDES is None:
        SOURCE_SKIP_LIST_OVERRIDES = _load_json_file(SOURCE_SKIP_LIST_OVERRIDES_PATH, {})
        if not isinstance(SOURCE_SKIP_LIST_OVERRIDES, dict):
            SOURCE_SKIP_LIST_OVERRIDES = {}
    return SOURCE_SKIP_LIST_OVERRIDES


def _skip_entry(ticker, source_name):
    ticker_key = text_or_empty(ticker).upper().strip()
    if not ticker_key:
        return None
    entry = load_source_skip_list().get(ticker_key, {})
    if not isinstance(entry, dict):
        return None
    source_entry = entry.get(source_name)
    if isinstance(source_entry, dict):
        return source_entry
    return None


def should_attempt_source(ticker, source_name):
    """Return False only while a failure-aware ticker/source cooldown is active."""
    if source_name not in SOURCE_SKIP_LIST_ELIGIBLE_SOURCES:
        return True
    if not should_attempt_global_source(source_name):
        return False
    ticker_key = text_or_empty(ticker).upper().strip()
    if not ticker_key:
        return True
    # Hard override (manual): never attempt while present.
    override_entry = load_source_skip_list_overrides().get(ticker_key, {})
    if isinstance(override_entry, dict) and source_name in override_entry:
        return False
    entry = _skip_entry(ticker_key, source_name)
    if not entry:
        return True
    # Legacy entries predate failure classes and seven-day re-probing.  Allow
    # them through once so a historical negative cannot suppress recovery.
    if not entry.get('failure_class'):
        return True
    consecutive = int(entry.get('consecutive_failures', 0) or 0)
    if consecutive < SOURCE_SKIP_LIST_FAIL_THRESHOLD:
        return True
    next_probe_at = parse_iso_datetime(entry.get('next_probe_at'))
    if next_probe_at is None:
        return True
    now = datetime.now(timezone.utc)
    if next_probe_at <= now:
        entry['state'] = 'probe_due'
        entry['probe_due_at'] = utc_now_iso()
        load_source_skip_list()[ticker_key][source_name] = entry
        global SOURCE_SKIP_LIST_DIRTY
        SOURCE_SKIP_LIST_DIRTY = True
        record_source_reprobe(source_name)
        return True
    return False


def record_source_outcome(ticker, source_name, success, outcome=None):
    """Update global health and the per-(ticker, source) skip-list after an attempt."""
    global SOURCE_SKIP_LIST_DIRTY
    if success:
        record_global_source_success(source_name)
    if source_name not in SOURCE_SKIP_LIST_ELIGIBLE_SOURCES:
        return
    ticker_key = text_or_empty(ticker).upper().strip()
    if not ticker_key:
        return
    skip_list = load_source_skip_list()
    entry = skip_list.get(ticker_key)
    if not isinstance(entry, dict):
        entry = {}
    source_entry = entry.get(source_name)
    if not isinstance(source_entry, dict):
        source_entry = {}
    now_iso = utc_now_iso()
    if success:
        # Clear on success; nothing to track.
        if source_name in entry:
            entry.pop(source_name, None)
            SOURCE_SKIP_LIST_DIRTY = True
    else:
        consecutive_failures = int(source_entry.get('consecutive_failures', 0) or 0) + 1
        cooldown_seconds = source_retry_cooldown_seconds(
            ticker_key,
            source_name,
            outcome or 'http_network_failures',
            consecutive_failures,
        )
        source_entry['last_failure'] = now_iso
        source_entry['last_probed'] = now_iso
        source_entry['consecutive_failures'] = consecutive_failures
        source_entry['failure_class'] = (
            'definitive' if is_definitive_source_failure(outcome) else 'transient'
        )
        source_entry['cooldown_seconds'] = cooldown_seconds
        source_entry['next_probe_at'] = (
            datetime.now(timezone.utc) + timedelta(seconds=cooldown_seconds)
        ).replace(microsecond=0).isoformat()
        source_entry['state'] = 'cooldown' if consecutive_failures >= SOURCE_SKIP_LIST_FAIL_THRESHOLD else 'degraded'
        if outcome:
            source_entry['reason'] = outcome
        entry[source_name] = source_entry
        SOURCE_SKIP_LIST_DIRTY = True
    if entry:
        skip_list[ticker_key] = entry
    elif ticker_key in skip_list:
        skip_list.pop(ticker_key, None)
        SOURCE_SKIP_LIST_DIRTY = True


def record_source_skipped(ticker, source_name):
    """Record a stat-only cooldown skip; stale positive cache remains eligible."""
    with SOURCE_CALL_STATS_LOCK:
        stats = _source_stats(source_name)
        stats['skipped_known_bad'] = stats.get('skipped_known_bad', 0) + 1
    _ = ticker  # currently unused; kept for future per-ticker breakdown


def record_source_reprobe(source_name):
    """Record that a persisted cooldown expired and a live probe was allowed."""
    with SOURCE_CALL_STATS_LOCK:
        stats = _source_stats(source_name)
        stats['reprobe_attempts'] = stats.get('reprobe_attempts', 0) + 1


def save_source_skip_list():
    global SOURCE_SKIP_LIST_DIRTY
    if not SOURCE_SKIP_LIST_DIRTY:
        return
    skip_list = load_source_skip_list()
    atomic_write_json(SOURCE_SKIP_LIST_PATH, skip_list)
    SOURCE_SKIP_LIST_DIRTY = False


def record_source_call(source_name, success=True, outcome=None):
    with SOURCE_CALL_STATS_LOCK:
        stats = _source_stats(source_name)
        stats['attempts'] += 1
        if outcome:
            stats[outcome] = stats.get(outcome, 0) + 1
        if not success:
            stats['failures'] += 1


def record_source_failure(source_name, outcome='http_network_failures'):
    with SOURCE_CALL_STATS_LOCK:
        stats = _source_stats(source_name)
        stats['failures'] += 1
        stats[outcome] = stats.get(outcome, 0) + 1
    record_global_source_failure(source_name, outcome)


def record_source_metric_found(source_name):
    with SOURCE_CALL_STATS_LOCK:
        stats = _source_stats(source_name)
        stats['metric_found'] = stats.get('metric_found', 0) + 1


def record_source_cache_hit(source_name):
    with SOURCE_CALL_STATS_LOCK:
        stats = _source_stats(source_name)
        stats['cache_hits'] = stats.get('cache_hits', 0) + 1


def record_source_field_absent(source_name):
    with SOURCE_CALL_STATS_LOCK:
        stats = _source_stats(source_name)
        stats['field_absent'] = stats.get('field_absent', 0) + 1


def record_source_not_attempted(source_name, reason='not_attempted_no_mapping'):
    with SOURCE_CALL_STATS_LOCK:
        stats = _source_stats(source_name)
        stats[reason] = stats.get(reason, 0) + 1


def save_source_call_stats():
    payload = {}
    with SOURCE_CALL_STATS_LOCK:
        stats_snapshot = {
            source_name: dict(stats)
            for source_name, stats in SOURCE_CALL_STATS.items()
        }
    for source_name, stats in sorted(stats_snapshot.items()):
        attempts = int(stats.get('attempts', 0))
        failures = int(stats.get('failures', 0))
        failure_rate_pct = round((failures / attempts) * 100.0, 2) if attempts else 0.0
        payload[source_name] = {
            'attempts': attempts,
            'failures': failures,
            'failure_rate_pct': failure_rate_pct,
            'http_network_failures': int(stats.get('http_network_failures', 0)),
            'blocked_or_not_found': int(stats.get('blocked_or_not_found', 0)),
            'blocked': int(stats.get('blocked', 0)),
            'not_found': int(stats.get('not_found', 0)),
            'rate_limited': int(stats.get('rate_limited', 0)),
            'http_5xx': int(stats.get('http_5xx', 0)),
            'parser_failure': int(stats.get('parser_failure', 0)),
            'field_absent': int(stats.get('field_absent', 0)),
            'metric_found': int(stats.get('metric_found', 0)),
            'not_attempted_no_mapping': int(stats.get('not_attempted_no_mapping', 0)),
            'cache_hits': int(stats.get('cache_hits', 0)),
            'skipped_known_bad': int(stats.get('skipped_known_bad', 0)),
            'reprobe_attempts': int(stats.get('reprobe_attempts', 0)),
            'stale_cache_hits': int(stats.get('stale_cache_hits', 0)),
        }
    os.makedirs(os.path.dirname(SOURCE_CALL_STATS_PATH), exist_ok=True)
    atomic_write_json(SOURCE_CALL_STATS_PATH, payload)


def seed_fund_evergreen_cache_from_workbook():
    if not os.path.exists(OUTPUT_PATH):
        return {}
    df = None
    try:
        df = pd.read_excel(OUTPUT_PATH, sheet_name='Funds Summary')
        if df.empty:
            return {}
        metric_col = df.columns[0]
        metrics_present = set(df[metric_col].astype(str))
        if not any(metric in metrics_present for metric in FUND_EVERGREEN_METRICS):
            return {}
        cache = {}
        for ticker in df.columns[1:]:
            if ticker == SOURCE_LOGIC_COLUMN:
                continue
            entry = {'Ticker': str(ticker)}
            for metric_name in FUND_EVERGREEN_METRICS:
                row = df[df[metric_col] == metric_name]
                if row.empty:
                    continue
                raw_value = row.iloc[0][ticker]
                value = json_safe_metric_value(raw_value)
                if value is not None:
                    entry[metric_name] = value
            if len(entry) > 1:
                cache[str(ticker).upper()] = entry
        return cache
    except Exception:
        return {}
    finally:
        # Free the seed DataFrame promptly; the underlying openpyxl workbook
        # can hold ~5-10 MB resident which we don't need during the fetch
        # phase that follows.
        if df is not None:
            del df
            gc.collect()


def load_fund_evergreen_cache():
    global FUND_EVERGREEN_CACHE, FUND_EVERGREEN_CACHE_DIRTY
    if FUND_EVERGREEN_CACHE is not None:
        return FUND_EVERGREEN_CACHE
    cache = {}
    cache_file_exists = os.path.exists(FUND_EVERGREEN_CACHE_PATH)
    if cache_file_exists:
        try:
            with open(FUND_EVERGREEN_CACHE_PATH, 'r', encoding='utf-8') as fh:
                cache = json.load(fh)
            if not isinstance(cache, dict):
                print('[WARNING] Fund evergreen cache JSON not a dict; continuing with empty cache.')
                cache = {}
        except Exception as exc:
            # JSON is corrupt or unreadable. Continue with an empty cache rather
            # than reseeding from a workbook (which would be wasteful and could
            # mask the corruption). Operator can delete the file to force reseed.
            print(f'[WARNING] Fund evergreen cache JSON load failed; continuing with empty cache: {exc}')
            cache = {}
    else:
        # Only seed from prior workbook when the JSON file truly does not exist.
        cache = seed_fund_evergreen_cache_from_workbook()
        if cache:
            FUND_EVERGREEN_CACHE_DIRTY = True
    invalidate_unproven_expense_ratio_cache_entries(cache)
    FUND_EVERGREEN_CACHE = cache
    return FUND_EVERGREEN_CACHE


def get_cached_fund_evergreen_entry(ticker):
    cache = load_fund_evergreen_cache()
    return cache.get(text_or_empty(ticker).upper().strip(), {})


def get_cached_fund_metric_metadata(ticker, metric_name):
    entry = get_cached_fund_evergreen_entry(ticker)
    meta = entry.get('_meta', {}) if isinstance(entry.get('_meta'), dict) else {}
    metric_meta = meta.get(metric_name, {}) if isinstance(meta.get(metric_name), dict) else {}
    return metric_meta


def get_cached_fund_metric(ticker, metric_name, max_age_days=None):
    entry = get_cached_fund_evergreen_entry(ticker)
    if not entry:
        return pd.NA
    raw_value = entry.get(metric_name, pd.NA)
    if is_missing_value(raw_value):
        return pd.NA
    if metric_name == 'Primary Benchmark':
        return canonical_primary_benchmark(ticker, raw_value)
    meta = entry.get('_meta', {}) if isinstance(entry.get('_meta'), dict) else {}
    metric_meta = meta.get(metric_name, {}) if isinstance(meta.get(metric_name), dict) else {}
    if metric_name == NET_EXPENSE_RATIO_METRIC and not has_complete_metric_provenance(metric_meta):
        return pd.NA
    if max_age_days is None:
        return raw_value
    updated_at = metric_meta.get('updated_at')
    if is_cache_value_fresh(updated_at, max_age_days):
        return raw_value
    return pd.NA


def has_complete_metric_provenance(metric_meta):
    """Require attributable, observed data before trusting expense-ratio cache values."""
    if not isinstance(metric_meta, dict):
        return False
    source = text_or_empty(metric_meta.get('source')).strip().lower()
    observed_at = metric_meta.get('observed_at')
    return (
        bool(source)
        and source not in CACHE_PROVENANCE_PLACEHOLDERS
        and parse_iso_datetime(observed_at) is not None
        and metric_meta.get('parser_version') == NET_EXPENSE_RATIO_CACHE_SCHEMA_VERSION
    )


def invalidate_unproven_expense_ratio_cache_entries(cache):
    """Remove legacy expense ratios that lack source/date provenance."""
    global FUND_EVERGREEN_CACHE_DIRTY
    if not isinstance(cache, dict):
        return
    for entry in cache.values():
        if not isinstance(entry, dict) or NET_EXPENSE_RATIO_METRIC not in entry:
            continue
        meta = entry.get('_meta', {}) if isinstance(entry.get('_meta'), dict) else {}
        metric_meta = meta.get(NET_EXPENSE_RATIO_METRIC, {})
        if has_complete_metric_provenance(metric_meta):
            continue
        entry.pop(NET_EXPENSE_RATIO_METRIC, None)
        meta.pop(NET_EXPENSE_RATIO_METRIC, None)
        if meta:
            entry['_meta'] = meta
        else:
            entry.pop('_meta', None)
        FUND_EVERGREEN_CACHE_DIRTY = True


def get_cached_number_of_holdings_status(ticker):
    entry = get_cached_fund_evergreen_entry(ticker)
    raw_value = entry.get('Number of Holdings', pd.NA) if entry else pd.NA
    value = parse_number(raw_value)
    if is_missing_value(value):
        return {'value': pd.NA, 'fresh': False, 'usable_fallback': False, 'updated_at': None}
    metric_meta = get_cached_fund_metric_metadata(ticker, 'Number of Holdings')
    updated_at = metric_meta.get('updated_at')
    parsed = parse_iso_datetime(updated_at)
    if parsed is None:
        return {'value': value, 'fresh': False, 'usable_fallback': True, 'updated_at': None}
    age_seconds = (datetime.now(timezone.utc) - parsed).total_seconds()
    age_days = age_seconds / 86400
    return {
        'value': value,
        'fresh': age_days <= NUMBER_OF_HOLDINGS_CACHE_FRESH_DAYS,
        'usable_fallback': age_days <= NUMBER_OF_HOLDINGS_CACHE_GRACE_DAYS,
        'updated_at': updated_at,
    }


def update_fund_evergreen_cache_entry(ticker, metrics):
    global FUND_EVERGREEN_CACHE_DIRTY
    cache = load_fund_evergreen_cache()
    cache_key = text_or_empty(ticker).upper().strip()
    if not cache_key:
        return
    entry = dict(cache.get(cache_key, {}))
    entry['Ticker'] = cache_key
    meta = dict(entry.get('_meta', {})) if isinstance(entry.get('_meta'), dict) else {}
    refresh_flags = metrics.get('_metric_cache_updates', {}) if isinstance(metrics, dict) else {}
    now_iso = utc_now_iso()
    changed = False
    for metric_name in FUND_EVERGREEN_METRICS:
        value = json_safe_metric_value(metrics.get(metric_name, pd.NA))
        if value is None:
            existing_value = entry.get(metric_name)
            should_remove = False
            if metric_name in {'Category', 'Segment'} and not is_missing_value(existing_value):
                should_remove = is_missing_value(normalize_classification_candidate(existing_value))
            if metric_name == 'Primary Benchmark' and not is_missing_value(existing_value):
                should_remove = is_missing_value(clean_benchmark_label(existing_value))
            if should_remove:
                entry.pop(metric_name, None)
                meta.pop(metric_name, None)
                changed = True
            continue
        if entry.get(metric_name) != value:
            entry[metric_name] = value
            changed = True
        metric_meta = dict(meta.get(metric_name, {})) if isinstance(meta.get(metric_name), dict) else {}
        refresh_info = refresh_flags.get(metric_name)
        if metric_name in {'Net Expense Ratio (%)', 'Number of Holdings', 'Primary Benchmark'}:
            should_refresh = bool(refresh_info)
            source_name = None
            if isinstance(refresh_info, dict):
                should_refresh = bool(refresh_info.get('updated'))
                source_name = refresh_info.get('source')
            if should_refresh:
                if metric_meta.get('updated_at') != now_iso:
                    metric_meta['updated_at'] = now_iso
                    changed = True
                if source_name and metric_meta.get('source') != source_name:
                    metric_meta['source'] = source_name
                    changed = True
                if isinstance(refresh_info, dict):
                    for metadata_key in ('observed_at', 'source_url', 'parser_version', 'proxy_exactness'):
                        metadata_value = refresh_info.get(metadata_key)
                        if not is_missing_value(metadata_value) and metric_meta.get(metadata_key) != metadata_value:
                            metric_meta[metadata_key] = metadata_value
                            changed = True
                meta[metric_name] = metric_meta
    if meta:
        entry['_meta'] = meta
    if changed or cache_key not in cache:
        cache[cache_key] = entry
        FUND_EVERGREEN_CACHE_DIRTY = True


def save_fund_evergreen_cache():
    global FUND_EVERGREEN_CACHE_DIRTY
    cache = load_fund_evergreen_cache()
    if not FUND_EVERGREEN_CACHE_DIRTY:
        return
    os.makedirs(os.path.dirname(FUND_EVERGREEN_CACHE_PATH), exist_ok=True)
    atomic_write_json(FUND_EVERGREEN_CACHE_PATH, dict(sorted(cache.items())))
    FUND_EVERGREEN_CACHE_DIRTY = False


def clean_home_page_url(value):
    if is_missing_value(value):
        return pd.NA
    text = str(value).strip()
    if not text:
        return pd.NA
    parsed = urlparse(text)
    if parsed.scheme not in {'http', 'https'} or not parsed.netloc:
        return pd.NA
    return text


def load_fund_home_page_overrides():
    global FUND_HOME_PAGE_OVERRIDES
    if FUND_HOME_PAGE_OVERRIDES is not None:
        return FUND_HOME_PAGE_OVERRIDES
    overrides = dict(OFFICIAL_FUND_HOME_PAGE_OVERRIDES)
    if os.path.exists(FUND_HOME_PAGE_OVERRIDES_PATH):
        try:
            with open(FUND_HOME_PAGE_OVERRIDES_PATH, 'r', encoding='utf-8') as fh:
                raw = json.load(fh)
        except Exception:
            raw = {}
        for ticker, url in (raw or {}).items():
            cleaned_url = clean_home_page_url(url)
            if not is_missing_value(cleaned_url):
                overrides[str(ticker).upper().strip()] = cleaned_url
    FUND_HOME_PAGE_OVERRIDES = overrides
    return FUND_HOME_PAGE_OVERRIDES


def load_fund_home_page_cache():
    global FUND_HOME_PAGE_CACHE
    if FUND_HOME_PAGE_CACHE is not None:
        return FUND_HOME_PAGE_CACHE
    cache = {}
    if os.path.exists(FUND_HOME_PAGE_CACHE_PATH):
        try:
            with open(FUND_HOME_PAGE_CACHE_PATH, 'r', encoding='utf-8') as fh:
                raw = json.load(fh)
        except Exception:
            raw = {}
        for ticker, entry in (raw or {}).items():
            if isinstance(entry, dict):
                cleaned_url = clean_home_page_url(entry.get('url'))
                if not is_missing_value(cleaned_url):
                    cache[str(ticker).upper().strip()] = {
                        'url': cleaned_url,
                        'source': text_or_empty(entry.get('source')).strip() or 'cache',
                    }
            else:
                cleaned_url = clean_home_page_url(entry)
                if not is_missing_value(cleaned_url):
                    cache[str(ticker).upper().strip()] = {'url': cleaned_url, 'source': 'cache'}
    FUND_HOME_PAGE_CACHE = cache
    return FUND_HOME_PAGE_CACHE


def get_cached_fund_home_page(ticker):
    ticker_key = text_or_empty(ticker).upper().strip()
    if not ticker_key:
        return pd.NA
    override_url = load_fund_home_page_overrides().get(ticker_key)
    if not is_missing_value(override_url):
        return override_url
    cache_entry = load_fund_home_page_cache().get(ticker_key, {})
    return clean_home_page_url(cache_entry.get('url'))


def update_fund_home_page_cache(ticker, url, source='discovered'):
    global FUND_HOME_PAGE_CACHE_DIRTY
    ticker_key = text_or_empty(ticker).upper().strip()
    cleaned_url = clean_home_page_url(url)
    if not ticker_key or is_missing_value(cleaned_url):
        return
    overrides = load_fund_home_page_overrides()
    if ticker_key in overrides:
        return
    cache = load_fund_home_page_cache()
    existing = cache.get(ticker_key, {})
    new_entry = {'url': cleaned_url, 'source': text_or_empty(source) or 'discovered'}
    if existing != new_entry:
        cache[ticker_key] = new_entry
        FUND_HOME_PAGE_CACHE_DIRTY = True


def save_fund_home_page_cache():
    global FUND_HOME_PAGE_CACHE_DIRTY
    cache = load_fund_home_page_cache()
    if not FUND_HOME_PAGE_CACHE_DIRTY:
        return
    os.makedirs(os.path.dirname(FUND_HOME_PAGE_CACHE_PATH), exist_ok=True)
    atomic_write_json(FUND_HOME_PAGE_CACHE_PATH, dict(sorted(cache.items())))
    FUND_HOME_PAGE_CACHE_DIRTY = False


def load_fund_issuer_document_cache():
    global FUND_ISSUER_DOCUMENT_CACHE
    if FUND_ISSUER_DOCUMENT_CACHE is not None:
        return FUND_ISSUER_DOCUMENT_CACHE
    cache = {}
    if os.path.exists(FUND_ISSUER_DOCUMENT_CACHE_PATH):
        try:
            with open(FUND_ISSUER_DOCUMENT_CACHE_PATH, 'r', encoding='utf-8') as fh:
                raw = json.load(fh)
        except Exception:
            raw = {}
        for home_url, entry in (raw or {}).items():
            cleaned_home = clean_home_page_url(home_url)
            if is_missing_value(cleaned_home) or not isinstance(entry, dict):
                continue
            documents = []
            for document in (entry.get('documents') or []):
                if not isinstance(document, dict):
                    continue
                cleaned_doc_url = clean_home_page_url(document.get('url'))
                if is_missing_value(cleaned_doc_url):
                    continue
                documents.append({
                    'url': cleaned_doc_url,
                    'label': normalize_text_spaces(document.get('label')),
                    'kind': text_or_empty(document.get('kind')).strip() or ('pdf' if cleaned_doc_url.lower().endswith('.pdf') else 'html'),
                })
            cache[cleaned_home] = {
                'issuer': text_or_empty(entry.get('issuer')).strip(),
                'documents': documents,
            }
    FUND_ISSUER_DOCUMENT_CACHE = cache
    return FUND_ISSUER_DOCUMENT_CACHE


def update_fund_issuer_document_cache(home_page_url, issuer_family, documents):
    global FUND_ISSUER_DOCUMENT_CACHE_DIRTY
    cleaned_home = clean_home_page_url(home_page_url)
    if is_missing_value(cleaned_home):
        return
    normalized_documents = []
    for document in (documents or []):
        if not isinstance(document, dict):
            continue
        cleaned_doc_url = clean_home_page_url(document.get('url'))
        if is_missing_value(cleaned_doc_url):
            continue
        normalized_documents.append({
            'url': cleaned_doc_url,
            'label': normalize_text_spaces(document.get('label')),
            'kind': text_or_empty(document.get('kind')).strip() or ('pdf' if cleaned_doc_url.lower().endswith('.pdf') else 'html'),
        })
    normalized_documents.sort(key=lambda item: (item.get('kind') != 'html', item.get('label', ''), item.get('url', '')))
    cache = load_fund_issuer_document_cache()
    new_entry = {
        'issuer': text_or_empty(issuer_family).strip(),
        'documents': normalized_documents,
    }
    if cache.get(cleaned_home) != new_entry:
        cache[cleaned_home] = new_entry
        FUND_ISSUER_DOCUMENT_CACHE_DIRTY = True


def save_fund_issuer_document_cache():
    global FUND_ISSUER_DOCUMENT_CACHE_DIRTY
    cache = load_fund_issuer_document_cache()
    if not FUND_ISSUER_DOCUMENT_CACHE_DIRTY:
        return
    os.makedirs(os.path.dirname(FUND_ISSUER_DOCUMENT_CACHE_PATH), exist_ok=True)
    atomic_write_json(FUND_ISSUER_DOCUMENT_CACHE_PATH, dict(sorted(cache.items())))
    FUND_ISSUER_DOCUMENT_CACHE_DIRTY = False


def resolve_fund_home_page(ticker, overview=None):
    ticker_key = text_or_empty(ticker).upper().strip()
    override_or_cache = get_cached_fund_home_page(ticker_key)
    if not is_missing_value(override_or_cache):
        return override_or_cache
    overview_url = clean_home_page_url((overview or {}).get('fund_home_page'))
    if not is_missing_value(overview_url):
        update_fund_home_page_cache(ticker_key, overview_url, source='stockanalysis')
        return overview_url
    return pd.NA


def normalized_ticker(ticker):
    return re.sub(r'[^A-Z]', '', str(ticker).upper())


def is_berkshire_b_ticker(ticker):
    return normalized_ticker(ticker) == 'BRKB'


def extract_two_col_rows(soup):
    rows = {}
    for tr in soup.find_all('tr'):
        cells = [cell.get_text(' ', strip=True) for cell in tr.find_all(['td', 'th'])]
        if len(cells) == 2 and cells[0] not in rows:
            rows[cells[0]] = cells[1]
    return rows


def extract_stockanalysis_series_value(soup, label, parser=parse_percent):
    text = soup.get_text(' | ', strip=True)
    match = re.search(rf'{re.escape(label)}\s*\|\s*([^|]+)', text, re.IGNORECASE)
    if not match:
        return pd.NA
    return parser(match.group(1).strip())


def quote_summary_value(container, *keys):
    current = container
    for key in keys:
        if not isinstance(current, dict) or key not in current:
            return pd.NA
        current = current[key]
    if isinstance(current, dict):
        if 'raw' in current:
            return current['raw']
        if 'fmt' in current:
            return current['fmt']
        return pd.NA
    return current


def extract_latest_stock_price(yahoo_data):
    """Return the regular-session price, not a later extended-hours quote.

    Extended-hours quotes are intentionally fallback-only.  This keeps the
    report comparable across tickers and reruns instead of making the value
    depend on when the agent happened to execute.
    """
    price = yahoo_data or {}
    regular_price = first_present(
        parse_number(quote_summary_value(price, 'price', 'regularMarketPrice')),
        parse_number(quote_summary_value(price, 'summaryDetail', 'previousClose')),
        parse_number(quote_summary_value(price, 'price', 'regularMarketPreviousClose')),
    )
    if not is_missing_value(regular_price):
        return regular_price
    return first_present(
        parse_number(quote_summary_value(price, 'price', 'postMarketPrice')),
        parse_number(quote_summary_value(price, 'price', 'preMarketPrice')),
    )


def first_epoch(value):
    if value is None or value is pd.NA:
        return pd.NA
    if isinstance(value, list):
        for item in value:
            epoch = first_epoch(item)
            if epoch is not pd.NA:
                return epoch
        return pd.NA
    if isinstance(value, dict):
        raw = value.get('raw')
        if raw is not None:
            return raw
        return pd.NA
    if isinstance(value, (int, float)):
        return value
    return pd.NA


def should_refresh_equity_valuation(data):
    now_ts = time.time()
    recent_earnings_window_days = 14
    upcoming_earnings_window_days = 21
    sharp_move_threshold = 0.05

    earnings_call_ts = first_epoch(quote_summary_value(data, 'calendarEvents', 'earnings', 'earningsCallDate'))
    if earnings_call_ts is not pd.NA and abs(now_ts - earnings_call_ts) <= recent_earnings_window_days * 86400:
        return True

    earnings_date_ts = first_epoch(quote_summary_value(data, 'calendarEvents', 'earnings', 'earningsDate'))
    if earnings_date_ts is not pd.NA and 0 <= (earnings_date_ts - now_ts) <= upcoming_earnings_window_days * 86400:
        return True

    market_price = parse_number(quote_summary_value(data, 'price', 'regularMarketPrice'))
    previous_close = first_present(
        parse_number(quote_summary_value(data, 'price', 'regularMarketPreviousClose')),
        parse_number(quote_summary_value(data, 'summaryDetail', 'previousClose')),
    )
    if market_price is not pd.NA and previous_close is not pd.NA and previous_close not in (0, None):
        try:
            if abs((market_price - previous_close) / previous_close) >= sharp_move_threshold:
                return True
        except Exception:
            pass

    return False


def relative_difference(value_a, value_b):
    if is_missing_value(value_a) or is_missing_value(value_b):
        return 0.0
    scale = max(abs(float(value_a)), abs(float(value_b)), 1e-9)
    return abs(float(value_a) - float(value_b)) / scale


def values_differ_materially(value_a, value_b, threshold=VALIDATION_DIFF_THRESHOLD):
    return relative_difference(value_a, value_b) > threshold


def choose_closest_source_value(primary_value, secondary_value, tertiary_value):
    if is_missing_value(tertiary_value):
        return primary_value, None
    primary_gap = relative_difference(primary_value, tertiary_value)
    secondary_gap = relative_difference(secondary_value, tertiary_value)
    chosen_value = primary_value if primary_gap <= secondary_gap else secondary_value
    return chosen_value, SOURCE_INCONSISTENT_COMMENT


def parse_sec_date(value):
    if not value:
        return None
    parsed = pd.to_datetime(value, errors='coerce')
    if pd.isna(parsed):
        return None
    return parsed.normalize()


def sec_ticker_key(ticker):
    return re.sub(r'[^A-Z0-9]', '', text_or_empty(ticker).upper())


def fetch_sec_json(url):
    return ticker_sources.fetch_sec_json(
        url,
        headers=SEC_HEADERS,
        http_get_func=http_get,
    )


_NEEDED_SEC_TAGS_BY_TAXONOMY = None

# Fields read by extract_sec_records; anything else (e.g. 'accn') is dropped on cache write.
_SEC_ENTRY_FIELDS = ('form', 'end', 'start', 'val', 'fy', 'fp', 'frame', 'filed')


def _needed_sec_tags_by_taxonomy():
    """Return {taxonomy: set(tag_names)} derived from SEC_DURATION_TAGS / SEC_INSTANT_TAGS."""
    global _NEEDED_SEC_TAGS_BY_TAXONOMY
    if _NEEDED_SEC_TAGS_BY_TAXONOMY is not None:
        return _NEEDED_SEC_TAGS_BY_TAXONOMY
    result = {}
    for tag_specs_dict in (SEC_DURATION_TAGS, SEC_INSTANT_TAGS):
        for spec_list in tag_specs_dict.values():
            for taxonomy, tag_name in spec_list:
                result.setdefault(taxonomy, set()).add(tag_name)
    _NEEDED_SEC_TAGS_BY_TAXONOMY = result
    return result


def _slim_sec_tag_payload(tag_payload):
    """Return a minimal tag-payload dict containing only fields used downstream."""
    if not isinstance(tag_payload, dict):
        return {'units': {}}
    units_in = tag_payload.get('units') or {}
    units_out = {}
    for unit_name, entries in units_in.items():
        slim_entries = []
        for entry in entries or []:
            if not isinstance(entry, dict):
                continue
            slim_entries.append({k: entry[k] for k in _SEC_ENTRY_FIELDS if k in entry})
        if slim_entries:
            units_out[unit_name] = slim_entries
    return {'units': units_out}


def _filter_full_sec_companyfacts(payload):
    """Fallback path: given a fully-parsed companyfacts dict, return a slim copy."""
    if not isinstance(payload, dict):
        return None
    needed = _needed_sec_tags_by_taxonomy()
    facts_in = payload.get('facts') or {}
    facts_out = {tax: {} for tax in needed}
    for taxonomy, wanted_tags in needed.items():
        taxonomy_dict = facts_in.get(taxonomy) or {}
        for tag_name in wanted_tags:
            tag_payload = taxonomy_dict.get(tag_name)
            if tag_payload:
                facts_out[taxonomy][tag_name] = _slim_sec_tag_payload(tag_payload)
    return {'facts': facts_out}


def _stream_sec_companyfacts(url):
    """Fetch SEC companyfacts with a bounded request and retain only needed tags.

    The SEC stream parser could remain blocked on a slow/chunked response well
    beyond the request timeout because ``ijson`` reads directly from the raw
    socket. A normal bounded request keeps the transport timeout effective; the
    filtered payload is still cached in the smaller downstream representation.
    """
    return _filter_full_sec_companyfacts(fetch_sec_json(url))


def load_sec_ticker_cik_map():
    global SEC_TICKER_CIK_CACHE
    if SEC_TICKER_CIK_CACHE is not None:
        return SEC_TICKER_CIK_CACHE

    payload = fetch_sec_json('https://www.sec.gov/files/company_tickers.json')
    mapping = {}
    items = payload.values() if isinstance(payload, dict) else payload
    for item in items:
        ticker = sec_ticker_key(item.get('ticker'))
        cik = item.get('cik_str')
        if ticker and cik is not None:
            mapping[ticker] = int(cik)
    SEC_TICKER_CIK_CACHE = mapping
    return mapping


def get_sec_companyfacts(ticker):
    ticker_key = sec_ticker_key(ticker)
    if not ticker_key:
        return None
    cik_map = load_sec_ticker_cik_map()
    cik = cik_map.get(ticker_key)
    if cik is None:
        return None
    if cik in SEC_COMPANYFACTS_CACHE:
        return SEC_COMPANYFACTS_CACHE[cik]
    url = f'https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json'
    payload = _stream_sec_companyfacts(url)
    SEC_COMPANYFACTS_CACHE[cik] = payload
    return payload


SEC_DURATION_FORMS = {
    '10-K', '10-K/A', '10-KT', '10-KT/A',
    '10-Q', '10-Q/A',
    '20-F', '20-F/A',
    '40-F', '40-F/A',
    '6-K', '6-K/A',
}

SEC_DURATION_TAGS = {
    'revenue': [
        ('us-gaap', 'RevenueFromContractWithCustomerExcludingAssessedTax'),
        ('us-gaap', 'SalesRevenueNet'),
        ('us-gaap', 'Revenues'),
        ('ifrs-full', 'Revenue'),
    ],
    'gross_profit': [
        ('us-gaap', 'GrossProfit'),
        ('ifrs-full', 'GrossProfit'),
    ],
    'operating_income': [
        ('us-gaap', 'OperatingIncomeLoss'),
        ('ifrs-full', 'ProfitLossFromOperatingActivities'),
        ('ifrs-full', 'OperatingProfitLoss'),
    ],
    'net_income': [
        ('us-gaap', 'NetIncomeLoss'),
        ('us-gaap', 'ProfitLoss'),
        ('ifrs-full', 'ProfitLoss'),
    ],
    'eps_diluted': [
        ('us-gaap', 'EarningsPerShareDiluted'),
        ('ifrs-full', 'DilutedEarningsLossPerShare'),
    ],
    'cfo': [
        ('us-gaap', 'NetCashProvidedByUsedInOperatingActivities'),
        ('ifrs-full', 'CashFlowsFromUsedInOperatingActivities'),
    ],
    'capex': [
        ('us-gaap', 'PaymentsToAcquirePropertyPlantAndEquipment'),
        ('us-gaap', 'CapitalExpendituresIncurredButNotYetPaid'),
        ('ifrs-full', 'PurchaseOfPropertyPlantAndEquipment'),
        ('ifrs-full', 'AcquisitionOfPropertyPlantAndEquipment'),
    ],
}

SEC_INSTANT_TAGS = {
    'equity': [
        ('us-gaap', 'StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest'),
        ('us-gaap', 'StockholdersEquity'),
        ('ifrs-full', 'Equity'),
    ],
    'total_debt': [
        ('us-gaap', 'DebtAndFinanceLeaseObligations'),
        ('us-gaap', 'LongTermDebtAndFinanceLeaseObligations'),
        ('us-gaap', 'LongTermDebtAndCapitalLeaseObligations'),
        ('us-gaap', 'LongTermDebtAndShortTermBorrowings'),
        ('us-gaap', 'LongTermDebtAndShortTermBorrowingsAndCurrentMaturities'),
        ('ifrs-full', 'Borrowings'),
    ],
    'current_debt': [
        ('us-gaap', 'LongTermDebtCurrent'),
        ('us-gaap', 'LongTermDebtAndFinanceLeaseObligationsCurrent'),
        ('us-gaap', 'ShortTermBorrowings'),
        ('us-gaap', 'CommercialPaper'),
        ('ifrs-full', 'CurrentBorrowings'),
    ],
    'noncurrent_debt': [
        ('us-gaap', 'LongTermDebtNoncurrent'),
        ('us-gaap', 'LongTermDebtAndFinanceLeaseObligationsNoncurrent'),
        ('us-gaap', 'LongTermDebt'),
        ('ifrs-full', 'NoncurrentBorrowings'),
    ],
}


def extract_sec_records(companyfacts, tag_specs, *, period_type='duration', unit_matcher=None):
    if not companyfacts:
        return []

    facts = companyfacts.get('facts') or {}
    records = []
    for taxonomy, tag_name in tag_specs:
        tag_payload = ((facts.get(taxonomy) or {}).get(tag_name) or {})
        units = tag_payload.get('units') or {}
        for unit_name, entries in units.items():
            if unit_matcher and not unit_matcher(unit_name):
                continue
            for entry in entries or []:
                form = entry.get('form')
                if form and form not in SEC_DURATION_FORMS:
                    continue
                end = parse_sec_date(entry.get('end'))
                if end is None:
                    continue
                start = parse_sec_date(entry.get('start')) if period_type == 'duration' else None
                if period_type == 'duration' and start is None:
                    continue
                value = entry.get('val')
                if value is None:
                    continue
                try:
                    value = float(value)
                except (TypeError, ValueError):
                    continue
                records.append({
                    'taxonomy': taxonomy,
                    'tag': tag_name,
                    'unit': unit_name,
                    'form': form,
                    'fy': entry.get('fy'),
                    'fp': entry.get('fp'),
                    'frame': entry.get('frame'),
                    'filed': parse_sec_date(entry.get('filed')),
                    'start': start,
                    'end': end,
                    'value': value,
                })

    deduped = {}
    for record in records:
        key = (
            record.get('taxonomy'),
            record.get('tag'),
            record.get('unit'),
            record.get('form'),
            record.get('fy'),
            record.get('fp'),
            record.get('frame'),
            record.get('start'),
            record.get('end'),
        )
        previous = deduped.get(key)
        previous_filed = previous.get('filed') if previous else None
        current_filed = record.get('filed')
        if previous is None or (current_filed is not None and (previous_filed is None or current_filed >= previous_filed)):
            deduped[key] = record

    return sorted(deduped.values(), key=lambda item: (item.get('end'), item.get('filed') or pd.Timestamp.min))


def duration_days(record):
    start = record.get('start')
    end = record.get('end')
    if start is None or end is None:
        return None
    return int((end - start).days) + 1


def is_quarter_record(record):
    days = duration_days(record)
    return days is not None and 75 <= days <= 120


def is_annual_record(record):
    days = duration_days(record)
    return days is not None and 330 <= days <= 380


def build_sec_ttm_windows(records):
    quarterly_records = []
    seen_end_dates = set()
    for record in records:
        if not is_quarter_record(record):
            continue
        if record['end'] in seen_end_dates:
            continue
        quarterly_records.append(record)
        seen_end_dates.add(record['end'])

    windows = []
    for idx in range(3, len(quarterly_records)):
        window = quarterly_records[idx - 3:idx + 1]
        if any(record.get('start') is None for record in window):
            continue
        if (window[-1]['end'] - window[0]['start']).days > 410:
            continue
        end_gaps = [(current['end'] - previous['end']).days for previous, current in zip(window, window[1:])]
        if any(gap < 45 or gap > 120 for gap in end_gaps):
            continue
        windows.append({
            'start': window[0]['start'],
            'end': window[-1]['end'],
            'value': sum(float(record['value']) for record in window),
        })
    return windows


def latest_sec_duration_value(records):
    windows = build_sec_ttm_windows(records)
    if windows:
        latest = windows[-1]
        return latest['value'], latest['end'], 'ttm'

    annual_records = [record for record in records if is_annual_record(record)]
    if annual_records:
        latest = annual_records[-1]
        return latest['value'], latest['end'], 'annual'

    return pd.NA, None, None


def previous_sec_duration_value(records, reference_end):
    if reference_end is None:
        return pd.NA

    windows = build_sec_ttm_windows(records)
    if windows:
        candidates = [window for window in windows if 300 <= (reference_end - window['end']).days <= 430]
        if candidates:
            candidates.sort(key=lambda item: abs((reference_end - item['end']).days - 365))
            return candidates[0]['value']

    annual_records = [record for record in records if is_annual_record(record)]
    candidates = [record for record in annual_records if 300 <= (reference_end - record['end']).days <= 430]
    if candidates:
        candidates.sort(key=lambda item: abs((reference_end - item['end']).days - 365))
        return candidates[0]['value']

    return pd.NA


def latest_sec_instant_value(records):
    if not records:
        return pd.NA, None
    latest = max(records, key=lambda item: (item.get('end') or pd.Timestamp.min, item.get('filed') or pd.Timestamp.min))
    return latest['value'], latest['end']


def prior_sec_instant_value(records, reference_end):
    if reference_end is None:
        return pd.NA
    candidates = [record for record in records if 300 <= (reference_end - record['end']).days <= 430]
    if not candidates:
        return pd.NA
    candidates.sort(key=lambda item: abs((reference_end - item['end']).days - 365))
    return candidates[0]['value']


def sec_usd_unit(unit_name):
    return str(unit_name).upper() == 'USD'


def sec_eps_unit(unit_name):
    unit_text = str(unit_name).lower()
    return unit_text in {'usd/shares', 'usd/share', 'usd / shares', 'usd / share'}


def sec_growth_percent(current_value, prior_value):
    if is_missing_value(current_value) or is_missing_value(prior_value) or prior_value in (0, None):
        return pd.NA
    try:
        return ((float(current_value) / float(prior_value)) - 1.0) * 100.0
    except Exception:
        return pd.NA


def sec_margin_percent(numerator, denominator):
    if is_missing_value(numerator) or is_missing_value(denominator) or denominator in (0, None):
        return pd.NA
    try:
        return (float(numerator) / float(denominator)) * 100.0
    except Exception:
        return pd.NA


def latest_sec_tag_value(companyfacts, tag_specs, *, unit_matcher=None, period_type='instant'):
    records = extract_sec_records(companyfacts, tag_specs, period_type=period_type, unit_matcher=unit_matcher)
    if period_type == 'instant':
        return latest_sec_instant_value(records)
    return latest_sec_duration_value(records)


def extract_sec_total_debt(companyfacts):
    total_debt, debt_end = latest_sec_tag_value(
        companyfacts,
        SEC_INSTANT_TAGS['total_debt'],
        unit_matcher=sec_usd_unit,
        period_type='instant',
    )
    if not is_missing_value(total_debt):
        return total_debt, debt_end

    current_debt, current_end = latest_sec_tag_value(
        companyfacts,
        SEC_INSTANT_TAGS['current_debt'],
        unit_matcher=sec_usd_unit,
        period_type='instant',
    )
    noncurrent_debt, noncurrent_end = latest_sec_tag_value(
        companyfacts,
        SEC_INSTANT_TAGS['noncurrent_debt'],
        unit_matcher=sec_usd_unit,
        period_type='instant',
    )
    debt = sum_present([current_debt, noncurrent_debt])
    debt_end = first_present(noncurrent_end, current_end)
    return debt, debt_end


def extract_equity_secondary_metrics_from_yahoo(data):
    total_revenue = quote_summary_value(data, 'financialData', 'totalRevenue')
    revenue_growth = quote_summary_value(data, 'financialData', 'revenueGrowth')
    gross_margin = quote_summary_value(data, 'financialData', 'grossMargins')
    operating_margin = quote_summary_value(data, 'financialData', 'operatingMargins')
    net_margin = first_present(
        quote_summary_value(data, 'defaultKeyStatistics', 'profitMargins'),
        quote_summary_value(data, 'financialData', 'profitMargins'),
    )
    free_cash_flow = quote_summary_value(data, 'financialData', 'freeCashflow')
    trailing_eps = first_present(
        quote_summary_value(data, 'defaultKeyStatistics', 'trailingEps'),
        quote_summary_value(data, 'financialData', 'currentEps'),
    )
    debt_to_equity = quote_summary_value(data, 'financialData', 'debtToEquity')
    roe = quote_summary_value(data, 'financialData', 'returnOnEquity')

    return {
        'Revenue (TTM, USD Billions)': safe_div(total_revenue, 1_000_000_000),
        'Revenue Growth (YoY %)': safe_div(revenue_growth, 0.01),
        'Gross Margin (%)': safe_div(gross_margin, 0.01),
        'Operating Margin (%)': safe_div(operating_margin, 0.01),
        'Net Margin (%)': safe_div(net_margin, 0.01),
        'EPS (Trailing)': trailing_eps,
        'Free Cash Flow (TTM, USD Billions)': safe_div(free_cash_flow, 1_000_000_000),
        'Debt-to-Equity Ratio': debt_to_equity,
        'Return on Equity (%)': safe_div(roe, 0.01),
    }


def extract_equity_metrics_from_edgar(ticker):
    companyfacts = get_sec_companyfacts(ticker)
    if not companyfacts:
        return {}

    revenue_records = extract_sec_records(companyfacts, SEC_DURATION_TAGS['revenue'], period_type='duration', unit_matcher=sec_usd_unit)
    gross_profit_records = extract_sec_records(companyfacts, SEC_DURATION_TAGS['gross_profit'], period_type='duration', unit_matcher=sec_usd_unit)
    operating_income_records = extract_sec_records(companyfacts, SEC_DURATION_TAGS['operating_income'], period_type='duration', unit_matcher=sec_usd_unit)
    net_income_records = extract_sec_records(companyfacts, SEC_DURATION_TAGS['net_income'], period_type='duration', unit_matcher=sec_usd_unit)
    eps_records = extract_sec_records(companyfacts, SEC_DURATION_TAGS['eps_diluted'], period_type='duration', unit_matcher=sec_eps_unit)
    cfo_records = extract_sec_records(companyfacts, SEC_DURATION_TAGS['cfo'], period_type='duration', unit_matcher=sec_usd_unit)
    capex_records = extract_sec_records(companyfacts, SEC_DURATION_TAGS['capex'], period_type='duration', unit_matcher=sec_usd_unit)
    equity_records = extract_sec_records(companyfacts, SEC_INSTANT_TAGS['equity'], period_type='instant', unit_matcher=sec_usd_unit)

    revenue_ttm, revenue_end, _ = latest_sec_duration_value(revenue_records)
    prior_revenue = previous_sec_duration_value(revenue_records, revenue_end)
    gross_profit_ttm, _, _ = latest_sec_duration_value(gross_profit_records)
    operating_income_ttm, _, _ = latest_sec_duration_value(operating_income_records)
    net_income_ttm, net_income_end, _ = latest_sec_duration_value(net_income_records)
    eps_ttm, _, _ = latest_sec_duration_value(eps_records)
    cfo_ttm, _, _ = latest_sec_duration_value(cfo_records)
    capex_ttm, _, _ = latest_sec_duration_value(capex_records)
    latest_equity, latest_equity_end = latest_sec_instant_value(equity_records)
    prior_equity = prior_sec_instant_value(equity_records, latest_equity_end)
    average_equity = sum_present([latest_equity, prior_equity])
    if not is_missing_value(average_equity) and not is_missing_value(prior_equity):
        average_equity = average_equity / 2.0

    total_debt, _ = extract_sec_total_debt(companyfacts)
    free_cash_flow = pd.NA
    if not is_missing_value(cfo_ttm) and not is_missing_value(capex_ttm):
        free_cash_flow = float(cfo_ttm) - abs(float(capex_ttm))

    roe_base = first_present(average_equity, latest_equity)

    return {
        'Revenue (TTM, USD Billions)': safe_div(revenue_ttm, 1_000_000_000),
        'Revenue Growth (YoY %)': sec_growth_percent(revenue_ttm, prior_revenue),
        'Gross Margin (%)': sec_margin_percent(gross_profit_ttm, revenue_ttm),
        'Operating Margin (%)': sec_margin_percent(operating_income_ttm, revenue_ttm),
        'Net Margin (%)': sec_margin_percent(net_income_ttm, revenue_ttm),
        'EPS (Trailing)': eps_ttm,
        'Free Cash Flow (TTM, USD Billions)': safe_div(free_cash_flow, 1_000_000_000),
        'Debt-to-Equity Ratio': safe_div(total_debt, latest_equity),
        'Return on Equity (%)': sec_margin_percent(net_income_ttm, roe_base),
    }


def extract_equity_tertiary_metrics_from_edgar(ticker):
    metrics = extract_equity_metrics_from_edgar(ticker)
    return {
        'Revenue Growth (YoY %)': metrics.get('Revenue Growth (YoY %)', pd.NA),
        'Operating Margin (%)': metrics.get('Operating Margin (%)', pd.NA),
        'Net Margin (%)': metrics.get('Net Margin (%)', pd.NA),
    }


def append_metric_note(notes, metric_name, ticker, message):
    key = (metric_name, ticker)
    existing = notes.get(key)
    notes[key] = f'{existing}; {message}' if existing else message


def extract_edgar_validation_metrics_from_finviz(ticker):
    pairs = extract_finviz_metric_pairs(ticker)
    return {
        'Revenue (TTM, USD Billions)': parse_billions(pairs.get('Sales')),
        'Gross Margin (%)': parse_percent(pairs.get('Gross Margin')),
        'Operating Margin (%)': parse_percent(first_present(pairs.get('Oper. Margin'), pairs.get('Oper Margin'))),
        'Net Margin (%)': parse_percent(first_present(pairs.get('Profit Margin'), pairs.get('Profit Marg'))),
        'EPS (Trailing)': parse_number(first_present(pairs.get('EPS (ttm)'), pairs.get('EPS (TTM)'))),
        'Debt-to-Equity Ratio': parse_number(first_present(pairs.get('Debt/Eq'), pairs.get('Debt / Eq'))),
        'Return on Equity (%)': parse_percent(pairs.get('ROE')),
    }


def apply_edgar_primary_metric_rules(ticker, metrics, yahoo_secondary_metrics):
    notes = {}
    try:
        edgar_metrics = extract_equity_metrics_from_edgar(ticker)
    except Exception as exc:
        print(f'[WARNING] SEC EDGAR/XBRL extraction failed for {ticker}: {exc}')
        edgar_metrics = {}

    tertiary_metrics = None
    for metric_name in EDGAR_PRIMARY_METRICS:
        primary_value = edgar_metrics.get(metric_name, pd.NA)
        secondary_value = yahoo_secondary_metrics.get(metric_name, pd.NA)

        if is_missing_value(primary_value) and is_missing_value(secondary_value):
            metrics[metric_name] = pd.NA
            continue
        if is_missing_value(primary_value):
            metrics[metric_name] = secondary_value
            append_metric_note(notes, metric_name, ticker, 'Yahoo fallback used because EDGAR/XBRL value was unavailable')
            continue
        if is_missing_value(secondary_value):
            metrics[metric_name] = primary_value
            continue
        if not values_differ_materially(primary_value, secondary_value):
            metrics[metric_name] = primary_value
            continue

        if tertiary_metrics is None:
            try:
                tertiary_metrics = extract_edgar_validation_metrics_from_finviz(ticker)
            except Exception as exc:
                print(f'[WARNING] Finviz EDGAR validation fetch failed for {ticker}: {exc}')
                tertiary_metrics = {}

        tertiary_value = tertiary_metrics.get(metric_name, pd.NA) if metric_name in EDGAR_FINVIZ_VALIDATION_METRICS else pd.NA
        if is_missing_value(tertiary_value):
            metrics[metric_name] = primary_value
            append_metric_note(notes, metric_name, ticker, 'EDGAR/Yahoo discrepancy detected; kept EDGAR primary because Finviz validation was unavailable')
            continue

        chosen_value, _ = choose_closest_source_value(primary_value, secondary_value, tertiary_value)
        metrics[metric_name] = chosen_value
        if relative_difference(chosen_value, secondary_value) < relative_difference(chosen_value, primary_value):
            append_metric_note(notes, metric_name, ticker, 'EDGAR/Yahoo discrepancy detected; Finviz validation was closer to Yahoo')
        else:
            append_metric_note(notes, metric_name, ticker, 'EDGAR/Yahoo discrepancy detected; Finviz validation was closer to EDGAR')

    return metrics, notes


def parse_percent_in_parentheses(value):
    text = text_or_empty(value).strip()
    match = re.search(r'\(([-+]?\d+(?:\.\d+)?)%\)', text)
    return float(match.group(1)) if match else pd.NA


def extract_finviz_metric_pairs(ticker):
    symbol = FINVIZ_TICKER_ALIASES.get(ticker, ticker)
    soup = BeautifulSoup(fetch_html(f'https://finviz.com/quote.ashx?t={quote(symbol)}&p=d'), DEFAULT_BS_PARSER)
    pairs = {}
    for tr in soup.find_all('tr'):
        cells = [cell.get_text(' ', strip=True) for cell in tr.find_all(['td', 'th'])]
        if len(cells) < 4 or len(cells) % 2 != 0:
            continue
        for idx in range(0, len(cells), 2):
            key = cells[idx].strip()
            value = cells[idx + 1].strip()
            if key and value and key not in pairs:
                pairs[key] = value
    soup.decompose()
    return pairs


def format_sector_industry(sector, industry):
    parts = []
    for value in (sector, industry):
        if value is None or value is pd.NA:
            continue
        text = str(value).strip()
        if text:
            parts.append(text)
    return ' / '.join(parts) if parts else pd.NA


def finnhub_api_key():
    for candidate in (os.environ.get('FINNHUB_API_KEY'), os.environ.get('FINNHUB_TOKEN')):
        if candidate and str(candidate).strip():
            return str(candidate).strip()
    return None


def alpha_vantage_api_key():
    for candidate in (
        os.environ.get('ALPHA_VANTAGE_API_KEY'),
        os.environ.get('ALPHAVANTAGE_API_KEY'),
        os.environ.get('AV_API_KEY'),
    ):
        if candidate and str(candidate).strip():
            return str(candidate).strip()
    return None


def fetch_alpha_vantage_json(function_name, symbol, **params):
    return ticker_sources.fetch_alpha_vantage_json(
        function_name,
        symbol,
        api_key=alpha_vantage_api_key(),
        cache=ALPHA_VANTAGE_CACHE,
        http_get_func=http_get,
        **params,
    )


def fetch_finnhub_json(path, **params):
    return ticker_sources.fetch_finnhub_json(
        path,
        api_key=finnhub_api_key(),
        cache=FINNHUB_CACHE,
        http_get_func=http_get,
        **params,
    )


def parse_finviz_price(pairs):
    return parse_number(pairs.get('Price'))


def derive_forward_eps_from_finviz(pairs):
    forward_pe = parse_number(pairs.get('Forward P/E'))
    price = parse_finviz_price(pairs)
    if is_missing_value(forward_pe) or is_missing_value(price) or forward_pe in (0, None):
        return pd.NA
    return safe_div(price, forward_pe)


def derive_fcf_yield_from_finviz(pairs):
    p_to_fcf = parse_number(first_present(pairs.get('P/FCF'), pairs.get('PFCF')))
    if is_missing_value(p_to_fcf) or p_to_fcf in (0, None):
        return pd.NA
    return 100.0 / float(p_to_fcf)


def derive_level_from_price_and_delta(price, delta_percent):
    if is_missing_value(price) or is_missing_value(delta_percent):
        return pd.NA
    denominator = 1.0 + (float(delta_percent) / 100.0)
    if denominator == 0:
        return pd.NA
    return float(price) / denominator


def finviz_recommendation_to_label(value):
    score = parse_number(value)
    if is_missing_value(score):
        return pd.NA
    if score < 1.5:
        return 'Strong Buy'
    if score < 2.5:
        return 'Buy'
    if score < 3.5:
        return 'Hold'
    if score < 4.5:
        return 'Sell'
    return 'Strong Sell'


def extract_equity_secondary_metrics_from_finviz(ticker):
    pairs = extract_finviz_metric_pairs(ticker)
    price = parse_finviz_price(pairs)
    high_delta = parse_percent(first_present(pairs.get('52W High'), pairs.get('52W High %')))
    low_delta = parse_percent(first_present(pairs.get('52W Low'), pairs.get('52W Low %')))
    return {
        'Sector / Industry': format_sector_industry(pairs.get('Sector'), pairs.get('Industry')),
        'Market Cap (USD Billions)': parse_billions(pairs.get('Market Cap')),
        'Latest Stock Price': price,
        'Price-to-Earnings (Trailing)': parse_number(pairs.get('P/E')),
        'Price-to-Earnings (Forward)': parse_number(pairs.get('Forward P/E')),
        'Price-to-Sales (TTM)': parse_number(pairs.get('P/S')),
        'Price-to-Book': parse_number(pairs.get('P/B')),
        'EV/EBITDA': parse_number(first_present(pairs.get('EV/EBITDA'), pairs.get('EV / EBITDA'))),
        'Revenue Growth (YoY %)': parse_percent(first_present(pairs.get('Sales Q/Q'), pairs.get('Sales QoQ'))),
        'Operating Margin (%)': parse_percent(first_present(pairs.get('Oper. Margin'), pairs.get('Oper Margin'))),
        'Net Margin (%)': parse_percent(first_present(pairs.get('Profit Margin'), pairs.get('Profit Marg'))),
        'EPS (Forward)': derive_forward_eps_from_finviz(pairs),
        'Free Cash Flow Yield (%)': derive_fcf_yield_from_finviz(pairs),
        'Free Cash Flow Growth (YoY %)': pd.NA,
        'PEG Ratio': parse_number(pairs.get('PEG')),
        'Dividend Yield (%)': parse_percent_in_parentheses(first_present(pairs.get('Dividend Est.'), pairs.get('Dividend TTM'))),
        'Dividend Payout Ratio (%)': parse_percent(pairs.get('Payout')),
        'Analyst Upgrades (Last 7 Calendar Days)': pd.NA,
        'Analyst Downgrades (Last 7 Calendar Days)': pd.NA,
        'Analyst Upgrades (Last 30 Days)': pd.NA,
        'Analyst Downgrades (Last 30 Days)': pd.NA,
        'Consensus Analyst Rating': finviz_recommendation_to_label(pairs.get('Recom')),
        '52-Week High': derive_level_from_price_and_delta(price, high_delta),
        '52-Week Low': derive_level_from_price_and_delta(price, low_delta),
    }


def safe_string(value):
    if value is None or value is pd.NA:
        return ''
    return str(value).strip()


def normalize_text_label(value):
    return re.sub(r'\s+', ' ', safe_string(value)).strip().lower()


def text_values_match(value_a, value_b):
    return normalize_text_label(value_a) == normalize_text_label(value_b) and normalize_text_label(value_a) != ''


def alpha_vantage_numeric(payload, *keys, parser=parse_number):
    for key in keys:
        if key in payload:
            return parser(payload.get(key))
    return pd.NA


def build_ttm_from_alpha_vantage_cash_flow(reports):
    quarterlies = []
    for entry in reports or []:
        end = parse_sec_date(entry.get('fiscalDateEnding'))
        if end is None:
            continue
        operating_cash_flow = parse_number(entry.get('operatingCashflow'))
        capex = parse_number(first_present(entry.get('capitalExpenditures'), entry.get('capitalExpenditure')))
        if is_missing_value(operating_cash_flow) or is_missing_value(capex):
            continue
        quarterlies.append((end, float(operating_cash_flow) - abs(float(capex))))
    quarterlies.sort(key=lambda item: item[0])
    if len(quarterlies) < 4:
        return pd.NA, pd.NA
    latest_window = quarterlies[-4:]
    ttm_value = sum(value for _, value in latest_window)
    prior_value = pd.NA
    if len(quarterlies) >= 8:
        prior_window = quarterlies[-8:-4]
        prior_value = sum(value for _, value in prior_window)
    return ttm_value, prior_value


def extract_equity_tertiary_metrics_from_alpha_vantage(ticker):
    overview = fetch_alpha_vantage_json('OVERVIEW', ticker)
    cash_flow = fetch_alpha_vantage_json('CASH_FLOW', ticker)
    market_cap = alpha_vantage_numeric(overview, 'MarketCapitalization', parser=parse_number)
    market_cap_billions = safe_div(market_cap, 1_000_000_000)
    fcf_ttm, prior_fcf = build_ttm_from_alpha_vantage_cash_flow(cash_flow.get('quarterlyReports'))
    fcf_yield = pd.NA
    if not is_missing_value(fcf_ttm) and not is_missing_value(market_cap) and market_cap not in (0, None):
        fcf_yield = (float(fcf_ttm) / float(market_cap)) * 100.0
    return {
        'Market Cap (USD Billions)': market_cap_billions,
        'Price-to-Earnings (Trailing)': alpha_vantage_numeric(overview, 'PERatio'),
        'Price-to-Sales (TTM)': alpha_vantage_numeric(overview, 'PriceToSalesRatioTTM'),
        'Price-to-Book': alpha_vantage_numeric(overview, 'PriceToBookRatio'),
        'EV/EBITDA': alpha_vantage_numeric(overview, 'EVToEBITDA'),
        'Free Cash Flow Yield (%)': fcf_yield,
        'Free Cash Flow Growth (YoY %)': sec_growth_percent(fcf_ttm, prior_fcf),
        'Dividend Yield (%)': alpha_vantage_numeric(overview, 'DividendYield', parser=parse_percent),
        'Dividend Payout Ratio (%)': alpha_vantage_numeric(overview, 'PayoutRatio', parser=parse_percent),
        '52-Week High': alpha_vantage_numeric(overview, '52WeekHigh'),
        '52-Week Low': alpha_vantage_numeric(overview, '52WeekLow'),
    }


def finnhub_recommendation_to_label(entry):
    if not isinstance(entry, dict):
        return pd.NA
    total = sum(int(entry.get(key, 0) or 0) for key in ('strongBuy', 'buy', 'hold', 'sell', 'strongSell'))
    if total <= 0:
        return pd.NA
    weighted = (
        1 * int(entry.get('strongBuy', 0) or 0) +
        2 * int(entry.get('buy', 0) or 0) +
        3 * int(entry.get('hold', 0) or 0) +
        4 * int(entry.get('sell', 0) or 0) +
        5 * int(entry.get('strongSell', 0) or 0)
    ) / total
    return finviz_recommendation_to_label(weighted)


def extract_next_finnhub_eps_estimate(ticker):
    payload = fetch_finnhub_json('stock/eps-estimate', symbol=ticker, freq='annual')
    records = payload.get('data') if isinstance(payload, dict) else payload
    candidates = []
    for entry in records or []:
        value = parse_number(entry.get('epsAvg'))
        period = entry.get('period')
        if is_missing_value(value):
            continue
        candidates.append((text_or_empty(period), float(value)))
    if not candidates:
        return pd.NA, pd.NA
    candidates.sort(key=lambda item: item[0])
    if len(candidates) == 1:
        return candidates[0][1], pd.NA
    return candidates[-1][1], candidates[-2][1]


def extract_equity_tertiary_metrics_from_finnhub(ticker, current_price=pd.NA):
    profile = fetch_finnhub_json('stock/profile2', symbol=ticker)
    recommendations = fetch_finnhub_json('stock/recommendation', symbol=ticker)
    next_eps, prior_eps = extract_next_finnhub_eps_estimate(ticker)
    forward_pe = pd.NA
    if not is_missing_value(current_price) and not is_missing_value(next_eps) and next_eps not in (0, None):
        forward_pe = float(current_price) / float(next_eps)
    peg_ratio = pd.NA
    eps_growth = sec_growth_percent(next_eps, prior_eps)
    if not is_missing_value(forward_pe) and not is_missing_value(eps_growth) and eps_growth > 0:
        peg_ratio = float(forward_pe) / float(eps_growth)
    latest_recommendation = recommendations[0] if isinstance(recommendations, list) and recommendations else pd.NA
    return {
        'Sector / Industry': format_sector_industry(profile.get('gsector'), first_present(profile.get('finnhubIndustry'), profile.get('ggroup'))),
        'Price-to-Earnings (Forward)': forward_pe,
        'EPS (Forward)': next_eps,
        'PEG Ratio': peg_ratio,
        'Consensus Analyst Rating': finnhub_recommendation_to_label(latest_recommendation),
    }


def extract_equity_validation_metrics_from_finviz(ticker):
    return extract_equity_secondary_metrics_from_finviz(ticker)


def extract_equity_validation_metrics_from_stockanalysis(ticker):
    soup, _ = get_stockanalysis_soup(ticker, ['stocks'])
    rows = extract_two_col_rows(soup)
    stats_soup, _ = get_stockanalysis_soup(ticker, ['stocks'], 'statistics/')
    stats_rows = extract_two_col_rows(stats_soup)
    dividend_match = re.search(r'\(([-+]?\d+(?:\.\d+)?)%\)', str(rows.get('Dividend', '')))

    return {
        'EPS (Forward)': parse_number(stats_rows.get('EPS Next Y')),
        'Price-to-Earnings (Trailing)': parse_number(first_present(rows.get('PE Ratio'), stats_rows.get('PE Ratio'))),
        'Price-to-Earnings (Forward)': parse_number(first_present(rows.get('Forward PE'), stats_rows.get('Forward PE'))),
        'PEG Ratio': parse_number(stats_rows.get('PEG Ratio')),
        'Dividend Yield (%)': float(dividend_match.group(1)) if dividend_match else pd.NA,
    }


def _positive_valuation_candidate(value):
    """Return a positive valuation candidate and flag non-meaningful values."""
    numeric = parse_number(value)
    if is_missing_value(numeric):
        return pd.NA, False
    if float(numeric) <= 0:
        return pd.NA, True
    return float(numeric), False


def apply_equity_validation_rules(ticker, primary_metrics, yahoo_data=None):
    notes = {}
    try:
        secondary_metrics = extract_equity_secondary_metrics_from_finviz(ticker)
    except Exception as exc:
        print(f'[WARNING] Finviz secondary fetch failed for {ticker}: {exc}')
        secondary_metrics = {}

    current_price = extract_latest_stock_price(yahoo_data or {})

    tertiary_finnhub = None
    tertiary_alpha = None
    tertiary_edgar = None
    all_metrics = (
        set(VALIDATED_EQUITY_METRICS)
        | YAHOO_FINVIZ_EDGAR_METRICS
        | YAHOO_FINVIZ_FINNHUB_METRICS
        | YAHOO_FINVIZ_ALPHA_METRICS
        | YAHOO_FINVIZ_NO_TERTIARY_METRICS
    )

    def choose_text_value(primary_value, secondary_value, tertiary_value):
        if safe_string(primary_value) and not safe_string(secondary_value):
            return primary_value, None
        if not safe_string(primary_value) and safe_string(secondary_value):
            return secondary_value, 'Finviz fallback used because Yahoo value was unavailable'
        if not safe_string(primary_value) and not safe_string(secondary_value):
            if safe_string(tertiary_value):
                return tertiary_value, 'Tertiary fallback used because Yahoo and Finviz values were unavailable'
            return pd.NA, None
        if text_values_match(primary_value, secondary_value):
            return primary_value, None
        if safe_string(tertiary_value):
            if text_values_match(primary_value, tertiary_value):
                return primary_value, 'Yahoo/Finviz discrepancy detected; tertiary validation matched Yahoo'
            if text_values_match(secondary_value, tertiary_value):
                return secondary_value, 'Yahoo/Finviz discrepancy detected; tertiary validation matched Finviz'
            return primary_value, 'Yahoo/Finviz discrepancy detected; kept Yahoo primary because tertiary validation did not resolve it'
        return primary_value, 'Yahoo/Finviz discrepancy detected; kept Yahoo primary because no tertiary validation was available'

    for metric_name in all_metrics:
        primary_value = primary_metrics.get(metric_name, pd.NA)
        secondary_value = secondary_metrics.get(metric_name, pd.NA)

        tertiary_value = pd.NA
        if metric_name in YAHOO_FINVIZ_FINNHUB_METRICS:
            if tertiary_finnhub is None:
                try:
                    tertiary_finnhub = extract_equity_tertiary_metrics_from_finnhub(ticker, current_price=current_price)
                except Exception as exc:
                    print(f'[WARNING] Finnhub tertiary fetch failed for {ticker}: {exc}')
                    tertiary_finnhub = {}
            tertiary_value = tertiary_finnhub.get(metric_name, pd.NA)
        elif metric_name in YAHOO_FINVIZ_ALPHA_METRICS:
            if tertiary_alpha is None:
                try:
                    tertiary_alpha = extract_equity_tertiary_metrics_from_alpha_vantage(ticker)
                except Exception as exc:
                    print(f'[WARNING] Alpha Vantage tertiary fetch failed for {ticker}: {exc}')
                    tertiary_alpha = {}
            tertiary_value = tertiary_alpha.get(metric_name, pd.NA)
        elif metric_name in YAHOO_FINVIZ_EDGAR_METRICS:
            if tertiary_edgar is None:
                try:
                    tertiary_edgar = extract_equity_tertiary_metrics_from_edgar(ticker)
                except Exception as exc:
                    print(f'[WARNING] EDGAR tertiary fetch failed for {ticker}: {exc}')
                    tertiary_edgar = {}
            tertiary_value = tertiary_edgar.get(metric_name, pd.NA)

        invalid_valuation_seen = False
        if metric_name in VALUATION_METRICS:
            normalized_values = []
            for candidate in (primary_value, secondary_value, tertiary_value):
                normalized, invalid = _positive_valuation_candidate(candidate)
                normalized_values.append(normalized)
                invalid_valuation_seen = invalid_valuation_seen or invalid
            primary_value, secondary_value, tertiary_value = normalized_values
            if all(is_missing_value(value) for value in normalized_values):
                primary_metrics[metric_name] = (
                    NOT_MEANINGFUL_VALUE if invalid_valuation_seen else pd.NA
                )
                continue

        if metric_name in {'Sector / Industry', 'Consensus Analyst Rating'}:
            chosen_value, note = choose_text_value(primary_value, secondary_value, tertiary_value)
            primary_metrics[metric_name] = chosen_value
            if note:
                notes[(metric_name, ticker)] = note
            continue

        if metric_name == 'PEG Ratio' and is_berkshire_b_ticker(ticker) and is_missing_value(primary_value):
            primary_metrics[metric_name] = pd.NA
            continue

        if metric_name == 'PEG Ratio' and not is_missing_value(tertiary_value):
            primary_metrics[metric_name] = tertiary_value
            notes[(metric_name, ticker)] = (
                'Standardized to Finnhub-derived forward P/E divided by annual EPS-estimate growth'
            )
            continue

        if is_missing_value(primary_value):
            if not is_missing_value(secondary_value):
                primary_metrics[metric_name] = secondary_value
                notes[(metric_name, ticker)] = 'Finviz fallback used because Yahoo value was unavailable'
            else:
                primary_metrics[metric_name] = tertiary_value if not is_missing_value(tertiary_value) else pd.NA
                if not is_missing_value(tertiary_value):
                    notes[(metric_name, ticker)] = 'Tertiary fallback used because Yahoo and Finviz values were unavailable'
            continue
        if is_missing_value(secondary_value):
            primary_metrics[metric_name] = primary_value
            continue
        if not values_differ_materially(primary_value, secondary_value):
            primary_metrics[metric_name] = primary_value
            continue
        if is_missing_value(tertiary_value):
            primary_metrics[metric_name] = primary_value
            notes[(metric_name, ticker)] = 'Yahoo/Finviz discrepancy detected; kept Yahoo primary because no tertiary validation was available'
            continue

        chosen_value, _ = choose_closest_source_value(primary_value, secondary_value, tertiary_value)
        primary_metrics[metric_name] = chosen_value
        if relative_difference(chosen_value, secondary_value) < relative_difference(chosen_value, primary_value):
            notes[(metric_name, ticker)] = 'Yahoo/Finviz discrepancy detected; tertiary validation was closer to Finviz'
        else:
            notes[(metric_name, ticker)] = 'Yahoo/Finviz discrepancy detected; tertiary validation was closer to Yahoo'

    for metric_name in VALUATION_METRICS:
        value = primary_metrics.get(metric_name, pd.NA)
        if isinstance(value, str) and value == NOT_MEANINGFUL_VALUE:
            continue
        _, invalid = _positive_valuation_candidate(value)
        if invalid:
            primary_metrics[metric_name] = NOT_MEANINGFUL_VALUE

    if (
        isinstance(primary_metrics.get('Price-to-Earnings (Forward)'), str)
        and primary_metrics.get('Price-to-Earnings (Forward)') == NOT_MEANINGFUL_VALUE
        and is_missing_value(primary_metrics.get('PEG Ratio', pd.NA))
    ):
        primary_metrics['PEG Ratio'] = NOT_MEANINGFUL_VALUE

    return primary_metrics, notes


def get_yahoo_quote_summary(ticker):
    symbol = YAHOO_TICKER_ALIASES.get(ticker, ticker)
    if symbol in YAHOO_QUOTE_SUMMARY_CACHE:
        return YAHOO_QUOTE_SUMMARY_CACHE[symbol]
    with _singleflight_lock('Yahoo quoteSummary', symbol):
        if symbol in YAHOO_QUOTE_SUMMARY_CACHE:
            return YAHOO_QUOTE_SUMMARY_CACHE[symbol]
        url = f'https://finance.yahoo.com/quote/{quote(symbol)}'
        page = fetch_html(url)
        soup = BeautifulSoup(page, DEFAULT_BS_PARSER)
        try:
            for script in soup.find_all('script', attrs={'type': 'application/json', 'data-sveltekit-fetched': True}):
                data_url = html.unescape(script.get('data-url', ''))
                if '/quoteSummary/' not in data_url:
                    continue
                if f'/quoteSummary/{symbol}' not in data_url and f'/quoteSummary/{ticker}' not in data_url:
                    continue
                payload = json.loads(html.unescape(script.string or script.text))
                body = payload.get('body')
                if not body:
                    continue
                parsed = json.loads(body)
                results = parsed.get('quoteSummary', {}).get('result') or []
                if results:
                    YAHOO_QUOTE_SUMMARY_CACHE[symbol] = results[0]
                    return results[0]
        finally:
            soup.decompose()
        raise ValueError(f'Yahoo quoteSummary payload not found for {ticker}')


def yahoo_chart_symbol(ticker):
    return YAHOO_TICKER_ALIASES.get(ticker, ticker)


def fetch_yahoo_chart_series(ticker, years=RELATIVE_RETURN_LOOKBACK_YEARS, interval='1mo'):
    record_source_call('Yahoo chart', True)
    cached_frame = None
    try:
        symbol = yahoo_chart_symbol(ticker)
        # Round bounds to whole UTC days so the URL is stable within a day; helps
        # Yahoo's edge cache and any future HTTP caching layer.
        period2 = (int(time.time()) // 86400) * 86400
        period1 = period2 - int(years * 366 * 86400)
        requested_start = pd.to_datetime(period1, unit='s').normalize()
        requested_end = pd.to_datetime(period2, unit='s').normalize()
        cached_frame = get_cached_yahoo_history(symbol, interval)
        fetch_period1 = period1
        if cached_frame is not None:
            cached_start = cached_frame.index.min()
            cached_end = cached_frame.index.max()
            if cached_start <= requested_start and cached_end >= (requested_end - pd.Timedelta(days=3)):
                return cached_frame.loc[
                    (cached_frame.index >= requested_start) &
                    (cached_frame.index <= requested_end)
                ].copy()
            if cached_start <= requested_start and cached_end < requested_end:
                fetch_period1 = max(
                    period1,
                    int((cached_end + pd.Timedelta(days=1)).timestamp()),
                )
        last_error = None
        for attempt in range(4):
            for host in ('query1.finance.yahoo.com', 'query2.finance.yahoo.com'):
                url = (
                    f'https://{host}/v8/finance/chart/{quote(symbol)}'
                    f'?interval={interval}&period1={fetch_period1}&period2={period2}&includeAdjustedClose=true&events=div%2Csplits'
                )
                response = http_get(url, headers=YAHOO_CHART_HEADERS)
                if response.status_code == 429:
                    last_error = requests.HTTPError(f'429 Too Many Requests for {ticker}')
                    continue
                response.raise_for_status()
                payload = response.json()
                break
            else:
                time.sleep(2 ** attempt)
                continue
            break
        else:
            raise last_error or requests.HTTPError(f'429 Too Many Requests for {ticker}')
        results = payload.get('chart', {}).get('result') or []
        if not results:
            raise ValueError(f'Yahoo chart payload not found for {ticker}')
        result = results[0]
        timestamps = result.get('timestamp') or []
        adjclose = ((result.get('indicators') or {}).get('adjclose') or [{}])[0].get('adjclose') or []
        volume = ((result.get('indicators') or {}).get('quote') or [{}])[0].get('volume') or []
        records = []
        for ts, adj_value, volume_value in zip(timestamps, adjclose, volume):
            if adj_value is None and volume_value is None:
                continue
            records.append((
                pd.to_datetime(ts, unit='s', utc=True).tz_localize(None).normalize(),
                float(adj_value) if adj_value is not None else pd.NA,
                float(volume_value) if volume_value is not None else pd.NA,
            ))
        if not records:
            raise ValueError(f'Yahoo adjusted close history unavailable for {ticker}')
        frame = pd.DataFrame(records, columns=['date', 'adjclose', 'volume']).drop_duplicates(subset=['date']).set_index('date').sort_index()
        if cached_frame is not None:
            frame = pd.concat([cached_frame, frame])
            frame = frame[~frame.index.duplicated(keep='last')].sort_index()
        update_yahoo_history_cache(symbol, interval, frame)
        YAHOO_HISTORY_CACHE_METADATA[_yahoo_history_cache_key(symbol, interval)] = {
            'stale': False,
            'source': 'network',
            'updated_at': utc_now_iso(),
            'observed_at': frame.index.max().date().isoformat() if not frame.empty else None,
        }
        return frame.loc[
            (frame.index >= requested_start) &
            (frame.index <= requested_end)
        ].copy()
    except Exception as exc:
        record_source_failure('Yahoo chart', classify_source_exception(exc))
        if cached_frame is not None:
            cached_end = cached_frame.index.max()
            requested_end = pd.to_datetime(int(time.time()) // 86400 * 86400, unit='s').normalize()
            if (requested_end - cached_end).days <= YAHOO_HISTORY_CACHE_GRACE_DAYS:
                YAHOO_HISTORY_CACHE_METADATA[_yahoo_history_cache_key(symbol, interval)] = {
                    'stale': True,
                    'source': 'persistent_cache_fallback',
                    'updated_at': None,
                    'observed_at': cached_end.date().isoformat() if not pd.isna(cached_end) else None,
                }
                print(f'[WARNING] Using cached Yahoo history for {ticker} after refresh failure.')
                return cached_frame.copy()
        raise


def fetch_yahoo_adjusted_close_series(ticker, years=RELATIVE_RETURN_LOOKBACK_YEARS, interval='1mo'):
    cache_key = (ticker, years, interval)
    if cache_key in YAHOO_ADJ_CLOSE_CACHE:
        return YAHOO_ADJ_CLOSE_CACHE[cache_key].copy()
    frame = fetch_yahoo_chart_series(ticker, years=years, interval=interval)
    result_series = frame['adjclose'].dropna().copy()
    if result_series.empty:
        raise ValueError(f'Yahoo adjusted close history unavailable for {ticker}')
    YAHOO_ADJ_CLOSE_CACHE[cache_key] = result_series.copy()
    return result_series


def fetch_yahoo_volume_series(ticker, years=1, interval='1d'):
    cache_key = (ticker, years, interval)
    if cache_key in YAHOO_VOLUME_CACHE:
        return YAHOO_VOLUME_CACHE[cache_key].copy()
    frame = fetch_yahoo_chart_series(ticker, years=years, interval=interval)
    result_series = frame['volume'].dropna().copy()
    if result_series.empty:
        raise ValueError(f'Yahoo volume history unavailable for {ticker}')
    YAHOO_VOLUME_CACHE[cache_key] = result_series.copy()
    return result_series


def benchmark_proxy_ticker(ticker, benchmark_label):
    ticker_key = text_or_empty(ticker).upper().strip()
    if ticker_key in BENCHMARK_PROXY_BY_TICKER:
        return BENCHMARK_PROXY_BY_TICKER[ticker_key]
    benchmark_text = text_or_empty(benchmark_label).strip()
    if benchmark_text in BENCHMARK_PROXY_BY_LABEL:
        return BENCHMARK_PROXY_BY_LABEL[benchmark_text]
    return pd.NA


def compute_annualized_return_from_series(series):
    if series is None or len(series) < 2:
        return pd.NA
    clean = series.dropna().sort_index()
    if len(clean) < 2:
        return pd.NA
    start_ts = clean.index[0]
    end_ts = clean.index[-1]
    elapsed_years = (end_ts - start_ts).days / 365.25
    if elapsed_years < RELATIVE_RETURN_MIN_YEARS:
        return pd.NA
    start_value = float(clean.iloc[0])
    end_value = float(clean.iloc[-1])
    if start_value <= 0 or end_value <= 0:
        return pd.NA
    return (((end_value / start_value) ** (1 / elapsed_years)) - 1) * 100


def _normalize_history_date(value):
    parsed = parse_date_to_timestamp(value)
    return pd.NaT if pd.isna(parsed) else pd.Timestamp(parsed).normalize()


def has_complete_history_window(series, years, asset_start_date=None):
    """Require both source history and asset age to cover the full requested period."""
    if series is None or len(series) < 2:
        return False
    clean = series.dropna().sort_index()
    if len(clean) < 2:
        return False
    end_ts = clean.index[-1].normalize()
    target_start = end_ts - pd.DateOffset(years=int(years))
    if not pd.isna(asset_start_date):
        start_date = _normalize_history_date(asset_start_date)
        if pd.isna(start_date) or start_date > target_start:
            return False
    return not clean[clean.index <= target_start].empty


def is_return_period_eligible(asset_start_date, years, as_of_date):
    """Return True only when the asset existed for the complete labeled period."""
    start_date = _normalize_history_date(asset_start_date)
    end_date = _normalize_history_date(as_of_date)
    if pd.isna(start_date) or pd.isna(end_date):
        return True
    return start_date <= end_date - pd.DateOffset(years=int(years))


def compute_trailing_total_return_from_series(
    series,
    years=1,
    min_years=TRAILING_RETURN_MIN_YEARS,
    asset_start_date=None,
):
    if series is None or len(series) < 2:
        return pd.NA
    clean = series.dropna().sort_index()
    if len(clean) < 2:
        return pd.NA
    end_ts = clean.index[-1]
    target_start = end_ts - pd.DateOffset(years=int(years))
    if not has_complete_history_window(clean, years, asset_start_date=asset_start_date):
        return pd.NA
    start_candidates = clean[clean.index <= target_start]
    if start_candidates.empty:
        return pd.NA
    start_ts = start_candidates.index[-1]
    start_value = start_candidates.iloc[-1]
    elapsed_years = (end_ts - start_ts).days / 365.25
    if elapsed_years < min_years:
        return pd.NA
    end_value = float(clean.iloc[-1])
    if start_value <= 0 or end_value <= 0:
        return pd.NA
    return ((end_value / start_value) - 1) * 100


def compute_trailing_annualized_return_from_series(
    series,
    years,
    min_years=TRAILING_RETURN_MIN_YEARS,
    asset_start_date=None,
):
    if series is None or len(series) < 2:
        return pd.NA
    clean = series.dropna().sort_index()
    if len(clean) < 2:
        return pd.NA
    end_ts = clean.index[-1]
    target_start = end_ts - pd.DateOffset(years=int(years))
    if not has_complete_history_window(clean, years, asset_start_date=asset_start_date):
        return pd.NA
    start_candidates = clean[clean.index <= target_start]
    if start_candidates.empty:
        return pd.NA
    start_ts = start_candidates.index[-1]
    start_value = start_candidates.iloc[-1]
    elapsed_years = (end_ts - start_ts).days / 365.25
    if elapsed_years < max(min_years, years * 0.95):
        return pd.NA
    end_value = float(clean.iloc[-1])
    if start_value <= 0 or end_value <= 0:
        return pd.NA
    return (((end_value / start_value) ** (1 / elapsed_years)) - 1) * 100


def compute_ytd_return_from_series(series, asset_start_date=None):
    if series is None or len(series) < 2:
        return pd.NA
    clean = series.dropna().sort_index()
    if len(clean) < 2:
        return pd.NA
    end_ts = clean.index[-1]
    start_of_year = pd.Timestamp(year=end_ts.year, month=1, day=1)
    prior_window = clean[clean.index < start_of_year]
    current_window = clean[clean.index >= start_of_year]
    if current_window.empty:
        return pd.NA
    # A YTD label requires a prior year-end close; since-inception return is a
    # different metric and must not be substituted into this field.
    if prior_window.empty:
        return pd.NA
    if not pd.isna(asset_start_date):
        start_date = _normalize_history_date(asset_start_date)
        if pd.isna(start_date) or start_date > start_of_year - pd.Timedelta(days=1):
            return pd.NA
    start_value = prior_window.iloc[-1]
    end_value = current_window.iloc[-1]
    if float(start_value) <= 0 or float(end_value) <= 0:
        return pd.NA
    return ((float(end_value) / float(start_value)) - 1) * 100


def prior_or_same_trading_value(clean, target_date):
    if clean is None or clean.empty:
        return None, pd.NA
    target = pd.Timestamp(target_date).normalize()
    candidates = clean[clean.index <= target]
    if candidates.empty:
        return None, pd.NA
    return candidates.index[-1], candidates.iloc[-1]


def calendar_year_return_from_series(
    series,
    years=1,
    annualized=False,
    min_year_coverage=0.9,
    asset_start_date=None,
):
    if series is None or len(series) < 2:
        return pd.NA
    clean = series.dropna().sort_index()
    if len(clean) < 2:
        return pd.NA
    as_of = clean.index[-1]
    completed_year = as_of.year - 1
    start_year = completed_year - years + 1
    start_boundary = pd.Timestamp(year=start_year, month=1, day=1)
    end_boundary = pd.Timestamp(year=completed_year, month=12, day=31)
    if not pd.isna(asset_start_date):
        start_date = _normalize_history_date(asset_start_date)
        if pd.isna(start_date) or start_date > start_boundary:
            return pd.NA
    start_ts, start_value = prior_or_same_trading_value(clean, start_boundary)
    end_ts, end_value = prior_or_same_trading_value(clean, end_boundary)
    if start_ts is None or end_ts is None or start_ts >= end_ts:
        return pd.NA
    elapsed_years = (end_ts - start_ts).days / 365.25
    if elapsed_years < years * min_year_coverage:
        return pd.NA
    if float(start_value) <= 0 or float(end_value) <= 0:
        return pd.NA
    total_return = (float(end_value) / float(start_value)) - 1
    if annualized and elapsed_years > 0:
        return (((float(end_value) / float(start_value)) ** (1 / elapsed_years)) - 1) * 100
    return total_return * 100


def compute_trailing_one_year_total_return_from_series(series, asset_start_date=None):
    if series is None or len(series) < 2:
        return pd.NA
    clean = series.dropna().sort_index()
    if len(clean) < 2:
        return pd.NA
    end_ts = clean.index[-1]
    target_start = end_ts - pd.DateOffset(years=1)
    if not pd.isna(asset_start_date):
        start_date = _normalize_history_date(asset_start_date)
        if pd.isna(start_date) or start_date > target_start:
            return pd.NA
    start_ts, start_value = prior_or_same_trading_value(clean, target_start)
    end_value = clean.iloc[-1]
    if start_ts is None:
        return pd.NA
    elapsed_years = (end_ts - start_ts).days / 365.25
    if elapsed_years < 0.95:
        return pd.NA
    if float(start_value) <= 0 or float(end_value) <= 0:
        return pd.NA
    return ((float(end_value) / float(start_value)) - 1) * 100


def fetch_alpha_vantage_adjusted_close_series(ticker):
    cache_key = ticker
    if cache_key in ALPHA_VANTAGE_ADJ_CLOSE_CACHE:
        return ALPHA_VANTAGE_ADJ_CLOSE_CACHE[cache_key].copy()
    payload = fetch_alpha_vantage_json('TIME_SERIES_DAILY_ADJUSTED', ticker, outputsize='full')
    daily = payload.get('Time Series (Daily)') if isinstance(payload, dict) else None
    records = []
    for date_text, row in (daily or {}).items():
        adjusted_close = parse_number((row or {}).get('5. adjusted close'))
        if is_missing_value(adjusted_close):
            continue
        records.append((pd.to_datetime(date_text).normalize(), float(adjusted_close)))
    if not records:
        raise ValueError(f'Alpha Vantage adjusted close history unavailable for {ticker}')
    series = pd.Series(
        [value for _, value in records],
        index=[date for date, _ in records],
        dtype='float64',
    ).sort_index()
    ALPHA_VANTAGE_ADJ_CLOSE_CACHE[cache_key] = series.copy()
    return series


EQUITY_RETURN_METRIC_ORDER = [
    'YTD Total Return (%)',
    'Trailing 1-Year Total Return (%)',
    'Last Calendar Year Total Return (%)',
    'Last 2 Calendar Years Annualized Total Return (%)',
    'Last 3 Calendar Years Annualized Total Return (%)',
    'Last 5 Calendar Years Annualized Total Return (%)',
]


SPCX_SINCE_INCEPTION_YTD_TICKER = 'SPCX'


def compute_since_inception_return_from_series(series, asset_start_date=None):
    """Calculate a simple total return from the first eligible close to the latest close."""
    if series is None or len(series) < 2:
        return pd.NA
    clean = series.dropna().sort_index()
    if not pd.isna(asset_start_date):
        start_date = _normalize_history_date(asset_start_date)
        if not pd.isna(start_date):
            clean = clean[clean.index >= start_date]
    if len(clean) < 2:
        return pd.NA
    start_value = clean.iloc[0]
    end_value = clean.iloc[-1]
    if float(start_value) <= 0 or float(end_value) <= 0:
        return pd.NA
    return ((float(end_value) / float(start_value)) - 1) * 100


def compute_equity_return_metrics_from_series(series, asset_start_date=None, ticker=None):
    ytd_return = compute_ytd_return_from_series(series, asset_start_date=asset_start_date)
    if (
        str(ticker or '').strip().upper() == SPCX_SINCE_INCEPTION_YTD_TICKER
        and is_missing_value(ytd_return)
    ):
        ytd_return = compute_since_inception_return_from_series(
            series,
            asset_start_date=asset_start_date,
        )
    return {
        'YTD Total Return (%)': ytd_return,
        'Trailing 1-Year Total Return (%)': compute_trailing_one_year_total_return_from_series(series, asset_start_date=asset_start_date),
        'Last Calendar Year Total Return (%)': calendar_year_return_from_series(series, years=1, annualized=False, asset_start_date=asset_start_date),
        'Last 2 Calendar Years Annualized Total Return (%)': calendar_year_return_from_series(series, years=2, annualized=True, asset_start_date=asset_start_date),
        'Last 3 Calendar Years Annualized Total Return (%)': calendar_year_return_from_series(series, years=3, annualized=True, asset_start_date=asset_start_date),
        'Last 5 Calendar Years Annualized Total Return (%)': calendar_year_return_from_series(series, years=5, annualized=True, asset_start_date=asset_start_date),
    }


def extract_security_start_date_from_yahoo(yahoo_data):
    """Return Yahoo's first-trade date when the quote payload exposes it."""
    candidates = []

    def walk(value):
        if isinstance(value, dict):
            for key, item in value.items():
                if str(key).lower() in {'firsttradedateepochutc', 'firsttradedate'}:
                    candidate = item.get('raw') if isinstance(item, dict) else item
                    candidates.append(candidate)
                walk(item)
        elif isinstance(value, list):
            for item in value[:20]:
                walk(item)

    walk(yahoo_data or {})
    for candidate in candidates:
        parsed = parse_date_to_timestamp(candidate)
        if not pd.isna(parsed):
            return parsed
    return pd.NaT


def extract_equity_return_metrics(ticker, yahoo_data=None):
    source = None
    series = None
    for source_name, fetcher in (
        ('Yahoo adjusted close', lambda: fetch_yahoo_adjusted_close_series(ticker, years=6.5, interval='1d')),
        ('Alpha Vantage adjusted close', lambda: fetch_alpha_vantage_adjusted_close_series(ticker)),
    ):
        try:
            series = fetcher()
            source = source_name
            break
        except Exception as exc:
            print(f'[WARNING] {source_name} return-history fetch failed for {ticker}: {exc}')
    if series is None:
        return {}, {}

    asset_start_date = extract_security_start_date_from_yahoo(yahoo_data)
    standard_ytd_return = compute_ytd_return_from_series(
        series,
        asset_start_date=asset_start_date,
    )
    metrics = compute_equity_return_metrics_from_series(
        series,
        asset_start_date=asset_start_date,
        ticker=ticker,
    )
    as_of = series.dropna().sort_index().index[-1].date().isoformat()
    comments = {}
    for metric_name in EQUITY_RETURN_METRIC_ORDER:
        if metric_name in metrics and not is_missing_value(metrics[metric_name]):
            start_text = asset_start_date.date().isoformat() if not pd.isna(asset_start_date) else 'unknown'
            basis_text = 'adjusted close total-return calculation'
            if (
                metric_name == 'YTD Total Return (%)'
                and ticker.strip().upper() == SPCX_SINCE_INCEPTION_YTD_TICKER
                and is_missing_value(standard_ytd_return)
            ):
                basis_text = (
                    'SPCX exception: since-inception return from the first eligible '
                    'adjusted close'
                )
            comments[(metric_name, ticker)] = (
                f'{source}; {basis_text}; '
                f'asset start {start_text}; as of {as_of}.'
            )
    return metrics, comments


def compute_average_daily_volume_k_from_series(series, days=30):
    if series is None or len(series) == 0:
        return pd.NA
    clean = series.dropna().sort_index()
    if clean.empty:
        return pd.NA
    trailing = clean.tail(days)
    if trailing.empty:
        return pd.NA
    average_volume = trailing.mean()
    if pd.isna(average_volume):
        return pd.NA
    return round(float(average_volume) / 1000)


def fetch_fred_monthly_series(series_id=RISK_FREE_FRED_SERIES_ID):
    if series_id in FRED_SERIES_CACHE:
        return FRED_SERIES_CACHE[series_id].copy()
    if series_id in FRED_SERIES_FAILURES:
        raise ValueError(f'Risk-free series unavailable for {series_id} (already failed this run)')

    cached_series, cached_stale = get_cached_fred_series(series_id)
    if cached_series is not None and not cached_stale:
        FRED_SERIES_CACHE[series_id] = cached_series.copy()
        FRED_SERIES_CACHE_METADATA[series_id] = {
            'stale': False,
            'source': 'persistent_cache',
            'series_id': series_id,
            'observed_at': cached_series.index.max().date().isoformat(),
        }
        record_source_cache_hit('FRED')
        return cached_series.copy()

    if not should_attempt_global_source('FRED'):
        print(f'[WARNING] Skipping FRED {series_id} during source cooldown.')
        if series_id != RISK_FREE_FRED_SERIES_ID:
            if cached_series is not None:
                return cached_series.copy()
            raise ValueError(f'FRED source is in cooldown for {series_id}')

    try:
        if not should_attempt_global_source('FRED'):
            raise ValueError(f'FRED source is in cooldown for {series_id}')
        series = ticker_sources.fetch_fred_csv_series(
            series_id,
            timeout=FRED_REQUEST_TIMEOUT,
            http_get_func=http_get,
        )
        FRED_SERIES_CACHE[series_id] = series.copy()
        FRED_SERIES_CACHE_METADATA[series_id] = {
            'stale': False,
            'source': 'network',
            'series_id': series_id,
            'observed_at': series.index.max().date().isoformat(),
        }
        record_global_source_success('FRED')
        update_fred_series_cache(series_id, series)
        return series
    except Exception as fred_exc:
        fred_error = fred_exc
        record_global_source_failure('FRED', classify_source_exception(fred_exc))
        print(f'[WARNING] FRED fetch failed for {series_id}; trying U.S. Treasury fallback: {fred_exc}')

    if series_id != RISK_FREE_FRED_SERIES_ID:
        FRED_SERIES_FAILURES.add(series_id)
        if cached_series is not None:
            FRED_SERIES_CACHE[series_id] = cached_series.copy()
            FRED_SERIES_CACHE_METADATA[series_id] = {
                'stale': True,
                'source': 'persistent_cache',
                'series_id': series_id,
                'observed_at': cached_series.index.max().date().isoformat(),
            }
            return cached_series.copy()
        raise fred_error

    if series_id == RISK_FREE_FRED_SERIES_ID:
        try:
            series = ticker_sources.fetch_treasury_monthly_bill_series(
                years=TREASURY_FALLBACK_YEARS,
                timeout=TREASURY_REQUEST_TIMEOUT,
            )
            FRED_SERIES_CACHE[series_id] = series.copy()
            FRED_SERIES_CACHE_METADATA[series_id] = {
                'stale': False,
                'source': 'U.S. Treasury fallback',
                'series_id': series_id,
                'source_series': '13 WEEKS COUPON EQUIVALENT',
                'observed_at': series.index.max().date().isoformat(),
            }
            record_global_source_success('U.S. Treasury')
            update_fred_series_cache(series_id, series)
            print('[INFO] Restored TB3MS-equivalent risk-free data from U.S. Treasury.')
            return series
        except Exception as treasury_exc:
            record_global_source_failure('U.S. Treasury', classify_source_exception(treasury_exc))
            print(f'[WARNING] U.S. Treasury fallback failed for {series_id}: {treasury_exc}')

    if cached_series is not None:
        FRED_SERIES_CACHE[series_id] = cached_series.copy()
        FRED_SERIES_CACHE_METADATA[series_id] = {
            'stale': True,
            'source': 'persistent_cache_fallback',
            'series_id': series_id,
            'observed_at': cached_series.index.max().date().isoformat(),
        }
        print(f'[WARNING] Using stale risk-free cache for {series_id} after refresh failure.')
        return cached_series.copy()
    FRED_SERIES_FAILURES.add(series_id)
    raise ValueError(f'Risk-free series unavailable for {series_id}')


def compute_monthly_return_series(price_series):
    return ticker_calculations.compute_monthly_return_series(price_series)


def compute_monthly_risk_free_rate_series(index):
    fred_series = fetch_fred_monthly_series().copy()
    fred_series.index = fred_series.index.to_period('M').to_timestamp()
    fred_series = fred_series[~fred_series.index.duplicated(keep='last')]
    aligned = fred_series.reindex(index).ffill()
    monthly_rate = ((1 + (aligned / 100.0)) ** (1 / 12.0)) - 1
    return monthly_rate


def compute_max_drawdown_from_series(series):
    return ticker_calculations.compute_max_drawdown_from_series(series)


def compute_sharpe_ratio(monthly_returns, risk_free_monthly):
    return ticker_calculations.compute_sharpe_ratio(monthly_returns, risk_free_monthly)


def compute_sortino_ratio(monthly_returns, risk_free_monthly):
    return ticker_calculations.compute_sortino_ratio(monthly_returns, risk_free_monthly)


def _history_dependency_metadata(ticker, interval='1mo'):
    key = _yahoo_history_cache_key(yahoo_chart_symbol(ticker), interval)
    metadata = dict(YAHOO_HISTORY_CACHE_METADATA.get(key, {}))
    if metadata:
        return metadata
    return {
        'stale': False,
        'source': 'network',
        'observed_at': None,
    }


def _fred_dependency_metadata(series_id=RISK_FREE_FRED_SERIES_ID):
    metadata = dict(FRED_SERIES_CACHE_METADATA.get(series_id, {}))
    if metadata.get('observed_at') is None:
        entry = load_fred_series_cache().get(series_id, {})
        dates = entry.get('dates') if isinstance(entry, dict) else None
        if dates:
            metadata['observed_at'] = dates[-1]
    return metadata


def _record_risk_metric_quality(ticker, metrics, dependencies_by_metric):
    ticker_key = str(ticker).upper().strip()
    quality = {}
    for metric_name, dependencies in dependencies_by_metric.items():
        value = metrics.get(metric_name, pd.NA)
        normalized = {
            name: _dependency_quality(metadata)
            for name, metadata in dependencies.items()
        }
        combined = _combine_dependency_quality(normalized, _metric_present(value))
        quality[metric_name] = {
            **combined,
            'dependencies': normalized,
            'observed_at': max(
                (
                    item.get('observed_at')
                    for item in normalized.values()
                    if item.get('observed_at')
                ),
                default=None,
            ),
            'attempted_sources': [
                item.get('source')
                for item in normalized.values()
                if item.get('source') and item.get('source') != 'unknown'
            ],
        }
    RISK_METRIC_PROVENANCE[ticker_key] = quality


def format_exposure_summary(rows, prefix, max_items=3):
    formatted = []
    for name, weight in rows[:max_items]:
        name_text = str(name).strip()
        weight_text = str(weight).strip()
        if name_text and weight_text:
            formatted.append(f'{name_text} {weight_text}')
        elif name_text:
            formatted.append(name_text)
    if not formatted:
        return pd.NA
    return f'{prefix}: ' + '; '.join(formatted)


def describe_geographic_exposure(region, country_rows):
    top_countries = format_exposure_summary(country_rows, 'Top countries')
    if has_value(top_countries):
        if has_value(region):
            return f'Region focus: {region}. {top_countries}'
        return top_countries
    if has_value(region):
        return f'Region focus: {region}. Country breakdown unavailable from current sources.'
    return pd.NA


def compute_fund_risk_metrics(ticker, benchmark_label, asset_start_date=None):
    risk_history_years = RELATIVE_RETURN_LOOKBACK_YEARS + 1
    proxy_ticker = benchmark_proxy_ticker(ticker, benchmark_label)
    proxy_exactness = BENCHMARK_PROXY_EXACTNESS_BY_TICKER.get(
        text_or_empty(ticker).upper().strip(), 'unknown'
    )
    fund_history_error = None
    try:
        # Request one extra calendar year because Yahoo monthly observations
        # are month-start samples; an exact five-year request can otherwise
        # begin after the five-year cutoff by several weeks.
        fund_series = fetch_yahoo_adjusted_close_series(ticker, years=risk_history_years)
    except Exception as exc:
        fund_series = pd.Series(dtype='float64')
        fund_history_error = str(exc)
        if 'already failed this run' not in fund_history_error:
            print(f'[WARNING] Fund risk history unavailable for {ticker}: {exc}')

    history_complete = has_complete_history_window(
        fund_series,
        RELATIVE_RETURN_LOOKBACK_YEARS,
        asset_start_date=asset_start_date,
    )
    max_drawdown = pd.NA
    monthly_returns = pd.Series(dtype='float64')
    if history_complete:
        max_drawdown = compute_max_drawdown_from_series(fund_series)
        monthly_returns = compute_monthly_return_series(fund_series)

    risk_free_error = None
    if not monthly_returns.empty:
        try:
            risk_free_monthly = compute_monthly_risk_free_rate_series(monthly_returns.index)
        except Exception as exc:
            risk_free_monthly = pd.Series(dtype='float64')
            risk_free_error = str(exc)
            if 'already failed this run' not in risk_free_error:
                print(f'[WARNING] Risk-free history unavailable for {ticker}: {exc}')
    else:
        risk_free_monthly = pd.Series(dtype='float64')

    relative_return = pd.NA
    tracking_difference_1y = pd.NA
    benchmark_history_error = None
    benchmark_series = pd.Series(dtype='float64')
    if not is_missing_value(proxy_ticker) and proxy_exactness != 'non_exact':
        try:
            benchmark_series = fetch_yahoo_adjusted_close_series(
                proxy_ticker, years=risk_history_years
            )
            overlap_prices = pd.concat([fund_series, benchmark_series], axis=1, join='inner').dropna()
            if not overlap_prices.empty:
                fund_return = compute_trailing_annualized_return_from_series(
                    overlap_prices.iloc[:, 0],
                    years=RELATIVE_RETURN_LOOKBACK_YEARS,
                    asset_start_date=asset_start_date,
                )
                benchmark_return = compute_trailing_annualized_return_from_series(
                    overlap_prices.iloc[:, 1],
                    years=RELATIVE_RETURN_LOOKBACK_YEARS,
                )
                if not is_missing_value(fund_return) and not is_missing_value(benchmark_return):
                    relative_return = fund_return - benchmark_return
                fund_return_1y = compute_trailing_total_return_from_series(
                    overlap_prices.iloc[:, 0], years=1, asset_start_date=asset_start_date
                )
                benchmark_return_1y = compute_trailing_total_return_from_series(
                    overlap_prices.iloc[:, 1], years=1
                )
                if not is_missing_value(fund_return_1y) and not is_missing_value(benchmark_return_1y):
                    tracking_difference_1y = fund_return_1y - benchmark_return_1y
        except Exception as exc:
            benchmark_history_error = str(exc)
            if 'already failed this run' not in benchmark_history_error:
                print(f'[WARNING] Benchmark history unavailable for {ticker}: {exc}')

    metrics = {
        'Relative Return vs Benchmark (%)': relative_return,
        'Sharpe Ratio': compute_sharpe_ratio(monthly_returns, risk_free_monthly),
        'Sortino Ratio': compute_sortino_ratio(monthly_returns, risk_free_monthly),
        'Max Drawdown (%)': max_drawdown,
        'Tracking Difference vs Benchmark (1-Year, %)': tracking_difference_1y,
        'Benchmark Ticker': proxy_ticker,
    }
    fund_history_metadata = _history_dependency_metadata(ticker)
    if fund_history_error:
        fund_history_metadata.update({
            'source': 'Yahoo chart',
            'failed': True,
            'error': fund_history_error,
        })
    if is_missing_value(proxy_ticker):
        benchmark_history_metadata = {
            'not_applicable': True,
            'source': 'benchmark mapping unavailable',
        }
    elif proxy_exactness == 'non_exact':
        benchmark_history_metadata = {
            'not_applicable': True,
            'source': f'non-exact ETF proxy {proxy_ticker}',
            'proxy_exactness': proxy_exactness,
            'proxy_ticker': proxy_ticker,
        }
    else:
        benchmark_history_metadata = _history_dependency_metadata(proxy_ticker)
    if benchmark_history_error:
        benchmark_history_metadata.update({
            'source': 'Yahoo chart',
            'failed': True,
            'error': benchmark_history_error,
        })
    benchmark_history_metadata['proxy_exactness'] = proxy_exactness
    benchmark_history_metadata['proxy_ticker'] = proxy_ticker
    if risk_free_error:
        risk_free_metadata = {
            'source': 'FRED / U.S. Treasury',
            'failed': True,
            'error': risk_free_error,
        }
    elif monthly_returns.empty:
        risk_free_metadata = {
            'not_applicable': True,
            'source': 'monthly fund history unavailable',
        }
    else:
        risk_free_metadata = _fred_dependency_metadata()
    _record_risk_metric_quality(
        ticker,
        metrics,
        {
            'Relative Return vs Benchmark (%)': {
                'fund_history': fund_history_metadata,
                'benchmark_history': benchmark_history_metadata,
            },
            'Tracking Difference vs Benchmark (1-Year, %)': {
                'fund_history': fund_history_metadata,
                'benchmark_history': benchmark_history_metadata,
            },
            'Sharpe Ratio': {
                'fund_history': fund_history_metadata,
                'risk_free_rate': risk_free_metadata,
            },
            'Sortino Ratio': {
                'fund_history': fund_history_metadata,
                'risk_free_rate': risk_free_metadata,
            },
            'Max Drawdown (%)': {
                'fund_history': fund_history_metadata,
            },
        },
    )
    return metrics


def compute_relative_return_vs_benchmark(ticker, benchmark_label):
    return compute_fund_risk_metrics(ticker, benchmark_label).get('Relative Return vs Benchmark (%)', pd.NA)


def count_analyst_actions(history, days):
    # Analyst columns are labeled in calendar days.  Yahoo often timestamps a
    # report near the end of the cutoff date, so a rolling-second cutoff can
    # incorrectly exclude a valid event from the labeled window.
    cutoff_date = datetime.now(timezone.utc).date() - timedelta(days=days)
    upgrades = 0
    downgrades = 0
    for event in history or []:
        ts = event.get('epochGradeDate')
        if not ts:
            continue
        try:
            timestamp = float(ts)
            if timestamp > 10**12:
                timestamp /= 1000.0
            event_date = datetime.fromtimestamp(timestamp, timezone.utc).date()
        except (TypeError, ValueError, OverflowError, OSError):
            continue
        if event_date < cutoff_date:
            continue
        action = str(event.get('action', '')).strip().lower()
        if action in {'up', 'upgrade'}:
            upgrades += 1
        elif action in {'down', 'downgrade'}:
            downgrades += 1
    return upgrades, downgrades


def extract_yahoo_analyst_history(data):
    """Return Yahoo's explicitly supplied history, or None when unavailable.

    Yahoo has used both ``upgradeDowngradeHistoryLatest`` and the older
    ``upgradeDowngradeHistory`` field.  An absent field is not equivalent to
    an empty history: callers must preserve that distinction so a schema
    change cannot silently become a false zero count.
    """
    for field_name in ('upgradeDowngradeHistoryLatest', 'upgradeDowngradeHistory'):
        payload = (data or {}).get(field_name)
        if not isinstance(payload, dict):
            continue
        history = payload.get('history')
        if isinstance(history, list):
            return history
    return None


def format_recommendation_key(value):
    if value is None or value is pd.NA:
        return pd.NA
    text = str(value).replace('-', ' ').strip()
    return text.title() if text else pd.NA


def compute_market_cap_billions(price, shares_outstanding):
    if price is pd.NA or shares_outstanding is pd.NA:
        return pd.NA
    try:
        if pd.isna(price) or pd.isna(shares_outstanding):
            return pd.NA
    except Exception:
        pass
    if shares_outstanding in (0, None):
        return pd.NA
    return (float(price) * float(shares_outstanding)) / 1_000_000_000


def extract_equity_metrics(ticker, yahoo_data=None):
    if yahoo_data is None:
        try:
            data = get_yahoo_quote_summary(ticker)
        except Exception as exc:
            print(f'[WARNING] Yahoo quote summary fetch failed for {ticker}: {exc}')
            data = {}
    else:
        data = yahoo_data
    sector = quote_summary_value(data, 'summaryProfile', 'sector')
    industry = quote_summary_value(data, 'summaryProfile', 'industry')
    market_price = extract_latest_stock_price(data)
    shares_outstanding = first_present(
        quote_summary_value(data, 'defaultKeyStatistics', 'sharesOutstanding'),
        quote_summary_value(data, 'price', 'sharesOutstanding'),
    )
    market_cap = first_present(
        safe_div(quote_summary_value(data, 'price', 'marketCap'), 1_000_000_000),
        compute_market_cap_billions(market_price, shares_outstanding),
    )
    total_revenue = quote_summary_value(data, 'financialData', 'totalRevenue')
    free_cash_flow = quote_summary_value(data, 'financialData', 'freeCashflow')
    upgrade_history = extract_yahoo_analyst_history(data)
    if upgrade_history is None:
        upgrades_7 = downgrades_7 = upgrades_30 = downgrades_30 = pd.NA
    else:
        upgrades_7, downgrades_7 = count_analyst_actions(upgrade_history, 7)
        upgrades_30, downgrades_30 = count_analyst_actions(upgrade_history, 30)

    revenue_growth = quote_summary_value(data, 'financialData', 'revenueGrowth')
    gross_margin = quote_summary_value(data, 'financialData', 'grossMargins')
    operating_margin = quote_summary_value(data, 'financialData', 'operatingMargins')
    net_margin = first_present(
        quote_summary_value(data, 'defaultKeyStatistics', 'profitMargins'),
        quote_summary_value(data, 'financialData', 'profitMargins'),
    )
    trailing_eps = first_present(
        quote_summary_value(data, 'defaultKeyStatistics', 'trailingEps'),
        quote_summary_value(data, 'financialData', 'currentEps'),
    )
    roe = quote_summary_value(data, 'financialData', 'returnOnEquity')
    dividend_yield = quote_summary_value(data, 'summaryDetail', 'dividendYield')
    payout_ratio = quote_summary_value(data, 'summaryDetail', 'payoutRatio')
    return_metrics, _ = extract_equity_return_metrics(ticker, yahoo_data=data)

    metrics = {
        'Sector / Industry': ' / '.join([str(part).strip() for part in [sector, industry] if not is_missing_value(part) and str(part).strip()]) or pd.NA,
        'Market Cap (USD Billions)': market_cap,
        'Latest Stock Price': market_price,
        'Price-to-Earnings (Trailing)': first_present(
            quote_summary_value(data, 'summaryDetail', 'trailingPE'),
            quote_summary_value(data, 'defaultKeyStatistics', 'trailingPE'),
        ),
        'Price-to-Earnings (Forward)': first_present(
            quote_summary_value(data, 'summaryDetail', 'forwardPE'),
            quote_summary_value(data, 'defaultKeyStatistics', 'forwardPE'),
        ),
        'Price-to-Sales (TTM)': quote_summary_value(data, 'defaultKeyStatistics', 'priceToSalesTrailing12Months'),
        'Price-to-Book': quote_summary_value(data, 'defaultKeyStatistics', 'priceToBook'),
        'EV/EBITDA': quote_summary_value(data, 'defaultKeyStatistics', 'enterpriseToEbitda'),
        'Revenue (TTM, USD Billions)': safe_div(total_revenue, 1_000_000_000),
        'Revenue Growth (YoY %)': safe_div(revenue_growth, 0.01),
        'Gross Margin (%)': safe_div(gross_margin, 0.01),
        'Operating Margin (%)': safe_div(operating_margin, 0.01),
        'Net Margin (%)': safe_div(net_margin, 0.01),
        'EPS (Trailing)': trailing_eps,
        'EPS (Forward)': quote_summary_value(data, 'defaultKeyStatistics', 'forwardEps'),
        'Free Cash Flow (TTM, USD Billions)': safe_div(free_cash_flow, 1_000_000_000),
        'Free Cash Flow Yield (%)': safe_div(safe_div(free_cash_flow, market_cap * 1_000_000_000 if market_cap is not pd.NA else pd.NA), 0.01),
        'Free Cash Flow Growth (YoY %)': pd.NA,
        'PEG Ratio': quote_summary_value(data, 'defaultKeyStatistics', 'pegRatio'),
        'Debt-to-Equity Ratio': quote_summary_value(data, 'financialData', 'debtToEquity'),
        'Return on Equity (%)': safe_div(roe, 0.01),
        'Dividend Yield (%)': safe_div(dividend_yield, 0.01),
        'Dividend Payout Ratio (%)': safe_div(payout_ratio, 0.01),
        'YTD Total Return (%)': return_metrics.get('YTD Total Return (%)', pd.NA),
        'Trailing 1-Year Total Return (%)': return_metrics.get('Trailing 1-Year Total Return (%)', pd.NA),
        'Last Calendar Year Total Return (%)': return_metrics.get('Last Calendar Year Total Return (%)', pd.NA),
        'Last 2 Calendar Years Annualized Total Return (%)': return_metrics.get('Last 2 Calendar Years Annualized Total Return (%)', pd.NA),
        'Last 3 Calendar Years Annualized Total Return (%)': return_metrics.get('Last 3 Calendar Years Annualized Total Return (%)', pd.NA),
        'Last 5 Calendar Years Annualized Total Return (%)': return_metrics.get('Last 5 Calendar Years Annualized Total Return (%)', pd.NA),
        'Analyst Upgrades (Last 7 Calendar Days)': upgrades_7,
        'Analyst Downgrades (Last 7 Calendar Days)': downgrades_7,
        'Analyst Upgrades (Last 30 Days)': upgrades_30,
        'Analyst Downgrades (Last 30 Days)': downgrades_30,
        'Consensus Analyst Rating': format_recommendation_key(quote_summary_value(data, 'financialData', 'recommendationKey')),
        '52-Week High': quote_summary_value(data, 'summaryDetail', 'fiftyTwoWeekHigh'),
        '52-Week Low': quote_summary_value(data, 'summaryDetail', 'fiftyTwoWeekLow'),
    }

    return {k: v for k, v in metrics.items() if k in EQUITY_METRICS}


def extract_equity_metrics_validated(ticker):
    try:
        yahoo_data = get_yahoo_quote_summary(ticker)
    except Exception:
        yahoo_data = {}
    metrics = extract_equity_metrics(ticker, yahoo_data=yahoo_data)
    yahoo_secondary_metrics = extract_equity_secondary_metrics_from_yahoo(yahoo_data)
    metrics, edgar_notes = apply_edgar_primary_metric_rules(ticker, metrics, yahoo_secondary_metrics)
    metrics, validation_notes = apply_equity_validation_rules(ticker, metrics, yahoo_data=yahoo_data)
    edgar_notes.update(validation_notes)
    _, return_notes = extract_equity_return_metrics(ticker, yahoo_data=yahoo_data)
    edgar_notes.update(return_notes)
    return metrics, edgar_notes


def extract_equity_metrics_from_stockanalysis(ticker):
    yahoo_data = None
    try:
        yahoo_data = get_yahoo_quote_summary(ticker)
    except Exception:
        yahoo_data = None

    soup, _ = get_stockanalysis_soup(ticker, ['stocks'])
    rows = extract_two_col_rows(soup)
    company_soup, _ = get_stockanalysis_soup(ticker, ['stocks'], 'company/')
    company_rows = extract_two_col_rows(company_soup)
    stats_soup, _ = get_stockanalysis_soup(ticker, ['stocks'], 'statistics/')
    stats_rows = extract_two_col_rows(stats_soup)
    financials_soup, _ = get_stockanalysis_soup(ticker, ['stocks'], 'financials/')

    sector = company_rows.get('Sector', pd.NA)
    industry = company_rows.get('Industry', pd.NA)

    market_cap_text = text_or_empty(first_present(rows.get('Market Cap'), stats_rows.get('Market Cap'), '')).split()
    market_value_text = text_or_empty(rows.get('Market Value', '')).split()
    revenue_text = text_or_empty(rows.get('Revenue (ttm)', '')).split()
    shares_outstanding = first_present(
        parse_compact_number(stats_rows.get('Shares Outstanding')),
        parse_compact_number(stats_rows.get('Current Share Class')),
    )
    yahoo_market_price = extract_latest_stock_price(yahoo_data) if yahoo_data else pd.NA
    market_cap = first_present(
        compute_market_cap_billions(yahoo_market_price, shares_outstanding),
        parse_billions(market_cap_text[0]) if market_cap_text else pd.NA,
        parse_billions(market_value_text[0]) if market_value_text else pd.NA,
    )
    revenue = parse_billions(revenue_text[0]) if revenue_text else pd.NA
    dividend_match = re.search(r'\(([-+]?\d+(?:\.\d+)?)%\)', str(rows.get('Dividend', '')))
    range_match = re.match(r'([-+]?\d+(?:\.\d+)?)\s*-\s*([-+]?\d+(?:\.\d+)?)', str(rows.get('52-Week Range', '')))

    metrics = {
        'Sector / Industry': ' / '.join([part for part in [sector, industry] if part is not pd.NA]) or pd.NA,
        'Market Cap (USD Billions)': market_cap,
        'Latest Stock Price': first_present(
            yahoo_market_price,
            parse_number(rows.get('Price')),
            parse_number(stats_rows.get('Stock Price')),
            parse_number(stats_rows.get('Price')),
        ),
        'Price-to-Earnings (Trailing)': parse_number(first_present(rows.get('PE Ratio'), stats_rows.get('PE Ratio'))),
        'Price-to-Earnings (Forward)': parse_number(first_present(rows.get('Forward PE'), stats_rows.get('Forward PE'))),
        'Price-to-Sales (TTM)': parse_number(stats_rows.get('PS Ratio')),
        'Price-to-Book': parse_number(stats_rows.get('PB Ratio')),
        'EV/EBITDA': parse_number(stats_rows.get('EV / EBITDA')),
        'Revenue (TTM, USD Billions)': revenue,
        'Revenue Growth (YoY %)': first_present(
            parse_percent(stats_rows.get('Revenue Growth (YoY)')),
            extract_stockanalysis_series_value(financials_soup, 'Revenue Growth (YoY)'),
        ),
        'Gross Margin (%)': parse_percent(stats_rows.get('Gross Margin')),
        'Operating Margin (%)': parse_percent(stats_rows.get('Operating Margin')),
        'Net Margin (%)': parse_percent(first_present(stats_rows.get('Profit Margin'), stats_rows.get('Net Margin'))),
        'EPS (Trailing)': first_present(
            parse_number(stats_rows.get('Earnings Per Share (EPS)')),
            parse_number((str(rows.get('EPS', '')).split() or [''])[0]),
            parse_number(quote_summary_value(yahoo_data, 'defaultKeyStatistics', 'trailingEps')) if yahoo_data else pd.NA,
            parse_number(quote_summary_value(yahoo_data, 'financialData', 'currentEps')) if yahoo_data else pd.NA,
        ),
        'EPS (Forward)': parse_number(stats_rows.get('EPS Next Y')),
        'Free Cash Flow (TTM, USD Billions)': parse_billions(stats_rows.get('Free Cash Flow')),
        'Free Cash Flow Yield (%)': parse_percent(stats_rows.get('FCF Yield')),
        'Free Cash Flow Growth (YoY %)': first_present(
            parse_percent(stats_rows.get('Free Cash Flow Growth')),
            extract_stockanalysis_series_value(financials_soup, 'Free Cash Flow Growth'),
        ),
        'PEG Ratio': parse_number(stats_rows.get('PEG Ratio')),
        'Debt-to-Equity Ratio': parse_number(stats_rows.get('Debt / Equity')),
        'Return on Equity (%)': parse_percent(stats_rows.get('Return on Equity (ROE)')),
        'Dividend Yield (%)': float(dividend_match.group(1)) if dividend_match else pd.NA,
        'Dividend Payout Ratio (%)': parse_percent(stats_rows.get('Payout Ratio')),
        'Analyst Upgrades (Last 7 Calendar Days)': pd.NA,
        'Analyst Downgrades (Last 7 Calendar Days)': pd.NA,
        'Analyst Upgrades (Last 30 Days)': pd.NA,
        'Analyst Downgrades (Last 30 Days)': pd.NA,
        'Consensus Analyst Rating': rows.get('Analysts', pd.NA),
        '52-Week High': parse_number(range_match.group(2)) if range_match else pd.NA,
        '52-Week Low': parse_number(range_match.group(1)) if range_match else pd.NA,
    }
    return {k: v for k, v in metrics.items() if k in EQUITY_METRICS}


def stockanalysis_url(ticker, kind, suffix=''):
    return ticker_sources.stockanalysis_url(
        ticker,
        kind,
        suffix,
        aliases=STOCKANALYSIS_TICKER_ALIASES,
    )


def get_stockanalysis_soup(ticker, kinds, suffix=''):
    return ticker_sources.get_stockanalysis_soup(
        ticker,
        kinds,
        suffix,
        aliases=STOCKANALYSIS_TICKER_ALIASES,
        parser=DEFAULT_BS_PARSER,
        http_get_func=http_get,
    )


def stockanalysis_overview_kinds(vehicle_type):
    return ['etf', 'stocks'] if vehicle_type == 'ETF' else ['stocks']


def extract_stockanalysis_overview(ticker, kinds=None):
    return ticker_sources.extract_stockanalysis_overview(
        ticker,
        kinds or ['stocks'],
        aliases=STOCKANALYSIS_TICKER_ALIASES,
        parser=DEFAULT_BS_PARSER,
        http_get_func=http_get,
    )


def extract_stockanalysis_dividends(ticker, kind):
    return ticker_sources.extract_stockanalysis_dividends(
        ticker,
        kind,
        aliases=STOCKANALYSIS_TICKER_ALIASES,
        parser=DEFAULT_BS_PARSER,
        http_get_func=http_get,
    )


def extract_barchart_overview_text(ticker):
    return ticker_sources.extract_barchart_text(
        ticker,
        'overview',
        http_get_func=http_get,
        parser=DEFAULT_BS_PARSER,
    )


def extract_barchart_performance_text(ticker):
    return ticker_sources.extract_barchart_text(
        ticker,
        'performance',
        http_get_func=http_get,
        parser=DEFAULT_BS_PARSER,
    )


def barchart_field(text, label):
    match = re.search(rf'{re.escape(label)}\s*\|\s*([^|]+)', text, re.IGNORECASE)
    return match.group(1).strip() if match else pd.NA


def barchart_dividend_yield(text):
    match = re.search(r'Annual Dividend & Yield\s*\|\s*[^|]*\(([-+]?\d+(?:\.\d+)?)%\)', text, re.IGNORECASE)
    if not match:
        match = re.search(r'Yield\s*\|\s*[^|]*\(([-+]?\d+(?:\.\d+)?)%\)', text, re.IGNORECASE)
    return float(match.group(1)) if match else pd.NA


def extract_barchart_period_return(text, label):
    match = re.search(
        rf'{re.escape(label)}\s*\|\s*[^|]+\|\s*[^|]+\|\s*on\s+[^|]+\|\s*[^|]+\|\s*[^|]+\|\s*on\s+[^|]+\|\s*[-+]?\d+(?:\.\d+)?\s*\|\s*\(([-+]?\d+(?:\.\d+)?)%\)',
        text,
        re.IGNORECASE,
    )
    if match:
        return float(match.group(1))
    return pd.NA


def extract_cefconnect_data(ticker):
    return ticker_sources.extract_cefconnect_data(
        ticker,
        http_get_func=http_get,
        parser=DEFAULT_BS_PARSER,
    )


def annualize_return(total_return_pct, years):
    if total_return_pct is pd.NA:
        return pd.NA
    try:
        total_return = float(total_return_pct) / 100.0
    except Exception:
        return pd.NA
    if total_return <= -1:
        return pd.NA
    return (((1 + total_return) ** (1 / years)) - 1) * 100


def determine_fund_style(overview):
    about = overview.get('about', '').lower()
    if 'actively managed' in about or 'actively-managed' in about:
        return 'Active'
    if overview['label_pairs'].get('Index Tracked') or 'tracks an index' in about or 'index' in about:
        return 'Passive'
    return pd.NA


def normalize_symbol(value):
    return re.sub(r'[^A-Z.]', '', text_or_empty(value).upper())


def extract_stockanalysis_holdings(ticker, kind):
    try:
        soup, _ = get_stockanalysis_soup(ticker, [kind], 'holdings/')
    except requests.RequestException:
        return []

    table_rows = []
    header_seen = False
    for tr in soup.find_all('tr'):
        cells = [cell.get_text(' ', strip=True) for cell in tr.find_all(['td', 'th'])]
        if not cells:
            continue
        lowered = [cell.lower() for cell in cells]
        if any('symbol' in cell for cell in lowered) and any('weight' in cell for cell in lowered):
            header_seen = True
            continue
        if not header_seen:
            continue
        if len(cells) < 4:
            break
        # Normalize to the same [name, symbol, weight] shape used by top_holdings.
        table_rows.append([cells[2], cells[1], cells[3]])
    soup.decompose()
    return table_rows


def normalize_holding_rows(rows):
    normalized = []
    for row in rows or []:
        if len(row) < 3:
            continue
        symbol = normalize_symbol(row[1])
        weight = parse_percent(row[2])
        if not symbol or weight is pd.NA or pd.isna(weight) or weight <= 0:
            continue
        normalized.append((symbol, float(weight)))
    return normalized


CONSTITUENT_ROE_CACHE = {}
CONSTITUENT_TRAILING_PE_CACHE = {}


def _persistent_constituent_metric(symbol, metric_name, source_name):
    cached = CONSTITUENT_METRIC_CACHE.get(symbol, metric_name)
    if cached is None:
        return None
    if cached.get('status') == 'fresh':
        record_source_cache_hit(source_name)
        return cached.get('value')
    # A stale value is only a fallback; the caller should attempt the source
    # before using it. This distinction avoids silently extending its age.
    return cached


def fetch_equity_roe_percent(symbol):
    clean_symbol = normalize_symbol(symbol)
    if not clean_symbol:
        return pd.NA
    if clean_symbol in CONSTITUENT_ROE_CACHE:
        return CONSTITUENT_ROE_CACHE[clean_symbol]

    with _singleflight_lock('constituent ROE', clean_symbol):
        if clean_symbol in CONSTITUENT_ROE_CACHE:
            return CONSTITUENT_ROE_CACHE[clean_symbol]
        cached = _persistent_constituent_metric(clean_symbol, 'Return on Equity (%)', 'Stock Analysis')
        if cached is not None and not isinstance(cached, dict):
            value = parse_percent(cached)
            CONSTITUENT_ROE_CACHE[clean_symbol] = value
            return value

        try:
            stats_soup, _ = get_stockanalysis_soup(clean_symbol, ['stocks'], 'statistics/')
            stats_rows = extract_two_col_rows(stats_soup)
            value = parse_percent(stats_rows.get('Return on Equity (ROE)'))
            stats_soup.decompose()
            if not is_missing_value(value):
                CONSTITUENT_METRIC_CACHE.put(
                    clean_symbol,
                    'Return on Equity (%)',
                    value,
                    source='Stock Analysis',
                )
        except Exception:
            value = pd.NA
            if isinstance(cached, dict):
                value = parse_percent(cached.get('value'))
        CONSTITUENT_ROE_CACHE[clean_symbol] = value
        return value


def fetch_equity_trailing_pe(symbol):
    clean_symbol = normalize_symbol(symbol)
    if not clean_symbol:
        return pd.NA
    if clean_symbol in CONSTITUENT_TRAILING_PE_CACHE:
        return CONSTITUENT_TRAILING_PE_CACHE[clean_symbol]

    with _singleflight_lock('constituent trailing PE', clean_symbol):
        if clean_symbol in CONSTITUENT_TRAILING_PE_CACHE:
            return CONSTITUENT_TRAILING_PE_CACHE[clean_symbol]
        cached = _persistent_constituent_metric(clean_symbol, 'Trailing P/E', 'Yahoo quoteSummary')
        if cached is not None and not isinstance(cached, dict):
            value = parse_number(cached)
            CONSTITUENT_TRAILING_PE_CACHE[clean_symbol] = value
            return value

        try:
            yahoo_data = get_yahoo_quote_summary(clean_symbol)
            value = first_present(
                quote_summary_value(yahoo_data, 'summaryDetail', 'trailingPE'),
                quote_summary_value(yahoo_data, 'defaultKeyStatistics', 'trailingPE'),
            )
            value = parse_number(value)
            if not is_missing_value(value):
                CONSTITUENT_METRIC_CACHE.put(
                    clean_symbol,
                    'Trailing P/E',
                    value,
                    source='Yahoo quoteSummary',
                )
        except Exception:
            value = pd.NA
            if isinstance(cached, dict):
                value = parse_number(cached.get('value'))
        CONSTITUENT_TRAILING_PE_CACHE[clean_symbol] = value
        return value


def estimate_portfolio_roe(full_holdings, top_holdings):
    source_rows = normalize_holding_rows(full_holdings)
    source_kind = 'full holdings'
    if not source_rows:
        source_rows = normalize_holding_rows(top_holdings)
        source_kind = 'top holdings'
    if not source_rows:
        return pd.NA

    covered_weight = 0.0
    weighted_roe_sum = 0.0
    roe_values = parallel_map_ordered(
        fetch_equity_roe_percent,
        [symbol for symbol, _ in source_rows],
    )
    for (_, weight), roe in zip(source_rows, roe_values):
        if roe is pd.NA or pd.isna(roe):
            continue
        covered_weight += weight
        weighted_roe_sum += (weight * float(roe))

    if covered_weight < PORTFOLIO_ROE_MIN_COVERAGE_PCT:
        return pd.NA

    # Normalize by covered holdings weight to avoid imputing uncovered holdings.
    return weighted_roe_sum / covered_weight


def estimate_portfolio_trailing_pe(full_holdings, top_holdings):
    def _estimate(rows):
        source_rows = normalize_holding_rows(rows)
        if not source_rows:
            return pd.NA

        covered_weight = 0.0
        weighted_pe_sum = 0.0
        trailing_pe_values = parallel_map_ordered(
            fetch_equity_trailing_pe,
            [symbol for symbol, _ in source_rows],
        )
        for (_, weight), trailing_pe in zip(source_rows, trailing_pe_values):
            if trailing_pe is pd.NA or pd.isna(trailing_pe) or float(trailing_pe) <= 0:
                continue
            covered_weight += weight
            weighted_pe_sum += (weight * float(trailing_pe))

        if covered_weight < PORTFOLIO_PE_MIN_COVERAGE_PCT:
            return pd.NA

        return weighted_pe_sum / covered_weight

    return first_present(_estimate(full_holdings), _estimate(top_holdings))


def normalize_text_spaces(value):
    return re.sub(r'\s+', ' ', text_or_empty(value)).strip()


def is_bond_fund(classification_text):
    text = normalize_text_spaces(classification_text).lower()
    keywords = (
        'bond',
        'fixed income',
        'treasury',
        'corporate',
        'municipal',
        'mortgage',
        'duration',
        'maturity',
        'aggregate',
        'government',
        'credit',
        'high yield',
        'ultra-short',
        'intermediate-term',
        'long-term',
    )
    return any(word in text for word in keywords)


def is_non_equity_fund(classification_text):
    text = normalize_text_spaces(classification_text).lower()
    keywords = ('gold', 'commodity', 'futures', 'currency', 'crypto', 'bitcoin', 'silver')
    return any(word in text for word in keywords)


def issuer_family_from_home_page(home_page_url):
    cleaned_url = clean_home_page_url(home_page_url)
    if is_missing_value(cleaned_url):
        return ''
    domain = urlparse(cleaned_url).netloc.lower()
    if 'blackrock.com' in domain or 'ishares.com' in domain:
        return 'blackrock'
    if 'vaneck.com' in domain or 'onlineprospectus.net' in domain:
        return 'vaneck'
    if 'franklintempleton.com' in domain or 'franklintempletonprod.widen.net' in domain:
        return 'franklin'
    return domain


def allowed_document_domains(home_page_url, issuer_family=''):
    cleaned_url = clean_home_page_url(home_page_url)
    domains = set()
    if not is_missing_value(cleaned_url):
        domains.add(urlparse(cleaned_url).netloc.lower())
    family = text_or_empty(issuer_family).strip().lower()
    if family == 'vaneck':
        domains.update({'vaneck.com', 'www.vaneck.com', 'vaneck.onlineprospectus.net'})
    elif family == 'blackrock':
        domains.update({'blackrock.com', 'www.blackrock.com', 'ishares.com', 'www.ishares.com'})
    elif family == 'franklin':
        domains.update({'franklintempleton.com', 'www.franklintempleton.com', 'franklintempletonprod.widen.net'})
    return domains


def document_link_priority(label, url, issuer_family=''):
    blob = f'{normalize_text_spaces(label).lower()} {text_or_empty(url).lower()}'
    score = 0
    boosts = {
        'fact sheet': 120,
        'factsheet': 120,
        'summary prospectus': 110,
        'statutory prospectus': 105,
        'prospectus': 100,
        'annual report': 80,
        'semi-annual report': 75,
        'product literature': 70,
        'documents': 40,
        'download': 20,
    }
    for token, value in boosts.items():
        if token in blob:
            score = max(score, value)
    if '.pdf' in blob:
        score += 5
    family = text_or_empty(issuer_family).strip().lower()
    if score > 0 and family == 'vaneck' and 'onlineprospectus' in blob:
        score += 15
    return score


def home_page_product_tokens(home_page_url):
    cleaned_url = clean_home_page_url(home_page_url)
    if is_missing_value(cleaned_url):
        return set()
    path = urlparse(cleaned_url).path.lower()
    raw_tokens = re.findall(r'[a-z0-9]+', path)
    stop_words = {
        'us', 'en', 'individual', 'investments', 'investment', 'products', 'product', 'overview', 'options',
        'exchange', 'traded', 'funds', 'fund', 'etf', 'closed', 'end', 'class', 'shareclass', 'singlclass',
        'resources', 'library', 'literature', 'productliterature', 'blackrock', 'vaneck', 'franklin', 'templeton', 'ishares'
    }
    return {token for token in raw_tokens if len(token) >= 3 and token not in stop_words}


def document_matches_product(home_page_url, document_url, label=''):
    cleaned_home = clean_home_page_url(home_page_url)
    cleaned_doc = clean_home_page_url(document_url)
    if is_missing_value(cleaned_home) or is_missing_value(cleaned_doc):
        return False
    if cleaned_doc.split('#', 1)[0] == cleaned_home.split('#', 1)[0]:
        return True
    tokens = home_page_product_tokens(cleaned_home)
    if not tokens:
        return True
    blob = f'{cleaned_doc.lower()} {normalize_text_spaces(label).lower()}'
    return any(token in blob for token in tokens)


def discover_official_fund_documents(home_page_url, page_html):
    cleaned_home = clean_home_page_url(home_page_url)
    if is_missing_value(cleaned_home) or not page_html:
        return []
    issuer_family = issuer_family_from_home_page(cleaned_home)
    allowed_domains = allowed_document_domains(cleaned_home, issuer_family)
    soup = BeautifulSoup(page_html, DEFAULT_BS_PARSER)
    discovered = {}

    def maybe_add(url, label=''):
        cleaned_url = clean_home_page_url(urljoin(cleaned_home, text_or_empty(url)))
        if is_missing_value(cleaned_url):
            return
        parsed = urlparse(cleaned_url)
        host = parsed.netloc.lower()
        if allowed_domains and host not in allowed_domains:
            return
        score = document_link_priority(label, cleaned_url, issuer_family)
        if score <= 0:
            return
        if not document_matches_product(cleaned_home, cleaned_url, label):
            return
        existing = discovered.get(cleaned_url)
        kind = 'pdf' if cleaned_url.lower().endswith('.pdf') else 'html'
        candidate = {
            'url': cleaned_url,
            'label': normalize_text_spaces(label),
            'kind': kind,
            '_score': score,
        }
        if existing is None or candidate['_score'] > existing['_score']:
            discovered[cleaned_url] = candidate

    for anchor in soup.find_all('a', href=True):
        maybe_add(anchor.get('href'), anchor.get_text(' ', strip=True))

    url_pattern = r'(https?://[^\s"\'<>]+|/[A-Za-z0-9_./?=#%\-]+(?:pdf|html|php)[^\s"\'<>]*)'
    for match in re.finditer(url_pattern, page_html, re.I):
        maybe_add(match.group(1), '')

    documents = list(discovered.values())
    documents.sort(key=lambda item: (-item.get('_score', 0), item.get('kind') != 'html', item.get('url', '')))
    trimmed = [{k: v for k, v in item.items() if k != '_score'} for item in documents[:8]]
    update_fund_issuer_document_cache(cleaned_home, issuer_family, trimmed)
    return trimmed


def fetch_document_text(document_url, kind='html'):
    cleaned_url = clean_home_page_url(document_url)
    if is_missing_value(cleaned_url):
        return '', ''
    try:
        response = http_get(cleaned_url)
        response.raise_for_status()
    except requests.RequestException:
        return '', ''
    if text_or_empty(kind).lower() == 'pdf':
        return '', ''
    html_text = response.text or ''
    soup = BeautifulSoup(html_text, DEFAULT_BS_PARSER)
    text = soup.get_text(' ', strip=True)
    soup.decompose()
    return text, html_text


def extract_official_fund_source_text(home_page_url):
    cache_key = '' if is_missing_value(home_page_url) else str(home_page_url).strip()
    if not has_value(home_page_url):
        return ''

    if not should_attempt_global_source('Official issuer page'):
        cached_payload = OFFICIAL_FUND_SOURCE_CACHE.get(cache_key)
        if not isinstance(cached_payload, dict) or not cached_payload.get('text'):
            cached_payload = get_official_source_snapshot(home_page_url, allow_stale=True)
        if isinstance(cached_payload, dict) and cached_payload.get('text'):
            OFFICIAL_FUND_SOURCE_CACHE[cache_key] = cached_payload
            return cached_payload['text']
        return ''

    probe_due = SOURCE_HEALTH.is_probe_due('Official issuer page')
    if not probe_due:
        if cache_key in OFFICIAL_FUND_SOURCE_CACHE:
            return OFFICIAL_FUND_SOURCE_CACHE[cache_key]['text']
        persistent_payload = get_official_source_snapshot(home_page_url)
        if isinstance(persistent_payload, dict) and persistent_payload.get('text'):
            OFFICIAL_FUND_SOURCE_CACHE[cache_key] = persistent_payload
            return persistent_payload['text']

    # A half-open source must make one real request even when a fresh snapshot
    # exists; otherwise a recovered source can remain hidden behind cache forever.
    stale_payload = get_official_source_snapshot(home_page_url, allow_stale=True)
    record_source_call('Official issuer page', True)
    try:
        root_resp = http_get(home_page_url)
        root_resp.raise_for_status()
    except requests.RequestException as exc:
        record_source_failure('Official issuer page', classify_source_exception(exc))
        if isinstance(stale_payload, dict) and stale_payload.get('text'):
            print(f'[WARNING] Using stale official issuer cache after refresh failure: {home_page_url}')
            OFFICIAL_FUND_SOURCE_CACHE[cache_key] = stale_payload
            return stale_payload['text']
        return ''

    record_global_source_success('Official issuer page')
    soup = BeautifulSoup(root_resp.text, DEFAULT_BS_PARSER)
    texts = [soup.get_text(' ', strip=True)]
    html_pages = [root_resp.text]
    cached_documents = load_fund_issuer_document_cache().get(cache_key, {}).get('documents', [])
    candidate_documents = cached_documents or discover_official_fund_documents(home_page_url, root_resp.text)
    for document in candidate_documents:
        document_text, document_html = fetch_document_text(document.get('url'), document.get('kind'))
        if document_text:
            texts.append(document_text)
        if document_html:
            html_pages.append(document_html)

    payload = {
        'text': normalize_text_spaces(' '.join(texts)),
        'html': html.unescape(' '.join(html_pages)),
    }
    OFFICIAL_FUND_SOURCE_CACHE[cache_key] = payload
    update_official_source_snapshot(home_page_url, payload)
    return payload['text']


def extract_official_fund_source_html(home_page_url):
    cache_key = '' if is_missing_value(home_page_url) else str(home_page_url).strip()
    if cache_key in OFFICIAL_FUND_SOURCE_CACHE:
        return OFFICIAL_FUND_SOURCE_CACHE[cache_key]['html']
    extract_official_fund_source_text(home_page_url)
    return OFFICIAL_FUND_SOURCE_CACHE.get(cache_key, {}).get('html', '')


def resolve_morningstar_quote_url(ticker, vehicle_type, is_cef_like=False):
    cache_key = text_or_empty(ticker).upper().strip()
    if not cache_key:
        return pd.NA
    override = MORNINGSTAR_URL_OVERRIDES.get(cache_key)
    if override:
        return override
    return pd.NA


def extract_morningstar_fund_source_text(morningstar_url):
    cache_key = '' if is_missing_value(morningstar_url) else str(morningstar_url).strip()
    if cache_key in MORNINGSTAR_SOURCE_CACHE:
        return MORNINGSTAR_SOURCE_CACHE[cache_key].get('text', '')
    if not has_value(morningstar_url):
        return ''
    record_source_call(MORNINGSTAR_SOURCE_NAME, True)
    try:
        response = http_get(morningstar_url)
        response.raise_for_status()
    except requests.RequestException as exc:
        record_source_failure(MORNINGSTAR_SOURCE_NAME, classify_source_exception(exc))
        MORNINGSTAR_SOURCE_CACHE[cache_key] = {'text': '', 'html': ''}
        return ''
    if int(getattr(response, 'status_code', 0) or 0) == 202 and 'challenge' in str(response.headers.get('x-amzn-waf-action', '')).lower():
        record_source_failure(MORNINGSTAR_SOURCE_NAME, 'blocked')
        MORNINGSTAR_SOURCE_CACHE[cache_key] = {'text': '', 'html': ''}
        return ''
    soup = BeautifulSoup(response.text, DEFAULT_BS_PARSER)
    payload = {
        'text': normalize_text_spaces(soup.get_text(' ', strip=True)),
        'html': html.unescape(response.text or ''),
    }
    soup.decompose()
    MORNINGSTAR_SOURCE_CACHE[cache_key] = payload
    return payload['text']


def get_morningstar_search_blobs(ticker, vehicle_type, is_cef_like=False):
    morningstar_url = resolve_morningstar_quote_url(ticker, vehicle_type, is_cef_like=is_cef_like)
    if not has_value(morningstar_url):
        record_source_not_attempted(MORNINGSTAR_SOURCE_NAME)
        return []
    text = extract_morningstar_fund_source_text(morningstar_url)
    html_text = MORNINGSTAR_SOURCE_CACHE.get(str(morningstar_url).strip(), {}).get('html', '') if has_value(morningstar_url) else ''
    return [blob for blob in (html_text, text) if blob]


def extract_morningstar_primary_benchmark(ticker, vehicle_type, is_cef_like=False):
    search_blobs = get_morningstar_search_blobs(ticker, vehicle_type, is_cef_like=is_cef_like)
    patterns = (
        r'(?i)benchmark[^A-Za-z0-9]{0,40}([A-Z][A-Za-z0-9&.,\'\-/() ]{5,140}?(?:Index|Benchmark))',
        r'(?i)prospectus\s+benchmark[^A-Za-z0-9]{0,40}([A-Z][A-Za-z0-9&.,\'\-/() ]{5,140}?(?:Index|Benchmark))',
        r'(?i)category\s+index[^A-Za-z0-9]{0,40}([A-Z][A-Za-z0-9&.,\'\-/() ]{5,140}?(?:Index|Benchmark))',
        r'(?i)compared\s+with\s+(?:the\s+)?benchmark[^A-Za-z0-9]{0,40}([A-Z][A-Za-z0-9&.,\'\-/() ]{5,140}?(?:Index|Benchmark))',
        r'(?i)index[^A-Za-z0-9]{0,20}benchmark[^A-Za-z0-9]{0,20}([A-Z][A-Za-z0-9&.,\'\-/() ]{5,140}?(?:Index|Benchmark))',
    )
    for blob in search_blobs:
        for pattern in patterns:
            match = re.search(pattern, blob)
            if match:
                cleaned = clean_benchmark_label(match.group(1))
                if not is_missing_value(cleaned):
                    record_source_metric_found(MORNINGSTAR_SOURCE_NAME)
                    return cleaned
    if search_blobs:
        record_source_field_absent(MORNINGSTAR_SOURCE_NAME)
    return pd.NA


def extract_morningstar_category_label(ticker, vehicle_type, is_cef_like=False):
    search_blobs = get_morningstar_search_blobs(ticker, vehicle_type, is_cef_like=is_cef_like)
    for blob in search_blobs:
        candidate = extract_official_text_label(
            blob,
            patterns=(
                r'"morningstarCategory"\s*:\s*"([^"]+)"',
                r'"categoryName"\s*:\s*"([^"]+)"',
                r'Morningstar\s+Category\b[^A-Za-z0-9]{0,30}([A-Za-z][A-Za-z0-9/&(),\-\s]{2,80})',
            ),
            invalid_tokens=(
                'overview', 'performance', 'holdings', 'portfolio', 'quote', 'snapshot',
                'netexpenseratio', 'expense', 'ratio', 'peers'
            ),
        )
        candidate = normalize_classification_candidate(candidate)
        if not is_missing_value(candidate):
            record_source_metric_found(MORNINGSTAR_SOURCE_NAME)
            return candidate
    if search_blobs:
        record_source_field_absent(MORNINGSTAR_SOURCE_NAME)
    return pd.NA


def extract_morningstar_number_of_holdings(ticker, vehicle_type, is_cef_like=False):
    search_blobs = get_morningstar_search_blobs(ticker, vehicle_type, is_cef_like=is_cef_like)
    value = extract_number_of_holdings_from_blobs(search_blobs)
    if not is_missing_value(value):
        record_source_metric_found(MORNINGSTAR_SOURCE_NAME)
        return value
    if search_blobs:
        record_source_field_absent(MORNINGSTAR_SOURCE_NAME)
    return pd.NA


def extract_number_of_holdings_from_blobs(search_blobs):
    patterns = (
        r'"numberOfHoldings"\s*:\s*"?([0-9,]+)"?',
        r'"numHoldings"\s*:\s*"?([0-9,]+)"?',
        r'"holdingsCount"\s*:\s*"?([0-9,]+)"?',
        r'"number_of_holdings"\s*:\s*"?([0-9,]+)"?',
        r'(?i)number\s+of\s+holdings[^0-9]{0,100}([0-9,]+)',
        r'(?i)total\s+holdings[^0-9]{0,100}([0-9,]+)',
        r'(?i)holdings\s+count[^0-9]{0,100}([0-9,]+)',
        r'(?i)portfolio\s+holdings[^0-9]{0,100}([0-9,]+)',
    )
    for blob in search_blobs:
        for pattern in patterns:
            match = re.search(pattern, blob, re.S)
            if match:
                value = parse_number(match.group(1).replace(',', ''))
                if not is_missing_value(value):
                    return float(value)
    return pd.NA


def etfdb_quote_url(ticker):
    ticker_text = text_or_empty(ticker).upper().strip()
    if not ticker_text:
        return pd.NA
    return f'https://etfdb.com/etf/{quote(ticker_text)}/'


def extract_etfdb_fund_source_text(ticker):
    url = etfdb_quote_url(ticker)
    cache_key = '' if is_missing_value(url) else str(url).strip()
    if cache_key in ETFDB_SOURCE_CACHE:
        return ETFDB_SOURCE_CACHE[cache_key].get('text', '')
    if not has_value(url):
        record_source_not_attempted(ETFDB_SOURCE_NAME)
        return ''
    record_source_call(ETFDB_SOURCE_NAME, True)
    try:
        response = http_get(url)
        response.raise_for_status()
    except requests.RequestException as exc:
        record_source_failure(ETFDB_SOURCE_NAME, classify_source_exception(exc))
        ETFDB_SOURCE_CACHE[cache_key] = {'text': '', 'html': ''}
        return ''
    soup = BeautifulSoup(response.text, DEFAULT_BS_PARSER)
    payload = {
        'text': normalize_text_spaces(soup.get_text(' ', strip=True)),
        'html': html.unescape(response.text or ''),
    }
    soup.decompose()
    ETFDB_SOURCE_CACHE[cache_key] = payload
    return payload['text']


def extract_etfdb_number_of_holdings(ticker):
    url = etfdb_quote_url(ticker)
    text = extract_etfdb_fund_source_text(ticker)
    html_text = ETFDB_SOURCE_CACHE.get(str(url).strip(), {}).get('html', '') if has_value(url) else ''
    search_blobs = [blob for blob in (html_text, text) if blob]
    value = extract_number_of_holdings_from_blobs(search_blobs)
    if not is_missing_value(value):
        record_source_metric_found(ETFDB_SOURCE_NAME)
        return value
    if search_blobs:
        record_source_field_absent(ETFDB_SOURCE_NAME)
    return pd.NA


def extract_morningstar_net_expense_ratio(ticker, vehicle_type, is_cef_like=False):
    search_blobs = get_morningstar_search_blobs(ticker, vehicle_type, is_cef_like=is_cef_like)
    patterns = (
        (r'"annualReportExpenseRatio"\s*:\s*\{[^}]*"raw"\s*:\s*([0-9.]+)', True),
        (r'"netExpenseRatio"\s*:\s*"?([0-9.]+)"?', False),
        (r'"expenseRatio"\s*:\s*"?([0-9.]+)"?', False),
        (r'(?i)net\s+expense\s+ratio[^0-9]{0,60}([0-9.]+)\s*%', False),
        (r'(?i)expense\s+ratio[^0-9]{0,60}([0-9.]+)\s*%', False),
    )
    for blob in search_blobs:
        for pattern, is_decimal in patterns:
            match = re.search(pattern, blob, re.S)
            if match:
                value = parse_number(match.group(1))
                if is_missing_value(value):
                    continue
                record_source_metric_found(MORNINGSTAR_SOURCE_NAME)
                return float(value) * 100.0 if is_decimal else float(value)
    if search_blobs:
        record_source_field_absent(MORNINGSTAR_SOURCE_NAME)
    return pd.NA


def clean_benchmark_label(value):
    if value is None or value is pd.NA:
        return pd.NA
    try:
        if pd.isna(value):
            return pd.NA
    except Exception:
        pass
    text = normalize_text_spaces(html.unescape(str(value)))
    text = re.sub(r'^(?:the\s+)?', '', text, flags=re.IGNORECASE)
    text = re.sub(r'\s+(?:is|was)\s+the\s+underlying.*$', '', text, flags=re.IGNORECASE)
    text = re.sub(r'\s+(?:ETF|Fund)\s+seeks\s+to\s+track.*$', '', text, flags=re.IGNORECASE)
    text = re.sub(r'^.*?(?=(?:Bloomberg|ICE|MSCI|FTSE|Dow Jones|S&P|Russell|CRSP|Wilshire|Nasdaq|NYSE|Morningstar|JP\.? Morgan|J\.?P\.? Morgan|Alerian|Standard\s*(?:&|and)\s*Poor\'s))', '', text, flags=re.IGNORECASE)
    text = re.sub(r'\s*\|.*$', '', text)
    text = re.sub(r'\s{2,}', ' ', text).strip(' .;:-')
    generic_phrases = {
        'investment results of an index',
        'performance of an index',
        'performance.chart.index',
        'performance of a benchmark index',
        'results of an index',
        'benchmark index',
        'index tracked',
        'nasdaq, and morningstar index',
        'morningstar index',
    }
    lowered = text.lower()
    if lowered in generic_phrases or re.fullmatch(r'performance(?:\.[a-z0-9_]+)+', lowered):
        return pd.NA
    suspicious_phrases = (
        'has established', 'information barrier', 'holdings versus the weighting', 'calculated by taking the sum',
        'investor type', 'markets as well as', 'premium discount', 'trading volume', 'market capitalization'
    )
    lowered = text.lower()
    if any(phrase in lowered for phrase in suspicious_phrases):
        return pd.NA
    if not text or len(text) < 4:
        return pd.NA
    if len(text) > 120:
        return pd.NA
    return text


def _benchmark_identity_key(value):
    """Normalize harmless punctuation/suffix differences for identity checks."""
    text = text_or_empty(value).lower()
    text = text.replace('&', ' and ')
    text = re.sub(r'[^a-z0-9]+', ' ', text)
    text = re.sub(r'\bindex\b', '', text)
    return re.sub(r'\s+', ' ', text).strip()


def canonical_primary_benchmark(ticker, value):
    """Return a vetted canonical primary benchmark label when it matches."""
    ticker_key = text_or_empty(ticker).upper().strip()
    candidate = clean_benchmark_label(value)
    expected = PRIMARY_BENCHMARK_CANONICAL_BY_TICKER.get(ticker_key)
    if expected is None:
        return candidate
    if is_missing_value(candidate):
        return pd.NA
    candidate_key = _benchmark_identity_key(candidate)
    expected_key = _benchmark_identity_key(expected)
    if candidate_key == expected_key or candidate_key in expected_key or expected_key in candidate_key:
        return expected
    # A known ticker with an unrelated category/index label is not safe to
    # publish as its primary tracking benchmark.
    return pd.NA


def extract_official_primary_benchmark(home_page_url):
    text = extract_official_fund_source_text(home_page_url)
    html_text = extract_official_fund_source_html(home_page_url)
    search_blobs = [blob for blob in (html_text, text) if blob]
    patterns = (
        r'(?i)underlying\s+index[^A-Za-z0-9]{0,40}([A-Z][A-Za-z0-9&.,\'\-/() ]{5,140}?Index)',
        r'(?i)index\s+name[^A-Za-z0-9]{0,40}([A-Z][A-Za-z0-9&.,\'\-/() ]{5,140}?Index)',
        r'(?i)benchmark[^A-Za-z0-9]{0,40}([A-Z][A-Za-z0-9&.,\'\-/() ]{5,140}?(?:Index|Benchmark))',
        r'(?i)track(?:s|ing)?\s+(?:the\s+)?([A-Z][A-Za-z0-9&.,\'\-/() ]{5,140}?Index)',
        r'(?i)(Bloomberg\s+[A-Z][A-Za-z0-9&.,\'\-/() ]{2,140}?Index)',
        r'(?i)(ICE\s+[A-Z][A-Za-z0-9&.,\'\-/() ]{2,140}?Index)',
        r'(?i)(MSCI\s+[A-Z][A-Za-z0-9&.,\'\-/() ]{2,140}?Index)',
        r'(?i)(Russell\s+[A-Z0-9][A-Za-z0-9&.,\'\-/() ]{0,140}?Index)',
        r'(?i)(CRSP\s+[A-Z][A-Za-z0-9&.,\'\-/() ]{2,140}?Index)',
        r'(?i)(S&P\s+[A-Z0-9][A-Za-z0-9&.,\'\-/() ]{0,140}?Index)',
        r'(?i)(Standard\s*(?:&|and)\s*Poor\'s\s+[A-Z0-9][A-Za-z0-9&.,\'\-/() ]{0,140}?Index)',
    )
    for blob in search_blobs:
        for pattern in patterns:
            match = re.search(pattern, blob)
            if match:
                cleaned = clean_benchmark_label(match.group(1))
                if not is_missing_value(cleaned):
                    return cleaned
    return pd.NA


def extract_official_net_expense_ratio(home_page_url):
    html_text = extract_official_fund_source_html(home_page_url)
    text = extract_official_fund_source_text(home_page_url)
    search_blobs = [blob for blob in (html_text, text) if blob]
    patterns = (
        # Vanguard embeds the authoritative value as e.g. "expenseRatio":"0.03%".
        # Match that field before broad text patterns so a nearby stale display
        # value cannot win.
        (r'"expenseRatio"\s*:\s*"([0-9.]+)\s*%"', False),
        (r'"expenseRatio"\s*:\s*"([0-9.]+)"', False),
        (r'"annualReportExpenseRatio"\s*:\s*\{[^}]*"raw"\s*:\s*([0-9.]+)', True),
        (r'(?i)net\s+expense\s+ratio[^0-9]{0,40}([0-9.]+)\s*%', False),
        (r'(?i)expense\s+ratio[^0-9]{0,40}([0-9.]+)\s*%', False),
    )
    for blob in search_blobs:
        for pattern, is_decimal in patterns:
            match = re.search(pattern, blob, re.S)
            if match:
                value = parse_number(match.group(1))
                if is_missing_value(value):
                    continue
                return float(value) * 100.0 if is_decimal else float(value)
    return pd.NA


def extract_official_number_of_holdings(home_page_url):
    html_text = extract_official_fund_source_html(home_page_url)
    text = extract_official_fund_source_text(home_page_url)
    search_blobs = [blob for blob in (html_text, text) if blob]
    patterns = (
        r'(?i)number\s+of\s+holdings[^0-9]{0,80}([0-9,]+)',
        r'(?i)total\s+holdings[^0-9]{0,80}([0-9,]+)',
        r'(?i)holdings\s+count[^0-9]{0,80}([0-9,]+)',
    )
    for blob in search_blobs:
        for pattern in patterns:
            match = re.search(pattern, blob, re.S)
            if match:
                value = parse_number(match.group(1).replace(',', ''))
                if not is_missing_value(value):
                    return float(value)
    return pd.NA


def extract_yahoo_net_expense_ratio(yahoo_data):
    value = first_present(
        quote_summary_value(yahoo_data, 'fundProfile', 'feesExpensesInvestment', 'annualReportExpenseRatio'),
        quote_summary_value(yahoo_data, 'defaultKeyStatistics', 'annualReportExpenseRatio'),
    )
    if is_missing_value(value):
        return pd.NA
    try:
        return float(value) * 100.0
    except Exception:
        return pd.NA


def extract_yahoo_number_of_holdings(yahoo_data):
    candidates = []

    def walk(obj):
        if isinstance(obj, dict):
            for key, value in obj.items():
                lowered = key.lower()
                if ('holding' in lowered and 'count' in lowered) or lowered in {'numberofholdings', 'numholdings'}:
                    if isinstance(value, dict):
                        candidate = first_present(value.get('raw'), value.get('fmt'))
                    else:
                        candidate = value
                    if not is_missing_value(candidate):
                        candidates.append(candidate)
                walk(value)
        elif isinstance(obj, list):
            for value in obj[:20]:
                walk(value)

    walk(yahoo_data)
    for candidate in candidates:
        parsed = parse_number(candidate)
        if not is_missing_value(parsed):
            return float(parsed)
    return pd.NA


def extract_official_inception_date(home_page_url):
    html_text = extract_official_fund_source_html(home_page_url)
    text = extract_official_fund_source_text(home_page_url)
    search_blobs = [blob for blob in (html_text, text) if blob]
    patterns = (
        r'"inceptionDate"\s*:\s*"([^"]+)"',
        r'(?i)fund\s+inception[^0-9A-Za-z]{0,80}([A-Za-z]{3,9}\s+\d{1,2},\s+\d{4}|\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2})',
        r'(?i)inception\s+date[^0-9A-Za-z]{0,80}([A-Za-z]{3,9}\s+\d{1,2},\s+\d{4}|\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2})',
    )
    for blob in search_blobs:
        for pattern in patterns:
            match = re.search(pattern, blob, re.S)
            if match:
                parsed = parse_date_to_mon_year(match.group(1))
                if not is_missing_value(parsed):
                    return parsed
    return pd.NA


def extract_yahoo_inception_date(yahoo_data):
    return parse_date_to_mon_year(
        first_present(
            quote_summary_value(yahoo_data, 'defaultKeyStatistics', 'fundInceptionDate'),
            quote_summary_value(yahoo_data, 'fundProfile', 'fundInceptionDate'),
        )
    )


def extract_inception_date_with_cache(ticker, home_page_url, yahoo_data, cef_rows, is_cef_like):
    cache_key = text_or_empty(ticker).upper().strip()
    cached_entry = get_cached_fund_evergreen_entry(cache_key)
    cached_value = parse_date_to_mon_year(cached_entry.get('Inception Date'))
    if not is_missing_value(cached_value):
        INCEPTION_DATE_CACHE[cache_key] = cached_value
        return cached_value
    if cache_key in INCEPTION_DATE_CACHE:
        return INCEPTION_DATE_CACHE[cache_key]
    value = first_present(
        extract_official_inception_date(home_page_url),
        parse_date_to_mon_year(cef_rows.get('Inception Date:')) if is_cef_like else extract_yahoo_inception_date(yahoo_data),
        extract_yahoo_inception_date(yahoo_data) if is_cef_like else parse_date_to_mon_year(cef_rows.get('Inception Date:')),
    )
    if cache_key and not is_missing_value(value):
        INCEPTION_DATE_CACHE[cache_key] = value
    return value


def clean_classification_label(value):
    if value is None or value is pd.NA:
        return pd.NA
    try:
        if pd.isna(value):
            return pd.NA
    except Exception:
        pass
    text = normalize_text_spaces(html.unescape(str(value)))
    if not text:
        return pd.NA
    text = re.sub(r'\s{2,}', ' ', text).strip(' .;:-')
    if not text:
        return pd.NA
    return text


def is_plausible_classification_label(value):
    if is_missing_value(value):
        return False
    text = str(value).strip()
    lowered = text.lower()
    if len(text) > 50:
        return False
    if len(re.findall(r'\d', text)) > 0:
        return False
    if len(text.split()) > 6:
        return False
    suspicious_phrases = (
        'as of', 'capabilities', 'investor type', 'alternatives', 'liquid', 'premium discount',
        'weighting', 'calculated by', 'trading volume', 'market capitalization', 'holdings'
    )
    if any(phrase in lowered for phrase in suspicious_phrases):
        return False
    return True


def normalize_classification_candidate(value):
    cleaned = clean_classification_label(value)
    if not is_plausible_classification_label(cleaned):
        return pd.NA
    return cleaned


def split_hyphenated_label(value):
    cleaned = normalize_classification_candidate(value)
    if is_missing_value(cleaned):
        return pd.NA, pd.NA
    parts = re.split(r'\s*-\s*', str(cleaned), maxsplit=1)
    if len(parts) == 2:
        left = clean_classification_label(parts[0])
        right = clean_classification_label(parts[1])
        return left, right
    return cleaned, pd.NA


GENERIC_CLASSIFICATION_LABELS = {
    'asset allocation', 'balanced', 'bond', 'bonds', 'domestic', 'equity', 'etf', 'fixed income', 'fund',
    'global', 'income', 'international', 'mutual fund', 'north america', 'sector', 'style', 'united states',
    'u.s.', 'us', 'world'
}


def should_override_with_official(primary_value, official_value):
    if is_missing_value(official_value):
        return False
    if is_missing_value(primary_value):
        return True
    primary_clean = clean_classification_label(primary_value)
    official_clean = clean_classification_label(official_value)
    if is_missing_value(primary_clean) or is_missing_value(official_clean):
        return False
    primary_lower = str(primary_clean).lower()
    official_lower = str(official_clean).lower()
    if primary_lower == official_lower:
        return False
    if primary_lower in GENERIC_CLASSIFICATION_LABELS and official_lower not in GENERIC_CLASSIFICATION_LABELS:
        return True
    if len(official_lower) >= len(primary_lower) + 8 and primary_lower in official_lower:
        return True
    return False


def extract_official_text_label(text, patterns, invalid_tokens=None):
    if not text:
        return pd.NA
    invalid_tokens = {token.lower() for token in (invalid_tokens or ())}
    for pattern in patterns:
        for match in re.finditer(pattern, text, re.I | re.S):
            candidate = normalize_classification_candidate(match.group(1))
            if is_missing_value(candidate):
                continue
            lowered = str(candidate).lower()
            if lowered in invalid_tokens:
                continue
            if any(token in lowered for token in ('http://', 'https://', 'javascript')):
                continue
            return candidate
    return pd.NA


def extract_official_category_label(home_page_url):
    html_text = extract_official_fund_source_html(home_page_url)
    text = extract_official_fund_source_text(home_page_url)
    return first_present(
        extract_official_text_label(
            text,
            patterns=(
                r'Morningstar\s+Category[^A-Za-z0-9]{0,20}([A-Za-z][A-Za-z0-9/&(),\-\s]{2,80})',
                r'Category[^A-Za-z0-9]{0,20}([A-Za-z][A-Za-z0-9/&(),\-\s]{2,80})',
                r'Asset\s+Class[^A-Za-z0-9]{0,20}([A-Za-z][A-Za-z0-9/&(),\-\s]{2,80})',
                r'Investment\s+Style[^A-Za-z0-9]{0,20}([A-Za-z][A-Za-z0-9/&(),\-\s]{2,80})',
            ),
            invalid_tokens=('overview', 'performance', 'holdings', 'portfolio'),
        ),
        extract_official_text_label(
            html_text,
            patterns=(
                r'"morningstarCategory"\s*:\s*"([^"]+)"',
                r'"fundCategory"\s*:\s*"([^"]+)"',
                r'"category"\s*:\s*"([^"]+)"',
                r'"assetClass"\s*:\s*"([^"]+)"',
            ),
            invalid_tokens=('overview', 'performance', 'holdings', 'portfolio'),
        ),
    )


def extract_official_segment_label(home_page_url):
    html_text = extract_official_fund_source_html(home_page_url)
    text = extract_official_fund_source_text(home_page_url)
    return first_present(
        extract_official_geographic_focus(home_page_url),
        extract_official_text_label(
            text,
            patterns=(
                r'Region[^A-Za-z0-9]{0,20}([A-Za-z][A-Za-z0-9/&(),\-\s]{2,80})',
                r'Investment\s+Focus[^A-Za-z0-9]{0,20}([A-Za-z][A-Za-z0-9/&(),\-\s]{2,80})',
                r'Geographic\s+Focus[^A-Za-z0-9]{0,20}([A-Za-z][A-Za-z0-9/&(),\-\s]{2,80})',
                r'Market\s+Focus[^A-Za-z0-9]{0,20}([A-Za-z][A-Za-z0-9/&(),\-\s]{2,80})',
            ),
            invalid_tokens=('overview', 'performance', 'holdings', 'portfolio'),
        ),
        extract_official_text_label(
            html_text,
            patterns=(
                r'"region"\s*:\s*"([^"]+)"',
                r'"market"\s*:\s*"([^"]+)"',
                r'"focus"\s*:\s*"([^"]+)"',
            ),
            invalid_tokens=('overview', 'performance', 'holdings', 'portfolio'),
        ),
    )


def extract_yahoo_category_label(yahoo_data):
    return normalize_classification_candidate(
        first_present(
            quote_summary_value(yahoo_data, 'fundProfile', 'categoryName'),
            quote_summary_value(yahoo_data, 'defaultKeyStatistics', 'category'),
        )
    )


def extract_yahoo_segment_label(yahoo_data):
    category_name = extract_yahoo_category_label(yahoo_data)
    geographic_focus = normalize_geographic_focus_label(category_name)
    if has_value(geographic_focus):
        return geographic_focus
    return normalize_classification_candidate(
        first_present(
            quote_summary_value(yahoo_data, 'fundProfile', 'legalType'),
            quote_summary_value(yahoo_data, 'quoteType', 'quoteType'),
        )
    )


def clean_geography_label(value):
    if value is None or value is pd.NA:
        return pd.NA
    try:
        if pd.isna(value):
            return pd.NA
    except Exception:
        pass
    text = normalize_text_spaces(html.unescape(str(value)))
    if not text:
        return pd.NA
    text = re.sub(r'\b(?:fund|etf|index|allocation|exposure|weight(?:ing)?|breakdown)\b', '', text, flags=re.IGNORECASE)
    text = re.sub(r'\s{2,}', ' ', text).strip(' .;:-')
    if not text:
        return pd.NA
    if text.upper() == text and re.search(r'[A-Z]', text):
        text = text.title()
    text = text.replace('Us', 'US').replace('U.S', 'U.S.')
    return text


def normalize_geographic_focus_label(value):
    cleaned = clean_geography_label(value)
    if is_missing_value(cleaned):
        return pd.NA
    lowered = str(cleaned).lower()
    if 'emerging' in lowered:
        return 'Emerging Markets'
    if 'world ex us' in lowered or 'world ex-u.s' in lowered or 'all-world ex us' in lowered or 'world ex u.s' in lowered:
        return 'World ex U.S.'
    if 'international' in lowered and 'global' in lowered:
        return 'International/Global'
    if 'international' in lowered or 'foreign' in lowered:
        return 'International'
    if lowered == 'global' or ' global ' in f' {lowered} ':
        return 'Global'
    if 'latin america' in lowered:
        return 'Latin America'
    if 'europe' in lowered:
        return 'Europe'
    if 'asia' in lowered or 'pacific' in lowered:
        return 'Asia/Pacific'
    if 'china' in lowered:
        return 'China'
    if 'japan' in lowered:
        return 'Japan'
    if 'india' in lowered:
        return 'India'
    if 'colombia' in lowered:
        return 'Colombia'
    if 'u.s.' in lowered or 'united states' in lowered or lowered in {'us', 'domestic'}:
        return 'United States'
    return cleaned


def append_geographic_row(rows, name, raw_value):
    cleaned_name = clean_geography_label(name)
    if is_missing_value(cleaned_name) or is_missing_value(raw_value):
        return
    numeric = parse_number(raw_value)
    if is_missing_value(numeric):
        return
    numeric = float(numeric)
    if numeric <= 1:
        numeric *= 100.0
    rows.append((cleaned_name, f'{numeric:.2f}%'))


GEOGRAPHIC_SECTION_PATTERNS = (
    r'var\s+(?:sub)?Tabs(?:Country|Countries|Region|Regions)Data(?:Table|Chart)\s*=\s*\[(.*?)\];',
    r'"(?:COUNTRY|REGION)_BREAKDOWN"\s*:\s*\{.*?"(?:countries|regions|markets|geographies)"\s*:\s*\{(.*?)\}\s*,\s*"other"',
    r'"(?:country|region)(?:Chart|Exposure|Allocation)?"\s*:\s*\{.*?"(?:countries|regions|markets|geographies)"\s*:\s*\{(.*?)\}\s*,\s*"other"',
)


def extract_geographic_rows_from_snippet(snippet, rows):
    if not snippet:
        return
    for name, value in re.findall(r'"name"\s*:\s*"([^"]+)"[^\]]*?(?:"value"|"y")\s*:\s*"?([0-9.]+)"?', snippet, re.I | re.S):
        append_geographic_row(rows, name, value)
    for name, value in re.findall(r'"([A-Za-z][A-Za-z .&()/\-]+)"\s*:\s*([0-9.]+)', snippet, re.I):
        if str(name).strip().lower() in {'rank', 'index', 'legendindex', 'fund', 'benchmark', 'data'}:
            continue
        append_geographic_row(rows, name, value)


GEOGRAPHY_FOCUS_TOKEN_PATTERNS = (
    r'world ex\s*u\.?s\.?',
    r'emerging markets',
    r'latin america',
    r'international/global',
    r'international',
    r'foreign',
    r'global',
    r'europe',
    r'asia(?:/pacific)?',
    r'pacific',
    r'china',
    r'japan',
    r'india',
    r'colombia',
    r'united states',
    r'domestic',
)


def extract_official_geographic_rows(home_page_url):
    html_text = extract_official_fund_source_html(home_page_url)
    if not html_text:
        return []
    html_text = html_text.replace('\\"', '"')
    rows = []
    for pattern in GEOGRAPHIC_SECTION_PATTERNS:
        for match in re.finditer(pattern, html_text, re.I | re.S):
            extract_geographic_rows_from_snippet(match.group(1), rows)
    deduped = []
    seen = set()
    for name, weight in rows:
        lowered_name = str(name).strip().lower()
        if lowered_name in {'other', 'cash and/or derivatives', 'cash', 'n/a'}:
            continue
        key = (lowered_name, weight)
        if key in seen:
            continue
        seen.add(key)
        deduped.append((name, weight))
    deduped.sort(key=lambda item: parse_percent(item[1]) if has_value(item[1]) else -1, reverse=True)
    return deduped


GEOGRAPHIC_FOCUS_EXTRACTION_PATTERNS = (
    r'Fund\s+objective[^.]{0,500}?\b(' + '|'.join(GEOGRAPHY_FOCUS_TOKEN_PATTERNS) + r')\b',
    r'seeks to[^.]{0,300}\b(' + '|'.join(GEOGRAPHY_FOCUS_TOKEN_PATTERNS) + r')\b',
    r'<title>([^<]{0,200})</title>',
    r'<meta[^>]+name="description"[^>]+content="([^"]{0,300})"',
    r'<meta[^>]+property="og:description"[^>]+content="([^"]{0,300})"',
    r'"longName"\s*:\s*"([^"]{0,200})"',
    r'"shortName"\s*:\s*"([^"]{0,200})"',
    r'"category"\s*:\s*"([^"]{0,120})"',
    r'"type"\s*:\s*"([^"]{0,120})"',
    r'"customizedStyle"\s*:\s*"([^"]{0,120})"',
    r'"primaryBenchmark"\s*:\s*\{[^}]{0,200}?"name"\s*:\s*"([^"]{0,160})"',
)


def extract_official_geographic_focus(home_page_url):
    html_text = extract_official_fund_source_html(home_page_url)
    if not html_text:
        return pd.NA
    html_text = html_text.replace('\\"', '"')
    candidate_texts = []
    for pattern in GEOGRAPHIC_FOCUS_EXTRACTION_PATTERNS:
        for match in re.finditer(pattern, html_text, re.I | re.S):
            candidate_texts.append(normalize_text_spaces(match.group(1)))
    cleaned_home = '' if is_missing_value(home_page_url) else str(home_page_url).lower()
    parsed_home = urlparse(cleaned_home) if cleaned_home else None
    if parsed_home and parsed_home.path:
        meaningful_slug = re.sub(r'\b(?:us|en|products|product|investments|investment|etfs|etf|profile)\b', ' ', parsed_home.path, flags=re.I)
        candidate_texts.append(meaningful_slug.replace('-', ' ').replace('_', ' ').replace('/', ' '))

    for candidate_text in candidate_texts:
        if not candidate_text:
            continue
        candidate_text = re.sub(r'for\s+u\.?s\.?\s+investors?', '', candidate_text, flags=re.I)
        lowered_text = candidate_text.lower()
        if any(noise in lowered_text for noise in ('select your country', 'change location', 'personalize your experience', 'news contact', 'as a global investment manager')):
            continue
        token_match = re.search(r'(' + '|'.join(GEOGRAPHY_FOCUS_TOKEN_PATTERNS) + r')', candidate_text, re.I)
        if token_match:
            if token_match.group(1).strip().lower() == 'global' and candidate_text.strip().lower() == 'global':
                token_match = None
            else:
                candidate = normalize_geographic_focus_label(token_match.group(1))
                if not is_missing_value(candidate):
                    return candidate
        candidate = normalize_geographic_focus_label(candidate_text)
        if not is_missing_value(candidate):
            lowered = str(candidate).lower()
            if lowered == 'global' and candidate_text.strip().lower() == 'global':
                continue
            if any(keyword in lowered for keyword in ('international', 'global', 'emerging', 'latin america', 'europe', 'asia', 'china', 'japan', 'india', 'colombia', 'united states')):
                return candidate

    if re.search(r'"isInternational"\s*:\s*false', html_text, re.I) and re.search(r'"isGlobal"\s*:\s*false', html_text, re.I):
        if re.search(r'\b(?:bond|treasury|corporate)\b', html_text, re.I):
            return 'United States'
    return pd.NA


def extract_official_geographic_exposure(home_page_url):
    rows = extract_official_geographic_rows(home_page_url)
    if rows:
        return format_exposure_summary(rows, 'Top geographies')
    focus = extract_official_geographic_focus(home_page_url)
    if has_value(focus):
        return f'Region focus: {focus}'
    return pd.NA


def extract_yahoo_geographic_exposure(yahoo_data):
    rows = []

    def walk(obj):
        if isinstance(obj, dict):
            for key, value in obj.items():
                lowered = key.lower()
                if isinstance(value, list) and any(token in lowered for token in ('country', 'region', 'geograph')):
                    for item in value[:10]:
                        if not isinstance(item, dict):
                            continue
                        name = first_present(item.get('name'), item.get('label'), item.get('country'), item.get('region'))
                        raw = first_present(item.get('value'), item.get('weight'), item.get('raw'), item.get('fmt'))
                        if isinstance(raw, dict):
                            raw = first_present(raw.get('raw'), raw.get('fmt'))
                        cleaned_name = clean_geography_label(name)
                        if is_missing_value(cleaned_name) or is_missing_value(raw):
                            continue
                        numeric = parse_number(raw)
                        if is_missing_value(numeric):
                            continue
                        weight = f'{float(numeric) * 100.0:.2f}%' if float(numeric) <= 1 else f'{float(numeric):.2f}%'
                        rows.append((cleaned_name, weight))
                walk(value)
        elif isinstance(obj, list):
            for value in obj[:10]:
                walk(value)

    walk(yahoo_data)
    if rows:
        deduped = []
        seen = set()
        for name, weight in rows:
            key = (str(name).strip().lower(), str(weight).strip())
            if key in seen:
                continue
            seen.add(key)
            deduped.append((name, weight))
        deduped.sort(key=lambda item: parse_percent(item[1]) if has_value(item[1]) else -1, reverse=True)
        if len(deduped) == 1:
            top_weight = parse_percent(deduped[0][1])
            if not is_missing_value(top_weight) and float(top_weight) >= 95:
                return pd.NA
        return format_exposure_summary(deduped, 'Top geographies')
    return pd.NA


def extract_holding_country(symbol):
    clean_symbol = normalize_symbol(symbol)
    if not clean_symbol:
        return pd.NA
    if clean_symbol in HOLDING_COUNTRY_CACHE:
        return HOLDING_COUNTRY_CACHE[clean_symbol]
    try:
        yahoo_data = get_yahoo_quote_summary(clean_symbol)
        country = first_present(
            quote_summary_value(yahoo_data, 'assetProfile', 'country'),
            quote_summary_value(yahoo_data, 'summaryProfile', 'country'),
            quote_summary_value(yahoo_data, 'price', 'region'),
        )
        country = normalize_geographic_focus_label(country)
    except Exception:
        country = pd.NA
    HOLDING_COUNTRY_CACHE[clean_symbol] = country
    return country


def derive_geographic_exposure_from_holdings(all_holdings, top_holdings, min_coverage_pct=60.0, max_rows=25):
    source_rows = normalize_holding_rows(all_holdings)
    if not source_rows:
        source_rows = normalize_holding_rows(top_holdings)
    if not source_rows:
        return pd.NA

    country_weights = {}
    covered_weight = 0.0
    covered_positions = 0
    invalid_symbols = {'NA', 'N/A', 'USD', 'CASH', 'GOLD'}
    for symbol, weight in source_rows[:max_rows]:
        symbol_text = text_or_empty(symbol).upper()
        if symbol_text in invalid_symbols or not re.fullmatch(r'[A-Z][A-Z.\-]{0,5}', symbol_text):
            continue
        country = extract_holding_country(symbol)
        if is_missing_value(country):
            continue
        covered_weight += float(weight)
        country_weights[country] = country_weights.get(country, 0.0) + float(weight)
        covered_positions += 1

    if covered_positions < 3 and not (len(country_weights) == 1 and covered_weight >= 40.0):
        return pd.NA
    if covered_weight < min_coverage_pct:
        return pd.NA

    rows = sorted(country_weights.items(), key=lambda item: item[1], reverse=True)
    formatted_rows = [(country, f'{weight:.2f}%') for country, weight in rows]
    return format_exposure_summary(formatted_rows, 'Top countries')


def extract_yahoo_primary_benchmark(yahoo_data):
    if not isinstance(yahoo_data, dict):
        return pd.NA

    candidates = []

    def walk(obj, key_path=''):
        if isinstance(obj, dict):
            for key, value in obj.items():
                next_path = f'{key_path}.{key}' if key_path else key
                lowered = key.lower()
                if any(token in lowered for token in ('benchmark', 'index', 'tracked')):
                    if isinstance(value, dict):
                        for subkey in ('longFmt', 'fmt', 'raw'):
                            candidate = value.get(subkey)
                            if isinstance(candidate, str):
                                candidates.append(candidate)
                    elif isinstance(value, str):
                        candidates.append(value)
                walk(value, next_path)
        elif isinstance(obj, list):
            for value in obj[:10]:
                walk(value, key_path)

    walk(yahoo_data)
    for candidate in candidates:
        cleaned = clean_benchmark_label(candidate)
        if not is_missing_value(cleaned):
            return cleaned
    return pd.NA


def extract_value_after_label(text, labels, units='number'):
    for label in labels:
        if units == 'percent':
            pattern = rf'{label}[^0-9]{{0,40}}([-+]?\d+(?:\.\d+)?)\s*%'
        elif units == 'years':
            pattern = rf'{label}[^0-9]{{0,40}}([-+]?\d+(?:\.\d+)?)\s*(?:years?|yrs?)'
        else:
            pattern = rf'{label}[^0-9]{{0,40}}([-+]?\d+(?:\.\d+)?)'
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return float(match.group(1))
    return pd.NA


def extract_visible_percent_after_label(
    text,
    labels,
    max_chars_after=180,
    prefer_keywords=(),
    reject_keywords=(),
):
    if not text:
        return pd.NA
    candidates = []
    lower_text = text.lower()
    prefer_keywords = tuple(keyword.lower() for keyword in prefer_keywords)
    reject_keywords = tuple(keyword.lower() for keyword in reject_keywords)
    percent_pattern = re.compile(r'([-+]?\d+(?:\.\d+)?)\s*%')

    for label in labels:
        for label_match in re.finditer(label, text, re.IGNORECASE):
            snippet_start = label_match.end()
            snippet = text[snippet_start:snippet_start + max_chars_after]
            snippet_lower = lower_text[snippet_start:snippet_start + max_chars_after]
            if reject_keywords and any(keyword in snippet_lower for keyword in reject_keywords):
                continue
            percent_match = percent_pattern.search(snippet)
            if not percent_match:
                continue
            try:
                value = float(percent_match.group(1))
            except Exception:
                continue
            prefers_visible_context = 0 if (not prefer_keywords or any(keyword in snippet_lower for keyword in prefer_keywords)) else 1
            candidates.append((prefers_visible_context, percent_match.start(), label_match.start(), value))

    if not candidates:
        return pd.NA

    candidates.sort(key=lambda item: (item[0], item[1], item[2]))
    return candidates[0][3]


def extract_credit_quality_mix(text):
    lower_text = text.lower()
    start = max(0, lower_text.find('credit quality'))
    if start == 0 and 'credit quality' not in lower_text:
        return pd.NA
    snippet = text[start:start + 2000]
    pairs = re.findall(r'\b(AAA|AA|A|BBB|BB|B|CCC|CC|C|D)\b[^0-9%]{0,15}(\d{1,3}(?:\.\d+)?)\s*%', snippet, re.IGNORECASE)
    if not pairs:
        return pd.NA
    seen = set()
    formatted = []
    for rating, value in pairs:
        key = rating.upper()
        if key in seen:
            continue
        seen.add(key)
        formatted.append(f'{key} {value}%')
        if len(formatted) >= 6:
            break
    return '; '.join(formatted) if formatted else pd.NA


def extract_official_ytd_total_return(home_page_url):
    text = extract_official_fund_source_text(home_page_url)
    if not text:
        return pd.NA

    ytd_patterns = (
        r'(nav\s+total\s+return|market\s+price\s+total\s+return|total\s+return)[^%]{0,220}?ytd[^0-9\-]{0,20}([-+]?\d+(?:\.\d+)?)\s*%',
        r'ytd[^0-9\-]{0,20}([-+]?\d+(?:\.\d+)?)\s*%[^A-Za-z0-9]{0,120}(nav\s+total\s+return|market\s+price\s+total\s+return|total\s+return)',
    )
    lowered = text.lower()
    for pattern in ytd_patterns:
        match = re.search(pattern, text, re.IGNORECASE | re.S)
        if not match:
            continue
        snippet = lowered[max(0, match.start() - 80):min(len(lowered), match.end() + 80)]
        if any(marker in snippet for marker in ('month_end', 'quarter_end', 'calendar_year', 'results may', 'volatility')):
            continue
        for group in match.groups():
            try:
                return float(group)
            except Exception:
                continue
    return pd.NA


def extract_official_visible_trailing_return(home_page_url, years):
    text = extract_official_fund_source_text(home_page_url)
    if not text:
        return pd.NA

    year_label = str(int(years))
    reject_markers = ('month_end', 'quarter_end', 'calendar_year', 'results may', 'volatility')
    lowered = text.lower()

    market_price_row_patterns = [
        (
            rf'market\s+price\s*\(%\)\s+([-+]?\d+(?:\.\d+)?)\s+([-+]?\d+(?:\.\d+)?)\s+([-+]?\d+(?:\.\d+)?)\s+[-—]\s+([-+]?\d+(?:\.\d+)?)',
            (1, 3, 5, 'inception'),
        ),
        (
            rf'fund\s+nav\s+market\s+price\s+index\s+1\s*year\s+[-+]?\d+(?:\.\d+)?%\s+([-+]?\d+(?:\.\d+)?)%\s+[-+]?\d+(?:\.\d+)?%\s+3\s*years\s+[-+]?\d+(?:\.\d+)?%\s+([-+]?\d+(?:\.\d+)?)%\s+[-+]?\d+(?:\.\d+)?%',
            (1, 3),
        ),
    ]
    for pattern, mapping_keys in market_price_row_patterns:
        match = re.search(pattern, text, re.IGNORECASE | re.S)
        if not match:
            continue
        snippet = lowered[max(0, match.start() - 80):min(len(lowered), match.end() + 80)]
        if any(marker in snippet for marker in reject_markers):
            continue
        values = [float(group) for group in match.groups()]
        mapping = {key: value for key, value in zip(mapping_keys, values)}
        if years in mapping:
            return mapping[years]

    generic_patterns = (
        rf'{year_label}\s*(?:y|yr|year|years)[^%]{{0,40}}market\s+price[^0-9\-]{{0,20}}([-+]?\d+(?:\.\d+)?)\s*%',
        rf'market\s+price[^%]{{0,120}}{year_label}\s*(?:y|yr|year|years)[^0-9\-]{{0,20}}([-+]?\d+(?:\.\d+)?)\s*%',
    )
    for pattern in generic_patterns:
        match = re.search(pattern, text, re.IGNORECASE | re.S)
        if not match:
            continue
        snippet = lowered[max(0, match.start() - 80):min(len(lowered), match.end() + 80)]
        if any(marker in snippet for marker in reject_markers):
            continue
        try:
            return float(match.group(1))
        except Exception:
            continue
    return pd.NA


def extract_official_bond_and_spread_metrics(home_page_url):
    text = extract_official_fund_source_text(home_page_url)
    if not text:
        return {
            'Effective Duration': pd.NA,
            'Average Maturity': pd.NA,
            'Yield to Maturity (%)': pd.NA,
            'SEC Yield (%)': pd.NA,
            'Distribution Yield (%)': pd.NA,
            '12-Month Yield (%)': pd.NA,
            'Portfolio-Weighted P/E Ratio (Trailing)': pd.NA,
            'Credit Quality Mix': pd.NA,
        }

    spread = extract_value_after_label(
        text,
        labels=(
            r'30[\s-]*day\s+median\s+bid[\s/-]*ask\s+spread',
            r'30[\s-]*day\s+bid[\s/-]*ask\s+spread',
            r'bid[\s-]*ask\s+spread\s*\(30[\s-]*day',
        ),
        units='percent',
    )
    effective_duration = extract_value_after_label(text, labels=(r'effective\s+duration',), units='years')
    average_maturity = extract_value_after_label(text, labels=(r'average\s+maturity',), units='years')
    ytm = extract_value_after_label(text, labels=(r'yield\s+to\s+maturity',), units='percent')
    reject_keywords = (
        r'results may',
        r'volatility',
        r'not expect such performance',
    )
    sec_yield = first_present(
        extract_visible_percent_after_label(
            text,
            labels=(
                r'30[\s-]*day\s+sec\s+yield',
                r'30[\s-]*day\s+yield',
                r'sec\s+yield',
            ),
            max_chars_after=120,
            prefer_keywords=(r'as of',),
            reject_keywords=reject_keywords,
        ),
        extract_value_after_label(
            text,
            labels=(
                r'30[\s-]*day\s+sec\s+yield',
                r'30[\s-]*day\s+yield',
                r'sec\s+yield',
            ),
            units='percent',
        ),
    )
    distribution_yield = first_present(
        extract_visible_percent_after_label(
            text,
            labels=(
                r'distribution\s+yield',
                r'current\s+distribution\s+yield',
                r'current\s+distribution\s+rate',
                r'distribution\s+rate(?:\s+at\s+market\s+price)?',
            ),
            max_chars_after=120,
            prefer_keywords=(r'as of',),
            reject_keywords=reject_keywords,
        ),
        extract_value_after_label(
            text,
            labels=(
                r'distribution\s+yield',
                r'current\s+distribution\s+yield',
                r'current\s+distribution\s+rate',
                r'distribution\s+rate(?:\s+at\s+market\s+price)?',
            ),
            units='percent',
        ),
    )
    twelve_month_yield = first_present(
        extract_visible_percent_after_label(
            text,
            labels=(
                r'12m\s+trailing\s+yield',
                r'12[\s-]*month\s+yield',
                r'12[\s-]*month\s+distribution\s+yield',
                r'12[\s-]*month\s+distribution\s+rate',
                r'trailing\s+12[\s-]*month\s+yield',
                r'trailing\s+12[\s-]*month\s+distribution\s+yield',
            ),
            max_chars_after=120,
            prefer_keywords=(r'as of',),
            reject_keywords=reject_keywords,
        ),
        extract_value_after_label(
            text,
            labels=(
                r'12m\s+trailing\s+yield',
                r'12[\s-]*month\s+yield',
                r'12[\s-]*month\s+distribution\s+yield',
                r'12[\s-]*month\s+distribution\s+rate',
                r'trailing\s+12[\s-]*month\s+yield',
                r'trailing\s+12[\s-]*month\s+distribution\s+yield',
            ),
            units='percent',
        ),
    )
    portfolio_pe = extract_value_after_label(
        text,
        labels=(
            r'weighted\s+average\s+p\s*/\s*e',
            r'weighted\s+average\s+price\s*/\s*earnings',
            r'portfolio\s+p\s*/\s*e',
            r'portfolio\s+price\s*/\s*earnings',
        ),
        units='number',
    )
    credit_mix = extract_credit_quality_mix(text)
    return {
        'Effective Duration': effective_duration,
        'Average Maturity': average_maturity,
        'Yield to Maturity (%)': ytm,
        'SEC Yield (%)': sec_yield,
        'Distribution Yield (%)': distribution_yield,
        '12-Month Yield (%)': twelve_month_yield,
        'Portfolio-Weighted P/E Ratio (Trailing)': portfolio_pe,
        'Credit Quality Mix': credit_mix,
    }


def default_stockanalysis_overview(ticker, vehicle_type):
    return {
        'title': ticker,
        'rows': {},
        'label_pairs': {},
        'top_holdings': [],
        'about': '',
        'kind': 'etf' if vehicle_type == 'ETF' else 'stocks',
        'fund_home_page': pd.NA,
    }


def safe_extract_stockanalysis_overview(ticker, vehicle_type):
    cached_home_page = get_cached_fund_home_page(ticker)
    if not should_attempt_source(ticker, 'Stock Analysis overview'):
        record_source_skipped(ticker, 'Stock Analysis overview')
        overview = default_stockanalysis_overview(ticker, vehicle_type)
        overview['fund_home_page'] = cached_home_page
        return overview
    record_source_call('Stock Analysis overview', True)
    try:
        overview = extract_stockanalysis_overview(ticker, stockanalysis_overview_kinds(vehicle_type))
        live_url = clean_home_page_url(overview.get('fund_home_page'))
        overview['fund_home_page'] = first_present(cached_home_page, live_url)
        if not is_missing_value(live_url):
            update_fund_home_page_cache(ticker, live_url, source='stockanalysis')
        record_source_outcome(ticker, 'Stock Analysis overview', True)
        return overview
    except Exception as exc:
        outcome = classify_source_exception(exc)
        record_source_failure('Stock Analysis overview', outcome)
        record_source_outcome(ticker, 'Stock Analysis overview', False, outcome)
        print(f'[WARNING] Stock Analysis overview fetch failed for {ticker}: {exc}')
        overview = default_stockanalysis_overview(ticker, vehicle_type)
        overview['fund_home_page'] = cached_home_page
        return overview


def safe_extract_stockanalysis_holdings(ticker, kind):
    if not should_attempt_source(ticker, 'Stock Analysis holdings'):
        record_source_skipped(ticker, 'Stock Analysis holdings')
        return []
    record_source_call('Stock Analysis holdings', True)
    try:
        result = extract_stockanalysis_holdings(ticker, kind)
        record_source_outcome(ticker, 'Stock Analysis holdings', True)
        return result
    except Exception as exc:
        outcome = classify_source_exception(exc)
        record_source_failure('Stock Analysis holdings', outcome)
        record_source_outcome(ticker, 'Stock Analysis holdings', False, outcome)
        print(f'[WARNING] Stock Analysis holdings fetch failed for {ticker}: {exc}')
        return []


def safe_extract_barchart_overview_text(ticker):
    if not should_attempt_source(ticker, 'Barchart overview'):
        record_source_skipped(ticker, 'Barchart overview')
        return ''
    record_source_call('Barchart overview', True)
    try:
        result = extract_barchart_overview_text(ticker)
        record_source_outcome(ticker, 'Barchart overview', True)
        return result
    except Exception as exc:
        outcome = classify_source_exception(exc)
        record_source_failure('Barchart overview', outcome)
        record_source_outcome(ticker, 'Barchart overview', False, outcome)
        print(f'[WARNING] Barchart overview fetch failed for {ticker}: {exc}')
        return ''


def safe_extract_barchart_performance_text(ticker):
    if not should_attempt_source(ticker, 'Barchart performance'):
        record_source_skipped(ticker, 'Barchart performance')
        return ''
    record_source_call('Barchart performance', True)
    try:
        result = extract_barchart_performance_text(ticker)
        record_source_outcome(ticker, 'Barchart performance', True)
        return result
    except Exception as exc:
        outcome = classify_source_exception(exc)
        record_source_failure('Barchart performance', outcome)
        record_source_outcome(ticker, 'Barchart performance', False, outcome)
        print(f'[WARNING] Barchart performance fetch failed for {ticker}: {exc}')
        return ''


def safe_extract_cefconnect_data(ticker):
    if not should_attempt_global_source('CEFConnect'):
        return {}
    record_source_call('CEFConnect', True)
    try:
        return extract_cefconnect_data(ticker)
    except Exception as exc:
        record_source_failure('CEFConnect', classify_source_exception(exc))
        print(f'[WARNING] CEFConnect fetch failed for {ticker}: {exc}')
        return {}


def safe_get_yahoo_quote_summary(ticker):
    if not should_attempt_source(ticker, 'Yahoo quoteSummary'):
        record_source_skipped(ticker, 'Yahoo quoteSummary')
        return {}
    record_source_call('Yahoo quoteSummary', True)
    try:
        result = get_yahoo_quote_summary(ticker)
        record_source_outcome(ticker, 'Yahoo quoteSummary', True)
        return result
    except Exception as exc:
        outcome = classify_source_exception(exc)
        record_source_failure('Yahoo quoteSummary', outcome)
        record_source_outcome(ticker, 'Yahoo quoteSummary', False, outcome)
        print(f'[WARNING] Yahoo fund quoteSummary fetch failed for {ticker}: {exc}')
        return {}


def yahoo_percent_to_display(value):
    if value is None or value is pd.NA:
        return pd.NA
    try:
        numeric = float(value)
    except Exception:
        return pd.NA
    return numeric * 100.0


def format_yahoo_sector_name(name):
    text = text_or_empty(name).strip().replace('_', ' ')
    aliases = {
        'realestate': 'Real Estate',
        'consumer cyclical': 'Consumer Cyclical',
        'consumer defensive': 'Consumer Defensive',
        'basic materials': 'Basic Materials',
        'communication services': 'Communication Services',
        'financial services': 'Financial Services',
        'industrials': 'Industrials',
        'technology': 'Technology',
        'utilities': 'Utilities',
        'energy': 'Energy',
        'healthcare': 'Healthcare',
    }
    lowered = text.lower().replace('  ', ' ')
    return aliases.get(lowered, text.title())


def extract_yahoo_top_holdings_rows(yahoo_data):
    rows = []
    for holding in ((yahoo_data.get('topHoldings') or {}).get('holdings') or []):
        symbol = holding.get('symbol')
        name = holding.get('holdingName') or symbol
        percent = yahoo_percent_to_display(quote_summary_value(holding, 'holdingPercent', 'raw'))
        if symbol and not is_missing_value(percent):
            rows.append([name, symbol, f'{float(percent):.2f}%'])
    return rows


def extract_yahoo_sector_rows(yahoo_data):
    rows = []
    for entry in ((yahoo_data.get('topHoldings') or {}).get('sectorWeightings') or []):
        if not isinstance(entry, dict):
            continue
        for key, payload in entry.items():
            numeric_percent = yahoo_percent_to_display(quote_summary_value(payload, 'raw'))
            percent = first_present(
                quote_summary_value(payload, 'fmt'),
                None,
            )
            if is_missing_value(percent):
                if is_missing_value(numeric_percent):
                    continue
                percent = f'{float(numeric_percent):.2f}%'
            rows.append((format_yahoo_sector_name(key), percent, numeric_percent))
    rows.sort(key=lambda item: float(item[2]) if not is_missing_value(item[2]) else -1, reverse=True)
    return [(name, percent) for name, percent, _ in rows]


def resolve_number_of_holdings_with_cache(ticker, home_page_url, yahoo_data, cef_rows, vehicle_type, is_cef_like=False):
    cached_status = get_cached_number_of_holdings_status(ticker)
    if cached_status.get('fresh'):
        return cached_status.get('value'), {
            'updated': False,
            'source': 'persistent fund cache',
            'attempted_sources': ['persistent fund cache'],
        }

    secondary_sources = (
        (
            ('CEFConnect', lambda: parse_number(cef_rows.get('Number of Holdings:'))),
            ('Yahoo quoteSummary', lambda: extract_yahoo_number_of_holdings(yahoo_data)),
        )
        if is_cef_like else
        (
            ('Yahoo quoteSummary', lambda: extract_yahoo_number_of_holdings(yahoo_data)),
            ('CEFConnect', lambda: parse_number(cef_rows.get('Number of Holdings:'))),
        )
    )
    source_extractors = [
        ('Official issuer page', lambda: extract_official_number_of_holdings(home_page_url)),
        *secondary_sources,
    ]
    if not is_cef_like:
        source_extractors.append((ETFDB_SOURCE_NAME, lambda: extract_etfdb_number_of_holdings(ticker)))
    source_extractors.append((MORNINGSTAR_SOURCE_NAME, lambda: extract_morningstar_number_of_holdings(ticker, vehicle_type, is_cef_like=is_cef_like)))

    attempted_sources = []
    for source_name, extractor in source_extractors:
        attempted_sources.append(source_name)
        try:
            value = parse_number(extractor())
        except Exception as exc:
            if 'already failed this run' not in str(exc):
                print(f'[WARNING] Number-of-holdings source failed for {ticker} ({source_name}): {exc}')
            continue
        if not is_missing_value(value):
            return float(value), {
                'updated': True,
                'source': source_name,
                'attempted_sources': attempted_sources,
            }

    if cached_status.get('usable_fallback'):
        return cached_status.get('value'), {
            'updated': False,
            'source': 'persistent fund cache (stale fallback)',
            'attempted_sources': attempted_sources,
        }
    return pd.NA, {
        'updated': False,
        'source': 'unavailable',
        'attempted_sources': attempted_sources,
    }


def cached_fund_source_value(ticker, source_name, fetcher):
    """Use fresh data first, then stale data during cooldown or failed refresh."""
    cached = get_fund_source_snapshot(ticker, source_name)
    if cached is not None:
        return cached
    stale = get_fund_source_snapshot(ticker, source_name, allow_stale=True)
    if not should_attempt_source(ticker, source_name) and stale is not None:
        record_source_skipped(ticker, source_name)
        return stale
    value = fetcher()
    if value not in (None, '', {}, []):
        update_fund_source_snapshot(ticker, source_name, value)
        return value
    return stale if stale is not None else value


def needs_barchart_performance(*preferred_returns):
    """Fetch Barchart only when at least one return still needs a fallback."""
    return any(is_missing_value(value) for value in preferred_returns)


def _extract_fund_price_range(row_pairs, cef_rows):
    for value in (
        (row_pairs or {}).get('52-Week Range'),
        (row_pairs or {}).get('52 Week Range'),
        (cef_rows or {}).get('52-Week Range:'),
    ):
        match = re.search(
            r'([-+]?\d+(?:\.\d+)?)\s*(?:-|–|—)\s*([-+]?\d+(?:\.\d+)?)',
            str(value or ''),
        )
        if match:
            return parse_number(match.group(2)), parse_number(match.group(1))
    return pd.NA, pd.NA


def extract_fund_price_metrics(yahoo_data, yahoo_price_history=None, row_pairs=None, cef_rows=None):
    """Resolve latest fund price and 52-week range with deterministic fallbacks."""
    row_pairs = row_pairs or {}
    cef_rows = cef_rows or {}
    history = pd.Series(dtype='float64')
    if yahoo_price_history is not None and hasattr(yahoo_price_history, 'tail'):
        history = pd.to_numeric(yahoo_price_history, errors='coerce').dropna().tail(252)
    latest_price = first_present(
        extract_latest_stock_price(yahoo_data),
        parse_number(row_pairs.get('Price')),
        parse_number(row_pairs.get('Market Price')),
        parse_number(cef_rows.get('Market Price:')),
        parse_number(cef_rows.get('NAV:')),
        float(history.iloc[-1]) if not history.empty else pd.NA,
    )
    range_high, range_low = _extract_fund_price_range(row_pairs, cef_rows)
    high = first_present(
        parse_number(quote_summary_value(yahoo_data or {}, 'summaryDetail', 'fiftyTwoWeekHigh')),
        range_high,
        parse_number(cef_rows.get('52-Week High:')),
    )
    low = first_present(
        parse_number(quote_summary_value(yahoo_data or {}, 'summaryDetail', 'fiftyTwoWeekLow')),
        range_low,
        parse_number(cef_rows.get('52-Week Low:')),
    )
    if not history.empty:
        high = first_present(high, float(history.max()))
        low = first_present(low, float(history.min()))
    return {
        'Latest Price': latest_price,
        '52-Week High': high,
        '52-Week Low': low,
    }


def extract_fund_metrics(ticker, vehicle_type, portfolio_classification=pd.NA):
    cached_fund_name = first_present(get_cached_fund_metric(ticker, 'Fund Name'), pd.NA)
    cached_category = normalize_classification_candidate(get_cached_fund_metric(ticker, 'Category'))
    cached_segment = normalize_classification_candidate(get_cached_fund_metric(ticker, 'Segment'))
    cached_expense_ratio = parse_percent(get_cached_fund_metric(ticker, NET_EXPENSE_RATIO_METRIC, NET_EXPENSE_RATIO_CACHE_MAX_AGE_DAYS))
    cached_expense_metadata = get_cached_fund_metric_metadata(ticker, NET_EXPENSE_RATIO_METRIC)
    cached_benchmark = canonical_primary_benchmark(
        ticker, get_cached_fund_metric(ticker, 'Primary Benchmark')
    )
    cached_benchmark_ticker = first_present(get_cached_fund_metric(ticker, 'Benchmark Ticker'), pd.NA)

    overview = cached_fund_source_value(
        ticker,
        'Stock Analysis overview',
        lambda: safe_extract_stockanalysis_overview(ticker, vehicle_type),
    )
    barchart_overview = cached_fund_source_value(
        ticker,
        'Barchart overview',
        lambda: safe_extract_barchart_overview_text(ticker),
    )
    cefconnect = cached_fund_source_value(
        ticker,
        'CEFConnect',
        lambda: safe_extract_cefconnect_data(ticker),
    )
    yahoo_data = cached_fund_source_value(
        ticker,
        'Yahoo quoteSummary',
        lambda: safe_get_yahoo_quote_summary(ticker),
    )
    home_page_url = resolve_fund_home_page(ticker, overview)

    label_pairs = overview['label_pairs']
    row_pairs = overview['rows']
    top_holdings = overview['top_holdings']
    all_holdings = cached_fund_source_value(
        ticker,
        'Stock Analysis holdings',
        lambda: safe_extract_stockanalysis_holdings(ticker, overview['kind']),
    )
    cef_rows = cefconnect.get('rows', {})
    cef_holdings = cefconnect.get('top_holdings', [])
    cef_sectors = cefconnect.get('sectors', [])
    cef_countries = cefconnect.get('countries', [])
    yahoo_top_holdings = extract_yahoo_top_holdings_rows(yahoo_data)
    yahoo_sector_rows = extract_yahoo_sector_rows(yahoo_data)
    is_cef_like = bool(cef_rows)
    inception_date = extract_inception_date_with_cache(
        ticker, home_page_url, yahoo_data, cef_rows, is_cef_like
    )
    asset_start_date = parse_date_to_timestamp(inception_date)

    category_value = cached_category
    segment_value = cached_segment

    if is_missing_value(category_value) or is_missing_value(segment_value):
        stockanalysis_category = normalize_classification_candidate(first_present(label_pairs.get('Category'), label_pairs.get('Asset Class')))
        stockanalysis_segment = normalize_classification_candidate(first_present(label_pairs.get('Region'), label_pairs.get('Asset Class')))
        cef_category_raw = normalize_classification_candidate(cef_rows.get('Category:'))
        cef_category, cef_segment = split_hyphenated_label(cef_category_raw)
        cef_segment = first_present(cef_segment, normalize_classification_candidate(cef_countries[0][0] if cef_countries else pd.NA))
        official_category = extract_official_category_label(home_page_url) if is_missing_value(category_value) else pd.NA
        official_segment = extract_official_segment_label(home_page_url) if is_missing_value(segment_value) else pd.NA
        yahoo_category = extract_yahoo_category_label(yahoo_data) if is_missing_value(category_value) else pd.NA
        yahoo_segment = extract_yahoo_segment_label(yahoo_data) if is_missing_value(segment_value) else pd.NA

        if is_missing_value(category_value):
            category_value = first_present(cef_category, official_category, yahoo_category) if is_cef_like else first_present(stockanalysis_category, official_category, yahoo_category)
        if is_missing_value(segment_value):
            segment_value = first_present(cef_segment, official_segment, yahoo_segment) if is_cef_like else first_present(stockanalysis_segment, official_segment, yahoo_segment)

        if should_override_with_official(category_value, official_category):
            category_value = official_category
        if should_override_with_official(segment_value, official_segment):
            segment_value = official_segment
        if is_missing_value(category_value):
            category_value = extract_morningstar_category_label(ticker, vehicle_type, is_cef_like=is_cef_like)

    benchmark_attempts = []
    benchmark_source = 'unavailable'
    benchmark = cached_benchmark
    if not is_missing_value(benchmark):
        benchmark_source = 'persistent fund cache'
        benchmark_attempts.append(benchmark_source)
    else:
        benchmark_candidates = [
            ('Official issuer page', extract_official_primary_benchmark(home_page_url)),
            ('Yahoo quoteSummary', extract_yahoo_primary_benchmark(yahoo_data)),
            (
                'Morningstar fund page',
                extract_morningstar_primary_benchmark(
                    ticker, vehicle_type, is_cef_like=is_cef_like
                ),
            ),
            ('Stock Analysis overview', clean_benchmark_label(label_pairs.get('Index Tracked'))),
        ]
        benchmark, benchmark_source, benchmark_attempts = select_first_source_value(
            benchmark_candidates
        )
        benchmark = canonical_primary_benchmark(ticker, benchmark)
        if is_missing_value(benchmark):
            verified_benchmark = PRIMARY_BENCHMARK_CANONICAL_BY_TICKER.get(
                text_or_empty(ticker).upper().strip()
            )
            if verified_benchmark:
                benchmark = verified_benchmark
                benchmark_source = 'verified benchmark identity map'
                benchmark_attempts.append(benchmark_source)
    benchmark_proxy = benchmark_proxy_ticker(ticker, benchmark)
    benchmark_proxy_exactness = BENCHMARK_PROXY_EXACTNESS_BY_TICKER.get(
        text_or_empty(ticker).upper().strip(), 'unknown'
    )
    record_fund_metric_source(
        ticker,
        'Primary Benchmark',
        source=benchmark_source,
        attempted_sources=benchmark_attempts,
        benchmark_proxy=benchmark_proxy,
        proxy_exactness=benchmark_proxy_exactness,
    )
    classification_text = f'{category_value} {segment_value} {benchmark} {portfolio_classification}'
    is_bond_or_bond_heavy = is_bond_fund(classification_text)
    is_equity_applicable = not is_bond_or_bond_heavy and not is_non_equity_fund(classification_text)
    official_metrics = extract_official_bond_and_spread_metrics(home_page_url)

    fund_risk_metrics = {
        'Relative Return vs Benchmark (%)': pd.NA,
        'Sharpe Ratio': pd.NA,
        'Sortino Ratio': pd.NA,
        'Max Drawdown (%)': pd.NA,
    }
    try:
        fund_risk_metrics = compute_fund_risk_metrics(
            ticker, benchmark, asset_start_date=asset_start_date
        )
    except Exception as exc:
        if 'already failed this run' not in str(exc):
            print(f'[WARNING] Failed to compute fund risk metrics for {ticker}: {exc}')

    yahoo_price_history = None
    try:
        yahoo_price_history = fetch_yahoo_adjusted_close_series(ticker, years=11, interval='1d')
    except Exception as exc:
        print(f'[WARNING] Failed to fetch Yahoo price history for {ticker}: {exc}')

    performance_as_of = (
        yahoo_price_history.dropna().sort_index().index[-1]
        if yahoo_price_history is not None and not yahoo_price_history.dropna().empty
        else pd.Timestamp.now().normalize()
    )
    official_ytd_return = extract_official_ytd_total_return(home_page_url) if vehicle_type == 'ETF' else pd.NA
    official_one_year_return = extract_official_visible_trailing_return(home_page_url, years=1) if vehicle_type == 'ETF' else pd.NA
    official_two_year_return = extract_official_visible_trailing_return(home_page_url, years=2) if vehicle_type == 'ETF' else pd.NA
    official_three_year_return = extract_official_visible_trailing_return(home_page_url, years=3) if vehicle_type == 'ETF' else pd.NA
    if not is_return_period_eligible(asset_start_date, 1, performance_as_of):
        official_one_year_return = pd.NA
    if not is_return_period_eligible(asset_start_date, 2, performance_as_of):
        official_two_year_return = pd.NA
    if not is_return_period_eligible(asset_start_date, 3, performance_as_of):
        official_three_year_return = pd.NA
    yahoo_ytd_return = compute_ytd_return_from_series(
        yahoo_price_history, asset_start_date=asset_start_date
    )
    yahoo_one_year_return = compute_trailing_total_return_from_series(
        yahoo_price_history, years=1, asset_start_date=asset_start_date
    )
    yahoo_two_year_return = compute_trailing_annualized_return_from_series(
        yahoo_price_history, years=2, asset_start_date=asset_start_date
    )
    yahoo_three_year_return = compute_trailing_annualized_return_from_series(
        yahoo_price_history, years=3, asset_start_date=asset_start_date
    )
    yahoo_five_year_return = compute_trailing_annualized_return_from_series(
        yahoo_price_history, years=5, asset_start_date=asset_start_date
    )
    yahoo_ten_year_return = compute_trailing_annualized_return_from_series(
        yahoo_price_history, years=10, asset_start_date=asset_start_date
    )

    barchart_performance = ''
    if needs_barchart_performance(
        first_present(official_ytd_return, yahoo_ytd_return),
        first_present(official_one_year_return, yahoo_one_year_return),
        first_present(official_three_year_return, yahoo_three_year_return),
        yahoo_five_year_return,
        yahoo_ten_year_return,
    ):
        barchart_performance = cached_fund_source_value(
            ticker,
            'Barchart performance',
            lambda: safe_extract_barchart_performance_text(ticker),
        )

    yahoo_average_volume_k = pd.NA
    try:
        yahoo_volume_history = fetch_yahoo_volume_series(ticker, years=1, interval='1d')
        yahoo_average_volume_k = compute_average_daily_volume_k_from_series(yahoo_volume_history, days=30)
    except Exception as exc:
        print(f'[WARNING] Failed to fetch Yahoo volume history for {ticker}: {exc}')

    fund_price_metrics = extract_fund_price_metrics(
        yahoo_data,
        yahoo_price_history,
        row_pairs,
        cef_rows,
    )

    aum_candidates = [
        (
            'Yahoo quoteSummary totalAssets',
            safe_div(
                quote_summary_value(yahoo_data, 'summaryDetail', 'totalAssets'),
                1_000_000_000,
            ),
            'fund_share_class',
        ),
        (
            'Yahoo defaultKeyStatistics totalAssets',
            safe_div(
                quote_summary_value(yahoo_data, 'defaultKeyStatistics', 'totalAssets'),
                1_000_000_000,
            ),
            'fund_share_class',
        ),
        (
            'CEFConnect total common assets',
            parse_billions(cef_rows.get('Total Common Assets:')),
            'cef_fund',
        ),
        (
            'CEFConnect total investment exposure',
            parse_billions(cef_rows.get('Total Investment Exposure:')),
            'cef_fund',
        ),
        (
            'Barchart assets under management',
            parse_billions(barchart_field(barchart_overview, 'Assets Under Management')),
            'unknown_scope',
        ),
        (
            'Stock Analysis assets',
            parse_billions(row_pairs.get('Assets')),
            'unknown_scope',
        ),
        (
            'Stock Analysis market value',
            parse_billions(row_pairs.get('Market Value')),
            'unknown_scope',
        ),
    ]
    assets_under_management = pd.NA
    aum_source = 'unavailable'
    aum_scope = None
    aum_attempts = []
    for source_name, candidate, scope in aum_candidates:
        aum_attempts.append(source_name)
        if not is_missing_value(candidate):
            assets_under_management = candidate
            aum_source = source_name
            aum_scope = scope
            break
    record_fund_metric_source(
        ticker,
        'Assets Under Management (USD Billions)',
        source=aum_source,
        source_kind='asset_scope_validation',
        attempted_sources=aum_attempts,
        asset_scope=aum_scope,
    )

    top_10_weight = pd.NA
    holdings_source = yahoo_top_holdings or top_holdings or cef_holdings
    if holdings_source:
        weights = [parse_percent(row[2]) for row in holdings_source[:10] if len(row) >= 3]
        weights = [w for w in weights if w is not pd.NA and not pd.isna(w)]
        if weights:
            top_10_weight = sum(weights)
    portfolio_trailing_pe = estimate_portfolio_trailing_pe(all_holdings, top_holdings or cef_holdings) if is_equity_applicable else pd.NA
    portfolio_roe = estimate_portfolio_roe(all_holdings, top_holdings or cef_holdings) if is_equity_applicable else pd.NA
    official_portfolio_pe = parse_number(
        official_metrics.get('Portfolio-Weighted P/E Ratio (Trailing)')
    )
    if not is_missing_value(official_portfolio_pe) and float(official_portfolio_pe) <= 0:
        official_portfolio_pe = pd.NA
    selected_portfolio_pe = first_present(official_portfolio_pe, portfolio_trailing_pe)
    if not is_missing_value(official_portfolio_pe):
        portfolio_pe_source = 'Official issuer page'
        portfolio_pe_source_kind = 'issuer'
        portfolio_pe_attempts = ['Official issuer page']
    elif not is_missing_value(portfolio_trailing_pe):
        portfolio_pe_source = 'holdings-weighted estimate'
        portfolio_pe_source_kind = 'derived'
        portfolio_pe_attempts = ['Official issuer page', 'holdings-weighted estimate']
    else:
        portfolio_pe_source = 'unavailable'
        portfolio_pe_source_kind = 'source_fallback'
        portfolio_pe_attempts = ['Official issuer page', 'holdings-weighted estimate']
    record_fund_metric_source(
        ticker,
        'Portfolio-Weighted P/E Ratio (Trailing)',
        source=portfolio_pe_source,
        source_kind=portfolio_pe_source_kind,
        attempted_sources=portfolio_pe_attempts,
    )

    ytd_return = extract_barchart_period_return(barchart_performance, 'YTD')
    if ytd_return is pd.NA:
        ytd_return = extract_barchart_period_return(barchart_performance, 'Year to Date')
    one_year_return = extract_barchart_period_return(barchart_performance, '52-Week')
    if one_year_return is pd.NA:
        one_year_return = extract_barchart_period_return(barchart_performance, '1-Year')
    three_year_total = extract_barchart_period_return(barchart_performance, '3-Year')
    five_year_total = extract_barchart_period_return(barchart_performance, '5-Year')
    ten_year_total = extract_barchart_period_return(barchart_performance, '10-Year')
    if not is_return_period_eligible(asset_start_date, 1, performance_as_of):
        one_year_return = pd.NA
    if not is_return_period_eligible(asset_start_date, 3, performance_as_of):
        three_year_total = pd.NA
    if not is_return_period_eligible(asset_start_date, 5, performance_as_of):
        five_year_total = pd.NA
    if not is_return_period_eligible(asset_start_date, 10, performance_as_of):
        ten_year_total = pd.NA

    barchart_three_year_annualized = (
        annualize_return(three_year_total, 3)
        if not is_missing_value(three_year_total) else pd.NA
    )
    barchart_five_year_annualized = (
        annualize_return(five_year_total, 5)
        if not is_missing_value(five_year_total) else pd.NA
    )
    barchart_ten_year_annualized = (
        annualize_return(ten_year_total, 10)
        if not is_missing_value(ten_year_total) else pd.NA
    )
    selected_returns = {
        'YTD Total Return (%)': select_return_candidate([
            ('Official issuer page', 'issuer_reported', official_ytd_return),
            ('Yahoo adjusted close', 'market_price_total_return', yahoo_ytd_return),
            ('Barchart performance', 'market_price_total_return', ytd_return),
        ]),
        '1-Year Total Return (%)': select_return_candidate([
            ('Official issuer page', 'issuer_reported', official_one_year_return),
            ('Yahoo adjusted close', 'market_price_total_return', yahoo_one_year_return),
            ('CEFConnect NAV return', 'nav_total_return', parse_percent(cef_rows.get('Total Return on NAV (12 months):'))),
            ('Barchart performance', 'market_price_total_return', one_year_return),
        ]),
        '2-Year Annualized Total Return (%)': select_return_candidate([
            ('Official issuer page', 'issuer_reported', official_two_year_return),
            ('Yahoo adjusted close', 'market_price_total_return', yahoo_two_year_return),
        ]),
        '3-Year Annualized Total Return (%)': select_return_candidate([
            ('Official issuer page', 'issuer_reported', official_three_year_return),
            ('Yahoo adjusted close', 'market_price_total_return', yahoo_three_year_return),
            ('Barchart performance', 'market_price_total_return', barchart_three_year_annualized),
        ]),
        '5-Year Annualized Total Return (%)': select_return_candidate([
            ('Yahoo adjusted close', 'market_price_total_return', yahoo_five_year_return),
            ('Barchart performance', 'market_price_total_return', barchart_five_year_annualized),
        ]),
        '10-Year Annualized Total Return (%)': select_return_candidate([
            ('Yahoo adjusted close', 'market_price_total_return', yahoo_ten_year_return),
            ('Barchart performance', 'market_price_total_return', barchart_ten_year_annualized),
        ]),
    }
    for metric_name, selected in selected_returns.items():
        years = {
            'YTD Total Return (%)': None,
            '1-Year Total Return (%)': 1,
            '2-Year Annualized Total Return (%)': 2,
            '3-Year Annualized Total Return (%)': 3,
            '5-Year Annualized Total Return (%)': 5,
            '10-Year Annualized Total Return (%)': 10,
        }[metric_name]
        period_start = (
            pd.Timestamp(year=performance_as_of.year, month=1, day=1)
            if years is None else performance_as_of - pd.DateOffset(years=years)
        )
        record_fund_metric_source(
            ticker,
            metric_name,
            source=selected['source'],
            source_kind='return_selection',
            attempted_sources=selected['attempted_sources'],
            return_basis=selected['return_basis'],
            as_of_date=performance_as_of.date().isoformat(),
            period_start=period_start.date().isoformat(),
            period_end=performance_as_of.date().isoformat(),
            rejection_reason=(
                'no_complete_eligible_period'
                if is_missing_value(selected['value']) else None
            ),
        )

    sector_concentration = first_present(
        format_exposure_summary(yahoo_sector_rows, 'Top sectors'),
        format_exposure_summary(cef_sectors, 'Top sectors'),
    )
    geographic_attempts = []
    geographic_candidates = [
        ('Official issuer page', extract_official_geographic_exposure(home_page_url)),
        (
            'CEFConnect countries' if is_cef_like else 'Yahoo quoteSummary geography',
            format_exposure_summary(cef_countries, 'Top countries')
            if is_cef_like else extract_yahoo_geographic_exposure(yahoo_data),
        ),
        (
            'Yahoo quoteSummary geography' if is_cef_like else 'CEFConnect countries',
            extract_yahoo_geographic_exposure(yahoo_data)
            if is_cef_like else format_exposure_summary(cef_countries, 'Top countries'),
        ),
    ]
    stockanalysis_region = normalize_geographic_focus_label(label_pairs.get('Region'))
    if not is_missing_value(stockanalysis_region):
        geographic_candidates.append(
            ('Stock Analysis overview region', f'Region focus: {stockanalysis_region}')
        )
    geographic_candidates.append(
        ('Holdings country inference', derive_geographic_exposure_from_holdings(all_holdings, top_holdings))
    )
    geographic_exposure, geographic_source, geographic_attempts = select_first_source_value(
        geographic_candidates
    )
    record_fund_metric_source(
        ticker,
        'Geographic Exposure',
        source=geographic_source,
        attempted_sources=geographic_attempts,
    )

    average_volume = first_present(
        parse_number(cef_rows.get('Average Daily Volume (shares):')),
        parse_number(row_pairs.get('Volume')),
    )
    average_volume_k = pd.NA
    if average_volume is not pd.NA and not pd.isna(average_volume):
        average_volume_k = round(average_volume / 1000)

    if is_missing_value(cached_fund_name):
        fund_name = first_present(
            quote_summary_value(yahoo_data, 'price', 'longName'),
            quote_summary_value(yahoo_data, 'price', 'shortName'),
            overview['title'],
            ticker,
        )
    else:
        fund_name = cached_fund_name

    expense_source = 'unavailable'
    expense_source_kind = 'source_fallback'
    expense_attempts = []
    expense_observed_at = None
    expense_source_url = None
    if not is_missing_value(cached_expense_ratio):
        net_expense_ratio = cached_expense_ratio
        expense_source = text_or_empty(cached_expense_metadata.get('source')).strip() or 'unavailable'
        expense_source_kind = 'persistent_cache'
        expense_attempts = ['persistent fund cache']
        expense_observed_at = cached_expense_metadata.get('observed_at')
        expense_source_url = cached_expense_metadata.get('source_url')
    else:
        expense_candidates = [('Official issuer page', extract_official_net_expense_ratio(home_page_url))]
        if is_cef_like:
            expense_candidates.extend([
                ('CEFConnect total expense ratio', parse_percent(cef_rows.get('Total:'))),
                ('CEFConnect management fees', parse_percent(cef_rows.get('Management Fees'))),
                ('Yahoo quoteSummary annual report expense ratio', extract_yahoo_net_expense_ratio(yahoo_data)),
            ])
        else:
            expense_candidates.extend([
                ('Yahoo quoteSummary annual report expense ratio', extract_yahoo_net_expense_ratio(yahoo_data)),
                ('CEFConnect total expense ratio', parse_percent(cef_rows.get('Total:'))),
                ('CEFConnect management fees', parse_percent(cef_rows.get('Management Fees'))),
            ])
        # Do not use Barchart's Management Fee as a net expense ratio; it can
        # represent gross management fees and was a source of mislabeled data.
        expense_candidates.append(
            ('Morningstar fund page', extract_morningstar_net_expense_ratio(ticker, vehicle_type, is_cef_like=is_cef_like))
        )
        net_expense_ratio, expense_source, expense_attempts = select_first_source_value(expense_candidates)
        if not is_missing_value(net_expense_ratio):
            expense_observed_at = utc_now_iso()
            expense_source_url = (
                home_page_url
                if expense_source == 'Official issuer page' and not is_missing_value(home_page_url)
                else None
            )
        expense_source_kind = 'issuer' if expense_source == 'Official issuer page' else 'source_fallback'

    record_fund_metric_source(
        ticker,
        NET_EXPENSE_RATIO_METRIC,
        source=expense_source,
        source_kind=expense_source_kind,
        attempted_sources=expense_attempts,
        observed_at=expense_observed_at,
        source_url=expense_source_url,
    )

    number_of_holdings, number_of_holdings_cache_update = resolve_number_of_holdings_with_cache(
        ticker,
        home_page_url,
        yahoo_data,
        cef_rows,
        vehicle_type,
        is_cef_like=is_cef_like,
    )
    holdings_source = number_of_holdings_cache_update.get('source', 'unavailable')
    holdings_source_kind = (
        'persistent_cache'
        if holdings_source.startswith('persistent fund cache')
        else 'source_fallback'
    )
    record_fund_metric_source(
        ticker,
        'Number of Holdings',
        source=holdings_source,
        source_kind=holdings_source_kind,
        attempted_sources=number_of_holdings_cache_update.get('attempted_sources', []),
    )

    metrics = {
        'Fund Name': fund_name,
        'Category': category_value,
        'Segment': segment_value,
        'Primary Benchmark': benchmark,
        'Net Expense Ratio (%)': net_expense_ratio,
        'Assets Under Management (USD Billions)': assets_under_management,
        **fund_price_metrics,
        'Number of Holdings': number_of_holdings,
        'Inception Date': inception_date,
        'Distribution Frequency': first_present(cef_rows.get('Distribution Frequency'), row_pairs.get('Payout Frequency', pd.NA)),
        'Distribution Yield (%)': first_present(
            official_metrics.get('Distribution Yield (%)'),
            official_metrics.get('12-Month Yield (%)') if vehicle_type == 'ETF' else pd.NA,
            parse_percent(cef_rows.get('Distribution Rate')),
            barchart_dividend_yield(barchart_overview),
        ),
        'SEC Yield (%)': official_metrics.get('SEC Yield (%)'),
        '12-Month Yield (%)': first_present(
            official_metrics.get('12-Month Yield (%)'),
            parse_percent(cef_rows.get('Annualized Distribution Rate on NAV:')),
            barchart_dividend_yield(barchart_overview),
        ),
        'YTD Total Return (%)': selected_returns['YTD Total Return (%)']['value'],
        '1-Year Total Return (%)': selected_returns['1-Year Total Return (%)']['value'],
        '2-Year Annualized Total Return (%)': selected_returns['2-Year Annualized Total Return (%)']['value'],
        '3-Year Annualized Total Return (%)': selected_returns['3-Year Annualized Total Return (%)']['value'],
        '5-Year Annualized Total Return (%)': selected_returns['5-Year Annualized Total Return (%)']['value'],
        '10-Year Annualized Total Return (%)': selected_returns['10-Year Annualized Total Return (%)']['value'],
        'Relative Return vs Benchmark (%)': fund_risk_metrics.get('Relative Return vs Benchmark (%)', pd.NA),
        'Sharpe Ratio': fund_risk_metrics.get('Sharpe Ratio', pd.NA),
        'Sortino Ratio': fund_risk_metrics.get('Sortino Ratio', pd.NA),
        'Max Drawdown (%)': fund_risk_metrics.get('Max Drawdown (%)', pd.NA),
        'Tracking Difference vs Benchmark (1-Year, %)': fund_risk_metrics.get('Tracking Difference vs Benchmark (1-Year, %)', pd.NA),
        'Benchmark Ticker': first_present(cached_benchmark_ticker, fund_risk_metrics.get('Benchmark Ticker', pd.NA)),
        'Top 10 Holdings (% of Net Assets)': top_10_weight,
        'Sector Concentration': sector_concentration,
        'Geographic Exposure': geographic_exposure,
        'Market-Cap Breakdown': pd.NA,
        'Portfolio-Weighted P/E Ratio (Trailing)': selected_portfolio_pe,
        'Portfolio Return on Equity (%)': portfolio_roe,
        'Average Daily Volume (30-Day, k\'s)': first_present(yahoo_average_volume_k, average_volume_k),
        'Effective Duration': official_metrics.get('Effective Duration') if is_bond_or_bond_heavy else pd.NA,
        'Average Maturity': official_metrics.get('Average Maturity') if is_bond_or_bond_heavy else pd.NA,
        'Yield to Maturity (%)': official_metrics.get('Yield to Maturity (%)') if is_bond_or_bond_heavy else pd.NA,
        'Credit Quality Mix': official_metrics.get('Credit Quality Mix') if is_bond_or_bond_heavy else pd.NA,
    }

    metrics['_metric_cache_updates'] = {
        'Primary Benchmark': {
            'updated': not is_missing_value(benchmark) and (
                is_missing_value(cached_benchmark) or cached_benchmark != benchmark
            ),
            'source': benchmark_source,
            'parser_version': PRIMARY_BENCHMARK_SCHEMA_VERSION,
        },
        NET_EXPENSE_RATIO_METRIC: {
            'updated': (
                is_missing_value(cached_expense_ratio)
                and not is_missing_value(metrics.get(NET_EXPENSE_RATIO_METRIC, pd.NA))
                and expense_source != 'unavailable'
            ),
            'source': expense_source,
            'observed_at': expense_observed_at,
            'source_url': expense_source_url,
            'parser_version': NET_EXPENSE_RATIO_CACHE_SCHEMA_VERSION,
        },
        'Number of Holdings': number_of_holdings_cache_update,
    }

    update_fund_evergreen_cache_entry(ticker, metrics)

    return metrics


def sort_columns_by_row_value(df, row_label):
    if row_label not in df.index:
        return df

    def _sort_key(column_name):
        raw_value = df.at[row_label, column_name]
        numeric_value = parse_number(raw_value)
        if not is_missing_value(numeric_value):
            return (0, -float(numeric_value), str(column_name).strip().lower())
        value = '' if pd.isna(raw_value) else str(raw_value).strip().lower()
        return (1, value, str(column_name).strip().lower())

    sorted_columns = sorted(df.columns, key=_sort_key)
    return df[sorted_columns]


def filter_and_reorder_metrics(df, allowed_metrics, priority_order):
    if df is None or df.empty:
        return df
    filtered_metrics = [metric for metric in df.index if metric in allowed_metrics]
    priority_present = [metric for metric in priority_order if metric in filtered_metrics]
    middle_metrics = [metric for metric in filtered_metrics if metric not in priority_order]
    return df.reindex(priority_present + middle_metrics)


def add_source_logic_column(df, source_logic_map):
    if df is None or df.empty:
        return df
    source_logic = [
        source_logic_map.get(metric, 'Primary: deterministic web extractor. Calc: direct published field. Fallback: blank if unavailable.')
        for metric in df.index
    ]
    df = df.copy()
    df[SOURCE_LOGIC_COLUMN] = source_logic
    return df


def verify_sheet_layout(worksheet, require_source_logic=True):
    freeze_value = worksheet.freeze_panes
    freeze_label = freeze_value.coordinate if hasattr(freeze_value, 'coordinate') else str(freeze_value)
    if freeze_label != 'B2':
        raise RuntimeError(
            f"Sheet '{worksheet.title}' lost freeze panes; expected B2 but found {freeze_label!r}."
        )

    if require_source_logic:
        headers = [worksheet.cell(1, col_idx).value for col_idx in range(1, worksheet.max_column + 1)]
        if SOURCE_LOGIC_COLUMN not in headers:
            raise RuntimeError(
                f"Sheet '{worksheet.title}' is missing the '{SOURCE_LOGIC_COLUMN}' column after workbook generation."
            )
        if headers[-1] != SOURCE_LOGIC_COLUMN:
            raise RuntimeError(
                f"Sheet '{worksheet.title}' does not keep '{SOURCE_LOGIC_COLUMN}' as the last column."
            )


def collect_unresolved_fund_sources(funds_df):
    report = {
        'official_home_page_missing': [],
        'primary_benchmark_missing': [],
        'number_of_holdings_missing': [],
        'geographic_exposure_missing': [],
    }
    if funds_df is None or funds_df.empty:
        return report
    ticker_columns = [col for col in funds_df.columns if col != SOURCE_LOGIC_COLUMN]
    for ticker in ticker_columns:
        if is_missing_value(get_cached_fund_home_page(ticker)):
            report['official_home_page_missing'].append(str(ticker))
        for metric_name, key in (
            ('Primary Benchmark', 'primary_benchmark_missing'),
            ('Number of Holdings', 'number_of_holdings_missing'),
            ('Geographic Exposure', 'geographic_exposure_missing'),
        ):
            if metric_name not in funds_df.index:
                continue
            value = funds_df.at[metric_name, ticker]
            if is_missing_value(value) or str(value).strip() in {'', '<NA>', 'nan', 'None'}:
                report[key].append(str(ticker))
    return report


def collect_metric_fill_stats(dataframes_by_sheet):
    report = {}
    for sheet_name, df in dataframes_by_sheet.items():
        if df is None or df.empty:
            continue
        value_columns = [col for col in df.columns if col != SOURCE_LOGIC_COLUMN]
        sheet_report = {}
        total_columns = len(value_columns)
        for metric_name, row in df.iterrows():
            missing = []
            for col in value_columns:
                value = row.get(col, pd.NA)
                if is_missing_value(value) or str(value).strip() in {'', '<NA>', 'nan', 'None'}:
                    missing.append(str(col))
            missing_count = len(missing)
            filled_count = total_columns - missing_count
            fill_rate_pct = round((filled_count / total_columns) * 100.0, 2) if total_columns else 0.0
            sheet_report[str(metric_name)] = {
                'filled': filled_count,
                'missing': missing_count,
                'total': total_columns,
                'fill_rate_pct': fill_rate_pct,
                'missing_tickers': missing,
            }
        report[sheet_name] = sheet_report
    return report


def collect_metric_quality_report(requested_by_sheet, dataframes_by_sheet):
    """Build conservative per-cell quality/provenance evidence for Phase 1."""
    cells = []
    status_by_sheet = TICKER_RUN_STATUS
    for sheet_name, requested in requested_by_sheet.items():
        dataframe = dataframes_by_sheet.get(sheet_name)
        if dataframe is None or dataframe.empty:
            continue
        output_tickers = [
            str(column).upper().strip()
            for column in dataframe.columns
            if column != SOURCE_LOGIC_COLUMN
        ]
        for metric_name in dataframe.index:
            metric_key = str(metric_name)
            for ticker in output_tickers:
                ticker_key = str(ticker).upper().strip()
                value = dataframe.at[metric_name, ticker]
                existing = METRIC_PROVENANCE.get((sheet_name, ticker_key, metric_key))
                if existing is None:
                    existing = {
                        'sheet': sheet_name,
                        'ticker': ticker_key,
                        'metric': metric_key,
                        'value_status': 'fresh' if _metric_present(value) else 'missing',
                        'refresh_status': 'fetched' if _metric_present(value) else 'not_available',
                        'value_present': _metric_present(value),
                        'source': 'untracked selection',
                        'source_kind': 'unknown',
                        'source_url': None,
                        'asset_scope': None,
                        'return_basis': None,
                        'as_of_date': None,
                        'period_start': None,
                        'period_end': None,
                        'rejection_reason': None,
                        'benchmark_proxy': None,
                        'proxy_exactness': None,
                        'observed_at': None,
                        'checked_at': utc_now_iso(),
                        'age_days': None,
                        'dependencies': {},
                        'attempted_sources': [],
                        'error': None,
                    }
                else:
                    existing = dict(existing)

                ticker_status = status_by_sheet.get(sheet_name, {}).get(ticker_key, {})
                if ticker_status.get('status') == 'stale_fallback':
                    existing.update({
                        'value_status': 'stale' if _metric_present(value) else 'missing',
                        'refresh_status': 'source_failed',
                        'source': 'previous_workbook',
                        'source_kind': 'stale_fallback',
                        'error': ticker_status.get('error'),
                    })
                elif ticker_status.get('status') == 'failed':
                    existing.update({
                        'value_status': 'missing' if not _metric_present(value) else 'stale',
                        'refresh_status': 'source_failed',
                        'source': 'ticker extraction',
                        'source_kind': 'failed',
                        'error': ticker_status.get('error'),
                    })
                cells.append(existing)

    cells.sort(key=lambda item: (item['sheet'], item['metric'], item['ticker']))
    grouped = defaultdict(lambda: defaultdict(list))
    for cell in cells:
        grouped[cell['sheet']][cell['metric']].append(cell)

    summary = {}
    for sheet_name, metrics in grouped.items():
        summary[sheet_name] = {}
        for metric_name, metric_cells in sorted(metrics.items()):
            value_counts = Counter(cell['value_status'] for cell in metric_cells)
            refresh_counts = Counter(cell['refresh_status'] for cell in metric_cells)
            tickers_by_status = defaultdict(list)
            for cell in metric_cells:
                tickers_by_status[cell['value_status']].append(cell['ticker'])
            summary[sheet_name][metric_name] = {
                'total': len(metric_cells),
                'fresh': value_counts.get('fresh', 0),
                'cached_fresh': value_counts.get('cached_fresh', 0),
                'stale': value_counts.get('stale', 0),
                'missing': value_counts.get('missing', 0),
                'unknown': value_counts.get('unknown', 0),
                'source_failed': refresh_counts.get('source_failed', 0),
                'refresh_status_counts': dict(sorted(refresh_counts.items())),
                'tickers_by_status': {
                    key: sorted(values)
                    for key, values in sorted(tickers_by_status.items())
                },
                'source_failed_tickers': sorted(
                    cell['ticker']
                    for cell in metric_cells
                    if cell['refresh_status'] == 'source_failed'
                ),
            }

    return {
        'schema_version': 2,
        'run_id': os.environ.get('TICKER_RUN_ID'),
        'generated_at': utc_now_iso(),
        'summary': summary,
        'cells': cells,
    }


def save_metric_quality_report(report):
    """Persist JSON and CSV quality reports atomically outside the workbooks."""
    atomic_write_json(METRIC_QUALITY_REPORT_PATH, report)
    fieldnames = [
        'sheet', 'ticker', 'metric', 'value_status', 'refresh_status',
        'value_present', 'source', 'source_kind', 'source_url', 'asset_scope',
        'return_basis', 'as_of_date', 'period_start', 'period_end', 'rejection_reason',
        'benchmark_proxy', 'proxy_exactness', 'observed_at', 'checked_at',
        'age_days', 'dependencies', 'attempted_sources', 'error',
    ]
    buffer = io.StringIO()
    writer = csv.DictWriter(buffer, fieldnames=fieldnames, lineterminator='\n')
    writer.writeheader()
    for cell in report.get('cells', []):
        row = dict(cell)
        row['dependencies'] = json.dumps(row.get('dependencies') or {}, sort_keys=True)
        row['attempted_sources'] = json.dumps(row.get('attempted_sources') or [])
        writer.writerow({field: row.get(field) for field in fieldnames})
    atomic_write_text(METRIC_QUALITY_CSV_PATH, buffer.getvalue())


def save_delivery_quality_warnings(warnings):
    """Persist delivery-quality warnings without affecting email delivery."""
    atomic_write_json(
        DELIVERY_QUALITY_WARNINGS_PATH,
        {
            'schema_version': 1,
            'run_id': os.environ.get('TICKER_RUN_ID'),
            'generated_at': utc_now_iso(),
            'warnings': list(warnings or []),
        },
    )


def print_metric_quality_report(report):
    warnings = []
    for sheet_name, metrics in report.get('summary', {}).items():
        for metric_name, stats in metrics.items():
            if stats.get('stale') or stats.get('missing') or stats.get('source_failed') or stats.get('unknown'):
                warnings.append(
                    f"  - {sheet_name} / {metric_name}: "
                    f"fresh={stats.get('fresh', 0)}, "
                    f"cached_fresh={stats.get('cached_fresh', 0)}, "
                    f"stale={stats.get('stale', 0)}, "
                    f"missing={stats.get('missing', 0)}, "
                    f"source_failed={stats.get('source_failed', 0)}"
                )
    print('[INFO] Metric quality report:')
    if warnings:
        for warning in warnings:
            print(warning)
    else:
        print('  - all tracked metric cells are fresh or cache-fresh')


def save_metric_fill_stats_report(report):
    atomic_write_json(METRIC_FILL_STATS_PATH, report)


def print_metric_fill_stats_report(report):
    funds_report = report.get('Funds Summary', {})
    if not funds_report:
        return
    print('[INFO] Metric-level fill report:')
    for metric_name in ('Number of Holdings', 'Geographic Exposure', 'Primary Benchmark'):
        stats = funds_report.get(metric_name)
        if not stats:
            continue
        print(
            f"  - {metric_name}: {stats['filled']}/{stats['total']} filled, "
            f"{stats['missing']} missing"
        )


def save_unresolved_fund_sources_report(report):
    atomic_write_json(UNRESOLVED_FUND_SOURCES_PATH, report)


def print_unresolved_fund_sources_report(report):
    print('[INFO] Unresolved fund source report:')
    for key, tickers in report.items():
        print(f'  - {key}: {len(tickers)} -> {", ".join(tickers) if tickers else "none"}')


def load_existing_sheet_dataframe(sheet_name):
    if not os.path.exists(OUTPUT_PATH):
        return None
    try:
        df = pd.read_excel(OUTPUT_PATH, sheet_name=sheet_name, index_col=0)
    except Exception:
        return None
    if df is None or df.empty:
        return None
    return df


def format_excel(workbook, sheet_name, cell_comments=None):
    """Compatibility wrapper around the isolated workbook formatter."""
    return format_workbook_sheet(
        workbook,
        sheet_name,
        cell_comments,
        source_logic_column=SOURCE_LOGIC_COLUMN,
        source_logic_col_width=SOURCE_LOGIC_COL_WIDTH,
        conditional_rules=(
            FUNDS_CONDITIONAL_METRIC_RULES
            if sheet_name == 'Funds Summary'
            else CONDITIONAL_METRIC_RULES
        ),
        percent_metrics=PERCENT_METRICS,
        two_decimal_percent_metrics=TWO_DECIMAL_PERCENT_METRICS,
        currency_metrics=CURRENCY_METRICS,
        currency_whole_metrics=CURRENCY_WHOLE_METRICS,
        whole_number_metrics=WHOLE_NUMBER_METRICS,
        one_decimal_number_metrics=ONE_DECIMAL_NUMBER_METRICS,
        whole_number_percent_metrics=WHOLE_NUMBER_PERCENT_METRICS,
    )


def reset_metric_provenance():
    """Clear per-run metric provenance without touching persistent caches."""
    METRIC_PROVENANCE.clear()
    RISK_METRIC_PROVENANCE.clear()
    FUND_METRIC_SOURCE_PROVENANCE.clear()


def _metric_present(value):
    return not is_missing_value(value) and str(value).strip() not in {'', '<NA>', 'nan', 'None'}


def _dependency_quality(metadata):
    """Normalize source/cache metadata into the Phase 1 quality vocabulary."""
    if not metadata:
        return {
            'value_status': 'missing',
            'refresh_status': 'source_failed',
            'source': 'unknown',
            'source_kind': 'unknown',
        }
    source = metadata.get('source') or 'unknown'
    if metadata.get('not_applicable'):
        return {
            'value_status': 'missing',
            'refresh_status': 'not_applicable',
            'source': source,
            'source_kind': 'mapping',
        }
    if metadata.get('failed'):
        return {
            'value_status': 'missing',
            'refresh_status': 'source_failed',
            'source': source,
            'source_kind': 'current_run',
            'error': metadata.get('error'),
        }
    stale = bool(metadata.get('stale')) or source == 'persistent_cache_fallback'
    if stale:
        return {
            'value_status': 'stale',
            'refresh_status': 'source_failed',
            'source': source,
            'source_kind': 'persistent_cache',
            'observed_at': metadata.get('observed_at'),
        }
    if source == 'persistent_cache':
        return {
            'value_status': 'cached_fresh',
            'refresh_status': 'cache_hit',
            'source': source,
            'source_kind': 'persistent_cache',
            'observed_at': metadata.get('observed_at'),
        }
    return {
        'value_status': 'fresh',
        'refresh_status': 'fetched',
        'source': source,
        'source_kind': 'current_run',
        'observed_at': metadata.get('observed_at'),
    }


def _combine_dependency_quality(dependencies, value_present):
    qualities = list(dependencies.values()) if isinstance(dependencies, dict) else list(dependencies or [])
    if not qualities:
        return {
            'value_status': 'fresh' if value_present else 'missing',
            'refresh_status': 'fetched' if value_present else 'not_available',
        }
    if any(item.get('refresh_status') == 'source_failed' for item in qualities):
        return {
            'value_status': 'stale' if value_present else 'missing',
            'refresh_status': 'source_failed',
        }
    if any(item.get('value_status') == 'stale' for item in qualities):
        return {
            'value_status': 'stale' if value_present else 'missing',
            'refresh_status': 'cache_hit',
        }
    if any(item.get('value_status') == 'missing' for item in qualities):
        return {
            'value_status': 'missing',
            'refresh_status': 'not_available',
        }
    if all(item.get('refresh_status') == 'cache_hit' for item in qualities):
        return {
            'value_status': 'cached_fresh' if value_present else 'missing',
            'refresh_status': 'cache_hit',
        }
    return {
        'value_status': 'fresh' if value_present else 'missing',
        'refresh_status': 'fetched',
    }


def record_metric_provenance(
    sheet_name,
    ticker,
    metric_name,
    value,
    *,
    source='current_run',
    source_kind='current_run',
    value_status=None,
    refresh_status=None,
    observed_at=None,
    dependencies=None,
    attempted_sources=None,
    error=None,
    source_url=None,
    asset_scope=None,
    return_basis=None,
    as_of_date=None,
    period_start=None,
    period_end=None,
    rejection_reason=None,
    benchmark_proxy=None,
    proxy_exactness=None,
):
    """Record one final metric decision for the quality report."""
    present = _metric_present(value)
    if value_status is None:
        value_status = 'fresh' if present else 'missing'
    if not present and value_status not in {'missing', 'not_applicable'}:
        value_status = 'missing'
    if refresh_status is None:
        refresh_status = 'fetched' if present else 'not_available'
    record = {
        'sheet': str(sheet_name),
        'ticker': str(ticker).upper().strip(),
        'metric': str(metric_name),
        'value_status': value_status,
        'refresh_status': refresh_status,
        'value_present': present,
        'source': source,
        'source_kind': source_kind,
        'source_url': source_url,
        'asset_scope': json_safe_metric_value(asset_scope),
        'return_basis': json_safe_metric_value(return_basis),
        'as_of_date': json_safe_metric_value(as_of_date),
        'period_start': json_safe_metric_value(period_start),
        'period_end': json_safe_metric_value(period_end),
        'rejection_reason': json_safe_metric_value(rejection_reason),
        'benchmark_proxy': json_safe_metric_value(benchmark_proxy),
        'proxy_exactness': json_safe_metric_value(proxy_exactness),
        'observed_at': observed_at,
        'checked_at': utc_now_iso(),
        'age_days': None,
        'dependencies': dependencies or {},
        'attempted_sources': attempted_sources or [],
        'error': error,
    }
    if observed_at:
        observed = parse_iso_datetime(observed_at)
        if observed is not None:
            if observed.tzinfo is None:
                observed = observed.replace(tzinfo=timezone.utc)
            record['age_days'] = round(
                max(0.0, (datetime.now(timezone.utc) - observed).total_seconds() / 86400.0),
                4,
            )
    METRIC_PROVENANCE[(str(sheet_name), str(ticker).upper().strip(), str(metric_name))] = record


def record_fund_metric_source(
    ticker,
    metric_name,
    *,
    source,
    source_kind='source_fallback',
    attempted_sources=None,
    observed_at=None,
    source_url=None,
    error=None,
    asset_scope=None,
    return_basis=None,
    as_of_date=None,
    period_start=None,
    period_end=None,
    rejection_reason=None,
    benchmark_proxy=None,
    proxy_exactness=None,
):
    ticker_key = str(ticker).upper().strip()
    FUND_METRIC_SOURCE_PROVENANCE.setdefault(ticker_key, {})[str(metric_name)] = {
        'source': source,
        'source_kind': source_kind,
        'attempted_sources': attempted_sources or [],
        'observed_at': observed_at,
        'source_url': source_url,
        'asset_scope': asset_scope,
        'return_basis': return_basis,
        'as_of_date': as_of_date,
        'period_start': period_start,
        'period_end': period_end,
        'rejection_reason': rejection_reason,
        'benchmark_proxy': benchmark_proxy,
        'proxy_exactness': proxy_exactness,
        'error': error,
    }


def select_first_source_value(candidates):
    """Select the first usable candidate and retain the attempted source order."""
    attempted_sources = []
    for source_name, candidate in candidates:
        attempted_sources.append(source_name)
        if not is_missing_value(candidate):
            return candidate, source_name, attempted_sources
    return pd.NA, 'unavailable', attempted_sources


def select_return_candidate(candidates):
    """Select a return while retaining source and market-price/NAV basis."""
    attempted_sources = []
    for source_name, return_basis, value in candidates:
        attempted_sources.append(source_name)
        if not is_missing_value(value):
            return {
                'value': value,
                'source': source_name,
                'return_basis': return_basis,
                'attempted_sources': attempted_sources,
            }
    return {
        'value': pd.NA,
        'source': 'unavailable',
        'return_basis': None,
        'attempted_sources': attempted_sources,
    }


def record_metrics_provenance(sheet_name, ticker, metrics, *, source, source_kind='current_run'):
    """Record ordinary metrics, then replace derived metrics with dependency-aware records."""
    for metric_name, value in (metrics or {}).items():
        if str(metric_name).startswith('_'):
            continue
        source_record = FUND_METRIC_SOURCE_PROVENANCE.get(
            str(ticker).upper().strip(), {}
        ).get(metric_name, {})
        record_metric_provenance(
            sheet_name,
            ticker,
            metric_name,
            value,
            source=source_record.get('source', source),
            source_kind=source_record.get('source_kind', source_kind),
            attempted_sources=source_record.get('attempted_sources'),
            observed_at=source_record.get('observed_at'),
            source_url=source_record.get('source_url'),
            asset_scope=source_record.get('asset_scope'),
            return_basis=source_record.get('return_basis'),
            as_of_date=source_record.get('as_of_date'),
            period_start=source_record.get('period_start'),
            period_end=source_record.get('period_end'),
            rejection_reason=source_record.get('rejection_reason'),
            benchmark_proxy=source_record.get('benchmark_proxy'),
            proxy_exactness=source_record.get('proxy_exactness'),
            error=source_record.get('error'),
        )
    for metric_name, derived in RISK_METRIC_PROVENANCE.get(str(ticker).upper().strip(), {}).items():
        value = (metrics or {}).get(metric_name, pd.NA)
        record_metric_provenance(
            sheet_name,
            ticker,
            metric_name,
            value,
            source='derived calculation',
            source_kind='derived',
            value_status=derived.get('value_status'),
            refresh_status=derived.get('refresh_status'),
            observed_at=derived.get('observed_at'),
            dependencies=derived.get('dependencies'),
            attempted_sources=derived.get('attempted_sources'),
            error=derived.get('error'),
        )

def build_equities_sheet(tickers):
    columns = {}
    comments = {}
    for ticker in tickers:
        with _timed_stage(f'equity:{ticker}'):
            try:
                metrics, ticker_comments = extract_equity_metrics_validated(ticker)
                columns[ticker] = metrics
                record_metrics_provenance(
                    'Individual Equities', ticker, metrics, source='equity extraction'
                )
                comments.update(ticker_comments)
                record_ticker_run_status('Individual Equities', ticker, 'fresh')
            except Exception as exc:
                print(f'[WARNING] Yahoo equity extraction failed for {ticker}; trying Stock Analysis fallback: {exc}')
                try:
                    columns[ticker] = extract_equity_metrics_from_stockanalysis(ticker)
                    record_metrics_provenance(
                        'Individual Equities',
                        ticker,
                        columns[ticker],
                        source='Stock Analysis fallback',
                    )
                    record_ticker_run_status(
                        'Individual Equities',
                        ticker,
                        'fallback',
                        error=type(exc).__name__,
                    )
                except Exception as fallback_exc:
                    print(f'[WARNING] Failed to fetch deterministic equity metrics for {ticker}: {fallback_exc}')
                    record_ticker_run_status(
                        'Individual Equities',
                        ticker,
                        'failed',
                        error=type(fallback_exc).__name__,
                    )
    if not columns:
        return None, {}
    df = pd.DataFrame(columns).reindex(EQUITY_METRIC_ORDER)
    df = filter_and_reorder_metrics(df, EQUITY_METRICS, EQUITY_METRIC_ORDER)
    df = sort_columns_by_row_value(df, 'Sector / Industry')
    return add_source_logic_column(df, EQUITY_SOURCE_LOGIC), comments


def build_funds_summary_sheet(etf_tickers, mutual_fund_tickers, geography_map=None):
    ordered_rows = (
        FUNDS_SUMMARY_CORE_ROWS
        + FUNDS_SUMMARY_ETF_ONLY_ROWS
        + FUNDS_SUMMARY_PRICE_ROWS
        + FUNDS_SUMMARY_TRAILING_ROWS
    )
    columns = {}
    geography_map = geography_map or {}

    for ticker in etf_tickers:
        with _timed_stage(f'fund:{ticker}'):
            try:
                columns[ticker] = extract_fund_metrics(ticker, 'ETF', geography_map.get(ticker, pd.NA))
                record_metrics_provenance(
                    'Funds Summary', ticker, columns[ticker], source='fund extraction'
                )
                record_ticker_run_status('Funds Summary', ticker, 'fresh')
            except Exception as exc:
                print(f'[WARNING] Failed to fetch deterministic fund metrics for {ticker}: {exc}')
                record_ticker_run_status(
                    'Funds Summary',
                    ticker,
                    'failed',
                    error=type(exc).__name__,
                )

    for ticker in mutual_fund_tickers:
        with _timed_stage(f'fund:{ticker}'):
            try:
                columns[ticker] = extract_fund_metrics(ticker, 'Mutual Fund', geography_map.get(ticker, pd.NA))
                record_metrics_provenance(
                    'Funds Summary', ticker, columns[ticker], source='fund extraction'
                )
                record_ticker_run_status('Funds Summary', ticker, 'fresh')
            except Exception as exc:
                print(f'[WARNING] Failed to fetch deterministic fund metrics for {ticker}: {exc}')
                record_ticker_run_status(
                    'Funds Summary',
                    ticker,
                    'failed',
                    error=type(exc).__name__,
                )

    if not columns:
        return None

    df = pd.DataFrame(columns).reindex(ordered_rows)
    df = sort_columns_by_row_value(df, '1-Year Total Return (%)')
    return add_source_logic_column(df, FUNDS_SOURCE_LOGIC)


def reset_ticker_run_status():
    TICKER_RUN_STATUS.clear()


def record_ticker_run_status(sheet_name, ticker, status, **details):
    sheet_status = TICKER_RUN_STATUS.setdefault(sheet_name, {})
    record = {'status': status}
    record.update(details)
    sheet_status[str(ticker).upper().strip()] = record


def collect_completeness_report(requested_by_sheet, dataframes_by_sheet):
    report = {'status': 'complete', 'sheets': {}}
    for sheet_name, requested in requested_by_sheet.items():
        requested_tickers = [str(ticker).upper().strip() for ticker in requested]
        dataframe = dataframes_by_sheet.get(sheet_name)
        output_tickers = []
        if dataframe is not None and not dataframe.empty:
            output_tickers = [
                str(column).upper().strip()
                for column in dataframe.columns
                if column != SOURCE_LOGIC_COLUMN
            ]
        missing = [ticker for ticker in requested_tickers if ticker not in output_tickers]
        statuses = TICKER_RUN_STATUS.get(sheet_name, {})
        stale = [
            ticker for ticker in output_tickers
            if statuses.get(ticker, {}).get('status') == 'stale_fallback'
        ]
        failed = [
            ticker for ticker in requested_tickers
            if statuses.get(ticker, {}).get('status') == 'failed'
        ]
        sheet_report = {
            'requested': requested_tickers,
            'output': output_tickers,
            'missing': missing,
            'stale_fallback': stale,
            'failed': failed,
            'complete': not missing,
        }
        report['sheets'][sheet_name] = sheet_report
        if missing or stale:
            report['status'] = 'degraded'
    return report


def save_completeness_report(report):
    atomic_write_json(COMPLETENESS_STATS_PATH, report)


def print_completeness_report(report):
    print(f"[INFO] Ticker completeness status: {report.get('status', 'unknown')}")
    for sheet_name, sheet_report in report.get('sheets', {}).items():
        print(
            f"  - {sheet_name}: {len(sheet_report.get('output', []))}/"
            f"{len(sheet_report.get('requested', []))} requested tickers present; "
            f"missing={len(sheet_report.get('missing', []))}, "
            f"stale_fallback={len(sheet_report.get('stale_fallback', []))}"
        )


def _write_sheet_csv(df, sheet_name):
    """Persist one sheet to Outputs/CSV/<Sheet-Name>-YYYY-MM-DD.csv atomically.

    Naming: spaces in sheet name -> hyphens (e.g. 'Funds Summary' ->
    'Funds-Summary'); date suffix matches the workbook's date. Written via a
    temp file + os.replace so a partial write never overwrites a previous CSV.
    """
    safe_sheet = sheet_name.replace(' ', '-')
    filename = f'{safe_sheet}-{CSV_DATE_SUFFIX}.csv'
    final_path = os.path.join(CSV_OUTPUT_DIR, filename)
    tmp_path = final_path + '.tmp'
    os.makedirs(CSV_OUTPUT_DIR, exist_ok=True)
    try:
        df.to_csv(tmp_path, index=True, encoding='utf-8')
        os.replace(tmp_path, final_path)
        print(f'CSV written: {final_path}')
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def _clear_equity_phase_caches():
    """Free in-memory caches only used during equity processing.

    Equity-only sources (SEC XBRL, Alpha Vantage, Finnhub) hold the bulk of the
    equity-phase RAM. After build_equities_sheet returns, none of these are
    read again; clearing them recovers ~50-150 MB on a typical portfolio.
    """
    SEC_COMPANYFACTS_CACHE.clear()
    ALPHA_VANTAGE_CACHE.clear()
    ALPHA_VANTAGE_ADJ_CLOSE_CACHE.clear()
    FINNHUB_CACHE.clear()
    gc.collect()


def _clear_fund_phase_caches():
    """Free fund-only and shared Yahoo caches before the Excel write phase."""
    OFFICIAL_FUND_SOURCE_CACHE.clear()
    MORNINGSTAR_SOURCE_CACHE.clear()
    ETFDB_SOURCE_CACHE.clear()
    INCEPTION_DATE_CACHE.clear()
    HOLDING_COUNTRY_CACHE.clear()
    CONSTITUENT_ROE_CACHE.clear()
    CONSTITUENT_TRAILING_PE_CACHE.clear()
    # Yahoo caches are shared across equities and funds; safe to drop now that
    # both build_*_sheet calls have completed.
    YAHOO_QUOTE_SUMMARY_CACHE.clear()
    YAHOO_ADJ_CLOSE_CACHE.clear()
    YAHOO_VOLUME_CACHE.clear()
    FRED_SERIES_CACHE.clear()
    FRED_SERIES_FAILURES.clear()
    with SINGLEFLIGHT_LOCKS_GUARD:
        SINGLEFLIGHT_LOCKS.clear()
    gc.collect()



def main_run():
    """Compatibility entrypoint delegating to the orchestration layer."""
    import sys
    from ticker_timing import RunTiming

    global RUN_TIMING
    RUN_TIMING = RunTiming(REPO_DIR)
    ticker_http.set_timing_recorder(RUN_TIMING.record_http)
    status = 'failed'
    pipeline_result = None
    pipeline_error = None
    try:
        pipeline_result = run_pipeline(sys.modules[__name__])
        status = 'success'
        return pipeline_result
    except BaseException as exc:
        pipeline_error = exc
        raise
    finally:
        timing_payload = None
        try:
            timing_payload = RUN_TIMING.finalize(status)
        except Exception as exc:
            print(f'[WARNING] Runtime timing log could not be written: {exc}')
        try:
            manifest = ticker_manifest.build_run_manifest(
                REPO_DIR,
                RUN_TIMING.run_id,
                status,
                timing_payload=timing_payload,
                pipeline_result=pipeline_result,
                error=type(pipeline_error).__name__ if pipeline_error else None,
            )
            ticker_manifest.validate_run_manifest(manifest)
            latest_manifest, _ = ticker_manifest.write_run_manifest(REPO_DIR, manifest)
            print(f'[INFO] Run manifest: {latest_manifest}')
        except Exception as exc:
            if pipeline_error is None:
                raise
            print(f'[WARNING] Run manifest could not be written: {exc}')


if __name__ == '__main__':
    main_run()
