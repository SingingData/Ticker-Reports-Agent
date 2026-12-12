# Metric Sources Reference

This document details the data sources and fallback hierarchy for each metric in the Key Ticker Metrics workbook.

---

## Overview

### Source Hierarchy

Metrics follow a priority-based source hierarchy:

1. **Primary** — Preferred source, highest reliability
2. **Secondary** — Used when primary is unavailable
3. **Tertiary** — Third-choice fallback
4. **Final Fallback** — Last resort (often blank/N/A)

### Cache Behavior

- **Evergreen Cache** — Values persist indefinitely until manually refreshed or source lookup returns a new value
- **Time-Limited Cache** — Values expire after a set period (e.g., 60 days) and trigger fresh lookups
- **Retention Window** — Stale cached values may be retained as fallbacks for a grace period (e.g., 120 days) when no source returns a value

---

## Data Sources

| Source | Type | Coverage | Notes |
|--------|------|----------|-------|
| **Yahoo Finance** | API | Broad | Primary for price, volume, returns, fundamentals |
| **Stock Analysis** | Web scrape | ETFs/Stocks | Category, segment, holdings; prone to 403 blocks |
| **Official Issuer Pages** | Web scrape | ETFs | Vanguard, iShares, Schwab, etc.; benchmark, expense ratio, holdings |
| **CEFConnect** | Web scrape | CEFs | Primary for closed-end fund metrics |
| **Morningstar** | Web scrape | Funds | Category, benchmark, holdings fallback |
| **Barchart** | Web scrape | Broad | Expense ratio, yield, returns fallback |
| **SEC EDGAR/XBRL** | API | US Stocks | Revenue, EPS, margins, debt ratios |
| **Finviz** | Web scrape | US Stocks | Secondary for equity fundamentals |
| **ETF Database** | Web scrape | ETFs | Holdings count fallback |
| **FRED** | API | Rates | Treasury bill rates for Sharpe/Sortino calculations |

### Known Source Limitations

**Yahoo Finance 404s** (no fund page exists):
- OIH, COLO, EMXC, FLLA, VEU, BBJP, INCM, VEGI, VGIT

**Stock Analysis 403s** (bot blocking):
- GLD, FNDE, VEU, BBJP, SCHD, VWO, VTI, VOO, PPH, VPU, VEGI, VCIT, FRDM, COLO, EMXC, IBB, FLLA, BND, VCSH, INCM

---

## Equity Metrics

### Sector / Industry
- **Primary:** Yahoo summary profile
- **Calculation:** Direct sector and industry fields
- **Secondary:** Finviz sector/industry
- **Tertiary:** Finnhub profile when configured

### Market Cap (USD Billions)
- **Primary:** Yahoo live price plus shares outstanding / market cap fields
- **Calculation:** price × shares / 1B when available, else Yahoo market cap / 1B
- **Secondary:** Finviz market cap
- **Tertiary:** Alpha Vantage overview when configured

### Revenue (TTM, USD Billions)
- **Primary:** SEC EDGAR/XBRL revenue facts
- **Calculation:** Latest TTM from four quarters when available, else latest annual, then divide by 1B
- **Secondary:** Yahoo total revenue
- **Tertiary:** Finviz Sales when available

### Revenue Growth (YoY %)
- **Primary:** Yahoo revenueGrowth
- **Calculation:** Vendor-reported year-over-year revenue growth
- **Secondary:** Finviz Sales Q/Q proxy when available
- **Tertiary:** SEC EDGAR/XBRL revenue-based growth derivation

### Gross Margin (%)
- **Primary:** SEC EDGAR/XBRL revenue plus gross profit facts
- **Calculation:** gross profit / revenue
- **Secondary:** Yahoo grossMargins
- **Tertiary:** Finviz Gross Margin when available

### Operating Margin (%)
- **Primary:** Yahoo operatingMargins
- **Calculation:** Vendor-reported operating margin
- **Secondary:** Finviz Oper. Margin when available
- **Tertiary:** SEC EDGAR/XBRL operating income divided by revenue

### Net Margin (%)
- **Primary:** Yahoo profitMargins
- **Calculation:** Vendor-reported net margin
- **Secondary:** Finviz Profit Margin when available
- **Tertiary:** SEC EDGAR/XBRL net income divided by revenue

### EPS (Trailing)
- **Primary:** SEC EDGAR/XBRL diluted EPS facts
- **Calculation:** Latest TTM from four quarters when available, else latest annual
- **Secondary:** Yahoo trailing/current EPS
- **Tertiary:** Finviz EPS (ttm) when available

### EPS (Forward)
- **Primary:** Yahoo forward EPS estimate
- **Secondary:** Finviz-derived forward EPS from price and forward P/E
- **Tertiary:** Finnhub annual EPS estimate when configured

### Price-to-Earnings (Trailing)
- **Primary:** Yahoo quote/valuation fields
- **Secondary:** Finviz P/E
- **Tertiary:** Alpha Vantage overview when configured

### Latest Stock Price
- **Primary:** Yahoo regular-session price or previous close
- **Fallback:** Post-market or pre-market quote only when no regular-session value is available
- **Secondary:** Finviz current price
- **Final fallback:** Stock Analysis price field when Yahoo is unavailable
- **Display:** USD with two decimal places

### Price-to-Earnings (Forward)
- **Primary:** Yahoo forward P/E
- **Secondary:** Finviz forward P/E
- **Tertiary:** Finnhub-derived forward P/E from price and EPS estimate when configured

### PEG Ratio
- **Primary:** Finnhub-derived forward P/E divided by annual EPS-estimate growth when configured
- **Secondary:** Yahoo PEG ratio
- **Tertiary:** Finviz PEG ratio
- **Note:** Negative or zero valuation inputs are reported as `N/M`; unavailable source data remains blank

### Dividend Yield (%)
- **Primary:** Yahoo dividend yield
- **Secondary:** Finviz dividend yield
- **Tertiary:** Alpha Vantage overview when configured

### Dividend Payout Ratio (%)
- **Primary:** Yahoo payoutRatio
- **Calculation:** Decimal converted to percent display
- **Secondary:** Finviz payout ratio
- **Tertiary:** Alpha Vantage overview when configured

### YTD Total Return (%)
- **Primary:** Yahoo daily adjusted close
- **Calculation:** Latest adjusted close versus the last trading day before Jan 1 of the current year
- **Fallback:** Alpha Vantage daily adjusted close when configured

### Trailing 1-Year Total Return (%)
- **Primary:** Yahoo daily adjusted close
- **Calculation:** Latest adjusted close versus the trading day on or before the same calendar date one year earlier
- **Fallback:** Alpha Vantage daily adjusted close when configured

### Last Calendar Year Total Return (%)
- **Primary:** Yahoo daily adjusted close
- **Calculation:** Most recent completed calendar year using last trading day before Jan 1 through last trading day on/before Dec 31
- **Fallback:** Alpha Vantage daily adjusted close when configured

### Last 2 Calendar Years Annualized Total Return (%)
- **Primary:** Yahoo daily adjusted close
- **Calculation:** CAGR over the last two completed calendar years
- **Fallback:** Alpha Vantage daily adjusted close when configured

### Last 3 Calendar Years Annualized Total Return (%)
- **Primary:** Yahoo daily adjusted close
- **Calculation:** CAGR over the last three completed calendar years
- **Fallback:** Alpha Vantage daily adjusted close when configured

### Last 5 Calendar Years Annualized Total Return (%)
- **Primary:** Yahoo daily adjusted close
- **Calculation:** CAGR over the last five completed calendar years
- **Fallback:** Alpha Vantage daily adjusted close when configured

### Price-to-Sales (TTM)
- **Primary:** Yahoo price-to-sales
- **Secondary:** Finviz P/S
- **Tertiary:** Alpha Vantage overview when configured

### Price-to-Book
- **Primary:** Yahoo price-to-book
- **Secondary:** Finviz P/B
- **Tertiary:** Alpha Vantage overview when configured

### EV/EBITDA
- **Primary:** Yahoo enterprise-to-EBITDA
- **Secondary:** Finviz EV/EBITDA when available
- **Tertiary:** Alpha Vantage overview when configured

### Free Cash Flow (TTM, USD Billions)
- **Primary:** SEC EDGAR/XBRL cash-from-operations minus capex facts
- **Calculation:** Latest TTM/annual free cash flow divided by 1B
- **Secondary:** Yahoo free cash flow
- **Tertiary:** None

### Free Cash Flow Yield (%)
- **Primary:** Yahoo free cash flow plus computed market cap
- **Calculation:** FCF / market cap
- **Secondary:** Finviz-derived FCF yield from P/FCF when available
- **Tertiary:** Alpha Vantage cash-flow plus market-cap data when configured

### Free Cash Flow Growth (YoY %)
- **Primary:** Yahoo free cash flow trends when available
- **Calculation:** Current free cash flow versus prior-year comparable period when derivable, else blank
- **Secondary:** Finviz unavailable
- **Tertiary:** Alpha Vantage cash-flow history when configured

### Debt-to-Equity Ratio
- **Primary:** SEC EDGAR/XBRL debt and equity facts
- **Calculation:** Latest total debt divided by latest equity
- **Secondary:** Yahoo debtToEquity
- **Tertiary:** Finviz Debt/Eq when available

### Return on Equity (%)
- **Primary:** SEC EDGAR/XBRL net income plus equity facts
- **Calculation:** Latest TTM/annual net income divided by average equity when available
- **Secondary:** Yahoo returnOnEquity
- **Tertiary:** Finviz ROE when available

### Analyst Upgrades (Last 7 Calendar Days)
- **Primary:** Yahoo upgrade/downgrade history
- **Calculation:** Count upgrades in trailing 7 calendar days
- **Missing-value rule:** An explicitly empty Yahoo history means confirmed zero; an absent or malformed history means N/A
- **Secondary:** Finviz unavailable
- **Tertiary:** None

### Analyst Downgrades (Last 7 Calendar Days)
- **Primary:** Yahoo upgrade/downgrade history
- **Calculation:** Count downgrades in trailing 7 calendar days
- **Missing-value rule:** An explicitly empty Yahoo history means confirmed zero; an absent or malformed history means N/A
- **Secondary:** Finviz unavailable
- **Tertiary:** None

### Analyst Upgrades (Last 30 Days)
- **Primary:** Yahoo upgrade/downgrade history
- **Calculation:** Count upgrades in trailing 30 days
- **Secondary:** Finviz unavailable
- **Tertiary:** None

### Analyst Downgrades (Last 30 Days)
- **Primary:** Yahoo upgrade/downgrade history
- **Calculation:** Count downgrades in trailing 30 days
- **Secondary:** Finviz unavailable
- **Tertiary:** None

### Consensus Analyst Rating
- **Primary:** Yahoo recommendation key
- **Calculation:** Formatted text label
- **Secondary:** Finviz recommendation score mapped to text
- **Tertiary:** Finnhub recommendation trend when configured

### 52-Week High
- **Primary:** Yahoo 52-week high
- **Secondary:** Finviz-derived 52-week high from price and percent-off-high
- **Tertiary:** Alpha Vantage overview when configured

### 52-Week Low
- **Primary:** Yahoo 52-week low
- **Secondary:** Finviz-derived 52-week low from price and percent-off-low
- **Tertiary:** Alpha Vantage overview when configured

---

## Fund Metrics

### Fund Name
- **Primary:** Evergreen fund-metric cache when populated; source lookups are used only when the cached value is missing
- **Fallback:** Yahoo fund long/short name fields, then Stock Analysis overview title, then ticker

### Category
- **Primary:** Evergreen fund-metric cache when populated; source lookups are used only when the cached value is missing
- **Fallback:** Stock Analysis category for ETFs/funds; for CEFs, CEFConnect category is primary
- **Secondary:** Official issuer page/factsheet may fill gaps when cache is missing
- **Tertiary:** Yahoo fund category when exposed
- **Final:** Morningstar category text when available

### Segment
- **Primary:** Evergreen fund-metric cache when populated; source lookups are used only when the cached value is missing
- **Fallback:** Stock Analysis segment/region label for ETFs/funds; for CEFs, CEFConnect segment split or geographic/focus label is primary
- **Secondary:** Official issuer page/factsheet may fill gaps when cache is missing
- **Final:** Yahoo segment/focus label when exposed

### Primary Benchmark
- **Primary:** Evergreen fund-metric cache when populated and canonicalized
- **Fallback:** Official issuer page/factsheet benchmark or underlying-index text
- **Secondary:** Yahoo benchmark/index field
- **Tertiary:** Morningstar benchmark/category-index text
- **Final:** Stock Analysis index tracked field
- **Validation:** Generic labels such as `performance.chart.index` are rejected; known ticker identities are canonicalized and ETF comparison proxies are stored separately

### Net Expense Ratio (%)
- **Primary:** Evergreen fund-metric cache only when no older than 60 days and accompanied by source/date provenance; legacy or workbook-seeded values without provenance are invalidated
- **Fallback:** Official issuer page/factsheet expense-ratio field
- **Secondary:** Yahoo annual report expense ratio when exposed
- **CEF-specific:** CEFConnect expense ratio is used as an earlier fallback
- **Final:** Morningstar expense-ratio text when available
- **Excluded:** Barchart Management Fee is not treated as a net expense ratio because it may represent gross management fees
- **Provenance:** Quality reports retain the selected source, source URL when available, observation time, cache age, and attempted-source order

### Assets Under Management (USD Billions)
- **Primary:** Yahoo total assets
- **Calculation:** Reported total assets / 1B, preserving source precision to one decimal in workbook display
- **Secondary:** CEFConnect total common assets / exposure
- **Tertiary:** Barchart or Stock Analysis assets

### Latest Price
- **Primary:** Yahoo regular-session price or previous close
- **Fallback:** Post-market or pre-market quote only when no regular-session value is available
- **Secondary:** Stock Analysis price field
- **CEF fallback:** CEFConnect market price or NAV when available
- **Display:** USD with two decimal places

### 52-Week High / 52-Week Low
- **Primary:** Yahoo 52-week high/low fields
- **Secondary:** Stock Analysis 52-week range
- **Fallback:** Maximum/minimum Yahoo adjusted close over the latest 252 trading observations

### Number of Holdings
- **Primary:** Evergreen fund-metric cache when populated and no older than 60 days; if older than 60 days, source lookups refresh it
- **Cache Retention:** Cached value retained as a fallback through 120 days when no source returns a value
- **Fallback:** Official issuer holdings/factsheet holdings-count field
- **Secondary:** Yahoo direct holdings-count field for ETFs or CEFConnect for CEF-like funds
- **Tertiary:** ETF Database ETF page
- **Final:** Morningstar holdings-count text when available; else blank

### Inception Date
- **Primary:** Evergreen fund-metric cache when populated; source lookups are used only when the cached value is missing
- **Fallback:** Official issuer page/factsheet inception date
- **Secondary:** Yahoo fund inception date when exposed
- **CEF-specific:** CEFConnect inception date is used as an earlier fallback
- **Final:** Blank

### Distribution Frequency
- **Primary:** CEFConnect distribution frequency
- **Calculation:** Direct text field
- **Secondary:** Stock Analysis payout frequency field when exposed
- **Final:** Blank

### Distribution Yield (%)
- **Primary:** Official issuer fund page/factsheet distribution-yield labels when a current visible labeled value is present
- **Calculation:** Parsed published distribution yield/rate percent from nearby label/value text, not buried stale blobs
- **Note:** If no explicit distribution-yield label is present but a current visible 12-month trailing yield is published, that may fill the ETF row
- **Secondary:** CEFConnect distribution rate
- **Tertiary:** Barchart yield

### SEC Yield (%)
- **Primary:** Official issuer fund page/factsheet labels (SEC yield and 30-day SEC yield variants) when a current visible labeled value is present
- **Calculation:** Parsed published SEC yield percent from nearby label/value text
- **Final:** Blank when no official published value is available

### 12-Month Yield (%)
- **Primary:** Official issuer fund page/factsheet 12-month yield labels when a current visible labeled value is present
- **Calculation:** Parsed published trailing 12-month yield/rate percent from nearby label/value text
- **Secondary:** CEFConnect annualized distribution rate on NAV
- **Tertiary:** Barchart yield

### YTD Total Return (%)
- **Primary:** Official issuer performance for ETFs only when a current visible YTD total-return figure is present on the issuer page/factsheet
- **Calculation:** Parsed visible year-to-date total return label/value pair, not buried month-end or quarter-end JSON
- **Secondary:** Yahoo adjusted close history using the last close before calendar-year start
- **Tertiary:** Barchart performance page

### 1-Year Total Return (%)
- **Primary:** Official issuer performance for ETFs when a current visible 1-year market-price total-return figure is published
- **Calculation:** Parsed visible labeled 1-year value from issuer performance tables
- **Secondary:** Yahoo adjusted close history trailing 1-year total return
- **CEF-specific:** CEFConnect 12-month NAV return is used as an earlier fallback
- **Tertiary:** Barchart 52-week/1-year return

### 2-Year Annualized Total Return (%)
- **Primary:** Official issuer performance for ETFs when a current visible 2-year market-price total-return figure is published
- **Calculation:** Parsed visible labeled 2-year annualized value from issuer performance tables
- **Secondary:** Yahoo adjusted close history annualized over the trailing 2-year window
- **Final:** Blank when no reliable value is available

### 3-Year Annualized Total Return (%)
- **Primary:** Official issuer performance for ETFs when a current visible 3-year market-price total-return figure is published
- **Calculation:** Parsed visible labeled 3-year annualized value from issuer performance tables
- **Secondary:** Yahoo adjusted close history annualized over the trailing 3-year window
- **Tertiary:** Barchart 3-year total return annualized

### 5-Year Annualized Total Return (%)
- **Primary:** Yahoo adjusted close history
- **Calculation:** Trailing 5-year annualized total return
- **Secondary:** Barchart 5-year total return annualized

### 10-Year Annualized Total Return (%)
- **Primary:** Yahoo adjusted close history
- **Calculation:** Trailing 10-year annualized total return
- **Secondary:** Barchart 10-year total return annualized

### Relative Return vs Benchmark (%)
- **Primary:** Yahoo adjusted close history for fund plus benchmark proxy
- **Calculation:** 5-year annualized return differential on overlapping history
- **Final:** Blank when benchmark proxy is unavailable

### Sharpe Ratio
- **Primary:** Yahoo adjusted close history plus FRED 3-month Treasury bill series
- **Calculation:** Annualized Sharpe ratio from 5-year monthly excess returns
- **Final:** Blank when history is unavailable

### Sortino Ratio
- **Primary:** Yahoo adjusted close history plus FRED 3-month Treasury bill series
- **Calculation:** Annualized Sortino ratio from 5-year monthly excess returns and downside deviation
- **Final:** Blank when history is unavailable

### Max Drawdown (%)
- **Primary:** Yahoo adjusted close history
- **Calculation:** Worst peak-to-trough drawdown over the 5-year price history window
- **Final:** Blank when history is unavailable

### Tracking Difference vs Benchmark (1-Year, %)
- **Primary:** Yahoo adjusted close history for fund plus benchmark proxy
- **Calculation:** Trailing 1-year total return differential on overlapping history
- **Final:** Blank when benchmark proxy is unavailable

### Benchmark Ticker
- **Primary:** Evergreen fund-metric cache when populated
- **Fallback:** Benchmark proxy mapping table keyed by fund ticker or benchmark label
- **Calculation:** Resolved Yahoo proxy ticker used for benchmark-relative calculations
- **Final:** Blank when no proxy mapping is available

### Top 10 Holdings (% of Net Assets)
- **Primary:** Yahoo topHoldings list
- **Calculation:** Sum top 10 holding weights
- **Secondary:** Stock Analysis holdings table
- **Tertiary:** CEFConnect holdings

### Sector Concentration
- **Primary:** Yahoo sector weightings
- **Calculation:** Top sector weights joined as text
- **Secondary:** CEFConnect sector table
- **Final:** Blank

### Geographic Exposure
- **Primary:** Official issuer geography table/chart or official document region/country allocation when published
- **Calculation:** Descriptive regional/country summary using top reported official geography labels or clear official region focus
- **CEF-specific:** CEFConnect country data is the next fallback
- **Secondary:** Yahoo region/country exposure fields when exposed
- **Last-resort:** Clearly defensible holdings-country inference only when official geography is unavailable
- **Final:** Blank

### Portfolio-Weighted P/E Ratio (Trailing)
- **Primary:** Official issuer fund page/factsheet portfolio valuation labels when available
- **Secondary:** Holdings-weighted estimate using Yahoo constituent trailing P/E values with covered-weight normalization
- **Requirement:** At least 50% covered holding weight
- **Final:** Blank for bond/non-equity funds or insufficient coverage

### Portfolio Return on Equity (%)
- **Primary:** Stock Analysis holdings + Stock Analysis constituent Return on Equity (ROE)
- **Calculation:** Holdings-weighted estimate using full holdings when available, else top holdings
- **Requirement:** At least 50% covered holding weight; uses covered-weight normalization
- **Final:** Blank for bond/non-equity funds or insufficient coverage

### Average Daily Volume (30-Day, k's)
- **Primary:** Yahoo daily volume history
- **Calculation:** Mean of the most recent 30 trading days divided by 1,000 and rounded
- **Secondary:** CEFConnect average daily volume shares
- **Tertiary:** Stock Analysis volume

### Effective Duration
- **Primary:** Official issuer fund page/factsheet
- **Calculation:** Parsed published effective duration for bond/bond-heavy funds only
- **Final:** Blank

### Average Maturity
- **Primary:** Official issuer fund page/factsheet
- **Calculation:** Parsed published average maturity for bond/bond-heavy funds only
- **Final:** Blank

### Yield to Maturity (%)
- **Primary:** Official issuer fund page/factsheet
- **Calculation:** Parsed published yield to maturity for bond/bond-heavy funds only
- **Final:** Blank

### Credit Quality Mix
- **Primary:** Official issuer fund page/factsheet credit-quality table/text
- **Calculation:** Normalized rating mix summary for bond/bond-heavy funds only
- **Final:** Blank

---

## Appendix: Cache Files

| File | Purpose |
|------|---------|
| `classification_cache.json` | Ticker universe and vehicle type classifications |
| `fund_evergreen_metrics_cache.json` | Long-lived fund metrics (benchmark, category, segment, etc.) |
| `fund_home_page_cache.json` | Official issuer page URLs per ticker |
| `fund_home_page_overrides.json` | Manual URL overrides for problematic tickers |
| `fund_issuer_document_cache.json` | Parsed issuer page content cache |
| `last_metric_fill_stats.json` | Per-metric fill rates from last run |
| `last_source_call_stats.json` | Source API call counts from last run |
| `last_unresolved_fund_sources.json` | Tickers with missing data by metric |

---

*Generated from source logic definitions in `generate_key_financial_metrics.py`*
