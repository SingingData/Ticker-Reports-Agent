"""Source adapters for external market and macroeconomic data."""

import io
import re
from datetime import datetime, timezone
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup

from ticker_http import get as http_get


def stockanalysis_url(ticker, kind, suffix='', aliases=None):
    aliases = aliases or {}
    symbol = aliases.get(ticker, ticker)
    return f'https://stockanalysis.com/{kind}/{symbol.lower()}/{suffix}'


def get_stockanalysis_soup(
    ticker,
    kinds,
    suffix='',
    *,
    aliases=None,
    parser='html.parser',
    http_get_func=None,
):
    """Load the first available Stock Analysis page for a ticker."""
    getter = http_get_func or http_get
    last_error = None
    for kind in kinds:
        url = stockanalysis_url(ticker, kind, suffix, aliases=aliases)
        try:
            response = getter(url, source_name='Stock Analysis')
            response.raise_for_status()
            return BeautifulSoup(response.text, parser), kind
        except requests.RequestException as exc:
            last_error = exc
    if last_error:
        raise last_error
    raise ValueError(f'Unable to load Stock Analysis page for {ticker}')


def extract_stockanalysis_overview(
    ticker,
    kinds=None,
    *,
    aliases=None,
    parser='html.parser',
    http_get_func=None,
):
    """Parse the normalized overview payload used by fund and equity flows."""
    soup, kind = get_stockanalysis_soup(
        ticker,
        kinds or ['stocks'],
        aliases=aliases,
        parser=parser,
        http_get_func=http_get_func,
    )
    page_url = stockanalysis_url(ticker, kind, aliases=aliases)
    h1 = soup.find('h1')
    page_title = h1.get_text(' ', strip=True) if h1 else ticker

    two_col_rows = {}
    all_rows = []
    for tr in soup.find_all('tr'):
        cells = [cell.get_text(' ', strip=True) for cell in tr.find_all(['td', 'th'])]
        if not cells:
            continue
        all_rows.append(cells)
        if len(cells) == 2 and cells[0] not in two_col_rows:
            two_col_rows[cells[0]] = cells[1]

    label_pairs = {}
    for div in soup.find_all('div'):
        spans = div.find_all('span', recursive=False)
        if len(spans) == 2:
            label = spans[0].get_text(' ', strip=True)
            value = spans[1].get_text(' ', strip=True)
            if label and value and label not in label_pairs:
                label_pairs[label] = value

    top_holdings = []
    in_holdings_table = False
    for row in all_rows:
        if row == ['Name', 'Symbol', 'Weight']:
            in_holdings_table = True
            continue
        if in_holdings_table:
            if len(row) != 3 or row[0] == 'Ex-Dividend':
                break
            top_holdings.append(row)

    about_match = re.search(
        r'About\s+' + re.escape(ticker) +
        r'\s+(.*?)(?:\s+View More|\s+Fund Home Page|\s+Top 10 Holdings|\s+Dividend History)',
        soup.get_text(' ', strip=True),
        re.IGNORECASE,
    )
    about_text = about_match.group(1).strip() if about_match else ''
    fund_home_page = pd.NA
    for anchor in soup.find_all('a', href=True):
        anchor_text = anchor.get_text(' ', strip=True).lower()
        if 'fund home page' in anchor_text:
            fund_home_page = urljoin(page_url, anchor['href'])
            break

    result = {
        'title': page_title,
        'rows': two_col_rows,
        'label_pairs': label_pairs,
        'top_holdings': top_holdings,
        'about': about_text,
        'kind': kind,
        'fund_home_page': fund_home_page,
    }
    soup.decompose()
    return result


def extract_stockanalysis_dividends(
    ticker,
    kind,
    *,
    aliases=None,
    parser='html.parser',
    http_get_func=None,
):
    try:
        soup, _ = get_stockanalysis_soup(
            ticker,
            [kind],
            'dividend/',
            aliases=aliases,
            parser=parser,
            http_get_func=http_get_func,
        )
    except requests.RequestException:
        return []
    rows = []
    in_dividend_table = False
    for tr in soup.find_all('tr'):
        cells = [cell.get_text(' ', strip=True) for cell in tr.find_all(['td', 'th'])]
        if not cells:
            continue
        if cells == ['Ex-Dividend Date', 'Cash Amount', 'Record Date', 'Pay Date']:
            in_dividend_table = True
            continue
        if in_dividend_table:
            if len(cells) != 4:
                break
            rows.append(cells)
    soup.decompose()
    return rows


def extract_barchart_text(ticker, page_kind, *, http_get_func=None, parser='html.parser'):
    """Fetch normalized visible text from one Barchart fund page."""
    url = f'https://www.barchart.com/etfs-funds/quotes/{ticker}/{page_kind}'
    html_text = fetch_html(
        url,
        http_get_func=http_get_func,
        source_name='Barchart',
    )
    soup = BeautifulSoup(html_text, parser)
    text = soup.get_text(' | ', strip=True)
    soup.decompose()
    return text


def extract_cefconnect_data(ticker, *, http_get_func=None, parser='html.parser'):
    """Fetch and parse the CEFConnect performance tables."""
    try:
        html_text = fetch_html(
            f'https://www.cefconnect.com/fund/{ticker}?view=performance',
            http_get_func=http_get_func,
            source_name='CEFConnect',
        )
        soup = BeautifulSoup(html_text, parser)
    except requests.RequestException:
        return {}

    rows = []
    for tr in soup.find_all('tr'):
        cells = [cell.get_text(' ', strip=True) for cell in tr.find_all(['td', 'th'])]
        if cells:
            rows.append(cells)

    two_col = {}
    top_holdings = []
    sectors = []
    countries = []
    current_table = None
    for row in rows:
        if current_table == 'holdings' and len(row) == 3 and row[0] != 'Holding':
            top_holdings.append(row)
            continue
        if current_table == 'sectors' and len(row) == 2 and row[0] not in {'Country', 'Period', '', 'Number of Holdings: As of 12/31/2025'}:
            sectors.append(row)
            continue
        if current_table == 'countries' and len(row) == 2 and row[0] not in {'Period', ''}:
            countries.append(row)
            continue
        if len(row) == 2:
            if row[0] == 'Sector':
                current_table = 'sectors'
                continue
            if row[0] == 'Country':
                current_table = 'countries'
                continue
            if row[0] == 'Holding':
                current_table = 'holdings'
                continue
            label = re.sub(r'\s*As of .*$', '', row[0]).strip()
            if label and label not in two_col:
                two_col[label] = row[1]
            current_table = None
            continue
        if len(row) == 3 and row[0] == 'Holding':
            current_table = 'holdings'
            continue
        current_table = None

    soup.decompose()
    return {
        'rows': two_col,
        'top_holdings': top_holdings,
        'sectors': sectors,
        'countries': countries,
    }


def fetch_html(url, *, http_get_func=None, headers=None, timeout=None, source_name=None):
    """Fetch one HTML document through the shared source-aware transport."""
    getter = http_get_func or http_get
    response = getter(
        url,
        headers=headers,
        timeout=timeout,
        source_name=source_name,
    )
    response.raise_for_status()
    return response.text


def fetch_sec_json(url, *, headers=None, http_get_func=None):
    """Fetch and decode a SEC JSON endpoint."""
    getter = http_get_func or http_get
    response = getter(url, headers=headers, source_name='SEC')
    response.raise_for_status()
    return response.json()


def fetch_alpha_vantage_json(
    function_name,
    symbol,
    *,
    api_key=None,
    cache=None,
    http_get_func=None,
    **params,
):
    """Fetch one Alpha Vantage JSON function with caller-owned cache."""
    if not api_key:
        return {}
    cache = cache if cache is not None else {}
    cache_key = ('alpha_vantage', function_name, symbol, tuple(sorted(params.items())))
    if cache_key in cache:
        return cache[cache_key]
    query = {'function': function_name, 'symbol': symbol, 'apikey': api_key}
    query.update(params)
    getter = http_get_func or http_get
    response = getter(
        'https://www.alphavantage.co/query',
        params=query,
        source_name='Alpha Vantage',
    )
    response.raise_for_status()
    payload = response.json()
    if any(key in payload for key in ('Error Message', 'Information', 'Note')):
        return {}
    cache[cache_key] = payload
    return payload


def fetch_finnhub_json(
    path,
    *,
    api_key=None,
    cache=None,
    http_get_func=None,
    **params,
):
    """Fetch one Finnhub JSON endpoint with caller-owned cache."""
    if not api_key:
        return {}
    cache = cache if cache is not None else {}
    cache_key = ('finnhub', path, tuple(sorted(params.items())))
    if cache_key in cache:
        return cache[cache_key]
    query = dict(params)
    query['token'] = api_key
    getter = http_get_func or http_get
    response = getter(
        f'https://finnhub.io/api/v1/{path}',
        params=query,
        source_name='Finnhub',
    )
    response.raise_for_status()
    payload = response.json()
    cache[cache_key] = payload
    return payload


def fetch_fred_csv_series(
    series_id,
    *,
    timeout,
    url_template='https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}',
    http_get_func=None,
):
    """Fetch and parse one FRED CSV series."""
    from urllib.parse import quote

    url = url_template.format(series_id=quote(str(series_id)))
    getter = http_get_func or http_get
    response = getter(url, timeout=timeout, source_name='FRED')
    response.raise_for_status()
    frame = pd.read_csv(io.StringIO(response.text))
    if frame.empty or len(frame.columns) < 2:
        raise ValueError(f'FRED series unavailable for {series_id}')
    date_col, value_col = frame.columns[0], frame.columns[1]
    frame[date_col] = pd.to_datetime(frame[date_col], errors='coerce')
    frame[value_col] = pd.to_numeric(frame[value_col], errors='coerce')
    series = frame.dropna().set_index(date_col)[value_col].sort_index()
    if series.empty:
        raise ValueError(f'FRED series contained no observations for {series_id}')
    return series


def _normalized_column(value):
    return re.sub(r'[^A-Z0-9]+', ' ', str(value).upper()).strip()


def fetch_treasury_monthly_bill_series(*, years=8, timeout=15, now=None):
    """Fetch official Treasury daily 13-week bill rates and average by month.

    The Treasury CSV is used as the no-key fallback when the FRED graph endpoint
    is unavailable. Values are coupon-equivalent annual percentage rates, which
    match the units expected by the existing risk-free-rate calculation.
    """
    current = now or datetime.now(timezone.utc)
    end_year = current.year
    start_year = end_year - max(1, int(years)) + 1
    frames = []
    for year in range(start_year, end_year + 1):
        url = (
            'https://home.treasury.gov/resource-center/data-chart-center/'
            f'interest-rates/daily-treasury-rates.csv/{year}/all'
            '?type=daily_treasury_bill_rates'
            f'&field_tdr_date_value={year}&page&_format=csv'
        )
        response = http_get(url, timeout=timeout, source_name='U.S. Treasury')
        response.raise_for_status()
        frame = pd.read_csv(io.StringIO(response.text))
        if frame.empty:
            continue
        normalized = {_normalized_column(column): column for column in frame.columns}
        date_col = normalized.get('DATE')
        rate_col = normalized.get('13 WEEKS COUPON EQUIVALENT')
        if date_col is None or rate_col is None:
            raise ValueError(
                f'Treasury response for {year} lacks Date/13-week coupon-equivalent columns'
            )
        subset = frame[[date_col, rate_col]].copy()
        subset.columns = ['date', 'rate']
        subset['date'] = pd.to_datetime(subset['date'], errors='coerce')
        subset['rate'] = pd.to_numeric(subset['rate'], errors='coerce')
        subset = subset.dropna()
        if not subset.empty:
            frames.append(subset)

    if not frames:
        raise ValueError('Treasury fallback returned no 13-week bill observations')
    daily = pd.concat(frames, ignore_index=True).drop_duplicates('date').sort_values('date')
    daily['month'] = daily['date'].dt.to_period('M').dt.to_timestamp()
    monthly = daily.groupby('month')['rate'].mean().sort_index()
    if monthly.empty:
        raise ValueError('Treasury fallback returned no monthly bill observations')
    return monthly
