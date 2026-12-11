"""Shared HTTP transport with source-aware timeout and retry policies."""

import threading
import time
from urllib.parse import urlsplit

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

DEFAULT_HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 '
                  '(KHTML, like Gecko) Chrome/136.0.0.0 Safari/537.36',
    'Accept-Language': 'en-US,en;q=0.9',
}
TIMEOUT = 30
RETRY_STATUS_CODES = (408, 429, 500, 502, 503, 504)

# A policy is intentionally conservative: most sources get one attempt, while
# shared or high-value sources can opt into one bounded transient retry.
SOURCE_POLICIES = {
    'default': {
        'timeout': TIMEOUT,
        'max_attempts': 1,
        'retry_statuses': frozenset(),
        'retry_read_timeout': False,
        'retry_delay_seconds': 0.0,
    },
    'FRED': {
        'timeout': 10,
        'max_attempts': 2,
        'retry_statuses': frozenset(RETRY_STATUS_CODES),
        'retry_read_timeout': True,
        'retry_delay_seconds': 1.0,
    },
    'U.S. Treasury': {
        'timeout': 15,
        'max_attempts': 1,
        'retry_statuses': frozenset(),
        'retry_read_timeout': False,
        'retry_delay_seconds': 0.0,
    },
}

_TIMING_RECORDER = None
_THREAD_LOCAL = threading.local()

# Keep concurrency deliberately small for sources that have shown rate-limit
# or bot-protection behavior. Unknown sources share the conservative default.
SOURCE_CONCURRENCY_LIMITS = {
    'default': 4,
    'Yahoo quoteSummary': 2,
    'Yahoo chart': 2,
    'Stock Analysis': 1,
    'Official issuer page': 1,
    'Barchart': 1,
    'Morningstar fund page': 1,
}
_SOURCE_SEMAPHORES = {
    source: threading.BoundedSemaphore(limit)
    for source, limit in SOURCE_CONCURRENCY_LIMITS.items()
}


def set_timing_recorder(recorder):
    """Register a callback receiving one sanitized request timing record."""
    global _TIMING_RECORDER
    _TIMING_RECORDER = recorder


def source_for_url(url):
    host = (urlsplit(str(url)).hostname or '').lower()
    if host == 'fred.stlouisfed.org':
        return 'FRED'
    if host == 'home.treasury.gov':
        return 'U.S. Treasury'
    if host in {'query1.finance.yahoo.com', 'query2.finance.yahoo.com'}:
        return 'Yahoo chart'
    if host == 'finance.yahoo.com':
        return 'Yahoo quoteSummary'
    if host.endswith('sec.gov'):
        return 'SEC'
    if host == 'stockanalysis.com':
        return 'Stock Analysis'
    if host == 'barchart.com' or host.endswith('.barchart.com'):
        return 'Barchart'
    if host == 'cefconnect.com' or host.endswith('.cefconnect.com'):
        return 'CEFConnect'
    if host == 'etfdb.com' or host.endswith('.etfdb.com'):
        return 'ETF Database ETF page'
    if host == 'morningstar.com' or host.endswith('.morningstar.com'):
        return 'Morningstar fund page'
    if host == 'alphavantage.co' or host.endswith('.alphavantage.co'):
        return 'Alpha Vantage'
    if host == 'finnhub.io' or host.endswith('.finnhub.io'):
        return 'Finnhub'
    return host or 'unknown'


def _retryable_exception(exc, policy):
    if not isinstance(exc, requests.RequestException):
        return False
    if isinstance(exc, requests.Timeout):
        return bool(policy.get('retry_read_timeout'))
    return True


def create_session():
    # urllib3 retries are disabled here. Manual retries below are source-aware,
    # observable, and cannot accidentally multiply every GET in the agent.
    retry = Retry(total=0, connect=0, read=0, status=0, raise_on_status=False)
    adapter = HTTPAdapter(max_retries=retry, pool_connections=12, pool_maxsize=12)
    session = requests.Session()
    session.headers.update(DEFAULT_HEADERS)
    session.mount('http://', adapter)
    session.mount('https://', adapter)
    return session


SESSION = create_session()


def _session_for_current_thread():
    """Use the patchable main session and one pooled session per worker."""
    if threading.current_thread() is threading.main_thread():
        return SESSION
    session = getattr(_THREAD_LOCAL, 'session', None)
    if session is None:
        session = create_session()
        _THREAD_LOCAL.session = session
    return session


def _source_semaphore(source):
    return _SOURCE_SEMAPHORES.get(source, _SOURCE_SEMAPHORES['default'])


def get(url, *, headers=None, timeout=None, source_name=None, **kwargs):
    """Perform a GET with a bounded policy and timing callback."""
    source = source_name or source_for_url(url)
    policy = SOURCE_POLICIES.get(source, SOURCE_POLICIES['default'])
    effective_timeout = timeout if timeout is not None else policy['timeout']
    max_attempts = int(policy.get('max_attempts', 1))
    retry_statuses = policy.get('retry_statuses', frozenset())
    last_error = None

    for attempt in range(1, max_attempts + 1):
        started = time.perf_counter()
        response = None
        error = None
        retry_reason = None
        try:
            with _source_semaphore(source):
                response = _session_for_current_thread().get(
                    url,
                    headers=headers,
                    timeout=effective_timeout,
                    **kwargs,
                )
            if response.status_code in retry_statuses and attempt < max_attempts:
                retry_reason = f'http_{response.status_code}'
                time.sleep(float(policy.get('retry_delay_seconds', 0.0)))
                continue
            return response
        except requests.RequestException as exc:
            last_error = exc
            error = type(exc).__name__
            if attempt < max_attempts and _retryable_exception(exc, policy):
                retry_reason = error
                time.sleep(float(policy.get('retry_delay_seconds', 0.0)))
                continue
            raise
        finally:
            if _TIMING_RECORDER is not None:
                _TIMING_RECORDER({
                    'source': source,
                    'host': (urlsplit(str(url)).hostname or '').lower(),
                    'method': 'GET',
                    'attempt': attempt,
                    'max_attempts': max_attempts,
                    'elapsed_seconds': round(time.perf_counter() - started, 4),
                    'status_code': getattr(response, 'status_code', None),
                    'error': error,
                    'retry_reason': retry_reason,
                })

    if last_error is not None:
        raise last_error
    raise requests.RequestException(f'GET failed without response: {url}')
