import os
import tempfile
import unittest
from datetime import datetime, timezone
from unittest.mock import patch

import pandas as pd

import generate_key_financial_metrics as generator
import ticker_sources
from ticker_cache import PersistentMetricCache
from ticker_storage import atomic_write_json


class FredAndConstituentCacheTests(unittest.TestCase):
    def test_treasury_adapter_averages_monthly_bill_rates(self):
        csv = (
            'Date,13 WEEKS COUPON EQUIVALENT\n'
            '2026-01-02,4.0\n'
            '2026-01-15,5.0\n'
            '2026-02-02,6.0\n'
        )

        class Response:
            text = csv

            def raise_for_status(self):
                return None

        with patch.object(ticker_sources, 'http_get', return_value=Response()) as getter:
            series = ticker_sources.fetch_treasury_monthly_bill_series(
                years=1,
                now=datetime(2026, 2, 10, tzinfo=timezone.utc),
            )
        self.assertEqual(series.index.strftime('%Y-%m').tolist(), ['2026-01', '2026-02'])
        self.assertEqual(series.tolist(), [4.5, 6.0])
        getter.assert_called_once()

    def test_fred_risk_free_fetch_uses_treasury_fallback(self):
        fallback = pd.Series(
            [4.1, 4.2],
            index=pd.to_datetime(['2026-01-01', '2026-02-01']),
        )
        generator.FRED_SERIES_CACHE.clear()
        generator.FRED_SERIES_FAILURES.clear()
        with patch.object(
            generator,
            'get_cached_fred_series',
            return_value=(None, False),
        ), patch.object(
            generator.ticker_sources,
            'fetch_fred_csv_series',
            side_effect=TimeoutError('FRED unavailable'),
        ), patch.object(
            generator.ticker_sources,
            'fetch_treasury_monthly_bill_series',
            return_value=fallback,
        ):
            loaded = generator.fetch_fred_monthly_series('TB3MS')
        self.assertEqual(loaded.tolist(), [4.1, 4.2])
        self.assertEqual(
            generator.FRED_SERIES_CACHE_METADATA['TB3MS']['source'],
            'U.S. Treasury fallback',
        )
        generator.FRED_SERIES_CACHE.clear()
        generator.FRED_SERIES_FAILURES.clear()

    def test_persistent_metric_cache_returns_fresh_and_stale_states(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'constituents.json')
            cache = PersistentMetricCache(
                path,
                atomic_write_json,
                fresh_days=7,
                grace_days=30,
            )
            cache.put('MSFT', 'Trailing P/E', 30.0, source='Yahoo quoteSummary')
            cache.save()
            fresh = cache.get('MSFT', 'Trailing P/E')
            self.assertEqual(fresh['status'], 'fresh')
            self.assertEqual(fresh['value'], 30.0)

            cache.data['MSFT']['Trailing P/E']['updated_at'] = '2026-01-01T00:00:00+00:00'
            stale = cache.get(
                'MSFT',
                'Trailing P/E',
                now=datetime(2026, 1, 20, tzinfo=timezone.utc),
            )
            self.assertEqual(stale['status'], 'stale')


if __name__ == '__main__':
    unittest.main()
