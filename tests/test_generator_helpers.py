import contextlib
import io
import json
import os
import tempfile
import time
import unittest
from unittest.mock import Mock, patch

import pandas as pd
import requests

import generate_key_financial_metrics as generator


class GeneratorHelperTests(unittest.TestCase):
    def test_annualized_return_rejects_history_before_asset_inception(self):
        index = pd.date_range('2023-12-01', '2026-12-01', freq='MS')
        series = pd.Series(range(len(index)), index=index, dtype='float64') + 100.0
        self.assertTrue(generator.is_missing_value(
            generator.compute_trailing_annualized_return_from_series(
                series,
                years=3,
                asset_start_date='2024-03-19',
            )
        ))

    def test_ytd_return_does_not_substitute_since_inception_return(self):
        index = pd.date_range('2026-03-01', '2026-12-01', freq='MS')
        series = pd.Series(range(len(index)), index=index, dtype='float64') + 100.0
        self.assertTrue(generator.is_missing_value(
            generator.compute_ytd_return_from_series(series, asset_start_date='2026-03-01')
        ))

    def test_spcx_uses_since_inception_return_for_ytd_only(self):
        index = pd.to_datetime(['2026-06-12', '2026-09-30', '2026-12-11'])
        series = pd.Series([100.0, 125.0, 140.0], index=index)
        metrics = generator.compute_equity_return_metrics_from_series(
            series,
            asset_start_date='2026-06-12',
            ticker='SPCX',
        )
        self.assertAlmostEqual(metrics['YTD Total Return (%)'], 40.0)
        self.assertTrue(generator.is_missing_value(metrics['Trailing 1-Year Total Return (%)']))

    def test_non_spcx_does_not_use_since_inception_return_for_ytd(self):
        index = pd.to_datetime(['2026-06-12', '2026-09-30', '2026-12-11'])
        series = pd.Series([100.0, 125.0, 140.0], index=index)
        metrics = generator.compute_equity_return_metrics_from_series(
            series,
            asset_start_date='2026-06-12',
            ticker='ABC',
        )
        self.assertTrue(generator.is_missing_value(metrics['YTD Total Return (%)']))

    def test_primary_benchmark_is_canonicalized_without_confusing_proxy(self):
        self.assertEqual(
            generator.canonical_primary_benchmark('EMXC', 'MSCI Emerging Markets ex China'),
            'MSCI Emerging Markets ex China Index',
        )
        self.assertEqual(
            generator.canonical_primary_benchmark('SCHD', 'Dow Jones U.S. Dividend 100'),
            'Dow Jones U.S. Dividend 100 Index',
        )
        self.assertTrue(generator.is_missing_value(
            generator.canonical_primary_benchmark('SCHD', 'Morningstar Category Index')
        ))

    def test_requested_fund_benchmarks_use_canonical_identities_and_reject_generic_labels(self):
        expected = {
            'SGOV': 'ICE 0-3 Month US Treasury Securities Index',
            'VOO': 'S&P 500 Index',
            'VTI': 'CRSP US Total Market Index',
            'AVEM': 'MSCI Emerging Markets Investable Market Index',
            'AVDV': 'MSCI World ex-USA Small Cap Index',
            'AVXC': 'MSCI Emerging Markets ex China IMI Index',
        }
        for ticker, benchmark in expected.items():
            self.assertEqual(
                generator.canonical_primary_benchmark(ticker, benchmark.replace(' Index', '')),
                benchmark,
            )
            self.assertTrue(generator.is_missing_value(
                generator.canonical_primary_benchmark(ticker, 'performance.chart.index')
            ))

    def test_benchmark_proxy_map_normalizes_ticker_case(self):
        self.assertEqual(generator.benchmark_proxy_ticker('sgov', pd.NA), 'BIL')
        self.assertEqual(generator.benchmark_proxy_ticker('avdv', pd.NA), 'VSS')

    def test_official_expense_ratio_prefers_vanguard_structured_percent_field(self):
        with patch.object(
            generator,
            'extract_official_fund_source_html',
            return_value='..."expenseRatio":"0.03%"... Expense Ratio 0.2%',
        ), patch.object(
            generator,
            'extract_official_fund_source_text',
            return_value='Expense Ratio 0.2%',
        ):
            self.assertEqual(
                generator.extract_official_net_expense_ratio('https://issuer.example/voo'),
                0.03,
            )

    def test_expense_ratio_cache_requires_source_and_observation_provenance(self):
        metric = generator.NET_EXPENSE_RATIO_METRIC
        cache = {
            'VTI': {
                'Ticker': 'VTI',
                metric: 0.2,
                '_meta': {metric: {'updated_at': '2026-12-10T00:00:00+00:00'}},
            },
            'VOO': {
                'Ticker': 'VOO',
                metric: 0.03,
                '_meta': {metric: {
                    'updated_at': '2026-12-10T00:00:00+00:00',
                    'observed_at': '2026-12-10T00:00:00+00:00',
                    'source': 'Official issuer page',
                    'parser_version': generator.NET_EXPENSE_RATIO_CACHE_SCHEMA_VERSION,
                }},
            },
        }
        with patch.object(generator, 'FUND_EVERGREEN_CACHE', cache):
            self.assertTrue(generator.is_missing_value(
                generator.get_cached_fund_metric('VTI', metric, 60)
            ))
            self.assertEqual(generator.get_cached_fund_metric('VOO', metric, 60), 0.03)

    def test_unproven_expense_ratio_cache_entries_are_removed(self):
        metric = generator.NET_EXPENSE_RATIO_METRIC
        cache = {
            'VTI': {
                'Ticker': 'VTI',
                metric: 0.2,
                '_meta': {metric: {'updated_at': '2026-12-10T00:00:00+00:00'}},
            },
            'VOO': {
                'Ticker': 'VOO',
                metric: 0.03,
                '_meta': {metric: {
                    'updated_at': '2026-12-10T00:00:00+00:00',
                    'observed_at': '2026-12-10T00:00:00+00:00',
                    'source': 'Official issuer page',
                    'parser_version': generator.NET_EXPENSE_RATIO_CACHE_SCHEMA_VERSION,
                }},
            },
        }
        with patch.object(generator, 'FUND_EVERGREEN_CACHE_DIRTY', False):
            generator.invalidate_unproven_expense_ratio_cache_entries(cache)
        self.assertNotIn(metric, cache['VTI'])
        self.assertEqual(cache['VOO'][metric], 0.03)

    def test_latest_stock_price_prefers_regular_session_over_extended_hours(self):
        yahoo_data = {
            'price': {
                'regularMarketPrice': {'raw': 100.0},
                'regularMarketTime': {'raw': 1000},
                'postMarketPrice': {'raw': 101.25},
                'postMarketTime': {'raw': 1100},
                'preMarketPrice': {'raw': 99.5},
                'preMarketTime': {'raw': 900},
            }
        }
        self.assertEqual(generator.extract_latest_stock_price(yahoo_data), 100.0)

    def test_latest_stock_price_uses_previous_close_when_regular_price_is_missing(self):
        yahoo_data = {
            'price': {
                'postMarketPrice': {'raw': 101.25},
                'preMarketPrice': {'raw': 99.5},
            },
            'summaryDetail': {'previousClose': {'raw': 100.0}},
        }
        self.assertEqual(generator.extract_latest_stock_price(yahoo_data), 100.0)

    def test_empty_yahoo_analyst_history_is_confirmed_zero(self):
        yahoo_data = {
            'upgradeDowngradeHistoryLatest': {'history': []},
            'financialData': {'recommendationKey': 'buy'},
        }
        with patch.object(
            generator,
            'extract_equity_return_metrics',
            return_value=({}, {}),
        ):
            metrics = generator.extract_equity_metrics('NVDA', yahoo_data=yahoo_data)
        for metric in (
            'Analyst Upgrades (Last 30 Days)',
            'Analyst Upgrades (Last 7 Calendar Days)',
            'Analyst Downgrades (Last 30 Days)',
            'Analyst Downgrades (Last 7 Calendar Days)',
        ):
            self.assertEqual(metrics[metric], 0)

    def test_analyst_actions_use_calendar_day_cutoff(self):
        cutoff_date = generator.datetime.now(generator.timezone.utc).date() - generator.timedelta(days=30)
        event_timestamp = generator.datetime(
            cutoff_date.year,
            cutoff_date.month,
            cutoff_date.day,
            23,
            59,
            tzinfo=generator.timezone.utc,
        ).timestamp()
        self.assertEqual(
            generator.count_analyst_actions(
                [{'epochGradeDate': event_timestamp, 'action': 'down'}],
                30,
            ),
            (0, 1),
        )

    def test_analyst_actions_use_latest_yahoo_history_field(self):
        history = [
            {
                'epochGradeDate': time.time() - 10 * 86400,
                'action': 'down',
            },
            {
                'epochGradeDate': time.time() - 40 * 86400,
                'action': 'up',
            },
        ]
        yahoo_data = {
            'upgradeDowngradeHistoryLatest': {'history': history},
            'financialData': {'recommendationKey': 'buy'},
        }
        with patch.object(
            generator,
            'extract_equity_return_metrics',
            return_value=({}, {}),
        ):
            metrics = generator.extract_equity_metrics('NVDA', yahoo_data=yahoo_data)
        self.assertEqual(metrics['Analyst Downgrades (Last 30 Days)'], 1)
        self.assertEqual(metrics['Analyst Downgrades (Last 7 Calendar Days)'], 0)
        self.assertEqual(metrics['Analyst Upgrades (Last 30 Days)'], 0)

    def test_legacy_yahoo_history_field_remains_supported(self):
        history = [{'epochGradeDate': time.time() - 2 * 86400, 'action': 'up'}]
        self.assertEqual(
            generator.extract_yahoo_analyst_history(
                {'upgradeDowngradeHistory': {'history': history}}
            ),
            history,
        )

    def test_missing_yahoo_analyst_history_is_not_reported_as_zero(self):
        yahoo_data = {'financialData': {'recommendationKey': 'buy'}}
        with patch.object(
            generator,
            'extract_equity_return_metrics',
            return_value=({}, {}),
        ):
            metrics = generator.extract_equity_metrics('NVDA', yahoo_data=yahoo_data)
        for metric in (
            'Analyst Upgrades (Last 30 Days)',
            'Analyst Upgrades (Last 7 Calendar Days)',
            'Analyst Downgrades (Last 30 Days)',
            'Analyst Downgrades (Last 7 Calendar Days)',
        ):
            self.assertIs(metrics[metric], pd.NA)

    def test_fund_price_metrics_use_quote_fields_and_history_fallback(self):
        yahoo_data = {
            'price': {
                'regularMarketPrice': {'raw': 100.0},
                'regularMarketTime': {'raw': 1000},
                'postMarketPrice': {'raw': 101.25},
                'postMarketTime': {'raw': 1100},
            },
            'summaryDetail': {
                'fiftyTwoWeekHigh': {'raw': 120.0},
                'fiftyTwoWeekLow': {'raw': 80.0},
            },
        }
        metrics = generator.extract_fund_price_metrics(yahoo_data)
        self.assertEqual(metrics, {
            'Latest Price': 100.0,
            '52-Week High': 120.0,
            '52-Week Low': 80.0,
        })

        fallback = generator.extract_fund_price_metrics(
            {'price': {}},
            pd.Series([90.0, 110.0, 100.0]),
            row_pairs={'52-Week Range': '85.00 - 115.00'},
        )
        self.assertEqual(fallback['Latest Price'], 100.0)
        self.assertEqual(fallback['52-Week High'], 115.0)
        self.assertEqual(fallback['52-Week Low'], 85.0)

    def test_equity_metrics_include_latest_stock_price(self):
        yahoo_data = {
            'price': {
                'regularMarketPrice': {'raw': 100.0},
                'regularMarketTime': {'raw': 1000},
                'postMarketPrice': {'raw': 101.25},
                'postMarketTime': {'raw': 1100},
            }
        }
        with patch.object(generator, 'extract_equity_return_metrics', return_value=({}, {})):
            metrics = generator.extract_equity_metrics('AAA', yahoo_data=yahoo_data)
        self.assertEqual(metrics['Latest Stock Price'], 100.0)


    def test_negative_equity_valuation_is_reported_as_not_meaningful(self):
        primary = {
            'Price-to-Earnings (Trailing)': pd.NA,
            'Price-to-Earnings (Forward)': -521.98,
            'PEG Ratio': pd.NA,
        }
        with patch.object(generator, 'extract_equity_secondary_metrics_from_finviz', return_value={}), \
                patch.object(generator, 'extract_equity_tertiary_metrics_from_finnhub', return_value={}), \
                patch.object(generator, 'extract_equity_tertiary_metrics_from_alpha_vantage', return_value={}), \
                patch.object(generator, 'extract_equity_tertiary_metrics_from_edgar', return_value={}):
            metrics, _ = generator.apply_equity_validation_rules(
                'NTRA', primary, yahoo_data={'price': {}}
            )
        self.assertEqual(metrics['Price-to-Earnings (Forward)'], generator.NOT_MEANINGFUL_VALUE)
        self.assertEqual(metrics['PEG Ratio'], generator.NOT_MEANINGFUL_VALUE)

    def test_finnhub_peg_is_preferred_when_available(self):
        primary = {'PEG Ratio': 2.0}
        with patch.object(generator, 'extract_equity_secondary_metrics_from_finviz', return_value={'PEG Ratio': 1.5}), \
                patch.object(generator, 'extract_equity_tertiary_metrics_from_finnhub', return_value={'PEG Ratio': 0.8}), \
                patch.object(generator, 'extract_equity_tertiary_metrics_from_alpha_vantage', return_value={}), \
                patch.object(generator, 'extract_equity_tertiary_metrics_from_edgar', return_value={}):
            metrics, notes = generator.apply_equity_validation_rules(
                'MSFT', primary, yahoo_data={'price': {}}
            )
        self.assertEqual(metrics['PEG Ratio'], 0.8)
        self.assertIn('standardized', notes[('PEG Ratio', 'MSFT')].lower())

    def test_fred_failure_does_not_erase_max_drawdown(self):
        index = pd.date_range('2015-01-31', '2026-01-31', freq='ME')
        series = pd.Series(100.0 + pd.Series(range(len(index)), index=index), index=index)
        with patch.object(generator, 'fetch_yahoo_adjusted_close_series', return_value=series), \
                patch.object(generator, 'compute_monthly_risk_free_rate_series', side_effect=RuntimeError('FRED unavailable')):
            metrics = generator.compute_fund_risk_metrics(
                'AAA', pd.NA, asset_start_date='2010-01-01'
            )
        self.assertFalse(generator.is_missing_value(metrics['Max Drawdown (%)']))
        self.assertTrue(generator.is_missing_value(metrics['Sharpe Ratio']))
        self.assertTrue(generator.is_missing_value(metrics['Sortino Ratio']))

    def test_fresh_holdings_cache_reports_provenance(self):
        with patch.object(
            generator,
            'get_cached_number_of_holdings_status',
            return_value={'fresh': True, 'value': 123},
        ):
            value, update = generator.resolve_number_of_holdings_with_cache(
                'AAA', pd.NA, {}, {}, 'ETF'
            )
        self.assertEqual(value, 123)
        self.assertEqual(update['source'], 'persistent fund cache')
        self.assertEqual(update['attempted_sources'], ['persistent fund cache'])

    def test_main_run_writes_valid_manifest_after_pipeline_success(self):
        with tempfile.TemporaryDirectory() as repo_dir:
            artifact = os.path.join(repo_dir, 'ticker.xlsx')
            with open(artifact, 'wb') as handle:
                handle.write(b'xlsx')
            pipeline_result = {
                'artifacts': [artifact],
                'input_paths': [],
                'report_paths': [],
                'completeness': {
                    'status': 'complete',
                    'sheets': {'Funds Summary': {'complete': True}},
                },
                'source_health': {},
                'email': {'status': 'disabled'},
            }
            try:
                with patch.object(generator, 'REPO_DIR', repo_dir), \
                        patch.object(generator, 'run_pipeline', return_value=pipeline_result), \
                        contextlib.redirect_stdout(io.StringIO()):
                    self.assertEqual(generator.main_run(), pipeline_result)
                manifest_path = os.path.join(
                    repo_dir,
                    'Cache_Storage',
                    'Evergreen_Data_Cache',
                    'last_run_manifest.json',
                )
                with open(manifest_path, 'r', encoding='utf-8') as handle:
                    manifest = json.load(handle)
                self.assertEqual(manifest['status'], 'success')
                self.assertTrue(manifest['artifacts'][0]['sha256'])
            finally:
                generator.ticker_http.set_timing_recorder(None)
                generator.RUN_TIMING = None

    def test_parallel_map_preserves_input_order(self):
        def delayed(value):
            time.sleep(0.01 * (3 - value))
            return value * 10

        result = generator.parallel_map_ordered(delayed, [1, 2, 3], max_workers=2)
        self.assertEqual(result, [10, 20, 30])

    def test_singleflight_reuses_lock_for_same_normalized_key(self):
        first = generator._singleflight_lock('test', 'abc')
        second = generator._singleflight_lock('test', 'ABC')
        other = generator._singleflight_lock('test', 'XYZ')
        self.assertIs(first, second)
        self.assertIsNot(first, other)

    def test_barchart_performance_is_demand_driven(self):
        self.assertFalse(generator.needs_barchart_performance(1.0, 2.0, 3.0))
        self.assertTrue(generator.needs_barchart_performance(1.0, pd.NA, 3.0))

    def test_failure_classes_keep_transient_errors_reprobeable(self):
        response_429 = Mock(status_code=429)
        self.assertEqual(
            generator.classify_source_exception(requests.HTTPError(response=response_429)),
            'rate_limited',
        )
        response_404 = Mock(status_code=404)
        self.assertEqual(
            generator.classify_source_exception(requests.HTTPError(response=response_404)),
            'not_found',
        )
        self.assertEqual(generator.classify_source_exception(ValueError('bad parse')), 'parser_failure')

    def test_ticker_source_cooldown_reprobes_and_clears_on_success(self):
        skip_list = {}
        with patch.object(generator, 'SOURCE_SKIP_LIST', skip_list), \
                patch.object(generator, 'SOURCE_SKIP_LIST_OVERRIDES', {}), \
                patch.object(generator, 'should_attempt_global_source', return_value=True):
            generator.record_source_outcome('AAA', 'Yahoo quoteSummary', False, 'rate_limited')
            generator.record_source_outcome('AAA', 'Yahoo quoteSummary', False, 'rate_limited')
            entry = skip_list['AAA']['Yahoo quoteSummary']
            self.assertEqual(entry['failure_class'], 'transient')
            self.assertFalse(generator.should_attempt_source('AAA', 'Yahoo quoteSummary'))
            entry['next_probe_at'] = '2000-01-01T00:00:00+00:00'
            self.assertTrue(generator.should_attempt_source('AAA', 'Yahoo quoteSummary'))
            generator.record_source_outcome('AAA', 'Yahoo quoteSummary', True)
            self.assertNotIn('AAA', skip_list)

    def test_stale_source_snapshot_is_used_during_cooldown(self):
        stale = {
            'AAA': {
                'Stock Analysis overview': {
                    'updated_at': '2020-01-01T00:00:00+00:00',
                    'value': {'rows': {'Price': '100'}, 'label_pairs': {}},
                },
            },
        }
        with patch.object(generator, 'FUND_SOURCE_SNAPSHOT_CACHE', stale), \
                patch.object(generator, 'should_attempt_source', return_value=False), \
                patch.object(generator, 'record_source_skipped') as skipped:
            fetcher = Mock(return_value={})
            value = generator.cached_fund_source_value('AAA', 'Stock Analysis overview', fetcher)
        self.assertEqual(value['rows']['Price'], '100')
        fetcher.assert_not_called()
        skipped.assert_called_once_with('AAA', 'Stock Analysis overview')

    def test_missing_benchmark_label_does_not_raise(self):
        self.assertIs(generator.benchmark_proxy_ticker('AVUV', pd.NA), pd.NA)

    def test_fred_failure_is_memoized_for_the_run(self):
        generator.FRED_SERIES_CACHE.clear()
        generator.FRED_SERIES_FAILURES.clear()
        with patch.object(generator, 'http_get', side_effect=requests.Timeout('offline')) as http_get:
            with self.assertRaises(requests.Timeout):
                generator.fetch_fred_monthly_series('TEST_SERIES')
            with self.assertRaisesRegex(ValueError, 'already failed this run'):
                generator.fetch_fred_monthly_series('TEST_SERIES')
        self.assertEqual(http_get.call_count, 1)
        http_get.assert_called_once_with(
            'https://fred.stlouisfed.org/graph/fredgraph.csv?id=TEST_SERIES',
            timeout=generator.FRED_REQUEST_TIMEOUT,
            source_name='FRED',
        )
        generator.FRED_SERIES_FAILURES.clear()

    def test_fred_persistent_cache_round_trips(self):
        series = pd.Series(
            [5.1, 5.2],
            index=pd.to_datetime(['2026-01-31', '2026-02-28']),
        )
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'fred.json')
            with patch.object(generator, 'FRED_SERIES_CACHE_PATH', path), \
                    patch.object(generator, 'FRED_SERIES_CACHE_DISK', None), \
                    patch.object(generator, 'FRED_SERIES_CACHE_DIRTY', False):
                generator.update_fred_series_cache('TB3MS', series)
                generator.save_fred_series_cache()
                generator.FRED_SERIES_CACHE_DISK = None
                loaded, stale = generator.get_cached_fred_series('TB3MS')
        self.assertFalse(stale)
        self.assertEqual(loaded.tolist(), [5.1, 5.2])

    def test_yahoo_history_cache_round_trips(self):
        frame = pd.DataFrame(
            {'adjclose': [100.0, 101.0], 'volume': [1000.0, 1100.0]},
            index=pd.to_datetime(['2026-01-02', '2026-01-05']),
        )
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'yahoo.json')
            with patch.object(generator, 'YAHOO_HISTORY_CACHE_PATH', path), \
                    patch.object(generator, 'YAHOO_HISTORY_CACHE_DISK', None), \
                    patch.object(generator, 'YAHOO_HISTORY_CACHE_DIRTY', False):
                generator.update_yahoo_history_cache('SPY', '1d', frame)
                generator.save_yahoo_history_cache()
                generator.YAHOO_HISTORY_CACHE_DISK = None
                loaded = generator.get_cached_yahoo_history('SPY', '1d')
        self.assertEqual(loaded['adjclose'].tolist(), [100.0, 101.0])

    def test_completeness_report_marks_missing_and_stale_tickers(self):
        generator.reset_ticker_run_status()
        generator.record_ticker_run_status('Funds Summary', 'AAA', 'fresh')
        generator.record_ticker_run_status('Funds Summary', 'BBB', 'stale_fallback')
        frame = pd.DataFrame({'AAA': [1], 'BBB': [2], 'Source Logic': ['logic']})
        report = generator.collect_completeness_report(
            {'Funds Summary': ['AAA', 'BBB', 'CCC']},
            {'Funds Summary': frame},
        )
        self.assertEqual(report['status'], 'degraded')
        self.assertEqual(report['sheets']['Funds Summary']['missing'], ['CCC'])
        self.assertEqual(report['sheets']['Funds Summary']['stale_fallback'], ['BBB'])
        generator.reset_ticker_run_status()

    def test_official_source_active_cooldown_uses_cache_without_network(self):
        url = 'https://issuer.example/fund'
        cached = {'text': 'cached issuer text', 'html': '<p>cached</p>'}
        generator.OFFICIAL_FUND_SOURCE_CACHE.clear()
        with patch.object(generator, 'should_attempt_global_source', return_value=False), \
                patch.object(generator, 'get_official_source_snapshot', return_value=cached), \
                patch.object(generator, 'http_get') as http_get:
            value = generator.extract_official_fund_source_text(url)
        self.assertEqual(value, 'cached issuer text')
        http_get.assert_not_called()
        generator.OFFICIAL_FUND_SOURCE_CACHE.clear()

    def test_official_source_probe_bypasses_fresh_cache_and_recovers(self):
        url = 'https://issuer.example/fund'
        cached = {'text': 'cached issuer text', 'html': '<p>cached</p>'}
        response = Mock(text='<html><body>live issuer text</body></html>')
        response.raise_for_status.return_value = None
        generator.OFFICIAL_FUND_SOURCE_CACHE.clear()
        with patch.object(generator, 'should_attempt_global_source', return_value=True), \
                patch.object(generator.SOURCE_HEALTH, 'is_probe_due', return_value=True), \
                patch.object(generator, 'get_official_source_snapshot', return_value=cached), \
                patch.object(generator, 'http_get', return_value=response) as http_get, \
                patch.object(generator, 'load_fund_issuer_document_cache', return_value={}), \
                patch.object(generator, 'discover_official_fund_documents', return_value=[]), \
                patch.object(generator, 'update_official_source_snapshot'), \
                patch.object(generator, 'record_global_source_success') as record_success:
            value = generator.extract_official_fund_source_text(url)
        self.assertEqual(value, 'live issuer text')
        http_get.assert_called_once_with(url)
        record_success.assert_called_once_with('Official issuer page')
        generator.OFFICIAL_FUND_SOURCE_CACHE.clear()

    def test_official_source_failed_probe_returns_stale_cache(self):
        url = 'https://issuer.example/fund'
        cached = {'text': 'stale issuer text', 'html': '<p>stale</p>'}
        generator.OFFICIAL_FUND_SOURCE_CACHE.clear()
        with patch.object(generator, 'should_attempt_global_source', return_value=True), \
                patch.object(generator.SOURCE_HEALTH, 'is_probe_due', return_value=True), \
                patch.object(generator, 'get_official_source_snapshot', return_value=cached), \
                patch.object(generator, 'http_get', side_effect=requests.Timeout('offline')), \
                patch.object(generator, 'record_source_failure') as record_failure:
            value = generator.extract_official_fund_source_text(url)
        self.assertEqual(value, 'stale issuer text')
        record_failure.assert_called_once_with('Official issuer page', 'http_network_failures')
        generator.OFFICIAL_FUND_SOURCE_CACHE.clear()


if __name__ == '__main__':
    unittest.main()
