import csv
import json
import os
import tempfile
import unittest
from unittest.mock import patch

import pandas as pd

import generate_key_financial_metrics as generator
from ticker_pipeline import collect_delivery_quality_warnings


class MetricQualityTests(unittest.TestCase):
    def setUp(self):
        generator.reset_metric_provenance()
        generator.reset_ticker_run_status()

    def tearDown(self):
        generator.reset_metric_provenance()
        generator.reset_ticker_run_status()

    def test_derived_metric_quality_uses_weakest_dependency(self):
        generator._record_risk_metric_quality(
            'AAA',
            {'Sharpe Ratio': 1.1},
            {
                'Sharpe Ratio': {
                    'fund_history': {
                        'source': 'network',
                        'stale': False,
                        'observed_at': '2026-12-10',
                    },
                    'risk_free_rate': {
                        'source': 'persistent_cache_fallback',
                        'stale': True,
                        'observed_at': '2026-12-10',
                    },
                }
            },
        )
        quality = generator.RISK_METRIC_PROVENANCE['AAA']['Sharpe Ratio']
        self.assertEqual(quality['value_status'], 'stale')
        self.assertEqual(quality['refresh_status'], 'source_failed')
        self.assertEqual(
            quality['dependencies']['risk_free_rate']['source'],
            'persistent_cache_fallback',
        )

    def test_fund_metric_quality_retains_source_url_and_observation(self):
        observed_at = '2026-12-10T00:00:00+00:00'
        generator.record_fund_metric_source(
            'VTI',
            generator.NET_EXPENSE_RATIO_METRIC,
            source='Official issuer page',
            source_kind='issuer',
            attempted_sources=['Official issuer page'],
            observed_at=observed_at,
            source_url='https://investor.vanguard.com/investment-products/etfs/profile/vti',
        )
        generator.record_metrics_provenance(
            'Funds Summary',
            'VTI',
            {generator.NET_EXPENSE_RATIO_METRIC: 0.03},
            source='fund extraction',
        )
        record = generator.METRIC_PROVENANCE[('Funds Summary', 'VTI', generator.NET_EXPENSE_RATIO_METRIC)]
        self.assertEqual(record['source'], 'Official issuer page')
        self.assertEqual(record['source_kind'], 'issuer')
        self.assertEqual(record['observed_at'], observed_at)
        self.assertIn('/vti', record['source_url'])
        self.assertEqual(record['attempted_sources'], ['Official issuer page'])

    def test_source_selection_preserves_fallback_attempts(self):
        value, source, attempts = generator.select_first_source_value(
            [
                ('Official issuer page', pd.NA),
                ('Stock Analysis overview region', 'Region focus: North America'),
                ('Holdings country inference', 'unused'),
            ]
        )
        self.assertEqual(value, 'Region focus: North America')
        self.assertEqual(source, 'Stock Analysis overview region')
        self.assertEqual(
            attempts,
            ['Official issuer page', 'Stock Analysis overview region'],
        )

    def test_source_selection_reports_unavailable_without_fabricating_value(self):
        value, source, attempts = generator.select_first_source_value(
            [('Official issuer page', pd.NA), ('Yahoo quoteSummary', pd.NA)]
        )
        self.assertTrue(generator.is_missing_value(value))
        self.assertEqual(source, 'unavailable')
        self.assertEqual(attempts, ['Official issuer page', 'Yahoo quoteSummary'])

    def test_quality_report_distinguishes_stale_and_source_failure(self):
        generator.record_metric_provenance(
            'Funds Summary',
            'AAA',
            'Sharpe Ratio',
            1.1,
            source='derived calculation',
            source_kind='derived',
            value_status='stale',
            refresh_status='source_failed',
            dependencies={'risk_free_rate': {'value_status': 'stale'}},
        )
        frame = pd.DataFrame({'AAA': [1.1], 'Source Logic': ['logic']}, index=['Sharpe Ratio'])
        report = generator.collect_metric_quality_report(
            {'Funds Summary': ['AAA']},
            {'Funds Summary': frame},
        )
        stats = report['summary']['Funds Summary']['Sharpe Ratio']
        self.assertEqual(stats['stale'], 1)
        self.assertEqual(stats['source_failed'], 1)
        self.assertEqual(stats['source_failed_tickers'], ['AAA'])
        self.assertEqual(report['cells'][0]['refresh_status'], 'source_failed')

    def test_quality_report_writes_json_and_csv_atomically(self):
        generator.record_metric_provenance(
            'Individual Equities',
            'MSFT',
            'Price-to-Book',
            10.2,
            source='equity extraction',
        )
        frame = pd.DataFrame(
            {'MSFT': [10.2], 'Source Logic': ['logic']},
            index=['Price-to-Book'],
        )
        report = generator.collect_metric_quality_report(
            {'Individual Equities': ['MSFT']},
            {'Individual Equities': frame},
        )
        with tempfile.TemporaryDirectory() as directory:
            json_path = os.path.join(directory, 'quality.json')
            csv_path = os.path.join(directory, 'quality.csv')
            with patch.object(generator, 'METRIC_QUALITY_REPORT_PATH', json_path), \
                    patch.object(generator, 'METRIC_QUALITY_CSV_PATH', csv_path):
                generator.save_metric_quality_report(report)
            with open(json_path, 'r', encoding='utf-8') as handle:
                loaded = json.load(handle)
            with open(csv_path, 'r', encoding='utf-8', newline='') as handle:
                rows = list(csv.DictReader(handle))
        self.assertEqual(loaded['schema_version'], 2)
        self.assertEqual(len(loaded['cells']), 1)
        self.assertEqual(rows[0]['ticker'], 'MSFT')
        self.assertEqual(rows[0]['value_status'], 'fresh')

    def test_delivery_quality_reports_missing_analyst_evidence_without_blocking(self):
        warnings = collect_delivery_quality_warnings(
            {'status': 'complete'},
            {
                'cells': [{
                    'sheet': 'Individual Equities',
                    'ticker': 'NVDA',
                    'metric': 'Analyst Downgrades (Last 30 Days)',
                    'value_status': 'missing',
                    'refresh_status': 'not_available',
                }],
            },
        )
        self.assertEqual(
            warnings,
            ['NVDA / Analyst Downgrades (Last 30 Days): value_status=missing'],
        )

    def test_delivery_quality_accepts_fresh_analyst_evidence(self):
        self.assertEqual(collect_delivery_quality_warnings(
            {'status': 'complete'},
            {
                'cells': [{
                    'sheet': 'Individual Equities',
                    'ticker': 'NVDA',
                    'metric': 'Analyst Downgrades (Last 30 Days)',
                    'value_status': 'fresh',
                    'refresh_status': 'fetched',
                }],
            },
        ), [])


if __name__ == '__main__':
    unittest.main()
