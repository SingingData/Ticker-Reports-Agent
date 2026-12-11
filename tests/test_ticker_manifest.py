import json
import os
import tempfile
import unittest

from ticker_manifest import build_run_manifest, validate_run_manifest, write_run_manifest


class TickerManifestTests(unittest.TestCase):
    def test_success_manifest_hashes_artifacts_and_is_written_twice(self):
        with tempfile.TemporaryDirectory() as repo_dir:
            artifact = os.path.join(repo_dir, 'report.xlsx')
            input_path = os.path.join(repo_dir, 'tickers.txt')
            with open(artifact, 'wb') as handle:
                handle.write(b'workbook')
            with open(input_path, 'w', encoding='utf-8') as handle:
                handle.write('SPY\n')
            payload = build_run_manifest(
                repo_dir,
                'run-123',
                'success',
                timing_payload={'duration_seconds': 1.25},
                pipeline_result={
                    'input_paths': [input_path],
                    'artifacts': [artifact],
                    'completeness': {
                        'status': 'complete',
                        'sheets': {'Funds Summary': {'complete': True}},
                    },
                    'email': {'status': 'disabled'},
                },
            )
            validate_run_manifest(payload)
            latest, history = write_run_manifest(repo_dir, payload)
            self.assertEqual(len(payload['artifacts'][0]['sha256']), 64)
            self.assertTrue(os.path.isfile(latest))
            self.assertTrue(os.path.isfile(history))
            with open(latest, 'r', encoding='utf-8') as handle:
                self.assertEqual(json.load(handle)['run_id'], 'run-123')

    def test_success_manifest_rejects_incomplete_ticker_coverage(self):
        with tempfile.TemporaryDirectory() as repo_dir:
            artifact = os.path.join(repo_dir, 'report.xlsx')
            with open(artifact, 'wb') as handle:
                handle.write(b'workbook')
            payload = build_run_manifest(
                repo_dir,
                'run-456',
                'success',
                pipeline_result={
                    'artifacts': [artifact],
                    'completeness': {
                        'status': 'degraded',
                        'sheets': {'Funds Summary': {'complete': False}},
                    },
                    'email': {'status': 'sent'},
                },
            )
            with self.assertRaisesRegex(ValueError, 'complete ticker coverage'):
                validate_run_manifest(payload)

    def test_failure_manifest_does_not_require_artifacts(self):
        with tempfile.TemporaryDirectory() as repo_dir:
            payload = build_run_manifest(
                repo_dir,
                'run-789',
                'failed',
                error='RuntimeError',
            )
            self.assertIs(validate_run_manifest(payload), payload)


if __name__ == '__main__':
    unittest.main()
