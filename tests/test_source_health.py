import json
import os
import tempfile
import unittest
from datetime import datetime, timedelta, timezone

from ticker_source_health import PersistentSourceHealth
from ticker_storage import atomic_write_json


class SourceHealthTests(unittest.TestCase):
    def make_health(self, path):
        return PersistentSourceHealth(
            path,
            atomic_write_json,
            failure_threshold=3,
            cooldown_seconds=60,
            permanent_cooldown_seconds=300,
            jitter_seconds=0,
        )

    def test_cooldown_requires_threshold_and_allows_reprobe(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'source_health.json')
            health = self.make_health(path)
            now = datetime(2026, 12, 10, 20, 0, tzinfo=timezone.utc)

            self.assertTrue(health.should_attempt('FRED', now=now))
            health.record_failure('FRED', 'http_network_failures', now=now)
            health.record_failure('FRED', 'http_network_failures', now=now)
            self.assertTrue(health.should_attempt('FRED', now=now))
            health.record_failure('FRED', 'http_network_failures', now=now)
            self.assertFalse(health.should_attempt('FRED', now=now))
            self.assertEqual(health.snapshot()['FRED']['state'], 'cooldown')

            reprobe = now + timedelta(seconds=61)
            self.assertTrue(health.should_attempt('FRED', now=reprobe))
            self.assertEqual(health.snapshot()['FRED']['state'], 'probe_due')

    def test_success_clears_cooldown_and_persists_state(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'source_health.json')
            now = datetime(2026, 12, 10, 20, 0, tzinfo=timezone.utc)
            health = self.make_health(path)
            for _ in range(3):
                health.record_failure('Yahoo quoteSummary', 'not_found', now=now)
            self.assertFalse(health.should_attempt('Yahoo quoteSummary', now=now))
            health.record_success('Yahoo quoteSummary', now=now + timedelta(seconds=1))
            self.assertTrue(health.should_attempt('Yahoo quoteSummary', now=now + timedelta(seconds=1)))
            health.save()

            with open(path, 'r', encoding='utf-8') as handle:
                payload = json.load(handle)
            self.assertEqual(payload['Yahoo quoteSummary']['state'], 'healthy')
            self.assertEqual(payload['Yahoo quoteSummary']['consecutive_failures'], 0)

    def test_permanent_failures_use_longer_cooldown(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'source_health.json')
            now = datetime(2026, 12, 10, 20, 0, tzinfo=timezone.utc)
            health = self.make_health(path)
            for _ in range(3):
                health.record_failure('Stock Analysis overview', 'not_found', now=now)
            state = health.snapshot()['Stock Analysis overview']
            self.assertEqual(state['cooldown_until'], '2026-12-10T20:05:00+00:00')
            self.assertFalse(health.should_attempt('Stock Analysis overview', now=now + timedelta(minutes=4)))
            self.assertTrue(health.should_attempt('Stock Analysis overview', now=now + timedelta(minutes=5, seconds=1)))

    def test_parser_failures_are_transient_and_backoff_is_bounded(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'source_health.json')
            health = PersistentSourceHealth(
                path,
                atomic_write_json,
                failure_threshold=1,
                cooldown_seconds=60,
                transient_max_cooldown_seconds=120,
                jitter_seconds=0,
            )
            now = datetime(2026, 12, 10, 20, 0, tzinfo=timezone.utc)
            health.record_failure('Yahoo quoteSummary', 'parser_failure', now=now)
            entry = health.snapshot()['Yahoo quoteSummary']
            self.assertEqual(entry['failure_class'], 'transient')
            self.assertEqual(entry['cooldown_seconds'], 60)
            health.record_failure(
                'Yahoo quoteSummary',
                'parser_failure',
                now=now + timedelta(seconds=61),
            )
            entry = health.snapshot()['Yahoo quoteSummary']
            self.assertEqual(entry['cooldown_seconds'], 120)


if __name__ == '__main__':
    unittest.main()
