"""Low-overhead timing for durable agent runtime analysis."""

import json
import os
import threading
import time
from collections import defaultdict
from contextlib import contextmanager
from datetime import datetime, timezone

from ticker_storage import atomic_write_json


class RunTiming:
    """Record stage and HTTP durations for one run."""

    def __init__(self, repo_dir, run_id=None):
        self.repo_dir = repo_dir
        self.run_id = run_id or os.environ.get('TICKER_RUN_ID') or f'{int(time.time())}-{os.getpid()}'
        self.started_at = datetime.now(timezone.utc)
        self.started_perf = time.perf_counter()
        self.stages = []
        self.http_events = []
        self._lock = threading.Lock()
        self.latest_path = os.path.join(
            repo_dir, 'Cache_Storage', 'Evergreen_Data_Cache', 'last_run_timing.json'
        )
        self.source_latest_path = os.path.join(
            repo_dir, 'Cache_Storage', 'Evergreen_Data_Cache', 'last_source_timing.json'
        )
        self.history_path = os.path.join(repo_dir, 'logs', 'agent-run-timing.jsonl')
        self.source_history_path = os.path.join(repo_dir, 'logs', 'agent-source-timing.jsonl')

    @contextmanager
    def stage(self, name, **metadata):
        started = time.perf_counter()
        status = 'success'
        error = None
        try:
            yield
        except BaseException as exc:
            status = 'failed'
            error = type(exc).__name__
            raise
        finally:
            elapsed = time.perf_counter() - started
            record = {
                'name': name,
                'duration_seconds': round(elapsed, 4),
                'status': status,
            }
            if metadata:
                record['metadata'] = metadata
            if error:
                record['error'] = error
            with self._lock:
                self.stages.append(record)
            print(f'[TIMING] {name}: {elapsed:.3f}s ({status})')

    def record_http(self, event):
        record = dict(event)
        record['run_id'] = self.run_id
        with self._lock:
            self.http_events.append(record)

    def _source_summary(self):
        grouped = defaultdict(list)
        with self._lock:
            events_snapshot = list(self.http_events)
        for event in events_snapshot:
            grouped[event.get('source', 'unknown')].append(event)
        summary = {}
        for source, events in sorted(grouped.items()):
            durations = [float(event.get('elapsed_seconds', 0.0)) for event in events]
            failures = [event for event in events if event.get('error') or (event.get('status_code') or 0) >= 400]
            retries = [event for event in events if event.get('retry_reason')]
            summary[source] = {
                'calls': len(events),
                'failures': len(failures),
                'retries': len(retries),
                'total_seconds': round(sum(durations), 4),
                'mean_seconds': round(sum(durations) / len(durations), 4) if durations else 0.0,
                'max_seconds': round(max(durations), 4) if durations else 0.0,
            }
        return summary

    def finalize(self, status='success'):
        ended_at = datetime.now(timezone.utc)
        source_summary = self._source_summary()
        payload = {
            'schema_version': 2,
            'run_id': self.run_id,
            'status': status,
            'started_at': self.started_at.isoformat(),
            'ended_at': ended_at.isoformat(),
            'duration_seconds': round(time.perf_counter() - self.started_perf, 4),
            'stages': self.stages,
            'source_summary': source_summary,
        }
        atomic_write_json(self.latest_path, payload)
        atomic_write_json(self.source_latest_path, {
            'schema_version': 1,
            'run_id': self.run_id,
            'status': status,
            'source_summary': source_summary,
            'events': self.http_events,
        })
        os.makedirs(os.path.dirname(self.history_path), exist_ok=True)
        with open(self.history_path, 'a', encoding='utf-8') as handle:
            handle.write(json.dumps(payload, sort_keys=True) + '\n')
            handle.flush()
        with open(self.source_history_path, 'a', encoding='utf-8') as handle:
            for event in self.http_events:
                handle.write(json.dumps(event, sort_keys=True) + '\n')
            handle.flush()
        print(f"[TIMING] total: {payload['duration_seconds']:.3f}s ({status})")
        return payload
