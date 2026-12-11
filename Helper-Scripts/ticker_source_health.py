"""Persistent, conservative source-level health and cooldown state."""

import threading
import hashlib
from datetime import datetime, timedelta, timezone


class PersistentSourceHealth:
    """Track source failures across runs without suppressing one-off errors."""

    def __init__(
        self,
        path,
        atomic_write,
        *,
        failure_threshold=3,
        cooldown_seconds=900,
        permanent_cooldown_seconds=3600,
        transient_max_cooldown_seconds=4 * 3600,
        jitter_seconds=30,
    ):
        self.path = path
        self.atomic_write = atomic_write
        self.failure_threshold = int(failure_threshold)
        self.cooldown_seconds = int(cooldown_seconds)
        self.permanent_cooldown_seconds = int(permanent_cooldown_seconds)
        self.transient_max_cooldown_seconds = int(transient_max_cooldown_seconds)
        self.jitter_seconds = int(jitter_seconds)
        self.data = None
        self.dirty = False
        self._lock = threading.RLock()

    @staticmethod
    def _now(now=None):
        current = now or datetime.now(timezone.utc)
        if current.tzinfo is None:
            current = current.replace(tzinfo=timezone.utc)
        return current.astimezone(timezone.utc)

    @staticmethod
    def _parse(value):
        if not value:
            return None
        try:
            parsed = datetime.fromisoformat(str(value).replace('Z', '+00:00'))
        except (TypeError, ValueError):
            return None
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        return parsed.astimezone(timezone.utc)

    @staticmethod
    def _iso(value):
        return value.astimezone(timezone.utc).replace(microsecond=0).isoformat()

    def load(self):
        with self._lock:
            if self.data is None:
                try:
                    import json
                    with open(self.path, 'r', encoding='utf-8') as handle:
                        payload = json.load(handle)
                except (FileNotFoundError, OSError, ValueError):
                    payload = {}
                self.data = payload if isinstance(payload, dict) else {}
            return self.data

    def _entry(self, source_name):
        key = str(source_name).strip()
        entry = self.load().get(key)
        if not isinstance(entry, dict):
            entry = {}
        return key, entry

    def should_attempt(self, source_name, *, now=None):
        """Return False only while a persisted cooldown is active."""
        with self._lock:
            key, entry = self._entry(source_name)
            if not key:
                return
            cooldown_until = self._parse(entry.get('cooldown_until'))
            current = self._now(now)
            if cooldown_until is None or cooldown_until <= current:
                if entry.get('state') == 'cooldown':
                    entry['state'] = 'probe_due'
                    self.load()[key] = entry
                    self.dirty = True
                return True
            return False

    def is_probe_due(self, source_name):
        """Return True when an expired cooldown requires one live probe."""
        with self._lock:
            key, entry = self._entry(source_name)
            return bool(key) and entry.get('state') == 'probe_due'

    def record_success(self, source_name, *, now=None):
        with self._lock:
            key, entry = self._entry(source_name)
            if not key:
                return True
            current = self._now(now)
            changed = bool(entry) and (
                entry.get('state') != 'healthy'
                or entry.get('consecutive_failures', 0) != 0
                or entry.get('cooldown_until') is not None
            )
            entry.update({
                'state': 'healthy',
                'consecutive_failures': 0,
                'last_success': self._iso(current),
                'failure_class': None,
                'cooldown_seconds': 0,
                'cooldown_until': None,
                'next_probe_at': None,
            })
            self.load()[key] = entry
            self.dirty = self.dirty or changed

    def record_failure(self, source_name, outcome='http_network_failures', *, now=None):
        with self._lock:
            key, entry = self._entry(source_name)
            if not key:
                return
            current = self._now(now)
            consecutive = int(entry.get('consecutive_failures', 0) or 0) + 1
            permanent = outcome in {'not_found', 'unsupported', 'no_mapping'}
            threshold_reached = consecutive >= self.failure_threshold
            if permanent:
                cooldown_seconds = self.permanent_cooldown_seconds
            else:
                exponent = max(0, consecutive - self.failure_threshold)
                cooldown_seconds = min(
                    self.cooldown_seconds * (2 ** exponent),
                    self.transient_max_cooldown_seconds,
                )
                if self.jitter_seconds:
                    digest = hashlib.sha256(str(source_name).encode('utf-8')).digest()
                    cooldown_seconds += int.from_bytes(digest[:2], 'big') % (self.jitter_seconds + 1)
            cooldown_until = (
                current + timedelta(seconds=cooldown_seconds)
                if threshold_reached else None
            )
            entry.update({
                'state': 'cooldown' if cooldown_until else 'degraded',
                'consecutive_failures': consecutive,
                'last_failure': self._iso(current),
                'last_outcome': str(outcome),
                'failure_class': 'definitive' if permanent else 'transient',
                'cooldown_seconds': cooldown_seconds if threshold_reached else 0,
                'cooldown_until': self._iso(cooldown_until) if cooldown_until else None,
                'next_probe_at': self._iso(cooldown_until) if cooldown_until else None,
            })
            self.load()[key] = entry
            self.dirty = True

    def record_skip(self, source_name):
        with self._lock:
            key, entry = self._entry(source_name)
            if not key:
                return
            entry['skipped_known_bad'] = int(entry.get('skipped_known_bad', 0) or 0) + 1
            self.load()[key] = entry
            self.dirty = True

    def snapshot(self):
        with self._lock:
            return {
                source: dict(entry)
                for source, entry in sorted(self.load().items())
                if isinstance(entry, dict)
            }

    def save(self):
        with self._lock:
            if not self.dirty:
                return
            self.atomic_write(self.path, self.snapshot())
            self.dirty = False

    def clear_memory(self):
        with self._lock:
            self.data = None
            self.dirty = False
