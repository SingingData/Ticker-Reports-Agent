"""Small persistent caches shared by source adapters."""

import json
import threading
from datetime import datetime, timezone


def utc_now_iso():
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def _parse_datetime(value):
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(str(value).replace('Z', '+00:00'))
    except (TypeError, ValueError):
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def _json_value(value):
    if value is None:
        return None
    try:
        if pd is not None and (value is pd.NA or pd.isna(value)):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(value, (str, int, float, bool)):
        return value
    try:
        return float(value)
    except (TypeError, ValueError):
        return str(value)


class PersistentMetricCache:
    """Persistent ticker/metric cache with fresh and stale-grace states."""

    def __init__(self, path, atomic_write, *, fresh_days, grace_days):
        self.path = path
        self.atomic_write = atomic_write
        self.fresh_days = float(fresh_days)
        self.grace_days = float(grace_days)
        self.data = None
        self.dirty = False
        self._lock = threading.RLock()

    def load(self):
        with self._lock:
            if self.data is None:
                try:
                    with open(self.path, 'r', encoding='utf-8') as fh:
                        payload = json.load(fh)
                except (FileNotFoundError, OSError, ValueError):
                    payload = {}
                self.data = payload if isinstance(payload, dict) else {}
            return self.data

    def get(self, ticker, metric, *, now=None):
        with self._lock:
            entry = self.load().get(str(ticker).upper().strip(), {})
            if not isinstance(entry, dict):
                return None
            metric_entry = entry.get(metric)
            if not isinstance(metric_entry, dict) or 'value' not in metric_entry:
                return None
            updated_at = metric_entry.get('updated_at')
            parsed = _parse_datetime(updated_at)
            if parsed is None:
                return None
            current = now or datetime.now(timezone.utc)
            age_days = max(0.0, (current - parsed).total_seconds() / 86400.0)
            if age_days > self.grace_days:
                return None
            return {
                'value': metric_entry.get('value'),
                'updated_at': updated_at,
                'source': metric_entry.get('source'),
                'age_days': round(age_days, 4),
                'status': 'fresh' if age_days <= self.fresh_days else 'stale',
            }

    def put(self, ticker, metric, value, *, source, updated_at=None):
        safe_value = _json_value(value)
        if safe_value is None:
            return
        key = str(ticker).upper().strip()
        if not key:
            return
        with self._lock:
            data = self.load()
            entry = dict(data.get(key, {})) if isinstance(data.get(key), dict) else {}
            new_entry = {
                'value': safe_value,
                'updated_at': updated_at or utc_now_iso(),
                'source': source,
            }
            if entry.get(metric) != new_entry:
                entry[metric] = new_entry
                data[key] = entry
                self.dirty = True

    def save(self):
        with self._lock:
            if not self.dirty:
                return
            self.atomic_write(self.path, dict(sorted(self.load().items())))
            self.dirty = False

    def clear_memory(self):
        with self._lock:
            self.data = None
            self.dirty = False


# Imported lazily in _json_value to avoid making pandas a requirement for users
# of the cache class that only store native JSON values.
try:
    import pandas as pd
except ImportError:  # pragma: no cover
    pd = None
