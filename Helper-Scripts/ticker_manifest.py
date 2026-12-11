"""Build, validate, and atomically publish one operational run manifest."""

import hashlib
import importlib.metadata
import os
import platform
import subprocess
from datetime import datetime, timezone

from ticker_storage import atomic_write_json


DIRECT_DEPENDENCIES = ('pandas', 'requests', 'beautifulsoup4', 'openpyxl', 'lxml')


def _sha256(path):
    digest = hashlib.sha256()
    with open(path, 'rb') as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b''):
            digest.update(chunk)
    return digest.hexdigest()


def describe_file(path, repo_dir):
    absolute = os.path.abspath(path)
    exists = os.path.isfile(absolute)
    return {
        'path': os.path.relpath(absolute, repo_dir),
        'exists': exists,
        'bytes': os.path.getsize(absolute) if exists else None,
        'sha256': _sha256(absolute) if exists else None,
    }


def dependency_versions():
    versions = {}
    for distribution in DIRECT_DEPENDENCIES:
        try:
            versions[distribution] = importlib.metadata.version(distribution)
        except importlib.metadata.PackageNotFoundError:
            versions[distribution] = None
    return versions


def git_state(repo_dir):
    def run(*args):
        result = subprocess.run(
            ['git', *args],
            cwd=repo_dir,
            capture_output=True,
            check=False,
            text=True,
            timeout=10,
        )
        return result.stdout.strip() if result.returncode == 0 else None

    status = run('status', '--porcelain')
    return {
        'commit': run('rev-parse', 'HEAD'),
        'branch': run('branch', '--show-current'),
        'dirty': bool(status) if status is not None else None,
    }


def build_run_manifest(
    repo_dir,
    run_id,
    status,
    *,
    timing_payload=None,
    pipeline_result=None,
    error=None,
):
    result = pipeline_result or {}
    artifacts = [describe_file(path, repo_dir) for path in result.get('artifacts', [])]
    inputs = [describe_file(path, repo_dir) for path in result.get('input_paths', [])]
    reports = [describe_file(path, repo_dir) for path in result.get('report_paths', [])]
    timing = timing_payload or {}
    return {
        'schema_version': 1,
        'run_id': str(run_id),
        'status': str(status),
        'started_at': timing.get('started_at'),
        'ended_at': timing.get('ended_at') or datetime.now(timezone.utc).isoformat(),
        'duration_seconds': timing.get('duration_seconds'),
        'code': git_state(repo_dir),
        'runtime': {
            'python': platform.python_version(),
            'dependencies': dependency_versions(),
        },
        'inputs': inputs,
        'artifacts': artifacts,
        'reports': reports,
        'completeness': result.get('completeness'),
        'delivery_quality_warnings': result.get('delivery_quality_warnings', []),
        'source_health': result.get('source_health'),
        'email': result.get('email', {'status': 'not_reached'}),
        'timing_path': os.path.relpath(
            timing.get('timing_path', os.path.join(repo_dir, 'Cache_Storage', 'Evergreen_Data_Cache', 'last_run_timing.json')),
            repo_dir,
        ),
        'error': error,
    }


def validate_run_manifest(payload):
    required = ('schema_version', 'run_id', 'status', 'ended_at', 'code', 'runtime')
    missing = [key for key in required if payload.get(key) in (None, '')]
    if missing:
        raise ValueError(f'Run manifest missing required fields: {", ".join(missing)}')
    if payload.get('status') == 'success':
        artifacts = payload.get('artifacts') or []
        if not artifacts:
            raise ValueError('Successful run manifest has no output artifacts.')
        invalid = [item.get('path') for item in artifacts if not item.get('exists') or not item.get('sha256')]
        if invalid:
            raise ValueError(f'Successful run manifest has invalid artifacts: {", ".join(invalid)}')
        completeness = payload.get('completeness') or {}
        sheets = completeness.get('sheets') or {}
        if not sheets or any(not sheet.get('complete') for sheet in sheets.values()):
            raise ValueError('Successful run manifest requires complete ticker coverage.')
        if (payload.get('email') or {}).get('status') not in {'sent', 'disabled'}:
            raise ValueError('Successful run manifest requires a terminal email status.')
    return payload


def write_run_manifest(repo_dir, payload):
    latest_path = os.path.join(
        repo_dir,
        'Cache_Storage',
        'Evergreen_Data_Cache',
        'last_run_manifest.json',
    )
    history_path = os.path.join(repo_dir, 'logs', 'run-manifests', f'{payload["run_id"]}.json')
    atomic_write_json(latest_path, payload)
    atomic_write_json(history_path, payload)
    return latest_path, history_path
