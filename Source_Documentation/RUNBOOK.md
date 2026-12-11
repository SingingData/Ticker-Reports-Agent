# Ticker Metrics Agent Runbook

## Run

From the repository root, run `./run.sh`. The runner prevents overlapping runs, compiles modules, runs tests, generates and validates workbooks, sends or explicitly disables email according to settings, persists caches, and writes a run manifest.

Do not edit `.env` through automation. Operator inputs and preferences remain in `Inputs/` and `Settings/` and are intentionally not committed.

## Success Evidence

- `Cache_Storage/Evergreen_Data_Cache/last_run_manifest.json` is the authoritative summary.
- Success requires complete ticker coverage, valid workbook SHA-256 hashes, and email status `sent` or `disabled`.
- `last_completeness_report.json` covers requested tickers; `last_metric_quality_report.json` covers individual cells.
- `last_source_timing.json` and `last_run_timing.json` explain runtime and source bottlenecks.
- Historical manifests are retained under `logs/run-manifests/`.

## Source Cooldowns

`source_health.json` persists health across runs. Active cooldowns use cache or approved fallbacks without a live request. Once a cooldown expires, the next request bypasses fresh cache for one live probe; success resets health, while failure starts a new cooldown.

## Failure Recovery

1. Read the runner error and `last_run_manifest.json`.
2. Check completeness, metric quality, source health, and source timing reports.
3. Correct the narrow failure; do not delete caches broadly.
4. Rerun `./run.sh`; its lock prevents overlap and stale locks are recovered.
5. Confirm workbook contracts, manifest hashes, email status, and absence of `.tmp` artifacts.

Generated workbooks, reports, caches, manifests, and logs are runtime artifacts covered by `.gitignore`; source code and this runbook remain versioned.
