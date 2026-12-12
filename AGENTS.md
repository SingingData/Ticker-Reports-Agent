# AGENTS.md - agent-key-ticker-metrics

This agent is scoped to generating `Key_Financial_Metrics.xlsx`.

## Scope

- Run only the key ticker metrics workbook generator.
- Do not run or recreate the full portfolio analysis notebook here.
- Do not generate equity, ETF, portfolio narrative, ratings-change, or SEC filing reports here.
- Email delivery is mandatory for every successful run. Do not set `DISABLE_EMAIL=1` or otherwise suppress the notification unless Patty explicitly requests no email for that specific run; approval for this agent's email delivery is permanent.
- Do not add cron scheduling or external posting without explicit approval.

## Inputs

The ticker universe is `Cache_Storage/Evergreen_Data_Cache/classification_cache.json`.

Fund evergreen/source caches live in `Cache_Storage/Evergreen_Data_Cache/` and can be refreshed from
`../agent-portfolio-analysis` with `helper-scripts/sync_from_portfolio_agent.py`.

## Outputs

Primary output:

- `Outputs/Key_Financial_Metrics-YYYY-MM-DD.xlsx`

Run diagnostics:

- `Cache_Storage/Evergreen_Data_Cache/last_source_call_stats.json`
- `Cache_Storage/Evergreen_Data_Cache/last_unresolved_fund_sources.json`
- `Cache_Storage/Evergreen_Data_Cache/last_metric_fill_stats.json`

