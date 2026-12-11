# Ticker Metrics Agent

Ticker Metrics is a self-hosted tool for DIY investors to track and compare the key statistics of their individual equities and funds. You just provide a text list of equities and a text list of funds to track; the agent gathers current and cached data, calculates the comparison metrics, builds Excel workbooks, and sends the results to an email address of your choosing. Run it manually or schedule at the frequency you choose, and each run produces and emails the latest report.  It's designed to be easy to run by the agent of your choosing.

```mermaid
flowchart LR
    E[Plain text Equity ticker list] --> A[Ticker Metrics agent\ngather, calculate, compare]
    F[Plain text Fund ticker list] --> A
    A --> W[Excel workbook]
    A --> M[Email recipient\nlatest workbook]
```
**Funds Metrics:** Category,Net Expense Ratio (%),YTD Total Return (%),1-Year Total Return (%),2-Year Annualized Total Return (%),3-Year Annualized Total Return (%),5-Year Annualized Total Return (%),10-Year Annualized Total Return (%),Assets Under Management (USD Billions),Relative Return vs Benchmark (%),"Tracking Difference vs Benchmark (1-Year, %)",Primary Benchmark,Benchmark Ticker,Number of Holdings,Top 10 Holdings (% of Net Assets),Sharpe Ratio,Sortino Ratio,Max Drawdown (%),Portfolio-Weighted P/E Ratio (Trailing),Portfolio Return on Equity (%),"Average Daily Volume (30-Day, k's)","Bid-Ask Spread (30-Day, %)",Latest Price,52-Week High,52-Week Low,Distribution Frequency,Geographic Exposure,Sector Concentration,Inception Date,Fund Name,Segment

**Equities Metrics:** YTD Total Return (%),Trailing 1-Year Total Return (%),Last Calendar Year Total Return (%),Last 2 Calendar Years Annualized Total Return (%),Last 3 Calendar Years Annualized Total Return (%),Last 5 Calendar Years Annualized Total Return (%),Market Cap (USD Billions),"Revenue (TTM, USD Billions)",Revenue Growth (YoY %),Gross Margin (%),Operating Margin (%),Net Margin (%),EPS (Trailing),EPS (Forward),Price-to-Earnings (Trailing),Price-to-Earnings (Forward),PEG Ratio,Dividend Yield (%),Dividend Payout Ratio (%),Consensus Analyst Rating,Analyst Upgrades (Last 30 Days),Analyst Upgrades (Last 7 Calendar Days),Analyst Downgrades (Last 30 Days),Analyst Downgrades (Last 7 Calendar Days),Latest Stock Price,52-Week High,52-Week Low,Sector / Industry

**Screenshots of example output:** 

<table>
  <tr>
    <td><img src="fund-image.png" alt="Fund metrics example"></td>
    <td><img src="equity-image.png" alt="Equity metrics example"></td>
  </tr>
</table>

## How to use:
1. Clone the repository, install Python 3.11+ and the pinned packages with `pip install -r requirements.txt'
2. Then create or edit `Inputs/individual_equity_list.txt` and `Inputs/funds_list.txt` with one ticker symbol per line.
3. Set up a local, uncommitted `.env` with your email address and app password (See the format example in dotenv_example.txt.  Replace `GMAIL_ADDRESS` and `GMAIL_APP_PASSWORD`with your email server and addresses), the recipient(s) in `NOTIFICATION_EMAIL`, the same recipient(s) in `ALLOWED_EMAIL_RECIPIENTS`, and `DISABLE_EMAIL=0`; leave email disabled while configuring if you prefer.  Set up your SEC data account in order to pull SEC data and record user name and email in the .env file.
4. Run `./run.sh` once to test it.
5. Once it runs successfully then schedule that command with your harness or automation tool at the cadence you want.
6. Ask your harness to schedule a chronological job to run this agent regularly (monthly?) 
7. For your reference: The generated workbooks are written to `Outputs/Workbooks/` and the runbook in `Source_Documentation/RUNBOOK.md` explains how to check success and recover from a failed run

## How the agent works

When you run `./run.sh`, the ticker agent:

1. Selects the configured Python environment.
2. Compiles the Python modules.
3. Runs the unit tests and optional Ruff/mypy checks.
4. Loads equity and fund ticker lists.
5. Fetches current financial data via HTTP from Yahoo Finance, SEC, FRED/Treasury, Finviz, Stock Analysis, Barchart, CEFConnect, and other sources.
6. Applies retries, caching, fallbacks, source-health tracking, and cooldowns.
7. Calculates comparison and risk metrics.
8. Builds regular and transposed Excel `.xlsx` workbooks.
9. Validates workbook structure and data completeness.
10. Writes caches, reports, timing data, and a run manifest.
11. Optionally sends the workbook by Gmail SMTP.

It does **not** invoke an LLM or perform model inference.

## Engineering overview:
This agent does not invoke an LLM. Running `./run.sh` executes local Python code, makes HTTP requests to the configured financial-data sources, performs the calculations, writes the Excel workbooks, and optionally sends them through Gmail SMTP. If OpenClaw is used to launch the command, OpenClaw may use an LLM to interpret the request, but the ticker-metrics pipeline itself is Python plus web fetches and email delivery.

`run.sh` is the guarded entry point: it selects Python, compiles the modules, runs the tests, and invokes `generate_key_financial_metrics.main_run()`. `ticker_pipeline.run_pipeline()` orchestrates ticker loading, source retrieval, calculations, workbook creation, validation, caching, reporting, and delivery; `ticker_sources` and `ticker_http.get()` provide source adapters and bounded HTTP retries; `ticker_cache.PersistentMetricCache` and source snapshots reuse successful data; failure-aware source health and per-ticker cooldowns classify transient versus definitive failures and schedule re-probes; `ticker_calculations` derives comparison metrics; `ticker_workbook` and `transpose_workbook.transpose_workbook()` create the regular and transposed workbooks; `workbook_validation.assert_workbook_contract()` verifies their structure; and `email_notification.send_email()` delivers the attachments.

```mermaid
flowchart TD
    R[run.sh] --> G[generate_key_financial_metrics.main_run]
    G --> P[ticker_pipeline.run_pipeline]
    P --> I[load_tickers_from_file]
    P --> S[ticker_sources + ticker_http.get\nsource adapters, retries, fallbacks]
    S --> C[ticker_cache.PersistentMetricCache\nsource snapshots and cooldown state]
    P --> D[ticker_calculations\nderived metrics and quality checks]
    D --> X[ticker_workbook\nworkbook assembly]
    X --> T[transpose_workbook.transpose_workbook\noptional transposed workbook]
    X --> V[workbook_validation.assert_workbook_contract]
    T --> V
    V --> E[email_notification.send_email]
    V --> O[Outputs/Workbooks + reports + run manifest]
```
