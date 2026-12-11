#!/bin/bash
# run.sh - Generate Key_Financial_Metrics.xlsx only.

set -u

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
LOG="/tmp/key-ticker-metrics-run.log"
START=$(date +%s)
RUN_ID="$(date '+%Y%m%dT%H%M%S')-$$"
export TICKER_RUN_ID="$RUN_ID"
LOCK_DIR="${TMPDIR:-/tmp}/agent-key-ticker-metrics.lock"

acquire_run_lock() {
    if mkdir "$LOCK_DIR" 2>/dev/null; then
        printf '%s\n' "$$" > "$LOCK_DIR/pid"
        return 0
    fi

    existing_pid=""
    if [ -r "$LOCK_DIR/pid" ]; then
        existing_pid="$(cat "$LOCK_DIR/pid" 2>/dev/null || true)"
    fi
    if [ -n "$existing_pid" ] && kill -0 "$existing_pid" 2>/dev/null; then
        echo "ERROR: another ticker-agent run is active (PID $existing_pid)." >&2
        exit 75
    fi

    # The lock directory is under TMPDIR and only contains this agent's PID.
    # Recover a stale lock left by a terminated process.
    rm -rf "$LOCK_DIR"
    mkdir "$LOCK_DIR"
    printf '%s\n' "$$" > "$LOCK_DIR/pid"
}

release_run_lock() {
    if [ -r "$LOCK_DIR/pid" ] && [ "$(cat "$LOCK_DIR/pid" 2>/dev/null || true)" = "$$" ]; then
        rm -rf "$LOCK_DIR"
    fi
}

acquire_run_lock
trap release_run_lock EXIT INT TERM

_FASTAI_ENV_CANDIDATES=(
    "/opt/homebrew/Caskroom/miniforge/base/envs/fastai"
    "$HOME/miniconda3/envs/fastai"
    "$HOME/anaconda3/envs/fastai"
)

_find_fastai_bin() {
    local bin_name="$1"
    local env_root
    for env_root in "${_FASTAI_ENV_CANDIDATES[@]}"; do
        if [ -x "$env_root/bin/$bin_name" ]; then
            printf '%s\n' "$env_root/bin/$bin_name"
            return 0
        fi
    done
    return 1
}

DEFAULT_FASTAI_PYTHON="$(_find_fastai_bin python || true)"

if [ -n "${PYTHON_BIN:-}" ]; then
    PYTHON="$PYTHON_BIN"
elif [ -n "$DEFAULT_FASTAI_PYTHON" ]; then
    PYTHON="$DEFAULT_FASTAI_PYTHON"
elif command -v python3 >/dev/null 2>&1; then
    PYTHON="$(command -v python3)"
elif command -v python >/dev/null 2>&1; then
    PYTHON="$(command -v python)"
else
    echo "ERROR: Python not found. Set PYTHON_BIN or install Python 3.11+." >&2
    exit 127
fi

echo "[$(date '+%Y-%m-%d %H:%M:%S')] Starting agent-key-ticker-metrics..." | tee "$LOG"
echo "[$(date '+%Y-%m-%d %H:%M:%S')] Using Python: $PYTHON" | tee -a "$LOG"
echo "[$(date '+%Y-%m-%d %H:%M:%S')] Run ID: $RUN_ID" | tee -a "$LOG"

PHASE_START=$SECONDS
"$PYTHON" -m py_compile \
    "$SCRIPT_DIR/Helper-Scripts/settings_loader.py" \
    "$SCRIPT_DIR/Helper-Scripts/email_notification.py" \
    "$SCRIPT_DIR/Helper-Scripts/generate_key_financial_metrics.py" \
    "$SCRIPT_DIR/Helper-Scripts/transpose_workbook.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_http.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_cache.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_calculations.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_manifest.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_pipeline.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_sources.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_storage.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_values.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_timing.py" \
    "$SCRIPT_DIR/Helper-Scripts/ticker_workbook.py" \
    "$SCRIPT_DIR/Helper-Scripts/workbook_validation.py" >> "$LOG" 2>&1
COMPILE_EXIT=$?
if [ $COMPILE_EXIT -ne 0 ]; then
    echo "ERROR: syntax check failed; see $LOG" | tee -a "$LOG"
    exit $COMPILE_EXIT
fi
echo "[TIMING] runner.compile: $((SECONDS - PHASE_START))s" | tee -a "$LOG"

PHASE_START=$SECONDS
PYTHONPATH="$SCRIPT_DIR/Helper-Scripts" "$PYTHON" -m unittest discover \
    -s "$SCRIPT_DIR/tests" -p 'test_*.py' >> "$LOG" 2>&1
TEST_EXIT=$?
if [ $TEST_EXIT -ne 0 ]; then
    echo "ERROR: unit tests failed; see $LOG" | tee -a "$LOG"
    exit $TEST_EXIT
fi
echo "[TIMING] runner.unit_tests: $((SECONDS - PHASE_START))s" | tee -a "$LOG"

PHASE_START=$SECONDS
if command -v ruff >/dev/null 2>&1; then
    ruff check "$SCRIPT_DIR/Helper-Scripts" "$SCRIPT_DIR/tests" >> "$LOG" 2>&1
    RUFF_EXIT=$?
    if [ $RUFF_EXIT -ne 0 ]; then
        echo "ERROR: ruff check failed; see $LOG" | tee -a "$LOG"
        exit $RUFF_EXIT
    fi
else
    echo "WARNING: ruff is not installed; lint check skipped." | tee -a "$LOG"
fi
echo "[TIMING] runner.ruff: $((SECONDS - PHASE_START))s" | tee -a "$LOG"

PHASE_START=$SECONDS
if command -v mypy >/dev/null 2>&1; then
    mypy --ignore-missing-imports "$SCRIPT_DIR/Helper-Scripts" >> "$LOG" 2>&1
    MYPY_EXIT=$?
    if [ $MYPY_EXIT -ne 0 ]; then
        echo "ERROR: mypy check failed; see $LOG" | tee -a "$LOG"
        exit $MYPY_EXIT
    fi
else
    echo "WARNING: mypy is not installed; type check skipped." | tee -a "$LOG"
fi
echo "[TIMING] runner.mypy: $((SECONDS - PHASE_START))s" | tee -a "$LOG"

PHASE_START=$SECONDS
PYTHONUNBUFFERED=1 "$PYTHON" "$SCRIPT_DIR/Helper-Scripts/generate_key_financial_metrics.py" >> "$LOG" 2>&1
EXIT_CODE=$?
echo "[TIMING] runner.generation: $((SECONDS - PHASE_START))s" | tee -a "$LOG"

END=$(date +%s)
ELAPSED=$(( END - START ))
MINS=$(( ELAPSED / 60 ))
SECS=$(( ELAPSED % 60 ))

if [ $EXIT_CODE -ne 0 ]; then
    echo "ERROR: key ticker metrics generation failed after ${MINS}m ${SECS}s; see $LOG" | tee -a "$LOG"
    exit $EXIT_CODE
fi

WORKBOOK="$SCRIPT_DIR/Outputs/Workbooks/Ticker-Metrics-$(date +%Y-%m-%d).xlsx"
EMAIL_WORKBOOK="$SCRIPT_DIR/Outputs/Workbooks/Key-Metrics-$(date +%Y-%m-%d).xlsx"
SOURCE_STATS="$SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/last_source_call_stats.json"
SOURCE_TIMING="$SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/last_source_timing.json"
COMPLETENESS="$SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/last_completeness_report.json"
FILL_STATS="$SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/last_metric_fill_stats.json"
QUALITY_REPORT="$SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/last_metric_quality_report.json"
QUALITY_CSV="$SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/last_metric_quality.csv"
DELIVERY_WARNINGS="$SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/last_delivery_quality_warnings.json"
RUN_MANIFEST="$SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/last_run_manifest.json"
UNRESOLVED="$SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/last_unresolved_fund_sources.json"

echo "[$(date '+%Y-%m-%d %H:%M:%S')] Completed successfully in ${MINS}m ${SECS}s." | tee -a "$LOG"
echo "Workbook: $WORKBOOK" | tee -a "$LOG"
echo "Email workbook: $EMAIL_WORKBOOK" | tee -a "$LOG"
echo "Source stats: $SOURCE_STATS" | tee -a "$LOG"
echo "Source health: $SCRIPT_DIR/Cache_Storage/Evergreen_Data_Cache/source_health.json" | tee -a "$LOG"
echo "Source timing: $SOURCE_TIMING" | tee -a "$LOG"
echo "Completeness: $COMPLETENESS" | tee -a "$LOG"
echo "Metric fill stats: $FILL_STATS" | tee -a "$LOG"
echo "Metric quality report: $QUALITY_REPORT" | tee -a "$LOG"
echo "Metric quality CSV: $QUALITY_CSV" | tee -a "$LOG"
echo "Delivery quality warnings: $DELIVERY_WARNINGS" | tee -a "$LOG"
echo "Run manifest: $RUN_MANIFEST" | tee -a "$LOG"
echo "Unresolved fund sources: $UNRESOLVED" | tee -a "$LOG"
echo "Timing log: $SCRIPT_DIR/logs/agent-run-timing.jsonl" | tee -a "$LOG"
