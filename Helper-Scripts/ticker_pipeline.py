"""Orchestration layer for the ticker metrics agent.

Source extraction, calculations, persistence, and workbook formatting stay in
their focused modules; this module coordinates their existing public helpers.
The module argument keeps the legacy script entrypoint usable without importing
another copy of the generator module.
"""

import os
from contextlib import nullcontext
from datetime import datetime

import pandas as pd

from workbook_validation import assert_workbook_contract


ANALYST_QUALITY_METRICS = {
    'Consensus Analyst Rating',
    'Analyst Upgrades (Last 30 Days)',
    'Analyst Upgrades (Last 7 Calendar Days)',
    'Analyst Downgrades (Last 30 Days)',
    'Analyst Downgrades (Last 7 Calendar Days)',
}


def _email_attachments(transposed_output_path):
    """Return the one workbook permitted in the notification email."""
    if not transposed_output_path:
        raise RuntimeError('Email requires the transposed workbook attachment.')
    return [transposed_output_path]


def collect_delivery_quality_warnings(completeness_report, metric_quality_report):
    """Collect source-quality warnings without blocking workbook or email delivery."""
    warnings = []
    if (completeness_report or {}).get('status') != 'complete':
        warnings.append(
            f"ticker completeness is {(completeness_report or {}).get('status', 'unknown')}"
        )

    for cell in (metric_quality_report or {}).get('cells', []):
        if cell.get('sheet') != 'Individual Equities':
            continue
        if cell.get('metric') not in ANALYST_QUALITY_METRICS:
            continue
        if cell.get('value_status') in {'missing', 'stale', 'unknown'}:
            warnings.append(
                f"{cell.get('ticker')} / {cell.get('metric')}: "
                f"value_status={cell.get('value_status')}"
            )
        elif cell.get('refresh_status') == 'source_failed':
            warnings.append(
                f"{cell.get('ticker')} / {cell.get('metric')}: source_failed"
            )
    return warnings


def _timed(g, timing, name, **metadata):
    if timing is None:
        return nullcontext()
    return timing.stage(name, **metadata)


def _write_workbook(g, result_equities, result_funds_summary, equity_comments, expected_sheets):
    os.makedirs(os.path.dirname(g.OUTPUT_PATH), exist_ok=True)
    output_root, output_ext = os.path.splitext(g.OUTPUT_PATH)
    temp_output_path = f'{output_root}.tmp{output_ext}'
    try:
        with pd.ExcelWriter(temp_output_path, engine='openpyxl') as writer:
            if result_equities is not None:
                result_equities.to_excel(writer, sheet_name='Individual Equities')
            if result_funds_summary is not None:
                result_funds_summary.to_excel(writer, sheet_name='Funds Summary')

            workbook = writer.book
            if result_equities is not None:
                g.format_excel(workbook, 'Individual Equities', equity_comments)
            if result_funds_summary is not None:
                g.format_excel(workbook, 'Funds Summary')

            actual_sheets = set(workbook.sheetnames)
            missing_sheets = [sheet for sheet in expected_sheets if sheet not in actual_sheets]
            if missing_sheets:
                raise RuntimeError(
                    f'Pre-write verification failed for {g.OUTPUT_PATH}; missing sheets: '
                    f'{", ".join(missing_sheets)}'
                )
            for sheet_name in expected_sheets:
                g.verify_sheet_layout(workbook[sheet_name], require_source_logic=True)

        os.replace(temp_output_path, g.OUTPUT_PATH)
        assert_workbook_contract(g.OUTPUT_PATH, 'regular')
    finally:
        if os.path.exists(temp_output_path):
            os.remove(temp_output_path)


def _merge_failed_tickers_from_previous(g, sheet_name, current, requested_tickers):
    """Carry forward failed ticker columns explicitly marked as stale."""
    status_by_ticker = getattr(g, 'TICKER_RUN_STATUS', {}).get(sheet_name, {})
    failed = [
        ticker for ticker in requested_tickers
        if status_by_ticker.get(str(ticker).upper().strip(), {}).get('status') == 'failed'
    ]
    if not failed:
        return current

    previous = g.load_existing_sheet_dataframe(sheet_name)
    if previous is None or previous.empty:
        return current

    if current is None or current.empty:
        current = previous.iloc[:, 0:0].copy()
        if g.SOURCE_LOGIC_COLUMN in previous.columns:
            current[g.SOURCE_LOGIC_COLUMN] = previous[g.SOURCE_LOGIC_COLUMN]

    for ticker in failed:
        ticker_key = str(ticker).upper().strip()
        previous_column = next(
            (column for column in previous.columns if str(column).upper().strip() == ticker_key),
            None,
        )
        if previous_column is None:
            continue
        current[ticker_key] = previous[previous_column]
        g.record_ticker_run_status(sheet_name, ticker_key, 'stale_fallback')
        print(f'[WARNING] Carrying forward stale {sheet_name} data for {ticker_key}.')

    return current


def run_pipeline(g):
    """Run the ticker pipeline using the generator module as its service API."""
    timing = getattr(g, 'RUN_TIMING', None)
    g.reset_ticker_run_status()
    g.reset_metric_provenance()

    with _timed(g, timing, 'load_inputs'):
        equity_tickers = g.load_tickers_from_file(g.EQUITY_INPUT_PATH)
        etf_tickers = g.load_tickers_from_file(g.FUNDS_INPUT_PATH)
        mutual_fund_tickers = []
        classification_cache = g.load_classification_cache()
        geography_map = classification_cache.get('geography_map', {})

    with _timed(g, timing, 'extract_equities', tickers=len(equity_tickers)):
        result_equities, equity_comments = g.build_equities_sheet(equity_tickers)
        result_equities = _merge_failed_tickers_from_previous(
            g, 'Individual Equities', result_equities, equity_tickers
        )
        g._clear_equity_phase_caches()

    with _timed(g, timing, 'extract_funds', tickers=len(etf_tickers) + len(mutual_fund_tickers)):
        result_funds_summary = g.build_funds_summary_sheet(
            etf_tickers,
            mutual_fund_tickers,
            geography_map,
        )
        result_funds_summary = _merge_failed_tickers_from_previous(
            g, 'Funds Summary', result_funds_summary, etf_tickers + mutual_fund_tickers
        )
        g._clear_fund_phase_caches()

    with _timed(g, timing, 'derive_reports'):
        unresolved_fund_sources = g.collect_unresolved_fund_sources(result_funds_summary)
        metric_fill_stats = g.collect_metric_fill_stats({
            'Individual Equities': result_equities,
            'Funds Summary': result_funds_summary,
        })
        completeness_report = g.collect_completeness_report(
            {
                'Individual Equities': equity_tickers,
                'Funds Summary': etf_tickers + mutual_fund_tickers,
            },
            {
                'Individual Equities': result_equities,
                'Funds Summary': result_funds_summary,
            },
        )
        metric_quality_report = g.collect_metric_quality_report(
            {
                'Individual Equities': equity_tickers,
                'Funds Summary': etf_tickers + mutual_fund_tickers,
            },
            {
                'Individual Equities': result_equities,
                'Funds Summary': result_funds_summary,
            },
        )
        # Phase 1 deliberately persists quality data outside the workbooks and
        # before workbook publication. A report failure therefore cannot leave
        # a workbook that lacks its corresponding quality evidence.
        g.save_metric_quality_report(metric_quality_report)

        expected_sheets = []
        if equity_tickers:
            if result_equities is None:
                raise RuntimeError(
                    'Individual equities tickers exist but Individual Equities sheet '
                    'could not be generated.'
                )
            expected_sheets.append('Individual Equities')
        elif result_equities is not None:
            expected_sheets.append('Individual Equities')

        if etf_tickers or mutual_fund_tickers:
            if result_funds_summary is None:
                raise RuntimeError(
                    'ETF or mutual fund tickers exist but Funds Summary sheet is empty.'
                )
            expected_sheets.append('Funds Summary')
        elif result_funds_summary is not None:
            expected_sheets.append('Funds Summary')

    if not expected_sheets:
        print('[WARNING] No sheets were generated.')
        raise RuntimeError('No workbook sheets were generated.')

    with _timed(g, timing, 'write_workbook', sheets=len(expected_sheets)):
        _write_workbook(
            g,
            result_equities,
            result_funds_summary,
            equity_comments,
            expected_sheets,
        )
    print(f'Metrics have been successfully extracted and written to {g.OUTPUT_PATH}')

    transposed_output_path = None
    transpose_requested = g.get_bool_setting('GENERATE_TRANSPOSED_WORKBOOK', default=False)
    if transpose_requested:
        with _timed(g, timing, 'transpose_workbook'):
            try:
                date_suffix = datetime.now().strftime('%Y-%m-%d')
                transposed_filename = f'Key-Metrics-{date_suffix}.xlsx'
                transposed_output_path = os.path.join(
                    os.path.dirname(g.OUTPUT_PATH),
                    transposed_filename,
                )
                g.transpose_workbook(g.OUTPUT_PATH, transposed_output_path)
                if not os.path.isfile(transposed_output_path):
                    raise RuntimeError(
                        f'Transpose completed without creating {transposed_output_path}'
                    )
                assert_workbook_contract(transposed_output_path, 'transposed')
            except Exception as exc:
                print(f'[ERROR] Required transposed workbook generation failed: {exc}')
                raise RuntimeError('Required transposed workbook was not generated') from exc

    with _timed(g, timing, 'csv_and_reports'):
        csv_sheets = []
        if result_equities is not None:
            csv_sheets.append(('Individual Equities', result_equities))
        if result_funds_summary is not None:
            csv_sheets.append(('Funds Summary', result_funds_summary))
        for sheet_name, sheet_df in csv_sheets:
            try:
                g._write_sheet_csv(sheet_df, sheet_name)
            except Exception as exc:
                print(f'[WARNING] CSV export failed for sheet {sheet_name!r}: {exc}')

        g.print_unresolved_fund_sources_report(unresolved_fund_sources)
        g.save_unresolved_fund_sources_report(unresolved_fund_sources)
        g.print_metric_fill_stats_report(metric_fill_stats)
        g.save_metric_fill_stats_report(metric_fill_stats)
        g.print_metric_quality_report(metric_quality_report)
        g.print_completeness_report(completeness_report)
        g.save_completeness_report(completeness_report)

    delivery_quality_warnings = collect_delivery_quality_warnings(
        completeness_report,
        metric_quality_report,
    )
    g.save_delivery_quality_warnings(delivery_quality_warnings)
    for warning in delivery_quality_warnings:
        print(f'[WARNING] Delivery quality: {warning}')

    with _timed(g, timing, 'email'):
        try:
            attachments = _email_attachments(transposed_output_path)
            email_result = g.send_email(attachments)
        except Exception as exc:
            print(f'[ERROR] Email notification failed: {exc}')
            raise

    with _timed(g, timing, 'persist_caches'):
        g.save_fund_evergreen_cache()
        g.save_fund_home_page_cache()
        g.save_fund_issuer_document_cache()
        g.save_fund_source_snapshots()
        g.save_official_source_snapshots()
        g.save_fred_series_cache()
        g.save_yahoo_history_cache()
        g.CONSTITUENT_METRIC_CACHE.save()
        g.save_source_call_stats()
        g.SOURCE_HEALTH.save()
        g.save_source_skip_list()
        g.atomic_write_text(g.CACHE_FILE, '')

    artifacts = [g.OUTPUT_PATH]
    if transposed_output_path:
        artifacts.insert(0, transposed_output_path)
    return {
        'input_paths': [g.EQUITY_INPUT_PATH, g.FUNDS_INPUT_PATH],
        'artifacts': artifacts,
        'report_paths': [
            g.SOURCE_CALL_STATS_PATH,
            g.SOURCE_HEALTH_PATH,
            g.SOURCE_TIMING_PATH,
            g.COMPLETENESS_STATS_PATH,
            g.METRIC_FILL_STATS_PATH,
            g.METRIC_QUALITY_REPORT_PATH,
            g.METRIC_QUALITY_CSV_PATH,
            g.DELIVERY_QUALITY_WARNINGS_PATH,
            g.UNRESOLVED_FUND_SOURCES_PATH,
        ],
        'completeness': completeness_report,
        'delivery_quality_warnings': delivery_quality_warnings,
        'source_health': g.SOURCE_HEALTH.snapshot(),
        'email': email_result,
    }
