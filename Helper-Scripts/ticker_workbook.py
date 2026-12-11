"""Workbook formatting adapter kept separate from extraction logic."""

import math

from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def format_workbook_sheet(
    workbook,
    sheet_name,
    cell_comments=None,
    *,
    source_logic_column,
    source_logic_col_width,
    conditional_rules,
    percent_metrics,
    two_decimal_percent_metrics,
    currency_metrics,
    currency_whole_metrics,
    whole_number_metrics,
    one_decimal_number_metrics,
    whole_number_percent_metrics,
):
    """Apply the established workbook presentation without extraction imports."""
    def is_percent_formatted(cell):
        return isinstance(cell.number_format, str) and '%' in cell.number_format

    def estimate_wrapped_lines(value, width_chars):
        if value in (None, '') or width_chars <= 0:
            return 1
        text = str(value)
        line_count = 0
        for raw_line in text.splitlines() or ['']:
            line = raw_line or ''
            line_count += max(1, math.ceil(len(line) / width_chars))
        return max(1, line_count)

    worksheet = workbook[sheet_name]
    max_len = max((len(str(cell.value)) for cell in worksheet['A'] if cell.value), default=10)
    metric_label_width = max_len
    if sheet_name == 'Funds Summary':
        metric_label_width = max(10, math.ceil(max_len * 0.9 + 1))
    worksheet.column_dimensions['A'].width = metric_label_width

    source_logic_col = None
    for col_idx in range(1, worksheet.max_column + 1):
        if worksheet.cell(1, col_idx).value == source_logic_column:
            source_logic_col = col_idx
            worksheet.column_dimensions[get_column_letter(col_idx)].width = source_logic_col_width
            break

    ticker_col_width = 12.6
    first_data_col = 2
    last_data_col = worksheet.max_column - 1 if source_logic_col else worksheet.max_column
    for col_idx in range(first_data_col, last_data_col + 1):
        worksheet.column_dimensions[get_column_letter(col_idx)].width = ticker_col_width

    worksheet.sheet_view.zoomScale = 100
    worksheet.sheet_view.zoomScaleNormal = 100
    worksheet.freeze_panes = 'B2'

    row_metric_map = {}
    for row in worksheet.iter_rows(min_row=2, min_col=1, max_col=1):
        for cell in row:
            if cell.value:
                row_metric_map[cell.row] = str(cell.value)

    if cell_comments:
        header_map = {
            str(worksheet.cell(1, col_idx).value): col_idx
            for col_idx in range(2, worksheet.max_column + 1)
            if worksheet.cell(1, col_idx).value not in (None, source_logic_column)
        }
        metric_row_map = {metric_name: row_num for row_num, metric_name in row_metric_map.items()}
        for (metric_name, ticker), comment_text in cell_comments.items():
            row_num = metric_row_map.get(metric_name)
            col_idx = header_map.get(ticker)
            if row_num and col_idx:
                worksheet.cell(row_num, col_idx).comment = Comment(comment_text, 'Codeful')

    sector_like_rows = []
    benchmark_row = None
    for row_num, metric_name in row_metric_map.items():
        if metric_name in ('Sector / Industry', 'Category', 'Segment', 'Sector Concentration', 'Geographic Exposure'):
            sector_like_rows.append(row_num)
        if metric_name == 'Primary Benchmark':
            benchmark_row = row_num

    for sector_row in sector_like_rows:
        max_lines = 1
        metric_name = row_metric_map.get(sector_row, '')
        for cell in worksheet[sector_row]:
            if cell.column == 1:
                cell.alignment = Alignment(horizontal='left', wrap_text=True, vertical='top')
            elif source_logic_col and cell.column == source_logic_col:
                cell.alignment = Alignment(horizontal='left', wrap_text=False, vertical='top')
            else:
                cell.alignment = Alignment(horizontal='center', wrap_text=True, vertical='top')
            if cell.value and first_data_col <= cell.column <= last_data_col:
                max_lines = max(max_lines, estimate_wrapped_lines(cell.value, ticker_col_width))
        min_height = 15 if metric_name in ('Category', 'Segment') else 30
        worksheet.row_dimensions[sector_row].height = max(min_height, max_lines * 15)

    if benchmark_row:
        max_content_len = 0
        benchmark_max_chars = 40
        for cell in worksheet[benchmark_row]:
            if cell.column == 1:
                cell.alignment = Alignment(horizontal='left', wrap_text=True, vertical='top')
            elif source_logic_col and cell.column == source_logic_col:
                cell.alignment = Alignment(horizontal='left', wrap_text=False, vertical='top')
            else:
                cell.alignment = Alignment(horizontal='center', wrap_text=True, vertical='top')
            if cell.value and first_data_col <= cell.column <= last_data_col:
                original_value = str(cell.value)
                if len(original_value) > benchmark_max_chars:
                    cell.value = original_value[:benchmark_max_chars]
                max_content_len = max(max_content_len, len(str(cell.value)))
        lines_needed = max(1, (max_content_len // int(ticker_col_width)) + 1)
        worksheet.row_dimensions[benchmark_row].height = max(15, lines_needed * 15)

    for row_num, metric_name in row_metric_map.items():
        if metric_name not in conditional_rules or last_data_col < first_data_col:
            continue
        end_col_letter = get_column_letter(last_data_col)
        worksheet.conditional_formatting.add(
            f'{get_column_letter(first_data_col)}{row_num}:{end_col_letter}{row_num}',
            conditional_rules[metric_name],
        )

    for col in worksheet.iter_cols(min_row=1, max_row=1):
        for cell in col:
            cell.font = Font(bold=True, color='000000')
            cell.fill = PatternFill(start_color='D8BFD8', end_color='D8BFD8', fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='center')

    for row in range(2, worksheet.max_row + 1):
        metric_name = row_metric_map.get(row, '')
        is_percent = metric_name in percent_metrics
        is_two_decimal_percent = metric_name in two_decimal_percent_metrics
        is_currency = metric_name in currency_metrics
        is_currency_whole = metric_name in currency_whole_metrics
        is_whole_number = metric_name in whole_number_metrics
        is_one_decimal_number = metric_name in one_decimal_number_metrics
        is_whole_number_percent = metric_name in whole_number_percent_metrics

        for cell in worksheet[row]:
            if row % 2 == 0:
                cell.fill = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
            else:
                cell.fill = PatternFill(start_color='EBF1DE', end_color='EBF1DE', fill_type='solid')

            if cell.column == 1:
                cell.alignment = Alignment(horizontal='left', vertical='top')
            elif source_logic_col and cell.column == source_logic_col:
                cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=False)
            elif metric_name in ('Benchmark Ticker', 'Fund Name') and first_data_col <= cell.column <= last_data_col:
                cell.alignment = Alignment(horizontal='center', vertical='top')

            if is_currency and first_data_col <= cell.column <= last_data_col and isinstance(cell.value, (int, float)):
                cell.number_format = '$#,##0.00'
            elif is_currency_whole and first_data_col <= cell.column <= last_data_col and isinstance(cell.value, (int, float)):
                cell.value = round(cell.value)
                cell.number_format = '$#,##0'
            elif is_whole_number and first_data_col <= cell.column <= last_data_col and isinstance(cell.value, (int, float)):
                cell.value = round(cell.value)
                cell.number_format = '0'
            elif is_one_decimal_number and first_data_col <= cell.column <= last_data_col and isinstance(cell.value, (int, float)):
                cell.number_format = '0.0'
            elif is_whole_number_percent and first_data_col <= cell.column <= last_data_col and isinstance(cell.value, (int, float)):
                if not is_percent_formatted(cell):
                    cell.value = round(cell.value) / 100
                cell.number_format = '0%'
            elif is_percent and first_data_col <= cell.column <= last_data_col and isinstance(cell.value, (int, float)):
                if not is_percent_formatted(cell):
                    cell.value = cell.value / 100
                cell.number_format = '0%'
            elif is_two_decimal_percent and first_data_col <= cell.column <= last_data_col and isinstance(cell.value, (int, float)):
                if not is_percent_formatted(cell):
                    cell.value = cell.value / 100
                cell.number_format = '0.00%'
