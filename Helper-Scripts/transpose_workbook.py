"""Create a transposed version of the Ticker Metrics workbook with custom formatting.

- No color fills are carried over from the original.
- Basic table formatting + specific rules per sheet.
- Return-oriented columns use split positive/negative gradients.
- Designed to stay reasonably memory efficient.
"""
import os
from copy import copy
from openpyxl import load_workbook, Workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def _apply_basic_table_formatting(ws):
    """Apply light borders and a subtle header style to a worksheet."""
    thin_border = Border(
        left=Side(style='thin', color='D0D0D0'),
        right=Side(style='thin', color='D0D0D0'),
        top=Side(style='thin', color='D0D0D0'),
        bottom=Side(style='thin', color='D0D0D0'),
    )

    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')

    # Header row (row 1 after transpose)
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = thin_border

    # Apply borders and light styling to data area
    for row in range(2, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            cell.border = thin_border
            if col == 1:
                cell.alignment = Alignment(horizontal='left', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='center', vertical='center')


def _make_bold_row_1_and_column_a(ws):
    """Bold row 1 (headers) and all of column A."""
    bold_font = Font(bold=True)

    # Bold entire row 1
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col)
        if cell.font:
            cell.font = Font(bold=True, color=cell.font.color, size=cell.font.size)
        else:
            cell.font = bold_font

    # Bold entire column A
    for row in range(1, ws.max_row + 1):
        cell = ws.cell(row=row, column=1)
        if cell.font:
            cell.font = Font(bold=True, color=cell.font.color, size=cell.font.size)
        else:
            cell.font = bold_font


def _left_align_column_a(ws):
    """Left-align all values in column A."""
    for row in range(1, ws.max_row + 1):
        cell = ws.cell(row=row, column=1)
        cell.alignment = Alignment(horizontal='left', vertical='center')

def _set_row1_font_size(ws, size=9):
    """Set font size for all cells in row 1 (header row)."""
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col)
        if cell.font:
            cell.font = Font(bold=True, size=size, color=cell.font.color)
        else:
            cell.font = Font(bold=True, size=size)


def _set_row_font_size(ws, row, size):
    """Change one row's font size while preserving the remaining font style."""
    if row < 1 or row > ws.max_row:
        return
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=row, column=col)
        updated_font = copy(cell.font)
        updated_font.sz = size
        cell.font = updated_font

def _reorder_columns(ws, new_order):
    """
    Reorder columns according to new_order list of original column indices.
    Example: [1, 3, 2, 4] moves original col 3 before original col 2.
    """
    # Snapshot complete cell state, not just values.  Reordering values while
    # leaving styles in place causes metrics to inherit another metric's format.
    data = []
    for row in range(1, ws.max_row + 1):
        row_data = []
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            row_data.append((
                cell.value,
                copy(cell._style),
                copy(cell.comment),
                copy(cell.hyperlink),
            ))
        data.append(row_data)

    # Write the reordered values and their complete styles back in one pass.
    for row_idx, row_data in enumerate(data, start=1):
        for new_col_idx, old_col_idx in enumerate(new_order, start=1):
            cell = ws.cell(row=row_idx, column=new_col_idx)
            value, style, comment, hyperlink = row_data[old_col_idx - 1]
            cell.value = value
            cell._style = copy(style)
            cell.comment = copy(comment)
            cell._hyperlink = copy(hyperlink)

def _remove_columns_by_headers(ws, headers_to_remove):
    """Remove transposed metric columns while preserving the remaining layout."""
    headers_to_remove = set(headers_to_remove)
    columns = [
        col for col in range(1, ws.max_column + 1)
        if ws.cell(row=1, column=col).value in headers_to_remove
    ]
    for col in reversed(columns):
        ws.delete_cols(col, 1)


def _sort_by_header_desc(ws, header_name):
    """Sort data rows (excluding header) by a specific header column, descending."""
    # Find the column index for the header
    header_col = None
    for col in range(1, ws.max_column + 1):
        if ws.cell(row=1, column=col).value and header_name.lower() in str(ws.cell(row=1, column=col).value).lower():
            header_col = col
            break
    if header_col is None:
        print(f"[Transpose]   Could not find header '{header_name}' for sorting.")
        return

    # Collect complete data rows with their sort key.  Sorting row snapshots in
    # memory avoids insert/delete mutations and preserves styles and alignment.
    data = []
    for row in range(2, ws.max_row + 1):
        val = ws.cell(row=row, column=header_col).value
        numeric_val = _parse_numeric_value(val)
        row_data = []
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            row_data.append((
                cell.value,
                copy(cell._style),
                copy(cell.comment),
                copy(cell.hyperlink),
            ))
        data.append((row_data, numeric_val))

    # Sort descending, keeping missing values at the bottom.
    data.sort(
        key=lambda item: item[1] if item[1] is not None else float('-inf'),
        reverse=True,
    )

    for new_row_idx, (row_data, _) in enumerate(data, start=2):
        for col_idx, (value, style, comment, hyperlink) in enumerate(row_data, start=1):
            cell = ws.cell(row=new_row_idx, column=col_idx)
            cell.value = value
            cell._style = copy(style)
            cell.comment = copy(comment)
            cell._hyperlink = copy(hyperlink)


def _center_columns(ws, start_col, end_col):
    """Center align a range of columns."""
    for col in range(start_col, end_col + 1):
        for row in range(2, ws.max_row + 1):  # skip header
            cell = ws.cell(row=row, column=col)
            cell.alignment = Alignment(
                horizontal='center',
                vertical=cell.alignment.vertical or 'center',
                wrap_text=cell.alignment.wrap_text,
                text_rotation=cell.alignment.text_rotation,
                shrink_to_fit=cell.alignment.shrink_to_fit,
                indent=cell.alignment.indent,
            )


def _metric_number_format(header):
    """Return the canonical number format implied by a metric header."""
    if not header:
        return 'General'

    metric = str(header).strip()
    if metric == 'Alpha':
        return '0.00%'
    if metric in {'Net Expense Ratio (%)', 'Gross Expense Ratio (%)'}:
        return '0.00%'
    if metric in {
        'Market Cap (USD Billions)',
        'Revenue (TTM, USD Billions)',
        'Free Cash Flow (TTM, USD Billions)',
    }:
        return '$#,##0'
    if metric == 'Assets Under Management (USD Billions)':
        return '0.0'
    if metric in {
        'EPS (Trailing)',
        'EPS (Forward)',
        'Latest Price',
        'Latest Stock Price',
        '52-Week High',
        '52-Week Low',
    }:
        return '$#,##0.00'
    if metric in {
        'Price-to-Earnings (Trailing)', 'Price-to-Earnings (Forward)', 'PEG Ratio',
        'Portfolio-Weighted P/E Ratio (Trailing)', 'Sharpe Ratio', 'Sortino Ratio',
    }:
        return '0.0'
    if metric in {
        'Number of Holdings',
        'Analyst Upgrades (Last 30 Days)',
        'Analyst Upgrades (Last 7 Calendar Days)',
        'Analyst Downgrades (Last 30 Days)',
        'Analyst Downgrades (Last 7 Calendar Days)',
        "Average Daily Volume (30-Day, k's)",
    }:
        return '0'
    if '%' in metric or 'Percent' in metric:
        return '0%'
    return 'General'


def _apply_metric_number_formats(ws):
    """Apply metric formats from row-1 headers after all data manipulation."""
    for col in range(2, ws.max_column + 1):
        number_format = _metric_number_format(ws.cell(row=1, column=col).value)
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=col)
            if isinstance(cell.value, (int, float)):
                cell.number_format = number_format


def _find_source_logic_row(ws):
    """Return the Source Logic row, or the last worksheet row if absent."""
    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == 'Source Logic':
            return row
    return ws.max_row + 1


def _apply_net_expense_ratio_formatting(ws):
    """Color higher fund expense ratios red without including Source Logic."""
    expense_col = None
    for col in range(1, ws.max_column + 1):
        if ws.cell(row=1, column=col).value == 'Net Expense Ratio (%)':
            expense_col = col
            break
    if expense_col is None:
        return

    data_end_row = _find_source_logic_row(ws) - 1
    if data_end_row < 2:
        return

    expense_range = (
        f'{get_column_letter(expense_col)}2:'
        f'{get_column_letter(expense_col)}{data_end_row}'
    )
    ws.conditional_formatting.add(
        expense_range,
        ColorScaleRule(
            start_type='min',
            start_color='FFFFFF',
            end_type='max',
            end_color='F8696B',
        ),
    )


def _set_funds_summary_dimensions(ws, fund_name_col):
    """Compact fund rows and size A/Fund Name without using Source Logic."""
    source_logic_row = _find_source_logic_row(ws)
    data_end_row = source_logic_row - 1

    # Keep the header readable while enforcing one-line data rows.
    ws.row_dimensions[1].height = 45
    for row in range(2, ws.max_row + 1):
        ws.row_dimensions[row].height = 15

    ticker_lengths = [
        len(str(ws.cell(row=row, column=1).value))
        for row in range(2, data_end_row + 1)
        if ws.cell(row=row, column=1).value not in (None, '')
    ]
    ws.column_dimensions['A'].width = (max(ticker_lengths) + 2) if ticker_lengths else 10

    fund_name_lengths = [
        len(str(ws.cell(row=row, column=fund_name_col).value))
        for row in range(2, data_end_row + 1)
        if ws.cell(row=row, column=fund_name_col).value not in (None, '')
    ]
    if fund_name_lengths:
        ws.column_dimensions[get_column_letter(fund_name_col)].width = max(fund_name_lengths) + 2


def _set_individual_equities_dimensions(ws):
    """Apply compact equity columns while keeping Sector / Industry readable."""
    source_logic_row = _find_source_logic_row(ws)
    ws.row_dimensions[1].height = 45
    for col in range(2, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 9.6

    sector_col = None
    for col in range(2, ws.max_column + 1):
        if ws.cell(row=1, column=col).value == 'Sector / Industry':
            sector_col = col
            break
    if sector_col is not None:
        ws.column_dimensions[get_column_letter(sector_col)].width = 32

    # Keep data rows compact; only Source Logic may use extra height.
    for row in range(2, source_logic_row):
        ws.row_dimensions[row].height = 15

    for row in range(2, source_logic_row):
        for col in range(2, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            cell.alignment = Alignment(
                horizontal=cell.alignment.horizontal or 'center',
                vertical=cell.alignment.vertical or 'center',
                wrap_text=False,
                text_rotation=cell.alignment.text_rotation,
                shrink_to_fit=True,
                indent=cell.alignment.indent,
            )

    if source_logic_row <= ws.max_row:
        ws.row_dimensions[source_logic_row].height = 90
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=source_logic_row, column=col)
            cell.alignment = Alignment(
                horizontal='left',
                vertical='top',
                wrap_text=True,
                text_rotation=cell.alignment.text_rotation,
                shrink_to_fit=False,
                indent=cell.alignment.indent,
            )

    ws.column_dimensions['A'].width = 6


def _wrap_text_columns(ws, cols):
    """Enable text wrapping on specific columns."""
    for col in cols:
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=col)
            cell.alignment = Alignment(wrap_text=True, vertical='top')


def _parse_numeric_value(value):
    """Return a float for supported numeric-looking cell values, else None."""
    if value is None or isinstance(value, bool):
        return None

    if isinstance(value, (int, float)):
        return float(value)

    if isinstance(value, str):
        cleaned = value.strip().replace(',', '').replace('$', '').replace('%', '')
        if not cleaned:
            return None
        try:
            return float(cleaned)
        except ValueError:
            return None

    return None


def _hex_to_rgb(hex_color):
    """Convert a 6-char hex color into an RGB tuple."""
    hex_color = hex_color.strip().lstrip('#')
    return tuple(int(hex_color[i:i + 2], 16) for i in (0, 2, 4))


def _rgb_to_hex(rgb):
    """Convert an RGB tuple into a 6-char uppercase hex color."""
    return ''.join(f'{max(0, min(255, int(round(channel)))):02X}' for channel in rgb)


def _interpolate_color(light_hex, dark_hex, ratio):
    """Blend from light to dark using a 0..1 ratio."""
    light_rgb = _hex_to_rgb(light_hex)
    dark_rgb = _hex_to_rgb(dark_hex)
    blended = tuple(
        light_rgb[idx] + (dark_rgb[idx] - light_rgb[idx]) * ratio
        for idx in range(3)
    )
    return _rgb_to_hex(blended)


def _build_fill(color_hex):
    """Create a solid fill for the given RGB hex color."""
    return PatternFill(start_color=color_hex, end_color=color_hex, fill_type='solid')


def _apply_split_return_gradients(
    ws,
    columns,
    light_green='E2F0D9',
    dark_green='548235',
    light_red='FCE4D6',
    dark_red='C00000',
):
    """Apply separate positive and negative gradients while leaving zeros neutral."""
    for col in columns:
        positive_cells = []
        negative_cells = []

        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=col)
            numeric_value = _parse_numeric_value(cell.value)
            if numeric_value is None:
                continue
            if numeric_value > 0:
                positive_cells.append((cell, numeric_value))
            elif numeric_value < 0:
                negative_cells.append((cell, numeric_value))

        if positive_cells:
            min_positive = min(value for _, value in positive_cells)
            max_positive = max(value for _, value in positive_cells)
            positive_span = max_positive - min_positive

            for cell, value in positive_cells:
                ratio = 1.0 if positive_span == 0 else (value - min_positive) / positive_span
                color_hex = _interpolate_color(light_green, dark_green, ratio)
                cell.fill = _build_fill(color_hex)

        if negative_cells:
            closest_to_zero = max(value for _, value in negative_cells)
            most_negative = min(value for _, value in negative_cells)
            negative_span = closest_to_zero - most_negative

            for cell, value in negative_cells:
                ratio = 1.0 if negative_span == 0 else (closest_to_zero - value) / negative_span
                color_hex = _interpolate_color(light_red, dark_red, ratio)
                cell.fill = _build_fill(color_hex)


def _apply_metric_fill_gradient(ws, header_name, dark_color):
    """Apply a white-to-color fill gradient to one transposed metric column."""
    metric_col = next(
        (
            col for col in range(2, ws.max_column + 1)
            if ws.cell(row=1, column=col).value == header_name
        ),
        None,
    )
    if metric_col is None:
        return

    data_end_row = _find_source_logic_row(ws) - 1
    if data_end_row < 2:
        return

    metric_range = (
        f'{get_column_letter(metric_col)}2:'
        f'{get_column_letter(metric_col)}{data_end_row}'
    )
    ws.conditional_formatting.add(
        metric_range,
        ColorScaleRule(
            start_type='min',
            start_color='FFFFFF',
            end_type='max',
            end_color=dark_color,
        ),
    )

    numeric_cells = []
    for row in range(2, data_end_row + 1):
        cell = ws.cell(row=row, column=metric_col)
        numeric_value = _parse_numeric_value(cell.value)
        if numeric_value is not None:
            numeric_cells.append((cell, numeric_value))
    if not numeric_cells:
        return

    minimum = min(value for _, value in numeric_cells)
    maximum = max(value for _, value in numeric_cells)
    span = maximum - minimum
    for cell, value in numeric_cells:
        ratio = 1.0 if span == 0 else (value - minimum) / span
        cell.fill = _build_fill(_interpolate_color('FFFFFF', dark_color, ratio))


def _apply_equity_metric_gradients(ws):
    """Apply the existing equity fills by metric name, not fragile column numbers."""
    split_headers = {
        'YTD Total Return (%)',
        'Trailing 1-Year Total Return (%)',
        'Last Calendar Year Total Return (%)',
        'Last 2 Calendar Years Annualized Total Return (%)',
        'Last 3 Calendar Years Annualized Total Return (%)',
        'Last 5 Calendar Years Annualized Total Return (%)',
        'Market Cap (USD Billions)',
        'Revenue (TTM, USD Billions)',
        'Gross Margin (%)',
        'Operating Margin (%)',
        'Net Margin (%)',
        'EPS (Trailing)',
        'Price-to-Earnings (Trailing)',
        'Price-to-Earnings (Forward)',
        'PEG Ratio',
        'Dividend Yield (%)',
    }
    split_columns = [
        col for col in range(2, ws.max_column + 1)
        if ws.cell(row=1, column=col).value in split_headers
    ]
    _apply_split_return_gradients(ws, split_columns)
    _apply_metric_fill_gradient(ws, 'Revenue Growth (YoY %)', '63BE7B')
    _apply_metric_fill_gradient(ws, 'EPS (Forward)', '63BE7B')


def _find_ytd_row(ws) -> int:
    """Find the row index that contains 'YTD Total Return' (case insensitive)."""
    for row in range(1, ws.max_row + 1):
        val = ws.cell(row=row, column=1).value
        if val and isinstance(val, str) and 'ytd' in val.lower() and 'return' in val.lower():
            return row
    return -1


def _sort_by_ytd_desc(ws):
    """Sort data rows (excluding header) by YTD Total Return descending."""
    ytd_row = _find_ytd_row(ws)
    if ytd_row == -1:
        print("[Transpose]   Could not find YTD Total Return row for sorting.")
        return

    # Collect all data rows
    data = []
    for row in range(2, ws.max_row + 1):
        row_data = [ws.cell(row=row, column=col).value for col in range(1, ws.max_column + 1)]
        data.append(row_data)

    # Sort by the YTD column (which becomes a column after transpose)
    # After transpose, YTD Total Return is now a column header in row 1
    # We need to find which column has "YTD Total Return"
    ytd_col = None
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val and isinstance(val, str) and 'ytd' in val.lower() and 'return' in val.lower():
            ytd_col = col
            break

    if ytd_col is None:
        print("[Transpose]   Could not locate YTD column after transpose for sorting.")
        return

    # Sort data rows by that column (descending, numeric)
    def sort_key(row):
        val = row[ytd_col - 1]
        try:
            return float(val) if val is not None else -999
        except (ValueError, TypeError):
            return -999

    data.sort(key=sort_key, reverse=True)

    # Write sorted data back
    for idx, row_data in enumerate(data, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            ws.cell(row=idx, column=col_idx).value = value


def _add_alpha_column(ws):
    """Add an Alpha column (Stock YTD - VOO YTD) to the Individual Equities sheet."""
    # Find the YTD Total Return column
    ytd_col = None
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val and isinstance(val, str) and 'ytd' in val.lower() and 'return' in val.lower():
            ytd_col = col
            break

    if ytd_col is None:
        print("[Transpose]   Could not locate YTD column for Alpha calculation.")
        return

    # Find the VOO row
    voo_row = None
    for row in range(2, ws.max_row + 1):
        ticker = ws.cell(row=row, column=1).value
        if ticker and isinstance(ticker, str) and ticker.strip().upper() == 'VOO':
            voo_row = row
            break

    if voo_row is None:
        print("[Transpose]   VOO not found in data — skipping Alpha column.")
        return

    voo_ytd = _parse_numeric_value(ws.cell(row=voo_row, column=ytd_col).value)
    if voo_ytd is None:
        print("[Transpose]   VOO YTD value is not numeric — skipping Alpha column.")
        return

    # Insert new column right after the YTD column
    alpha_col = ytd_col + 1
    ws.insert_cols(alpha_col)

    # Set header
    ws.cell(row=1, column=alpha_col).value = 'Alpha'
    ws.cell(row=1, column=alpha_col).font = Font(bold=True, color='FFFFFF')
    ws.cell(row=1, column=alpha_col).fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    ws.cell(row=1, column=alpha_col).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.cell(row=1, column=alpha_col).border = Border(
        left=Side(style='thin', color='D0D0D0'),
        right=Side(style='thin', color='D0D0D0'),
        top=Side(style='thin', color='D0D0D0'),
        bottom=Side(style='thin', color='D0D0D0'),
    )

    # Calculate and populate Alpha for each row
    for row in range(2, ws.max_row + 1):
        stock_ytd = _parse_numeric_value(ws.cell(row=row, column=ytd_col).value)
        cell = ws.cell(row=row, column=alpha_col)

        if stock_ytd is not None:
            alpha_value = stock_ytd - voo_ytd
            cell.value = alpha_value
            cell.number_format = '0.00%'
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = Border(
                left=Side(style='thin', color='D0D0D0'),
                right=Side(style='thin', color='D0D0D0'),
                top=Side(style='thin', color='D0D0D0'),
                bottom=Side(style='thin', color='D0D0D0'),
            )
        else:
            cell.value = None
            cell.border = Border(
                left=Side(style='thin', color='D0D0D0'),
                right=Side(style='thin', color='D0D0D0'),
                top=Side(style='thin', color='D0D0D0'),
                bottom=Side(style='thin', color='D0D0D0'),
            )

    # Apply split gradient to the new Alpha column
    _apply_split_return_gradients(ws, [alpha_col])

    print(f"[Transpose]   Added Alpha column (VOO-relative YTD) at column {alpha_col}")


def transpose_workbook(source_path: str, target_path: str) -> str:
    """Create a transposed workbook with the requested formatting rules."""
    print(f"[Transpose] Reading source workbook: {os.path.basename(source_path)}")

    # One workbook load is sufficient: generated workbooks contain materialized
    # values, and this also avoids reloading the same file once per sheet.
    source_wb = load_workbook(source_path, data_only=True)
    target_wb = Workbook()
    if 'Sheet' in target_wb.sheetnames:
        del target_wb['Sheet']

    for sheet_name in source_wb.sheetnames:
        source_sheet = source_wb[sheet_name]
        print(f"[Transpose] Processing sheet: {sheet_name}")

        target_sheet = target_wb.create_sheet(title=sheet_name)

        max_row = source_sheet.max_row
        max_col = source_sheet.max_column

        if max_row == 0 or max_col == 0:
            print(f"[Transpose]   Skipping empty sheet: {sheet_name}")
            continue

        # Transpose values only (no color fills)
        for r in range(1, max_row + 1):
            for c in range(1, max_col + 1):
                source_cell = source_sheet.cell(row=r, column=c)
                target_cell = target_sheet.cell(row=c, column=r)
                target_cell.value = source_cell.value
                # Number format only (no fills)
                if source_cell.number_format:
                    target_cell.number_format = source_cell.number_format

        # === General formatting rules (all sheets) ===
        _apply_basic_table_formatting(target_sheet)
        _make_bold_row_1_and_column_a(target_sheet)
        _left_align_column_a(target_sheet)

        # === Sheet-specific rules ===
        if sheet_name == 'Individual Equities':
            # Reorder columns: Move Sector/Industry (col 2) to end, Market Cap (col 3) before Revenue (col 10)
            max_col = target_sheet.max_column
            # Build new order excluding the two columns we want to move
            new_order = [col for col in range(1, max_col + 1) if col not in (2, 3)]
            # Insert Market Cap (3) before Revenue (10) position
            revenue_pos = new_order.index(10)
            new_order.insert(revenue_pos, 3)
            # Append Sector/Industry (2) at the very end
            new_order.append(2)
            _reorder_columns(target_sheet, new_order)

            # Sort by Trailing 1-Year Total Return (descending)
            _sort_by_header_desc(target_sheet, 'Trailing 1-Year Total Return')

            # Add Alpha column (Stock YTD - VOO YTD)
            _add_alpha_column(target_sheet)

            # Bold entire first column
            for row in range(1, target_sheet.max_row + 1):
                cell = target_sheet.cell(row=row, column=1)
                if cell.font:
                    cell.font = Font(bold=True, size=cell.font.size, color=cell.font.color)
                else:
                    cell.font = Font(bold=True)

            # Apply the existing fills by metric name so column insertion/reordering
            # cannot send a red P/E gradient to the wrong metric.
            _apply_equity_metric_gradients(target_sheet)

            # Reduce header row font size to 9
            _set_row1_font_size(target_sheet, 9)
            _set_row_font_size(target_sheet, _find_source_logic_row(target_sheet), 8)

        elif sheet_name == 'Funds Summary':
            _remove_columns_by_headers(
                target_sheet,
                {
                    'Distribution Yield (%)',
                    'SEC Yield (%)',
                    '12-Month Yield (%)',
                },
            )

            # Keep the order driven by metric names so it remains correct if
            # the source worksheet gains or loses metrics.
            header_to_col = {
                target_sheet.cell(row=1, column=col).value: col
                for col in range(1, target_sheet.max_column + 1)
            }
            fund_name_col = header_to_col.get('Fund Name')
            segment_col = header_to_col.get('Segment')
            assets_col = header_to_col.get('Assets Under Management (USD Billions)')
            distribution_col = header_to_col.get('Distribution Yield (%)')
            placement_anchor_col = distribution_col or header_to_col.get(
                'Tracking Difference vs Benchmark (1-Year, %)'
            ) or header_to_col.get(
                'Primary Benchmark'
            )

            if fund_name_col and assets_col and placement_anchor_col:
                movable = {fund_name_col, assets_col}
                if segment_col:
                    movable.add(segment_col)
                new_order = [
                    col for col in range(1, target_sheet.max_column + 1)
                    if col not in movable
                ]
                placement_pos = new_order.index(placement_anchor_col)
                new_order.insert(placement_pos, assets_col)
                new_order.append(fund_name_col)
                if segment_col:
                    new_order.append(segment_col)
                _reorder_columns(target_sheet, new_order)

                fund_name_col = new_order.index(fund_name_col) + 1

            # Separate positive/negative gradients on return-oriented columns
            # by semantic header, not fixed positions.
            return_gradient_headers = {
                'YTD Total Return (%)',
                '1-Year Total Return (%)',
                '2-Year Annualized Total Return (%)',
                '3-Year Annualized Total Return (%)',
                '5-Year Annualized Total Return (%)',
                '10-Year Annualized Total Return (%)',
                'Relative Return vs Benchmark (%)',
                'Tracking Difference vs Benchmark (1-Year, %)',
            }
            return_gradient_columns = [
                col for col in range(2, target_sheet.max_column + 1)
                if target_sheet.cell(row=1, column=col).value in return_gradient_headers
            ]
            _apply_split_return_gradients(target_sheet, return_gradient_columns)
            _apply_net_expense_ratio_formatting(target_sheet)
            _set_row1_font_size(target_sheet, 9)

        # Apply semantic formats and the requested alignment only after every
        # transpose, reorder, sort, and inserted-column operation is complete.
        _apply_metric_number_formats(target_sheet)
        _center_columns(target_sheet, 2, target_sheet.max_column)

        # Reasonable default column widths after transpose.
        for col_idx in range(1, max_row + 1):
            target_sheet.column_dimensions[get_column_letter(col_idx)].width = 16

        if sheet_name == 'Funds Summary' and fund_name_col:
            _set_funds_summary_dimensions(target_sheet, fund_name_col)
        elif sheet_name == 'Individual Equities':
            _set_individual_equities_dimensions(target_sheet)
        else:
            # Auto-fit column A to the widest value in the column (with padding).
            max_len = 0
            for row in range(1, target_sheet.max_row + 1):
                val = target_sheet.cell(row=row, column=1).value
                if val:
                    max_len = max(max_len, len(str(val)))
            target_sheet.column_dimensions['A'].width = max_len + 3

        # Freeze only column A.  B1 means columns left of B remain visible,
        # while row 1 is allowed to scroll vertically.
        if sheet_name in {'Individual Equities', 'Funds Summary'}:
            target_sheet.freeze_panes = 'B1'

    source_wb.close()

    target_dir = os.path.dirname(target_path) or '.'
    os.makedirs(target_dir, exist_ok=True)
    temp_target_path = f'{target_path}.tmp'
    try:
        target_wb.save(temp_target_path)
        os.replace(temp_target_path, target_path)
    finally:
        if os.path.exists(temp_target_path):
            os.remove(temp_target_path)
    print(f"[Transpose] Saved transposed workbook: {os.path.basename(target_path)}")

    return target_path
