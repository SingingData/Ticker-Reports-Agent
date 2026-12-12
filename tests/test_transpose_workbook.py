import os
import tempfile
import unittest
import contextlib
import io

from openpyxl import Workbook, load_workbook

from generate_key_financial_metrics import (
    EQUITY_METRIC_ORDER,
    FUNDS_SUMMARY_CORE_ROWS,
    FUNDS_SUMMARY_ETF_ONLY_ROWS,
    FUNDS_SUMMARY_PRICE_ROWS,
    FUNDS_SUMMARY_TRAILING_ROWS,
)
from transpose_workbook import _apply_equity_metric_gradients, transpose_workbook
from workbook_validation import validate_workbook


GOLDEN_TRANSPOSED_WORKBOOK = os.path.join(
    os.path.dirname(__file__),
    'fixtures',
    'golden_transposed_workbook.xlsx',
)


class TransposeWorkbookTests(unittest.TestCase):
    def test_golden_transposed_workbook_contract_and_formatting(self):
        self.assertEqual(
            validate_workbook(GOLDEN_TRANSPOSED_WORKBOOK, 'transposed'),
            [],
        )

        workbook = load_workbook(GOLDEN_TRANSPOSED_WORKBOOK, data_only=False)
        equities = workbook['Individual Equities']
        funds = workbook['Funds Summary']

        self.assertEqual(equities.freeze_panes, 'B1')
        self.assertEqual(funds.freeze_panes, 'B1')

        equity_headers = {
            equities.cell(1, column).value: column
            for column in range(1, equities.max_column + 1)
        }
        self.assertEqual(equity_headers['Latest Stock Price'], 26)
        self.assertEqual(equities.cell(2, equity_headers['Latest Stock Price']).number_format, '$#,##0.00')

        for column in range(15, 20):
            self.assertEqual(
                equities.column_dimensions[equities.cell(1, column).column_letter].width,
                9.6,
            )
            for row in range(2, equities.max_row + 1):
                cell = equities.cell(row, column)
                if isinstance(cell.value, (int, float)) and cell.value != 0:
                    self.assertEqual(cell.fill.fill_type, 'solid')

        source_logic_row = next(
            row for row in range(1, equities.max_row + 1)
            if equities.cell(row, 1).value == 'Source Logic'
        )
        self.assertEqual(equities.cell(source_logic_row, 1).font.sz, 8.0)
        self.assertEqual(equities.row_dimensions[source_logic_row].height, 90.0)
        self.assertTrue(equities.cell(source_logic_row, 2).alignment.wrap_text)

        fund_headers = {
            funds.cell(1, column).value: column
            for column in range(1, funds.max_column + 1)
        }
        latest_price_column = fund_headers['Latest Price']
        self.assertEqual(
            funds.cell(2, latest_price_column).number_format,
            '$#,##0.00',
        )
        return_column = fund_headers['1-Year Total Return (%)']
        self.assertEqual(funds.cell(2, return_column).fill.fill_type, 'solid')
        workbook.close()

    def test_funds_summary_segment_is_last_with_values_still_paired(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, 'source.xlsx')
            target = os.path.join(directory, 'target.xlsx')
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = 'Funds Summary'
            sheet.append([None, 'AAA', 'BBB', 'Source Logic'])
            metrics = (
                FUNDS_SUMMARY_CORE_ROWS
                + FUNDS_SUMMARY_ETF_ONLY_ROWS
                + FUNDS_SUMMARY_PRICE_ROWS
                + FUNDS_SUMMARY_TRAILING_ROWS
            )
            for metric in metrics:
                if metric == 'Fund Name':
                    value_a, value_b = 'Fund AAA', 'Fund BBB'
                elif metric == 'Category':
                    value_a, value_b = 'Small Blend', 'Large Blend'
                elif metric == 'Segment':
                    value_a, value_b = 'US Small Value', 'US Large Blend'
                elif metric == 'Latest Price':
                    value_a, value_b = 101.25, 202.50
                elif metric == '52-Week High':
                    value_a, value_b = 115.00, 220.00
                elif metric == '52-Week Low':
                    value_a, value_b = 85.00, 180.00
                elif metric == 'Inception Date':
                    value_a, value_b = 'Jan 2020', 'Jan 2010'
                else:
                    value_a, value_b = 1.0, 2.0
                sheet.append([metric, value_a, value_b, f'Logic for {metric}'])
            workbook.save(source)
            workbook.close()

            with contextlib.redirect_stdout(io.StringIO()):
                transpose_workbook(source, target)

            result = load_workbook(target, data_only=True)
            output = result['Funds Summary']
            headers = {
                output.cell(1, column).value: column
                for column in range(1, output.max_column + 1)
            }
            self.assertEqual(output.cell(1, 22).value, 'Latest Price')
            self.assertEqual(output.cell(1, 23).value, '52-Week High')
            self.assertEqual(output.cell(1, 24).value, '52-Week Low')
            self.assertNotIn('Bid-Ask Spread (30-Day, %)', headers)
            self.assertNotIn('Distribution Yield (%)', headers)
            self.assertNotIn('SEC Yield (%)', headers)
            self.assertNotIn('12-Month Yield (%)', headers)
            self.assertNotIn('Relative Return vs Benchmark (%)', headers)
            self.assertEqual(output.cell(1, output.max_column).value, 'Segment')
            self.assertEqual(output.cell(1, output.max_column - 1).value, 'Fund Name')
            ticker_rows = {
                output.cell(row=row, column=1).value: row
                for row in range(2, output.max_row + 1)
            }
            self.assertEqual(
                output.cell(ticker_rows['AAA'], headers['Segment']).value,
                'US Small Value',
            )
            self.assertEqual(
                output.cell(ticker_rows['AAA'], headers['Fund Name']).value,
                'Fund AAA',
            )
            self.assertEqual(
                output.cell(ticker_rows['BBB'], headers['Segment']).value,
                'US Large Blend',
            )
            self.assertEqual(output.cell(ticker_rows['AAA'], headers['Latest Price']).value, 101.25)
            self.assertEqual(output.cell(ticker_rows['AAA'], headers['52-Week High']).value, 115.0)
            self.assertEqual(output.cell(ticker_rows['AAA'], headers['52-Week Low']).value, 85.0)
            self.assertEqual(
                output.cell(ticker_rows['AAA'], headers['Latest Price']).number_format,
                '$#,##0.00',
            )
            self.assertEqual(
                output.cell(ticker_rows['AAA'], headers['1-Year Total Return (%)']).fill.fill_type,
                'solid',
            )
            self.assertEqual(output.freeze_panes, 'B1')
            result.close()

    def test_latest_stock_price_is_column_z_with_values_and_currency_format(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, 'source.xlsx')
            target = os.path.join(directory, 'target.xlsx')
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = 'Individual Equities'
            sheet.append([None, 'AAA', 'BBB', 'Source Logic'])
            for metric in EQUITY_METRIC_ORDER:
                if metric == 'Sector / Industry':
                    values = ['Technology', 'Industrials']
                elif metric == 'Latest Stock Price':
                    values = [123.45, 67.89]
                elif metric == 'Trailing 1-Year Total Return (%)':
                    values = [20.0, 10.0]
                else:
                    values = [1.0, 2.0]
                sheet.append([metric, *values, f'Logic for {metric}'])
            workbook.save(source)
            workbook.close()

            with contextlib.redirect_stdout(io.StringIO()):
                transpose_workbook(source, target)

            result = load_workbook(target, data_only=False)
            output = result['Individual Equities']
            self.assertEqual(output['Z1'].value, 'Latest Stock Price')
            ticker_rows = {
                output.cell(row=row, column=1).value: row
                for row in range(2, output.max_row + 1)
            }
            self.assertEqual(output.cell(ticker_rows['AAA'], 26).value, 123.45)
            self.assertEqual(output.cell(ticker_rows['BBB'], 26).value, 67.89)
            self.assertEqual(output.cell(ticker_rows['AAA'], 26).number_format, '$#,##0.00')
            self.assertEqual(output['AA1'].value, '52-Week High')
            source_logic_row = next(
                row for row in range(1, output.max_row + 1)
                if output.cell(row=row, column=1).value == 'Source Logic'
            )
            self.assertEqual(output.cell(source_logic_row, 1).font.sz, 8.0)
            self.assertEqual(output.row_dimensions[source_logic_row].height, 90.0)
            self.assertTrue(output.cell(source_logic_row, 2).alignment.wrap_text)
            for row in range(2, output.max_row + 1):
                if row != source_logic_row:
                    self.assertEqual(output.row_dimensions[row].height, 15.0)
            for column in range(15, 20):
                self.assertEqual(output.column_dimensions[output.cell(1, column).column_letter].width, 9.6)
            result.close()

    def test_equity_columns_o_through_s_have_metric_fill_formatting(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, 'source.xlsx')
            target = os.path.join(directory, 'target.xlsx')
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = 'Individual Equities'
            sheet.append([None, 'AAA', 'BBB', 'Source Logic'])
            for metric in EQUITY_METRIC_ORDER:
                if metric == 'Sector / Industry':
                    values = ['Technology', 'Industrials']
                else:
                    values = [1.0, 2.0]
                sheet.append([metric, *values, f'Logic for {metric}'])
            workbook.save(source)
            workbook.close()

            with contextlib.redirect_stdout(io.StringIO()):
                transpose_workbook(source, target)

            result = load_workbook(target, data_only=False)
            output = result['Individual Equities']
            expected_headers = {
                15: 'EPS (Forward)',
                16: 'Price-to-Earnings (Trailing)',
                17: 'Price-to-Earnings (Forward)',
                18: 'PEG Ratio',
                19: 'Dividend Yield (%)',
            }
            for column, header in expected_headers.items():
                self.assertEqual(output.cell(1, column).value, header)
                for row in range(2, output.max_row):
                    self.assertEqual(output.cell(row, column).fill.fill_type, 'solid')
            result.close()

    def test_forward_pe_uses_positive_and_negative_fills(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append([None, 'Price-to-Earnings (Forward)'])
        sheet.append(['POSITIVE', 20.0])
        sheet.append(['NEGATIVE', -5.0])

        _apply_equity_metric_gradients(sheet)

        positive_fill = sheet.cell(2, 2).fill.fgColor.rgb
        negative_fill = sheet.cell(3, 2).fill.fgColor.rgb
        self.assertNotEqual(positive_fill, negative_fill)
        self.assertIn('548235', positive_fill)
        self.assertIn('C00000', negative_fill)

    def test_transpose_publishes_atomically(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, 'source.xlsx')
            target = os.path.join(directory, 'nested', 'target.xlsx')
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = 'Example'
            sheet.append(['Metric', 'A', 'B'])
            sheet.append(['Value', 1, 2])
            workbook.save(source)

            with contextlib.redirect_stdout(io.StringIO()):
                transpose_workbook(source, target)

            self.assertTrue(os.path.isfile(target))
            self.assertFalse(os.path.exists(target + '.tmp'))
            result = load_workbook(target, data_only=True)
            self.assertEqual(result['Example']['A1'].value, 'Metric')
            self.assertEqual(result['Example']['B1'].value, 'Value')
            self.assertEqual(result['Example']['A2'].value, 'A')
            self.assertEqual(result['Example']['B2'].value, 1)


if __name__ == '__main__':
    unittest.main()
