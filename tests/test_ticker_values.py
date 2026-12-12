import unittest

import pandas as pd

from ticker_values import (
    first_present,
    is_missing_value,
    parse_date_to_mon_year,
    parse_date_to_timestamp,
    parse_number,
    parse_percent,
    safe_div,
    text_or_empty,
)


class TickerValuesTests(unittest.TestCase):
    def test_pandas_na_is_never_evaluated_as_boolean(self):
        self.assertTrue(is_missing_value(pd.NA))
        self.assertEqual(text_or_empty(pd.NA), '')
        self.assertIs(safe_div(pd.NA, 2), pd.NA)
        self.assertEqual(first_present(pd.NA, '', 'fallback'), 'fallback')

    def test_date_parser_preserves_precision_and_display_format(self):
        parsed = parse_date_to_timestamp('2024-03-19')
        self.assertEqual(parsed.strftime('%Y-%m-%d'), '2024-03-19')
        self.assertEqual(parse_date_to_mon_year('2024-03-19'), 'Mar-2024')

    def test_numeric_parsers_preserve_display_units(self):
        self.assertEqual(parse_number('$1,234.50'), 1234.5)
        self.assertEqual(parse_percent('12.5%'), 12.5)
        self.assertIs(parse_number('N/A'), pd.NA)

    def test_array_like_values_are_not_marked_missing_by_truthiness(self):
        value = pd.Series([1, 2])
        self.assertFalse(is_missing_value(value))
        self.assertEqual(text_or_empty(value), '0    1\n1    2\ndtype: int64')


if __name__ == '__main__':
    unittest.main()
