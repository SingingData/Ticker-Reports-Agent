import unittest

from ticker_pipeline import _email_attachments


class TickerPipelineTests(unittest.TestCase):
    def test_email_attachments_contains_only_transposed_workbook(self):
        path = '/tmp/Key-Metrics-2026-12-10.xlsx'
        self.assertEqual(_email_attachments(path), [path])

    def test_email_attachments_requires_transposed_workbook(self):
        with self.assertRaisesRegex(RuntimeError, 'transposed workbook attachment'):
            _email_attachments(None)


if __name__ == '__main__':
    unittest.main()
