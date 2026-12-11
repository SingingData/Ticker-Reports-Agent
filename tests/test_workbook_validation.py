import os
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

from workbook_validation import CONTRACT_PATH, validate_workbook


class WorkbookValidationTests(unittest.TestCase):
    def test_live_workbooks_match_contract_when_present(self):
        if os.environ.get('VALIDATE_LIVE_WORKBOOKS') != '1':
            self.skipTest('Live generated artifacts are validated by the pipeline; opt in explicitly.')
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        paths = {
            'regular': os.path.join(root, 'Outputs', 'Workbooks', 'Ticker-Metrics-2026-12-10.xlsx'),
            'transposed': os.path.join(root, 'Outputs', 'Workbooks', 'Key-Metrics-2026-12-10.xlsx'),
        }
        for profile, path in paths.items():
            if os.path.isfile(path):
                self.assertEqual(validate_workbook(path, profile), [])

    def test_contract_rejects_wrong_sheet_order(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'bad.xlsx')
            workbook = Workbook()
            workbook.active.title = 'Wrong'
            workbook.save(path)
            workbook.close()
            errors = validate_workbook(path, 'regular')
            self.assertTrue(errors)
            self.assertTrue(any('Sheets differ' in error for error in errors))

    def test_xlsx_named_ooxml_file_can_be_loaded_for_validation(self):
        with tempfile.TemporaryDirectory() as directory:
            xlsx_path = os.path.join(directory, 'source.xlsx')
            workbook = Workbook()
            workbook.active.title = 'Individual Equities'
            workbook.save(xlsx_path)
            workbook.close()
            loaded = load_workbook(xlsx_path)
            self.assertEqual(loaded.sheetnames, ['Individual Equities'])
            loaded.close()


if __name__ == '__main__':
    unittest.main()
