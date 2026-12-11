"""Schema-level golden-output validation for generated workbooks."""

import json
import os
from openpyxl import load_workbook


CONTRACT_PATH = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    'Source_Documentation',
    'workbook_output_contract.json',
)


def load_contract(path=CONTRACT_PATH):
    with open(path, 'r', encoding='utf-8') as handle:
        return json.load(handle)


def _is_ordered_subsequence(expected, actual):
    iterator = iter(actual)
    return all(any(candidate == item for candidate in iterator) for item in expected)


def validate_workbook(path, profile, contract_path=CONTRACT_PATH):
    contract = load_contract(contract_path).get(profile, {})
    errors = []
    if not os.path.isfile(path):
        return [f'Workbook does not exist: {path}']

    workbook = load_workbook(path, data_only=False, read_only=False)
    try:
        expected_sheets = list(contract)
        if workbook.sheetnames != expected_sheets:
            errors.append(
                f'Sheets differ: expected {expected_sheets!r}, found {workbook.sheetnames!r}'
            )
        for sheet_name, sheet_contract in contract.items():
            if sheet_name not in workbook.sheetnames:
                continue
            sheet = workbook[sheet_name]
            freeze = sheet.freeze_panes
            freeze_label = freeze.coordinate if hasattr(freeze, 'coordinate') else str(freeze)
            if freeze_label != sheet_contract.get('freeze_panes'):
                errors.append(
                    f'{sheet_name}: expected freeze panes '
                    f'{sheet_contract.get("freeze_panes")!r}, found {freeze_label!r}'
                )

            if profile == 'regular':
                actual = [sheet.cell(row=row, column=1).value for row in range(2, sheet.max_row + 1)]
                expected = sheet_contract.get('required_row_labels', [])
                if not _is_ordered_subsequence(expected, actual):
                    errors.append(f'{sheet_name}: required row-label sequence is missing or reordered')
                if sheet_contract.get('source_logic_last'):
                    if sheet.cell(row=1, column=sheet.max_column).value != 'Source Logic':
                        errors.append(f'{sheet_name}: Source Logic is not the final column')
            else:
                actual = [sheet.cell(row=1, column=column).value for column in range(2, sheet.max_column + 1)]
                expected = sheet_contract.get('required_headers', [])
                if not _is_ordered_subsequence(expected, actual):
                    errors.append(f'{sheet_name}: required header sequence is missing or reordered')
    finally:
        workbook.close()
    return errors


def assert_workbook_contract(path, profile, contract_path=CONTRACT_PATH):
    errors = validate_workbook(path, profile, contract_path)
    if errors:
        raise AssertionError('; '.join(errors))
