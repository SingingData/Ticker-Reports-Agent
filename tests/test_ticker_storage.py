import json
import os
import tempfile
import unittest

from ticker_storage import atomic_write_json, atomic_write_text


class TickerStorageTests(unittest.TestCase):
    def test_json_write_is_atomic_and_round_trips(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'state.json')
            atomic_write_json(path, {'b': 2, 'a': [1, 2]})
            with open(path, encoding='utf-8') as handle:
                self.assertEqual(json.load(handle), {'a': [1, 2], 'b': 2})
            self.assertEqual([name for name in os.listdir(directory) if name.endswith('.tmp')], [])

    def test_text_write_creates_parent_and_replaces_existing_file(self):
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'nested', 'marker')
            atomic_write_text(path, 'new value')
            with open(path, encoding='utf-8') as handle:
                self.assertEqual(handle.read(), 'new value')
            atomic_write_text(path, 'updated value')
            with open(path, encoding='utf-8') as handle:
                self.assertEqual(handle.read(), 'updated value')


if __name__ == '__main__':
    unittest.main()
