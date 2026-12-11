import unittest
from unittest.mock import patch

import requests

import ticker_http


class TickerHttpTests(unittest.TestCase):
    def test_session_has_no_implicit_urllib3_retries_and_pooling(self):
        session = ticker_http.create_session()
        adapter = session.get_adapter('https://example.com')
        retry = adapter.max_retries
        self.assertEqual(retry.total, 0)
        self.assertEqual(adapter._pool_connections, 12)
        self.assertEqual(adapter._pool_maxsize, 12)

    def test_fred_retries_one_transient_timeout(self):
        response = requests.Response()
        response.status_code = 200
        response._content = b'ok'
        with patch.object(ticker_http.SESSION, 'get', side_effect=[requests.Timeout('offline'), response]) as get:
            with patch.object(ticker_http.time, 'sleep') as sleep:
                result = ticker_http.get('https://fred.stlouisfed.org/graph/fredgraph.csv?id=TB3MS')
        self.assertEqual(result.status_code, 200)
        self.assertEqual(get.call_count, 2)
        sleep.assert_called_once_with(1.0)

    def test_default_source_does_not_retry_timeout(self):
        with patch.object(ticker_http.SESSION, 'get', side_effect=requests.Timeout('offline')) as get:
            with self.assertRaises(requests.Timeout):
                ticker_http.get('https://example.com/data')
        self.assertEqual(get.call_count, 1)

    def test_source_inference(self):
        self.assertEqual(ticker_http.source_for_url('https://query1.finance.yahoo.com/v8/finance/chart/SPY'), 'Yahoo chart')
        self.assertEqual(ticker_http.source_for_url('https://fred.stlouisfed.org/graph/fredgraph.csv?id=TB3MS'), 'FRED')


if __name__ == '__main__':
    unittest.main()
