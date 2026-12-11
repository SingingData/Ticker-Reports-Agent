import unittest

import ticker_sources


class FakeResponse:
    def __init__(self, payload=None, text='html'):
        self._payload = payload or {}
        self.text = text

    def raise_for_status(self):
        return None

    def json(self):
        return self._payload


class TickerSourceAdapterTests(unittest.TestCase):
    def test_html_and_sec_adapters_use_injected_transport(self):
        calls = []

        def getter(url, **kwargs):
            calls.append((url, kwargs))
            if url.endswith('.json'):
                return FakeResponse({'facts': 1})
            return FakeResponse(text='<html>ok</html>')

        self.assertEqual(
            ticker_sources.fetch_html('https://example.com', http_get_func=getter),
            '<html>ok</html>',
        )
        self.assertEqual(
            ticker_sources.fetch_sec_json(
                'https://www.sec.gov/companyfacts.json',
                headers={'User-Agent': 'test'},
                http_get_func=getter,
            ),
            {'facts': 1},
        )
        self.assertEqual(calls[0][1]['source_name'], None)
        self.assertEqual(calls[1][1]['source_name'], 'SEC')

    def test_stockanalysis_overview_parser_returns_normalized_payload(self):
        html = '''
        <html><h1>Example ETF (EX)</h1>
        <div><span>Region</span><span>North America</span></div>
        <div><span>Index Tracked</span><span>Example Index</span></div>
        <table><tr><th>Name</th><th>Symbol</th><th>Weight</th></tr>
        <tr><td>Example Co</td><td>EXC</td><td>5.00%</td></tr></table>
        <a href="https://issuer.example/ex">Fund Home Page</a>
        </html>
        '''

        def getter(url, **kwargs):
            return FakeResponse(text=html)

        overview = ticker_sources.extract_stockanalysis_overview(
            'EX', ['etf'], http_get_func=getter
        )
        self.assertEqual(overview['label_pairs']['Region'], 'North America')
        self.assertEqual(overview['label_pairs']['Index Tracked'], 'Example Index')
        self.assertEqual(overview['top_holdings'], [['Example Co', 'EXC', '5.00%']])
        self.assertEqual(overview['fund_home_page'], 'https://issuer.example/ex')

    def test_api_adapters_use_caller_owned_cache(self):
        calls = []
        cache = {}

        def getter(url, **kwargs):
            calls.append((url, kwargs))
            return FakeResponse({'value': len(calls)})

        first = ticker_sources.fetch_alpha_vantage_json(
            'OVERVIEW', 'MSFT', api_key='key', cache=cache, http_get_func=getter
        )
        second = ticker_sources.fetch_alpha_vantage_json(
            'OVERVIEW', 'MSFT', api_key='key', cache=cache, http_get_func=getter
        )
        self.assertEqual(first, second)
        self.assertEqual(len(calls), 1)
        self.assertEqual(calls[0][1]['source_name'], 'Alpha Vantage')

        payload = ticker_sources.fetch_finnhub_json(
            'stock/profile2', api_key='key', cache={}, http_get_func=getter, symbol='MSFT'
        )
        self.assertEqual(payload, {'value': 2})
        self.assertEqual(calls[-1][1]['source_name'], 'Finnhub')


if __name__ == '__main__':
    unittest.main()
