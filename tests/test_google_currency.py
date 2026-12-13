import unittest
from unittest.mock import patch

from src.market import update_portfolio_prices
from src.parser import load_from_google_sheet


class GoogleSheetCurrencyTests(unittest.TestCase):
    @patch('src.parser.requests.get')
    @patch('src.market.get_usd_krw_rate', return_value=1400.0)
    @patch('src.market.get_us_price', return_value=10.0)
    @patch('src.market.get_naver_price', return_value=1200.0)
    def test_currency_basis_controls_conversion(
        self, get_naver_price, get_us_price, get_usd_krw_rate, get
    ):
        response = get.return_value
        response.status_code = 200
        response.content = (
            '계좌구분,종목명,종목코드,수량,매입단가,자산분류,통화기준\n'
            '해외계좌,USD 자산,123456,2,8,해외주식,usd\n'
            '해외계좌,KRW 자산,MSFT,2,1000,해외주식,krw\n'
        ).encode('utf-8')

        portfolio = load_from_google_sheet(
            'https://docs.google.com/spreadsheets/d/example/edit'
        )
        live_portfolio = update_portfolio_prices(portfolio)

        self.assertEqual(portfolio['통화'].tolist(), ['USD', 'KRW'])
        self.assertEqual(live_portfolio['실시간평가금액'].tolist(), [28000.0, 2400.0])
        get_usd_krw_rate.assert_called_once()
        get_us_price.assert_called_once_with('123456')
        get_naver_price.assert_called_once_with('MSFT')


if __name__ == '__main__':
    unittest.main()
