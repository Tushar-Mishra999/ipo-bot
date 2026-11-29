import unittest
from unittest.mock import patch

from ipo_bot.market import _bullion_quotes, market_snapshot
from ipo_bot.site import render_site


class MarketSnapshotTests(unittest.TestCase):
    @patch("ipo_bot.market.requests.get")
    def test_weekend_uses_latest_dated_pm_rates(self, get):
        get.return_value.status_code = 200
        get.return_value.text = """
          <table id="TodayRatesTableDataNo"><tr><td>Rates are not published on SAT/SUN</td></tr></table>
          <table><tr><th></th><th>999</th><th>Silver 999</th></tr>
            <tr><td>27/11/2026</td><td>125316</td><td>153275</td></tr></table>
          <table><tr><th></th><th>999</th><th>Silver 999</th></tr>
            <tr><td>27/11/2026</td><td>126299</td><td>154300</td></tr></table>"""
        quotes = _bullion_quotes()
        self.assertEqual(quotes["gold"]["value"], 126299)
        self.assertEqual(quotes["silver"]["value"], 154300)
        self.assertEqual(quotes["gold"]["as_of"], "27 Nov 2026 · PM rate")

    @patch("ipo_bot.market._bullion_quotes", side_effect=ValueError("IBJA unavailable"))
    @patch("ipo_bot.market._index_quote", side_effect=ValueError("Google unavailable"))
    def test_source_failure_retains_saved_quotes_and_labels_them(self, index, bullion):
        previous = {"fetched_at": "2026-11-27T18:00", "quotes": {
            "nifty": {"value": 25607.2, "as_of": "Nov 27, 3:31 PM GMT+5:30", "source": "Google Finance", "url": "https://example.com/nifty"},
            "gold": {"value": 126299, "as_of": "27 Nov 2026 · PM rate", "source": "IBJA", "url": "https://ibjarates.com/"},
            "silver": {"value": 154300, "as_of": "27 Nov 2026 · PM rate", "source": "IBJA", "url": "https://ibjarates.com/"},
        }}
        result = market_snapshot(previous)
        self.assertEqual(result["quotes"]["gold"]["value"], 126299)
        self.assertTrue(result["quotes"]["gold"]["stale"])
        self.assertTrue(result["quotes"]["nifty"]["stale"])
        self.assertNotIn("sensex", result["quotes"])
        self.assertIn("Last available: 27 Nov 2026 · PM rate", render_site([], market=result))


if __name__ == "__main__":
    unittest.main()
