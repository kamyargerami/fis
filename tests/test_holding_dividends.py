import sys
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skill" / "scripts" / "batch"))
import holdings


class HoldingDividendsTest(unittest.TestCase):
    def setUp(self):
        self.position = {"shares_held": 400_000, "own": 0.4}
        self.report = {"prev_fy_end": "1404/09/30", "fy_net": 100,
                       "agm_held_this_period": True, "last_dividend": 20, "shares": 1_000_000}
        self.earnings = (200, 300, "1405/09/30", "1406/09/30")
        today = patch.object(holdings, "TODAY", "1405/09/21")
        today.start()
        self.addCleanup(today.stop)

    def cash(self, dividends, start="1404/12/29", end="1405/12/29"):
        return holdings.investee_cash_dividends(
            self.position, dividends, self.report, self.earnings, 0.2, start, end
        )

    def test_includes_previous_fiscal_years_declared_dividend(self):
        self.assertEqual(self.cash({}), 8)

    def test_preserves_forecast_if_the_agm_is_inside_the_window(self):
        self.assertEqual(self.cash({}, "1405/12/29", "1406/12/29"), 16)

    def test_actual_dividend_for_each_year_overrides_estimates(self):
        table = [[("نام شرکت", 1)], [("تاریخ برگزاری مجمع", 1)]]
        for fy, agm, shares, dps in (
            ("۱۴۰۴/۰۹/۳۰", "۱۴۰۵/۰۲/۲۹", "۳۰۰٬۰۰۰", "۳۰"),
            ("۱۴۰۳/۱۲/۲۹", "۱۴۰۵/۰۴/۰۱", "۲۰۰٬۰۰۰", "۱۰"),
        ):
            table.append([(x, 1) for x in ("سرمایه‌پذیر", fy, agm, shares, "", "", "", "", dps)])
        with patch.object(holdings, "excel_tables", return_value=[table]):
            _, dividends = holdings.parse_portfolio("serial")
        self.assertEqual(self.cash(dividends[holdings.name_key("سرمایه‌پذیر")]), 11)

    def test_known_agm_outside_window_supersedes_estimated_date(self):
        dividends = {"1404/09": {"agm": "1404/12/29", "shares_held": 300_000, "dps": 30}}
        self.assertEqual(self.cash(dividends), 0)

    def test_declared_zero_does_not_fall_back_to_forecast(self):
        dividends = {"1404/09": {"agm": "1405/02/29", "shares_held": 300_000, "dps": 0}}
        self.assertEqual(self.cash(dividends), 0)
