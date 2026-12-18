import math
import unittest
from datetime import date
from pathlib import Path

import sales_forecast


class SalesForecastTests(unittest.TestCase):
    def test_aggregate_monthly_sales_excludes_cancelled_and_returned(self):
        orders = [
            {"OrderID": "O1", "OrderDate": "45658", "OrderStatus": "Delivered"},
            {"OrderID": "O2", "OrderDate": "45659", "OrderStatus": "Cancelled"},
            {"OrderID": "O3", "OrderDate": "45660", "OrderStatus": "Returned"},
            {"OrderID": "O4", "OrderDate": "45690", "OrderStatus": "Shipped"},
        ]
        items = [
            {"OrderID": "O1", "LineAmount": "100"},
            {"OrderID": "O2", "LineAmount": "500"},
            {"OrderID": "O3", "LineAmount": "300"},
            {"OrderID": "O4", "LineAmount": "50"},
        ]

        self.assertEqual(
            sales_forecast.aggregate_monthly_sales(orders, items),
            [(date(2025, 1, 1), 100.0), (date(2025, 2, 1), 50.0)],
        )

    def test_forecast_returns_future_months_and_nonnegative_sales(self):
        history = [
            (date(2025, month, 1), 1000.0 + month * 100)
            for month in range(1, 13)
        ]

        predictions = sales_forecast.forecast_months(history, 3)

        self.assertEqual(
            [month for month, _ in predictions],
            [date(2026, 1, 1), date(2026, 2, 1), date(2026, 3, 1)],
        )
        self.assertTrue(
            all(math.isfinite(value) and value >= 0 for _, value in predictions)
        )

    def test_validation_requires_a_holdout_month(self):
        history = [
            (date(2025, month, 1), 1000.0 + month * 100)
            for month in range(1, 7)
        ]

        with self.assertRaisesRegex(ValueError, "At least 7 months"):
            sales_forecast.validate_forecast(history)

    def test_workbook_produces_a_valid_forecast(self):
        workbook = Path(__file__).with_name("retail_analytics_sample_data.xlsx")
        tables = sales_forecast._read_workbook_tables(workbook)
        with self.assertWarnsRegex(UserWarning, "missing LineAmount"):
            history = sales_forecast.aggregate_monthly_sales(
                tables["Orders_Raw"], tables["OrderItems_Raw"]
            )

        self.assertEqual(len(history), 12)
        self.assertEqual(history[0][0], date(2025, 1, 1))
        self.assertEqual(history[-1][0], date(2025, 12, 1))
        self.assertEqual(len(sales_forecast.forecast_months(history, 3)), 3)
        mae, mape = sales_forecast.validate_forecast(history)
        self.assertTrue(math.isfinite(mae))
        self.assertIsNotNone(mape)


if __name__ == "__main__":
    unittest.main()
