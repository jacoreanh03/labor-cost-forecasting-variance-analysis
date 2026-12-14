import unittest
from src.analysis import analyze

class LaborAnalysisTests(unittest.TestCase):
    def test_resume_metrics_reconcile(self):
        df, monthly, category, summary = analyze()
        self.assertEqual(summary["records"], 144)
        self.assertEqual(summary["labor_categories"], 3)
        self.assertAlmostEqual(summary["budget"], 1_300_000, places=2)
        self.assertAlmostEqual(summary["actual"], 1_391_000, places=2)
        self.assertAlmostEqual(summary["variance_pct"], 0.07, places=8)
        self.assertAlmostEqual(summary["three_month_forecast"], 360_000, places=2)
        self.assertEqual(len(monthly), 12)

if __name__ == "__main__":
    unittest.main()
