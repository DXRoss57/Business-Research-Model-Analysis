from __future__ import annotations

import sys
import unittest
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "code"))

from modeling import _score_measurement_quality  # noqa: E402
from stats_utils import (  # noqa: E402
    clustered_ols,
    cronbach_alpha,
    icc_oneway,
    make_composite,
    prepare_regression_frame,
)


class TestStatsAndModelingFixes(unittest.TestCase):
    def test_icc_oneway_positive_between_group_variance(self):
        # Groups with clear between-group differences and small within-group variance.
        values = pd.Series([1.0, 1.1, 1.0, 4.9, 5.0, 5.1, 3.0, 3.1, 2.9])
        groups = pd.Series(["A", "A", "A", "B", "B", "B", "C", "C", "C"])
        icc = icc_oneway(values, groups)
        self.assertGreater(icc, 0.95)
        self.assertLessEqual(icc, 1.0)

    def test_make_composite_complete_all_vs_available(self):
        df = pd.DataFrame(
            {
                "Q2.1": [4.0, 4.0, 6.0],
                "Q2.2": [2.0, np.nan, 3.0],
            }
        )
        comp_all = make_composite(df, ["Q2.1", "Q2.2"], policy="complete_all")
        self.assertAlmostEqual(comp_all.iloc[0], 3.0)
        self.assertTrue(np.isnan(comp_all.iloc[1]))
        self.assertTrue(np.isnan(comp_all.iloc[2]))

        comp_avail = make_composite(df, ["Q2.1", "Q2.2"], policy="available")
        self.assertAlmostEqual(comp_avail.iloc[1], 4.0)
        self.assertAlmostEqual(comp_avail.iloc[2], 3.0)

    def test_prepare_regression_frame_dummies_and_minus_one(self):
        n = 40
        rng = np.random.default_rng(42)
        data = pd.DataFrame(
            {
                "company_code": [f"C{i % 10}" for i in range(n)],
                "Q1.9": [(i % 4) + 1 for i in range(n)],
                "Q1.12": [(i % 2) + 1 for i in range(n)],
                "Q1.8": rng.integers(1, 20, size=n).astype(float),
                "Q1.10": rng.integers(10, 500, size=n).astype(float),
            }
        )
        data.loc[0, "Q1.8"] = -1.0  # Do not know -> should become NaN
        data.loc[1, "Q1.9"] = -1.0  # Do not know -> should become NaN

        x = pd.Series(rng.normal(3.0, 0.5, size=n))
        y = 1.5 + 0.6 * x + rng.normal(0, 0.2, size=n)

        reg_df, controls = prepare_regression_frame(
            data, x, y, categorical_controls=["Q1.9", "Q1.12"], numeric_controls=["Q1.8", "Q1.10"]
        )
        # Raw Q1.9 and Q1.12 must not appear as continuous columns; dummies must appear instead.
        self.assertNotIn("Q1.9", controls)
        self.assertNotIn("Q1.12", controls)
        self.assertTrue(any(c.startswith("Q1.9_") for c in controls))
        self.assertTrue(any(c.startswith("Q1.12_") for c in controls))
        # Rows 0 and 1 had -1 in controls and must be excluded.
        self.assertEqual(len(reg_df), n - 2)

        res = clustered_ols(reg_df, "Y", "X", controls, min_obs=20, min_clusters=5)
        self.assertEqual(res["status"], "TESTED")
        self.assertIn("ordinary_se", res)
        self.assertIn("spearman_rho", res)

    def test_measurement_quality_score_distinguishes_alpha(self):
        high = _score_measurement_quality(0.82, 0.75, is_single_item=False)
        low = _score_measurement_quality(0.38, 0.72, is_single_item=False)
        self.assertGreater(high, low)

    def test_cronbach_alpha_constant_items_returns_nan(self):
        df = pd.DataFrame({"a": [3, 3, 3, 3], "b": [3, 3, 3, 3]})
        self.assertTrue(np.isnan(cronbach_alpha(df)))


if __name__ == "__main__":
    unittest.main()
