from __future__ import annotations

import json
import unittest
from pathlib import Path

import pandas as pd

from scripts.prepare_dashboard_data import parse_oemp_weighted_monthly


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data" / "processed"


class IESOMultiYearSnapshotTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.demand = pd.read_csv(
            DATA_DIR / "ieso_demand_monthly_2024_2026.csv.gz",
            parse_dates=["month_start", "peak_timestamp"],
        )
        cls.generation = pd.read_csv(
            DATA_DIR / "ieso_generation_monthly_2024_2026.csv.gz",
            parse_dates=["month_start"],
        )
        cls.price = pd.read_csv(
            DATA_DIR / "ieso_price_monthly_2024_2026.csv.gz",
            parse_dates=["month_start"],
        )
        cls.summary = pd.read_csv(
            DATA_DIR / "ieso_matched_h1_summary_2024_2026.csv.gz",
            parse_dates=["period_start", "period_end", "peak_timestamp"],
        )
        cls.manifest = json.loads(
            (DATA_DIR / "data_manifest.json").read_text(encoding="utf-8")
        )

    def test_demand_uses_completed_month_cutoff_and_exposes_source_gap(self) -> None:
        self.assertEqual(len(self.demand), 30)
        self.assertEqual(
            self.demand.groupby("year")["month"].max().to_dict(),
            {2024: 12, 2025: 12, 2026: 6},
        )
        self.assertEqual(self.demand["missing_hours"].sum(), 1)
        incomplete = self.demand.loc[~self.demand["is_complete_month"]]
        self.assertEqual(len(incomplete), 1)
        self.assertEqual(
            (int(incomplete.iloc[0]["year"]), int(incomplete.iloc[0]["month"])),
            (2025, 5),
        )
        self.assertEqual(int(incomplete.iloc[0]["hours_observed"]), 743)
        self.assertEqual(int(incomplete.iloc[0]["hours_expected"]), 744)

    def test_generation_has_six_fuels_for_every_retained_month(self) -> None:
        self.assertEqual(len(self.generation), 180)
        self.assertEqual(
            set(self.generation["fuel"]),
            {"Nuclear", "Hydro", "Gas", "Wind", "Solar", "Biofuel"},
        )
        self.assertTrue(
            self.generation.groupby(["year", "month"])["fuel"].nunique().eq(6).all()
        )
        self.assertEqual(
            self.generation.groupby("year")["month"].nunique().to_dict(),
            {2024: 12, 2025: 12, 2026: 6},
        )

    def test_price_regimes_are_explicit_and_do_not_overlap(self) -> None:
        self.assertEqual(len(self.price), 30)
        legacy = self.price.loc[self.price["comparability_group"].eq("legacy_hoep")]
        renewed = self.price.loc[self.price["comparability_group"].eq("renewed_oemp")]
        self.assertEqual(legacy["month_start"].max(), pd.Timestamp("2025-04-01"))
        self.assertEqual(renewed["month_start"].min(), pd.Timestamp("2025-05-01"))
        self.assertTrue(legacy["da_ozp_cad_mwh"].isna().all())
        self.assertTrue(legacy["lfda_cad_mwh"].isna().all())
        self.assertTrue(
            (
                renewed["da_ozp_cad_mwh"]
                + renewed["lfda_cad_mwh"]
                - renewed["price_cad_mwh"]
            ).abs().lt(0.02).all()
        )
        boundary = self.price.loc[self.price["is_market_renewal_boundary"]]
        self.assertEqual(len(boundary), 1)
        self.assertEqual(boundary.iloc[0]["month_start"], pd.Timestamp("2025-05-01"))
        self.assertEqual(
            set(self.price.loc[self.price["year"].eq(2025) & self.price["is_matched_ytd"], "comparability_group"]),
            {"legacy_hoep", "renewed_oemp"},
        )

    def test_matched_h1_summary_is_regression_stable(self) -> None:
        self.assertEqual(list(self.summary["year"]), [2024, 2025, 2026])
        energy = self.summary.set_index("year")["ontario_energy_twh"]
        self.assertAlmostEqual(float(energy.loc[2024]), 68.510935, places=6)
        self.assertAlmostEqual(float(energy.loc[2025]), 70.969919, places=6)
        self.assertAlmostEqual(float(energy.loc[2026]), 72.583247, places=6)
        peaks = self.summary.set_index("year")["peak_demand_mw"].to_dict()
        self.assertEqual(peaks, {2024: 23_852.0, 2025: 24_862.0, 2026: 23_526.0})
        coverage = self.summary.set_index("year")["demand_coverage_ratio"]
        self.assertEqual(float(coverage.loc[2024]), 1.0)
        self.assertLess(float(coverage.loc[2025]), 1.0)
        self.assertEqual(float(coverage.loc[2026]), 1.0)

    def test_manifest_documents_cutoff_sources_and_price_break(self) -> None:
        self.assertEqual(self.manifest["schema_version"], 2)
        self.assertFalse(self.manifest["runtime_network_access"])
        comparison = self.manifest["ieso"]["comparison"]
        self.assertEqual(comparison["complete_month_cutoff"], "2026-06-30")
        self.assertEqual(comparison["price_regime_boundary"], "2025-05-01")
        self.assertEqual(comparison["rows"]["monthly_demand"], 30)
        self.assertEqual(comparison["rows"]["monthly_generation"], 180)
        self.assertEqual(comparison["rows"]["monthly_price"], 30)
        self.assertEqual(len(comparison["sources"]), 9)
        for source in comparison["sources"].values():
            self.assertRegex(source["sha256"], r"^[0-9a-f]{64}$")
            self.assertTrue(source["url"].startswith("https://"))

    def test_oemp_parser_selects_weighted_not_arithmetic_table(self) -> None:
        payload = b"""
        <div id="AA"><table>
          <tr><th>Date</th><th>DA-OZP</th><th>LFDA</th><th>Ontario Price (OEMP)</th></tr>
          <tr><td>Jun 2026</td><td>10.00</td><td>0.50</td><td>10.50</td></tr>
        </table></div>
        <div id="WA"><table>
          <tr><th>Date</th><th>DA-OZP</th><th>LFDA</th><th>Ontario Price (OEMP)</th></tr>
          <tr><td>Jun 2026</td><td>20.00</td><td>0.50</td><td>20.50</td></tr>
        </table></div>
        """
        parsed = parse_oemp_weighted_monthly(payload)
        self.assertEqual(len(parsed), 1)
        self.assertEqual(float(parsed.iloc[0]["price_cad_mwh"]), 20.5)


if __name__ == "__main__":
    unittest.main()
