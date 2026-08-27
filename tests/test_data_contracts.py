from __future__ import annotations

import unittest

import pandas as pd

from dashboard.data import (
    filter_bps,
    grid_metrics,
    load_bps_snapshot,
    load_ieso_hourly,
    load_ieso_monthly_generation,
    load_manifest,
    portfolio_metrics,
)


class DashboardDataContractTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.bps = load_bps_snapshot()
        cls.ieso = load_ieso_hourly()
        cls.monthly_generation = load_ieso_monthly_generation()

    def test_bps_adjusted_regression_metrics(self) -> None:
        self.assertEqual(len(self.bps), 11_857)
        adjusted = self.bps.loc[self.bps["included_adjusted"]]
        self.assertEqual(len(adjusted), 11_856)

        metrics = portfolio_metrics(adjusted)
        self.assertAlmostEqual(metrics["site_energy_gj"], 59_879_834.6, places=1)
        self.assertAlmostEqual(metrics["ghg_tco2e"], 1_890_605.37, places=2)
        self.assertAlmostEqual(metrics["median_eui"], 23.539847, places=5)

    def test_bps_filters_are_composable(self) -> None:
        filtered = filter_bps(
            self.bps,
            sectors=["Public Hospital"],
            cities=["Toronto"],
            adjusted_only=True,
        )
        self.assertGreater(len(filtered), 0)
        self.assertEqual(set(filtered["sector"]), {"Public Hospital"})
        self.assertEqual(set(filtered["city"]), {"Toronto"})
        self.assertTrue(filtered["included_adjusted"].all())

    def test_ieso_hourly_coverage_and_kpis(self) -> None:
        self.assertEqual(len(self.ieso), 8_784)
        self.assertFalse(self.ieso["timestamp"].duplicated().any())
        self.assertEqual(self.ieso["timestamp"].min(), pd.Timestamp("2024-01-01 00:00:00"))
        self.assertEqual(self.ieso["timestamp"].max(), pd.Timestamp("2024-12-31 23:00:00"))
        self.assertFalse(self.ieso.isna().any().any())

        metrics = grid_metrics(self.ieso, self.monthly_generation)
        self.assertAlmostEqual(metrics["ontario_energy_twh"], 140.417171, places=6)
        self.assertEqual(metrics["peak_demand_mw"], 23_852)
        self.assertEqual(metrics["peak_timestamp"], pd.Timestamp("2024-06-19 16:00:00"))
        self.assertAlmostEqual(metrics["weighted_hoep_cad_mwh"], 33.7443348, places=5)

    def test_monthly_generation_contract(self) -> None:
        self.assertEqual(len(self.monthly_generation), 72)
        self.assertEqual(self.monthly_generation["month"].nunique(), 12)
        self.assertEqual(
            set(self.monthly_generation["fuel"]),
            {"Nuclear", "Hydro", "Gas", "Wind", "Solar", "Biofuel"},
        )
        self.assertAlmostEqual(self.monthly_generation["energy_gwh"].sum(), 156_884.27, places=2)

    def test_manifest_declares_no_runtime_network_access(self) -> None:
        manifest = load_manifest()
        self.assertEqual(manifest["snapshot_year"], 2024)
        self.assertFalse(manifest["runtime_network_access"])
        self.assertEqual(manifest["bps"]["rows"], 11_857)
        self.assertEqual(manifest["ieso"]["rows"], 8_784)
        self.assertEqual(len(manifest["ieso"]["sources"]), 4)


if __name__ == "__main__":
    unittest.main()

