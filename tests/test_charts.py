from __future__ import annotations

import unittest

import pandas as pd

from dashboard.charts import facility_scatter_figure


def facility_rows(sector: str, count: int, start: int = 0) -> pd.DataFrame:
    values = range(start + 1, start + count + 1)
    return pd.DataFrame(
        {
            "included_eui_benchmark": [True] * count,
            "eui_ekwh_sqft": [float(value) for value in values],
            "ghg_tco2e": [float(value * 2) for value in values],
            "site_energy_gj": [float(value * 10) for value in values],
            "sector": [sector] * count,
            "facility_name": [f"Facility {value}" for value in values],
            "organization": ["Test organization"] * count,
            "property_type": ["Test property"] * count,
            "city": ["Toronto"] * count,
        }
    )


class FacilityScatterFigureTests(unittest.TestCase):
    def test_uses_one_independent_log_scale_panel_per_sector(self) -> None:
        frame = pd.concat(
            [
                facility_rows("Municipal", 5),
                facility_rows("Public Hospital", 4, start=10),
            ],
            ignore_index=True,
        )

        figure = facility_scatter_figure(frame)

        self.assertEqual(len(figure.data), 2)
        self.assertEqual({trace.type for trace in figure.data}, {"scattergl"})
        self.assertEqual({trace.name for trace in figure.data}, {"Municipal", "Public Hospital"})
        self.assertTrue(all(not trace.showlegend for trace in figure.data))
        self.assertEqual(figure.layout.xaxis.type, "log")
        self.assertEqual(figure.layout.xaxis2.type, "log")
        self.assertEqual(figure.layout.yaxis.type, "log")
        self.assertEqual(figure.layout.yaxis2.type, "log")
        titles = {annotation.text for annotation in figure.layout.annotations}
        self.assertIn("Municipal · 5 facilities shown", titles)
        self.assertIn("Public Hospital · 4 facilities shown", titles)

    def test_sampling_balances_sectors_and_keeps_each_largest_emitter(self) -> None:
        frame = pd.concat(
            [
                facility_rows("Municipal", 1_000),
                facility_rows("Post-Secondary", 100, start=2_000),
                facility_rows("Public Hospital", 50, start=4_000),
            ],
            ignore_index=True,
        )

        figure = facility_scatter_figure(frame, max_points=300)

        trace_sizes = {trace.name: len(trace.x) for trace in figure.data}
        self.assertEqual(trace_sizes, {"Municipal": 150, "Post-Secondary": 100, "Public Hospital": 50})
        self.assertEqual(sum(trace_sizes.values()), 300)
        largest_by_sector = frame.groupby("sector")["eui_ekwh_sqft"].max().to_dict()
        for trace in figure.data:
            self.assertIn(largest_by_sector[trace.name], set(trace.x))

    def test_empty_selection_renders_an_explanatory_state(self) -> None:
        frame = facility_rows("Municipal", 2)
        frame["included_eui_benchmark"] = False

        figure = facility_scatter_figure(frame)

        self.assertEqual(len(figure.data), 0)
        self.assertIn("No facilities", figure.layout.annotations[0].text)


if __name__ == "__main__":
    unittest.main()
