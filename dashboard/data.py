"""Pure data-loading, filtering, and aggregation helpers."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Iterable

import numpy as np
import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data" / "processed"
BPS_PATH = DATA_DIR / "bps_facilities_2024.csv.gz"
IESO_HOURLY_PATH = DATA_DIR / "ieso_hourly_2024.csv.gz"
IESO_MONTHLY_GENERATION_PATH = DATA_DIR / "ieso_generation_monthly_2024.csv.gz"
IESO_DEMAND_COMPARISON_PATH = DATA_DIR / "ieso_demand_monthly_2024_2026.csv.gz"
IESO_GENERATION_COMPARISON_PATH = DATA_DIR / "ieso_generation_monthly_2024_2026.csv.gz"
IESO_PRICE_COMPARISON_PATH = DATA_DIR / "ieso_price_monthly_2024_2026.csv.gz"
IESO_MATCHED_SUMMARY_PATH = DATA_DIR / "ieso_matched_h1_summary_2024_2026.csv.gz"
MANIFEST_PATH = DATA_DIR / "data_manifest.json"

FUEL_COLUMNS = {
    "Nuclear": "nuclear_mwh",
    "Hydro": "hydro_mwh",
    "Gas": "gas_mwh",
    "Wind": "wind_mwh",
    "Solar": "solar_mwh",
    "Biofuel": "biofuel_mwh",
}


def load_bps_snapshot(path: Path = BPS_PATH) -> pd.DataFrame:
    frame = pd.read_csv(path, compression="gzip")
    boolean_columns = [
        "included_adjusted",
        "included_eui_benchmark",
        "included_ghg_benchmark",
        "top5_ghg",
        "top10_peer_eui",
    ]
    for column in boolean_columns:
        if frame[column].dtype != bool:
            frame[column] = frame[column].astype(str).str.lower().eq("true")
    return frame


def load_ieso_hourly(path: Path = IESO_HOURLY_PATH) -> pd.DataFrame:
    frame = pd.read_csv(path, compression="gzip", parse_dates=["timestamp", "date"])
    frame["month_name"] = frame["timestamp"].dt.month_name().str.slice(stop=3)
    return frame


def load_ieso_monthly_generation(path: Path = IESO_MONTHLY_GENERATION_PATH) -> pd.DataFrame:
    return pd.read_csv(path, compression="gzip")


def load_ieso_demand_comparison(path: Path = IESO_DEMAND_COMPARISON_PATH) -> pd.DataFrame:
    """Load the compact 2024–2026 monthly Ontario-demand comparison."""

    frame = pd.read_csv(
        path,
        compression="gzip",
        parse_dates=["month_start", "peak_timestamp"],
    )
    for column in ["is_complete_month", "is_matched_ytd"]:
        if frame[column].dtype != bool:
            frame[column] = frame[column].astype(str).str.lower().eq("true")
    return frame


def load_ieso_generation_comparison(
    path: Path = IESO_GENERATION_COMPARISON_PATH,
) -> pd.DataFrame:
    """Load monthly reported generator output by fuel for 2024–2026."""

    frame = pd.read_csv(path, compression="gzip", parse_dates=["month_start"])
    if frame["is_matched_ytd"].dtype != bool:
        frame["is_matched_ytd"] = frame["is_matched_ytd"].astype(str).str.lower().eq("true")
    return frame


def load_ieso_price_comparison(path: Path = IESO_PRICE_COMPARISON_PATH) -> pd.DataFrame:
    """Load regime-aware monthly HOEP and OEMP observations."""

    frame = pd.read_csv(path, compression="gzip", parse_dates=["month_start"])
    for column in ["is_matched_ytd", "is_market_renewal_boundary"]:
        if frame[column].dtype != bool:
            frame[column] = frame[column].astype(str).str.lower().eq("true")
    return frame


def load_ieso_matched_summary(path: Path = IESO_MATCHED_SUMMARY_PATH) -> pd.DataFrame:
    """Load matched January–June grid indicators for 2024, 2025, and 2026."""

    return pd.read_csv(
        path,
        compression="gzip",
        parse_dates=["period_start", "period_end", "peak_timestamp"],
    )


def load_manifest(path: Path = MANIFEST_PATH) -> dict[str, object]:
    return json.loads(path.read_text(encoding="utf-8"))


def _selected_mask(series: pd.Series, selected: Iterable[str] | None) -> pd.Series:
    values = list(selected or [])
    if not values:
        return pd.Series(True, index=series.index)
    return series.isin(values)


def filter_bps(
    frame: pd.DataFrame,
    *,
    sectors: Iterable[str] | None = None,
    property_types: Iterable[str] | None = None,
    cities: Iterable[str] | None = None,
    organization_query: str = "",
    adjusted_only: bool = True,
) -> pd.DataFrame:
    mask = (
        _selected_mask(frame["sector"], sectors)
        & _selected_mask(frame["property_type"], property_types)
        & _selected_mask(frame["city"], cities)
    )
    if adjusted_only:
        mask &= frame["included_adjusted"]
    query = organization_query.strip()
    if query:
        mask &= frame["organization"].str.contains(query, case=False, na=False, regex=False)
    return frame.loc[mask].copy()


def portfolio_metrics(frame: pd.DataFrame) -> dict[str, float | int]:
    eui = frame.loc[frame["included_eui_benchmark"], "eui_ekwh_sqft"]
    ghgi = frame.loc[frame["included_ghg_benchmark"], "ghgi_kg_m2"]
    return {
        "facilities": int(frame["property_id"].nunique()),
        "organizations": int(frame["organization"].nunique()),
        "gfa_m2": float(frame["gfa_m2"].sum(min_count=1)),
        "site_energy_gj": float(frame["site_energy_gj"].sum(min_count=1)),
        "ghg_tco2e": float(frame["ghg_tco2e"].sum(min_count=1)),
        "median_eui": float(eui.median()) if not eui.empty else np.nan,
        "median_ghgi": float(ghgi.median()) if not ghgi.empty else np.nan,
    }


def sector_summary(frame: pd.DataFrame) -> pd.DataFrame:
    grouped = frame.groupby("sector", dropna=False)
    summary = grouped.agg(
        facilities=("property_id", "nunique"),
        organizations=("organization", "nunique"),
        gfa_m2=("gfa_m2", "sum"),
        site_energy_gj=("site_energy_gj", "sum"),
        ghg_tco2e=("ghg_tco2e", "sum"),
    ).reset_index()

    eui = (
        frame.loc[frame["included_eui_benchmark"]]
        .groupby("sector")["eui_ekwh_sqft"]
        .median()
        .rename("median_eui")
    )
    summary = summary.merge(eui, on="sector", how="left")
    for value_column, share_column in [
        ("gfa_m2", "gfa_share"),
        ("site_energy_gj", "energy_share"),
        ("ghg_tco2e", "ghg_share"),
    ]:
        total = summary[value_column].sum()
        summary[share_column] = summary[value_column] / total if total else 0.0
    return summary.sort_values("ghg_tco2e", ascending=False).reset_index(drop=True)


def bps_energy_mix(frame: pd.DataFrame) -> pd.DataFrame:
    working = frame.copy()
    working["district_energy_gj"] = working[
        ["district_steam_gj", "district_hot_water_gj", "district_chilled_water_gj"]
    ].sum(axis=1, min_count=1)
    working["other_fuels_gj"] = (
        working["tracked_energy_gj"]
        - working["electricity_gj"].fillna(0)
        - working["natural_gas_gj"].fillna(0)
        - working["district_energy_gj"].fillna(0)
    ).clip(lower=0)
    working["unallocated_gj"] = (
        working["site_energy_gj"] - working["tracked_energy_gj"]
    ).clip(lower=0)

    value_columns = {
        "Electricity": "electricity_gj",
        "Natural gas": "natural_gas_gj",
        "District energy": "district_energy_gj",
        "Other fuels": "other_fuels_gj",
        "Unallocated / difference": "unallocated_gj",
    }
    grouped = working.groupby("sector")[list(value_columns.values())].sum(min_count=1).reset_index()
    long = grouped.melt(id_vars="sector", var_name="component_column", value_name="energy_gj")
    reverse_lookup = {value: key for key, value in value_columns.items()}
    long["component"] = long["component_column"].map(reverse_lookup)
    totals = long.groupby("sector")["energy_gj"].transform("sum")
    long["share"] = long["energy_gj"].div(totals.where(totals.ne(0)))
    return long[["sector", "component", "energy_gj", "share"]]


def grid_daily(hourly: pd.DataFrame) -> pd.DataFrame:
    return (
        hourly.groupby("date", as_index=False)
        .agg(
            ontario_energy_gwh=("ontario_demand_mw", lambda values: values.sum() / 1_000),
            average_demand_mw=("ontario_demand_mw", "mean"),
            peak_demand_mw=("ontario_demand_mw", "max"),
            average_hoep_cad_mwh=("hoep_cad_mwh", "mean"),
            minimum_hoep_cad_mwh=("hoep_cad_mwh", "min"),
            maximum_hoep_cad_mwh=("hoep_cad_mwh", "max"),
        )
        .sort_values("date")
        .reset_index(drop=True)
    )


def grid_monthly(hourly: pd.DataFrame) -> pd.DataFrame:
    records: list[dict[str, float | int | str]] = []
    for month, group in hourly.groupby("month", sort=True):
        demand = group["ontario_demand_mw"]
        weighted_hoep = np.average(group["hoep_cad_mwh"], weights=demand)
        records.append(
            {
                "month": int(month),
                "month_name": group["timestamp"].dt.month_name().iloc[0],
                "ontario_energy_gwh": float(demand.sum() / 1_000),
                "average_demand_mw": float(demand.mean()),
                "peak_demand_mw": float(demand.max()),
                "average_hoep_cad_mwh": float(group["hoep_cad_mwh"].mean()),
                "weighted_hoep_cad_mwh": float(weighted_hoep),
            }
        )
    return pd.DataFrame.from_records(records)


def grid_metrics(hourly: pd.DataFrame, monthly_generation: pd.DataFrame) -> dict[str, object]:
    peak_index = hourly["ontario_demand_mw"].idxmax()
    peak_row = hourly.loc[peak_index]
    weighted_hoep = np.average(hourly["hoep_cad_mwh"], weights=hourly["ontario_demand_mw"])
    annual_generation = monthly_generation.groupby("fuel")["energy_gwh"].sum()
    selected_non_fossil = annual_generation.reindex(["Nuclear", "Hydro", "Wind", "Solar"]).sum()
    total_generation = annual_generation.sum()
    return {
        "ontario_energy_twh": float(hourly["ontario_demand_mw"].sum() / 1_000_000),
        "peak_demand_mw": float(peak_row["ontario_demand_mw"]),
        "peak_timestamp": peak_row["timestamp"],
        "weighted_hoep_cad_mwh": float(weighted_hoep),
        "nuclear_hydro_wind_solar_share": float(selected_non_fossil / total_generation),
    }
