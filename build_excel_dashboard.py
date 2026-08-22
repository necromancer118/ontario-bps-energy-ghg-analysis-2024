# -*- coding: utf-8 -*-
"""Build a presentation-ready Excel dashboard for the 2024 Ontario BPS data.

The workbook deliberately keeps two views of the data:

1. Raw reported values.
2. A sensitivity-adjusted view that temporarily isolates only catastrophic
   magnitude anomalies.  The source values are never overwritten or imputed.

Intensity metrics are recalculated from Site Energy / GHG and the
self-reported gross floor area.  Records with self-reported GFA below 10 m2
remain in portfolio totals but are not used for building-intensity benchmarks.
"""

from __future__ import annotations

import math
import os
import re
from datetime import datetime
from pathlib import Path
from typing import Iterable

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, BarChart3D, DoughnutChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


BASE_DIR = Path(__file__).resolve().parent
SOURCE_PATH = BASE_DIR / "Data1.xlsx"
OUTPUT_DIR = BASE_DIR / "excel_outputs"
DEFAULT_OUTPUT_PATH = OUTPUT_DIR / "BPS_2024_Energy_GHG_Dashboard_English.xlsx"
OUTPUT_PATH = Path(os.environ.get("BPS_DASHBOARD_OUTPUT", str(DEFAULT_OUTPUT_PATH)))

GJ_M2_TO_EKWH_SQFT = 25.8064
CRITICAL_SITE_ENERGY_GJ = 100_000_000
CRITICAL_GHG_TCO2E = 1_000_000
MIN_BENCHMARK_AREA_M2 = 10

NAVY = "16324F"
TEAL = "0F766E"
GREEN = "2A9D8F"
BLUE = "3A86FF"
ORANGE = "F4A261"
RED = "E76F51"
PURPLE = "7656A3"
GOLD = "E9C46A"
LIGHT_BLUE = "EAF2F8"
LIGHT_GREEN = "E8F5F2"
LIGHT_ORANGE = "FFF2E6"
LIGHT_RED = "FDECEA"
LIGHT_GREY = "F4F7FA"
MID_GREY = "D7DEE7"
WHITE = "FFFFFF"
TEXT = "243447"

THIN_GREY = Side(style="thin", color=MID_GREY)
MEDIUM_NAVY = Side(style="medium", color=NAVY)


COL = {
    "Year": "year",
    "Sector": "sector",
    "Subsector": "subsector",
    "Organization": "organization",
    "Property Name": "property_name",
    "Primary Property Type - Self Selected": "property_type",
    "Portfolio Manager Property ID": "property_id",
    "Portfolio Manager Parent Property ID": "parent_property_id",
    "Parent Property Name": "parent_property_name",
    "Year Ending": "year_ending",
    "Address": "address",
    "City": "city",
    "Postal Code": "postal_code",
    "Property GFA - Self-Reported (m\u00b2)": "floor_area_m2",
    "Number of Buildings": "building_count",
    "Electricity Use - Grid Purchase (kWh)": "electricity_kwh",
    "Electricity Use - Grid Purchase (GJ)": "electricity_gj",
    "Natural Gas Use (therms)": "natural_gas_therms",
    "Natural Gas Use (GJ)": "natural_gas_gj",
    "Fuel Oil #1 Use (GJ)": "fuel_oil_1_gj",
    "Fuel Oil #2 Use (GJ)": "fuel_oil_2_gj",
    "Fuel Oil #4 Use (GJ)": "fuel_oil_4_gj",
    "Fuel Oil #5 & 6 Use (GJ)": "fuel_oil_5_6_gj",
    "Diesel Use (GJ)": "diesel_gj",
    "Kerosene Use (GJ)": "kerosene_gj",
    "Propane Use (GJ)": "propane_gj",
    "District Steam Use (GJ)": "district_steam_gj",
    "District Hot Water Use (GJ)": "district_hot_water_gj",
    "District Chilled Water Use (GJ)": "district_chilled_water_gj",
    "Wood Use (GJ)": "wood_gj",
    "Site Energy Use (GJ)": "site_energy_gj",
    "Source Energy Use (GJ)": "source_energy_gj",
    "Site EUI (GJ/m\u00b2)": "reported_site_eui_gj_m2",
    "Site EUI (ekWh/sqft)": "reported_site_eui_ekwh_sqft",
    "Source EUI (GJ/m\u00b2)": "reported_source_eui_gj_m2",
    "Source EUI (ekWh/sqft)": "reported_source_eui_ekwh_sqft",
    "Weather Normalized Site Energy Use (GJ)": "weather_norm_site_energy_gj",
    "Weather Normalized Source Energy Use (GJ)": "weather_norm_source_energy_gj",
    "Total (Location-Based) GHG Emissions (Metric Tons CO2e)": "ghg_emissions_tco2e",
    "Total (Location-Based) GHG Emissions Intensity (kgCO2e/m\u00b2)": "reported_ghg_intensity_kg_m2",
    "List of All Property Use Types (GFA) (m\u00b2)": "property_use_gfa_text",
    "Largest Property Use Type": "largest_property_use_type",
    "Report Submission Date": "report_submission_date",
    "Data Quality Checker Run?": "data_quality_checker_run",
    "Data Quality Checker - Date Run": "data_quality_checker_date",
}

NUMERIC_COLS = [
    "year",
    "floor_area_m2",
    "building_count",
    "electricity_kwh",
    "electricity_gj",
    "natural_gas_therms",
    "natural_gas_gj",
    "fuel_oil_1_gj",
    "fuel_oil_2_gj",
    "fuel_oil_4_gj",
    "fuel_oil_5_6_gj",
    "diesel_gj",
    "kerosene_gj",
    "propane_gj",
    "district_steam_gj",
    "district_hot_water_gj",
    "district_chilled_water_gj",
    "wood_gj",
    "site_energy_gj",
    "source_energy_gj",
    "reported_site_eui_gj_m2",
    "reported_site_eui_ekwh_sqft",
    "reported_source_eui_gj_m2",
    "reported_source_eui_ekwh_sqft",
    "weather_norm_site_energy_gj",
    "weather_norm_source_energy_gj",
    "ghg_emissions_tco2e",
    "reported_ghg_intensity_kg_m2",
]

ENERGY_COMPONENT_COLS = [
    "electricity_gj",
    "natural_gas_gj",
    "fuel_oil_1_gj",
    "fuel_oil_2_gj",
    "fuel_oil_4_gj",
    "fuel_oil_5_6_gj",
    "diesel_gj",
    "kerosene_gj",
    "propane_gj",
    "district_steam_gj",
    "district_hot_water_gj",
    "district_chilled_water_gj",
    "wood_gj",
]

OTHER_FUEL_COLS = [
    "fuel_oil_1_gj",
    "fuel_oil_2_gj",
    "fuel_oil_4_gj",
    "fuel_oil_5_6_gj",
    "diesel_gj",
    "kerosene_gj",
    "propane_gj",
    "wood_gj",
]

DISTRICT_COLS = [
    "district_steam_gj",
    "district_hot_water_gj",
    "district_chilled_water_gj",
]


def safe_divide(numerator: pd.Series, denominator: pd.Series) -> pd.Series:
    """Vectorized divide that returns NaN when the denominator is non-positive."""
    numerator = pd.to_numeric(numerator, errors="coerce")
    denominator = pd.to_numeric(denominator, errors="coerce")
    result = pd.Series(np.nan, index=numerator.index, dtype="float64")
    valid = denominator.gt(0) & numerator.notna()
    result.loc[valid] = numerator.loc[valid] / denominator.loc[valid]
    return result


AREA_PATTERN = re.compile(r"\(([\d,]+(?:\.\d+)?)\)")


def parse_property_use_area(value: object) -> float:
    if pd.isna(value):
        return np.nan
    matches = AREA_PATTERN.findall(str(value))
    if not matches:
        return np.nan
    return float(sum(float(item.replace(",", "")) for item in matches))


def load_and_prepare() -> pd.DataFrame:
    raw = pd.read_excel(SOURCE_PATH)
    missing_columns = [name for name in COL if name not in raw.columns]
    if missing_columns:
        raise KeyError(f"Required source columns are missing: {missing_columns}")

    df = raw[list(COL)].rename(columns=COL).copy()
    df.insert(0, "source_excel_row", np.arange(len(df)) + 2)

    for col in NUMERIC_COLS:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    for col in ["year_ending", "report_submission_date", "data_quality_checker_date"]:
        df[col] = pd.to_datetime(df[col], errors="coerce", format="mixed")

    text_cols = df.select_dtypes(include=["object", "string"]).columns
    missing_tokens = {"": pd.NA, "Not Available": pd.NA, "N/A": pd.NA, "NA": pd.NA, "-": pd.NA}
    for col in text_cols:
        df[col] = df[col].astype("string").str.strip().replace(missing_tokens)

    df["property_use_gfa_m2"] = df["property_use_gfa_text"].map(parse_property_use_area)

    df["district_energy_gj"] = df[DISTRICT_COLS].sum(axis=1, min_count=1)
    df["other_fuels_gj"] = df[OTHER_FUEL_COLS].sum(axis=1, min_count=1)
    df["tracked_component_energy_gj"] = df[ENERGY_COMPONENT_COLS].sum(axis=1, min_count=1)
    df["site_minus_components_gj"] = df["site_energy_gj"] - df["tracked_component_energy_gj"]

    df["calc_site_eui_gj_m2"] = safe_divide(df["site_energy_gj"], df["floor_area_m2"])
    df["calc_site_eui_ekwh_sqft"] = df["calc_site_eui_gj_m2"] * GJ_M2_TO_EKWH_SQFT
    df["calc_ghg_intensity_kg_m2"] = safe_divide(
        df["ghg_emissions_tco2e"] * 1000,
        df["floor_area_m2"],
    )
    df["source_to_site_ratio"] = safe_divide(df["source_energy_gj"], df["site_energy_gj"])

    calc_eui = df["calc_site_eui_gj_m2"]
    calc_ghgi = df["calc_ghg_intensity_kg_m2"]
    df["reported_eui_relative_diff"] = safe_divide(
        (df["reported_site_eui_gj_m2"] - calc_eui).abs(),
        calc_eui.abs(),
    )
    df["reported_ghgi_relative_diff"] = safe_divide(
        (df["reported_ghg_intensity_kg_m2"] - calc_ghgi).abs(),
        calc_ghgi.abs(),
    )
    df["self_vs_use_gfa_relative_diff"] = safe_divide(
        (df["floor_area_m2"] - df["property_use_gfa_m2"]).abs(),
        df["floor_area_m2"].abs(),
    )
    df["component_relative_diff"] = safe_divide(
        df["site_minus_components_gj"].abs(),
        df["site_energy_gj"].abs(),
    )
    df["electricity_unit_relative_diff"] = safe_divide(
        (df["electricity_gj"] - df["electricity_kwh"] * 0.0036).abs(),
        df["electricity_gj"].abs(),
    )
    df["gas_unit_relative_diff"] = safe_divide(
        (df["natural_gas_gj"] - df["natural_gas_therms"] * 0.1055).abs(),
        df["natural_gas_gj"].abs(),
    )

    duplicate_keys = ["organization", "property_name", "address", "floor_area_m2"]
    has_duplicate_keys = df[duplicate_keys].notna().all(axis=1)
    df["candidate_duplicate_flag"] = has_duplicate_keys & df.duplicated(duplicate_keys, keep=False)

    df["critical_extreme_flag"] = (
        df["site_energy_gj"].gt(CRITICAL_SITE_ENERGY_GJ)
        | df["ghg_emissions_tco2e"].gt(CRITICAL_GHG_TCO2E)
    )
    df["floor_area_nonpositive_flag"] = df["floor_area_m2"].isna() | df["floor_area_m2"].le(0)
    df["floor_area_small_flag"] = df["floor_area_m2"].gt(0) & df["floor_area_m2"].lt(MIN_BENCHMARK_AREA_M2)
    df["missing_site_energy_flag"] = df["site_energy_gj"].isna()
    df["missing_ghg_flag"] = df["ghg_emissions_tco2e"].isna()
    df["reported_eui_mismatch_flag"] = df["reported_eui_relative_diff"].gt(0.05).fillna(False)
    df["reported_ghgi_mismatch_flag"] = df["reported_ghgi_relative_diff"].gt(0.05).fillna(False)
    df["area_basis_mismatch_flag"] = df["self_vs_use_gfa_relative_diff"].gt(0.05).fillna(False)
    df["component_mismatch_flag"] = df["component_relative_diff"].gt(0.05).fillna(False)
    df["electricity_unit_mismatch_flag"] = df["electricity_unit_relative_diff"].gt(0.02).fillna(False)
    df["gas_unit_mismatch_flag"] = df["gas_unit_relative_diff"].gt(0.02).fillna(False)
    df["dqc_run_flag"] = df["data_quality_checker_run"].str.lower().eq("yes").fillna(False)

    df["included_in_adjusted_totals"] = ~df["critical_extreme_flag"]
    df["valid_for_eui"] = (
        df["included_in_adjusted_totals"]
        & df["floor_area_m2"].ge(MIN_BENCHMARK_AREA_M2)
        & df["site_energy_gj"].gt(0)
    )
    df["valid_for_ghg_intensity"] = (
        df["included_in_adjusted_totals"]
        & df["floor_area_m2"].ge(MIN_BENCHMARK_AREA_M2)
        & df["ghg_emissions_tco2e"].ge(0)
    )

    issue_map = [
        ("critical_extreme_flag", 'Catastrophic magnitude anomaly (temporarily quarantined)'),
        ("floor_area_nonpositive_flag", 'Self-reported floor area is missing or non-positive'),
        ("floor_area_small_flag", 'Self-reported floor area is below 10 m²; excluded from intensity benchmarks'),
        ("missing_site_energy_flag", 'Site energy is missing'),
        ("missing_ghg_flag", 'GHG emissions are missing'),
        ("reported_eui_mismatch_flag", 'Reported EUI differs from Site Energy / self-reported GFA by more than 5%'),
        ("reported_ghgi_mismatch_flag", 'Reported GHG intensity differs from GHG / self-reported GFA by more than 5%'),
        ("area_basis_mismatch_flag", 'Self-reported GFA differs from property-use GFA by more than 5%'),
        ("component_mismatch_flag", 'Sum of energy components differs from site energy by more than 5%'),
        ("electricity_unit_mismatch_flag", 'Electricity kWh-to-GJ conversion differs by more than 2%'),
        ("gas_unit_mismatch_flag", 'Natural gas therms-to-GJ conversion differs by more than 2%'),
        ("candidate_duplicate_flag", 'Potential duplicate: same organization, name, address, and floor area'),
    ]
    issue_cols = [name for name, _ in issue_map]
    df["issue_count"] = df[issue_cols].sum(axis=1).astype(int)
    df["quality_reasons"] = [
        "; ".join(label for col, label in issue_map if bool(row[col]))
        for _, row in df[issue_cols].iterrows()
    ]
    df["quality_status"] = np.select(
        [df["critical_extreme_flag"], df["issue_count"].gt(0)],
        ['Quarantined - Pending Verification', 'Review Required'],
        default='No Rule-Based Issues Found',
    )

    adjusted = df["included_in_adjusted_totals"]
    ghg_valid = adjusted & df["ghg_emissions_tco2e"].notna()
    ghg_p95 = df.loc[ghg_valid, "ghg_emissions_tco2e"].quantile(0.95)
    df["high_impact_top5_flag"] = ghg_valid & df["ghg_emissions_tco2e"].ge(ghg_p95)
    df.loc[ghg_valid, "impact_percentile"] = df.loc[ghg_valid, "ghg_emissions_tco2e"].rank(pct=True)
    df.loc[df["valid_for_eui"], "peer_eui_percentile"] = (
        df.loc[df["valid_for_eui"]]
        .groupby("property_type", dropna=False)["calc_site_eui_ekwh_sqft"]
        .rank(pct=True)
    )
    peer_stats = (
        df.loc[df["valid_for_eui"]]
        .groupby("property_type", dropna=False)["calc_site_eui_ekwh_sqft"]
        .agg(peer_eui_median="median", peer_eui_sample="count")
    )
    df = df.join(peer_stats, on="property_type")
    df["peer_eui_ratio"] = safe_divide(df["calc_site_eui_ekwh_sqft"], df["peer_eui_median"])
    df["high_peer_eui_top10_flag"] = (
        df["valid_for_eui"]
        & df["peer_eui_sample"].ge(10)
        & df["peer_eui_percentile"].ge(0.90)
    )

    df.loc[ghg_valid, "emissions_rank"] = df.loc[ghg_valid, "ghg_emissions_tco2e"].rank(
        method="min", ascending=False
    )
    peer_rank_mask = df["valid_for_eui"] & df["peer_eui_sample"].ge(10)
    df.loc[peer_rank_mask, "peer_eui_rank"] = df.loc[peer_rank_mask, "peer_eui_ratio"].rank(
        method="min", ascending=False
    )
    return df


def portfolio_kpis(df: pd.DataFrame, adjusted: bool) -> dict[str, float]:
    include = df["included_in_adjusted_totals"] if adjusted else pd.Series(True, index=df.index)
    eui_valid = include & df["floor_area_m2"].ge(MIN_BENCHMARK_AREA_M2) & df["site_energy_gj"].gt(0)
    ghgi_valid = include & df["floor_area_m2"].ge(MIN_BENCHMARK_AREA_M2) & df["ghg_emissions_tco2e"].ge(0)
    ghg_values = df.loc[include, "ghg_emissions_tco2e"].dropna()
    ghg_p95 = ghg_values.quantile(0.95)
    top5_share = (
        df.loc[include & df["ghg_emissions_tco2e"].ge(ghg_p95), "ghg_emissions_tco2e"].sum()
        / ghg_values.sum()
        if ghg_values.sum() > 0
        else np.nan
    )
    return {
        "facility_count": int(include.sum()),
        "organization_count": int(df.loc[include, "organization"].nunique()),
        "city_count": int(df.loc[include, "city"].nunique()),
        "floor_area_m2": float(df.loc[include, "floor_area_m2"].sum()),
        "site_energy_gj": float(df.loc[include, "site_energy_gj"].sum()),
        "ghg_emissions_tco2e": float(df.loc[include, "ghg_emissions_tco2e"].sum()),
        "valid_eui_count": int(eui_valid.sum()),
        "median_eui_ekwh_sqft": float(df.loc[eui_valid, "calc_site_eui_ekwh_sqft"].median()),
        "weighted_eui_ekwh_sqft": float(
            df.loc[eui_valid, "site_energy_gj"].sum()
            / df.loc[eui_valid, "floor_area_m2"].sum()
            * GJ_M2_TO_EKWH_SQFT
        ),
        "valid_ghgi_count": int(ghgi_valid.sum()),
        "median_ghgi_kg_m2": float(df.loc[ghgi_valid, "calc_ghg_intensity_kg_m2"].median()),
        "weighted_ghgi_kg_m2": float(
            df.loc[ghgi_valid, "ghg_emissions_tco2e"].sum()
            * 1000
            / df.loc[ghgi_valid, "floor_area_m2"].sum()
        ),
        "top5_ghg_share": float(top5_share),
    }


def build_group_summary(df: pd.DataFrame, group_cols: list[str]) -> pd.DataFrame:
    work = df.loc[df["included_in_adjusted_totals"]].copy()
    work["eui_value"] = work["calc_site_eui_ekwh_sqft"].where(work["valid_for_eui"])
    work["eui_area"] = work["floor_area_m2"].where(work["valid_for_eui"])
    work["eui_energy"] = work["site_energy_gj"].where(work["valid_for_eui"])
    work["ghgi_value"] = work["calc_ghg_intensity_kg_m2"].where(work["valid_for_ghg_intensity"])
    work["ghgi_area"] = work["floor_area_m2"].where(work["valid_for_ghg_intensity"])
    work["ghgi_emissions"] = work["ghg_emissions_tco2e"].where(work["valid_for_ghg_intensity"])

    grouped = work.groupby(group_cols, dropna=False)
    summary = grouped.agg(
        facility_count=("source_excel_row", "size"),
        organization_count=("organization", "nunique"),
        city_count=("city", "nunique"),
        total_floor_area_m2=("floor_area_m2", "sum"),
        total_site_energy_gj=("site_energy_gj", "sum"),
        energy_valid_count=("site_energy_gj", "count"),
        total_ghg_tco2e=("ghg_emissions_tco2e", "sum"),
        ghg_valid_count=("ghg_emissions_tco2e", "count"),
        valid_eui_count=("eui_value", "count"),
        median_eui_ekwh_sqft=("eui_value", "median"),
        eui_area_m2=("eui_area", "sum"),
        eui_energy_gj=("eui_energy", "sum"),
        valid_ghgi_count=("ghgi_value", "count"),
        median_ghgi_kg_m2=("ghgi_value", "median"),
        ghgi_area_m2=("ghgi_area", "sum"),
        ghgi_emissions_tco2e=("ghgi_emissions", "sum"),
        median_source_to_site=("source_to_site_ratio", "median"),
        top5_impact_count=("high_impact_top5_flag", "sum"),
        review_count=("issue_count", lambda s: int((s > 0).sum())),
    ).reset_index()
    summary["weighted_eui_ekwh_sqft"] = (
        safe_divide(summary["eui_energy_gj"], summary["eui_area_m2"]) * GJ_M2_TO_EKWH_SQFT
    )
    summary["weighted_ghgi_kg_m2"] = (
        safe_divide(summary["ghgi_emissions_tco2e"] * 1000, summary["ghgi_area_m2"])
    )
    summary["energy_share_pct"] = summary["total_site_energy_gj"] / work["site_energy_gj"].sum()
    summary["ghg_share_pct"] = summary["total_ghg_tco2e"] / work["ghg_emissions_tco2e"].sum()
    summary["area_share_pct"] = summary["total_floor_area_m2"] / work["floor_area_m2"].sum()
    summary["energy_coverage_pct"] = summary["energy_valid_count"] / summary["facility_count"]
    summary["ghg_coverage_pct"] = summary["ghg_valid_count"] / summary["facility_count"]
    summary["emissions_to_area_ratio"] = safe_divide(summary["ghg_share_pct"], summary["area_share_pct"])
    return summary


def build_energy_mix(df: pd.DataFrame) -> pd.DataFrame:
    work = df.loc[df["included_in_adjusted_totals"]].copy()
    for col in ENERGY_COMPONENT_COLS:
        work[col] = work[col].fillna(0)
    work["district_energy_gj"] = work[DISTRICT_COLS].sum(axis=1)
    work["other_fuels_gj"] = work[OTHER_FUEL_COLS].sum(axis=1)
    work["tracked_energy_gj"] = work[["electricity_gj", "natural_gas_gj", "district_energy_gj", "other_fuels_gj"]].sum(axis=1)
    work["unallocated_energy_gj"] = (work["site_energy_gj"] - work["tracked_energy_gj"]).clip(lower=0).fillna(0)
    work["site_minus_tracked_gj"] = work["site_energy_gj"] - work["tracked_energy_gj"]

    mix = (
        work.groupby("sector", dropna=False)
        .agg(
            total_site_energy_gj=("site_energy_gj", "sum"),
            electricity_gj=("electricity_gj", "sum"),
            natural_gas_gj=("natural_gas_gj", "sum"),
            district_energy_gj=("district_energy_gj", "sum"),
            other_fuels_gj=("other_fuels_gj", "sum"),
            unallocated_energy_gj=("unallocated_energy_gj", "sum"),
            site_minus_tracked_gj=("site_minus_tracked_gj", "sum"),
        )
        .reset_index()
    )
    mix["mix_denominator_gj"] = mix[
        ["electricity_gj", "natural_gas_gj", "district_energy_gj", "other_fuels_gj", "unallocated_energy_gj"]
    ].sum(axis=1)
    for col in ["electricity_gj", "natural_gas_gj", "district_energy_gj", "other_fuels_gj", "unallocated_energy_gj"]:
        mix[col.replace("_gj", "_share_pct")] = safe_divide(mix[col], mix["mix_denominator_gj"])
    mix["component_to_site_ratio"] = safe_divide(
        mix[["electricity_gj", "natural_gas_gj", "district_energy_gj", "other_fuels_gj"]].sum(axis=1),
        mix["total_site_energy_gj"],
    )
    return mix


def bool_to_yes_no(series: pd.Series) -> pd.Series:
    return series.map({True: 'Yes', False: 'No'}).fillna("")


def create_outputs(df: pd.DataFrame) -> dict[str, pd.DataFrame | dict[str, float]]:
    raw_kpi = portfolio_kpis(df, adjusted=False)
    adj_kpi = portfolio_kpis(df, adjusted=True)

    sector = build_group_summary(df, ["sector"])
    sector_order = {"Municipal": 0, "Post-Secondary": 1, "Public Hospital": 2}
    sector["_order"] = sector["sector"].map(sector_order).fillna(99)
    sector = sector.sort_values("_order").drop(columns="_order")

    raw_sector = (
        df.groupby("sector", dropna=False)
        .agg(raw_site_energy_gj=("site_energy_gj", "sum"), raw_ghg_tco2e=("ghg_emissions_tco2e", "sum"))
        .reset_index()
    )
    sector = sector.merge(raw_sector, on="sector", how="left")

    property_type = build_group_summary(df, ["property_type"]).sort_values("total_ghg_tco2e", ascending=False)
    organization = build_group_summary(df, ["sector", "organization"]).sort_values("total_ghg_tco2e", ascending=False)
    city = build_group_summary(df, ["city"]).sort_values("total_ghg_tco2e", ascending=False)
    energy_mix = build_energy_mix(df)
    energy_mix["_order"] = energy_mix["sector"].map(sector_order).fillna(99)
    energy_mix = energy_mix.sort_values("_order").drop(columns="_order")

    property_intensity_top = (
        property_type.loc[property_type["valid_eui_count"].ge(20), [
            "property_type",
            "facility_count",
            "valid_eui_count",
            "median_eui_ekwh_sqft",
            "weighted_eui_ekwh_sqft",
            "median_ghgi_kg_m2",
        ]]
        .sort_values("median_eui_ekwh_sqft", ascending=False)
        .head(15)
    )

    impact_idx = set(
        df.loc[df["included_in_adjusted_totals"] & df["ghg_emissions_tco2e"].notna()]
        .nlargest(100, "ghg_emissions_tco2e")
        .index
    )
    peer_idx = set(
        df.loc[df["valid_for_eui"] & df["peer_eui_sample"].ge(10) & df["peer_eui_ratio"].notna()]
        .nlargest(100, "peer_eui_ratio")
        .index
    )
    priority_idx = sorted(impact_idx | peer_idx)
    priority = df.loc[priority_idx].copy()
    priority["list_category"] = [
        'High Impact + High Peer-Relative Intensity' if idx in impact_idx and idx in peer_idx else 'Top 100 by Absolute GHG Emissions' if idx in impact_idx else 'Top 100 by Peer EUI Ratio'
        for idx in priority.index
    ]
    priority = priority.sort_values(["emissions_rank", "peer_eui_rank"], na_position="last")

    pareto = (
        df.loc[df["included_in_adjusted_totals"] & df["ghg_emissions_tco2e"].notna()]
        .nlargest(20, "ghg_emissions_tco2e")
        .copy()
    )
    pareto["rank"] = np.arange(1, len(pareto) + 1)
    pareto["facility_label"] = pareto["property_name"].fillna('Unnamed Facility').str.slice(0, 42)
    pareto["cumulative_share"] = pareto["ghg_emissions_tco2e"].cumsum() / adj_kpi["ghg_emissions_tco2e"]

    quality_flag_cols = [
        "critical_extreme_flag",
        "floor_area_nonpositive_flag",
        "floor_area_small_flag",
        "missing_site_energy_flag",
        "missing_ghg_flag",
        "reported_eui_mismatch_flag",
        "reported_ghgi_mismatch_flag",
        "area_basis_mismatch_flag",
        "component_mismatch_flag",
        "electricity_unit_mismatch_flag",
        "gas_unit_mismatch_flag",
        "candidate_duplicate_flag",
    ]
    issue_specs = [
        ('Catastrophic magnitude anomaly (temporarily quarantined)', "critical_extreme_flag", 'Critical', 'Verify the unit or decimal point; exclude from official KPIs until confirmed.'),
        ('Self-Reported GFA Missing or ≤ 0', "floor_area_nonpositive_flag", 'High', 'Retain for totals but exclude from intensity analysis.'),
        ('0 < Self-Reported GFA < 10 m²', "floor_area_small_flag", 'Medium', 'Treat as a non-standard area and exclude from intensity analysis.'),
        ('Site energy is missing', "missing_site_energy_flag", 'Medium', 'Do not impute; display the valid sample count.'),
        ('GHG Emissions Missing', "missing_ghg_flag", 'Medium', 'Do not impute; display the valid sample count.'),
        ('Reported EUI Differs from Recalculated Value by > 5%', "reported_eui_mismatch_flag", 'Medium', 'Use the recalculated value based on self-reported GFA in intensity charts.'),
        ('Reported GHG Intensity Differs from Recalculated Value by > 5%', "reported_ghgi_mismatch_flag", 'Medium', 'Use the recalculated value based on self-reported GFA in intensity charts.'),
        ('Two Floor-Area Measures Differ by > 5%', "area_basis_mismatch_flag", 'Medium', 'Verify self-reported GFA against property-use GFA.'),
        ('Energy Components Differ from Site Energy by > 5%', "component_mismatch_flag", 'Medium', 'Check for undisclosed energy sources or data-entry errors.'),
        ('Electricity kWh/GJ Conversion Differs by > 2%', "electricity_unit_mismatch_flag", 'Medium', 'Verify the unit conversion.'),
        ('Natural Gas therms/GJ Conversion Differs by > 2%', "gas_unit_mismatch_flag", 'Medium', 'Verify the unit conversion.'),
        ('Potential Duplicate Records', "candidate_duplicate_flag", 'Notice', 'Different Property IDs; do not deduplicate automatically.'),
        ('Data Quality Checker Not Run', "dqc_not_run", 'Notice', 'Coverage flag only; do not exclude records on this basis.'),
    ]
    quality_rows = []
    for label, col, severity, action in issue_specs:
        mask = ~df["dqc_run_flag"] if col == "dqc_not_run" else df[col]
        quality_rows.append(
            {
                'Data Quality Issue': label,
                'Record Count': int(mask.sum()),
                'Share of All Records': float(mask.mean()),
                'Severity': severity,
                'Recommended Action': action,
            }
        )
    quality_summary = pd.DataFrame(quality_rows)

    quality_detail = df.loc[df[quality_flag_cols].any(axis=1)].copy()
    quality_detail = quality_detail.sort_values(
        ["critical_extreme_flag", "issue_count", "ghg_emissions_tco2e"],
        ascending=[False, False, False],
    )
    critical = df.loc[df["critical_extreme_flag"]].copy()

    return {
        "raw_kpi": raw_kpi,
        "adj_kpi": adj_kpi,
        "sector": sector,
        "property_type": property_type,
        "property_intensity_top": property_intensity_top,
        "organization": organization,
        "city": city,
        "energy_mix": energy_mix,
        "priority": priority,
        "pareto": pareto,
        "quality_summary": quality_summary,
        "quality_detail": quality_detail,
        "critical": critical,
    }


SECTOR_HEADERS = {
    "sector": 'Sector',
    "facility_count": 'Facility Count',
    "organization_count": 'Organization Count',
    "city_count": 'City Count',
    "total_floor_area_m2": 'Total Self-Reported GFA (m²)',
    "total_site_energy_gj": 'Adjusted Site Energy (GJ)',
    "energy_share_pct": 'Energy Share',
    "total_ghg_tco2e": 'Adjusted GHG (tCO2e)',
    "ghg_share_pct": 'GHG Share',
    "area_share_pct": 'Floor Area Share',
    "valid_eui_count": 'Valid EUI Records',
    "median_eui_ekwh_sqft": 'Median Recalculated EUI (ekWh/sqft)',
    "weighted_eui_ekwh_sqft": 'Weighted Recalculated EUI (ekWh/sqft)',
    "valid_ghgi_count": 'Valid GHG Intensity Records',
    "median_ghgi_kg_m2": 'Median Recalculated GHG Intensity (kgCO2e/m²)',
    "weighted_ghgi_kg_m2": 'Weighted Recalculated GHG Intensity (kgCO2e/m²)',
    "median_source_to_site": 'Median Source-to-Site Ratio',
    "energy_coverage_pct": 'Site Energy Coverage',
    "ghg_coverage_pct": 'GHG Coverage',
    "top5_impact_count": 'Top 5% GHG Facility Count',
    "review_count": 'Records Requiring Review',
    "emissions_to_area_ratio": 'GHG Share / Floor Area Share',
    "raw_site_energy_gj": 'Raw Site Energy (GJ)',
    "raw_ghg_tco2e": 'Raw GHG (tCO2e)',
}

PROPERTY_HEADERS = {
    "property_type": 'Property Types',
    **{key: value for key, value in SECTOR_HEADERS.items() if key not in {"sector", "raw_site_energy_gj", "raw_ghg_tco2e"}},
}

ORG_HEADERS = {
    "sector": 'Sector',
    "organization": 'Organization',
    **{key: value for key, value in SECTOR_HEADERS.items() if key not in {"sector", "raw_site_energy_gj", "raw_ghg_tco2e"}},
}

CITY_HEADERS = {
    "city": 'City',
    **{key: value for key, value in SECTOR_HEADERS.items() if key not in {"sector", "raw_site_energy_gj", "raw_ghg_tco2e"}},
}

ENERGY_MIX_HEADERS = {
    "sector": 'Sector',
    "total_site_energy_gj": 'Adjusted Site Energy (GJ)',
    "electricity_gj": 'Electricity (GJ)',
    "electricity_share_pct": 'Electricity Share',
    "natural_gas_gj": 'Natural Gas (GJ)',
    "natural_gas_share_pct": 'Natural Gas Share',
    "district_energy_gj": 'District Energy (GJ)',
    "district_energy_share_pct": 'District Energy Share',
    "other_fuels_gj": 'Other Fuels (GJ)',
    "other_fuels_share_pct": 'Other Fuels Share',
    "unallocated_energy_gj": 'Unallocated / Difference (GJ)',
    "unallocated_energy_share_pct": 'Unallocated / Difference Share',
    "site_minus_tracked_gj": 'Site Energy - Tracked Components (GJ)',
    "component_to_site_ratio": 'Tracked Components / Site Energy',
    "mix_denominator_gj": 'Energy Mix Denominator (GJ)',
}

PRIORITY_HEADERS = {
    "list_category": 'List Category',
    "emissions_rank": 'GHG Rank',
    "peer_eui_rank": 'Peer EUI Ratio Rank',
    "sector": 'Sector',
    "organization": 'Organization',
    "property_name": 'Facility Name',
    "property_type": 'Property Types',
    "city": 'City',
    "property_id": "Property ID",
    "floor_area_m2": 'Self-Reported GFA (m²)',
    "site_energy_gj": 'Site Energy (GJ)',
    "ghg_emissions_tco2e": "GHG (tCO2e)",
    "calc_site_eui_ekwh_sqft": 'Recalculated EUI (ekWh/sqft)',
    "peer_eui_median": 'Peer Median EUI',
    "peer_eui_ratio": 'Facility EUI / Peer Median',
    "calc_ghg_intensity_kg_m2": 'Recalculated GHG Intensity (kgCO2e/m²)',
    "impact_percentile": 'GHG Percentile',
    "peer_eui_percentile": 'Peer EUI Percentile',
    "quality_status": 'Quality Status',
    "quality_reasons": 'Quality Reasons',
    "source_excel_row": 'Source Excel Row',
}

QUALITY_DETAIL_HEADERS = {
    "quality_status": 'Quality Status',
    "issue_count": 'Issue Count',
    "quality_reasons": 'Quality Reasons',
    "sector": 'Sector',
    "organization": 'Organization',
    "property_name": 'Facility Name',
    "property_type": 'Property Types',
    "city": 'City',
    "property_id": "Property ID",
    "floor_area_m2": 'Self-Reported GFA (m²)',
    "property_use_gfa_m2": 'Property-Use GFA Total (m²)',
    "site_energy_gj": 'Site Energy (GJ)',
    "ghg_emissions_tco2e": "GHG (tCO2e)",
    "reported_site_eui_ekwh_sqft": 'Reported EUI (ekWh/sqft)',
    "calc_site_eui_ekwh_sqft": 'Recalculated EUI (ekWh/sqft)',
    "reported_ghg_intensity_kg_m2": 'Reported GHG Intensity (kgCO2e/m²)',
    "calc_ghg_intensity_kg_m2": 'Recalculated GHG Intensity (kgCO2e/m²)',
    "data_quality_checker_run": 'DQC Run?',
    "source_excel_row": 'Source Excel Row',
}

CLEAN_HEADERS = {
    "source_excel_row": 'Source Excel Row',
    "year": 'Year',
    "sector": 'Sector',
    "subsector": 'Subsector',
    "organization": 'Organization',
    "property_name": 'Facility Name',
    "property_type": 'Self-Selected Property Type',
    "largest_property_use_type": 'Largest Property Use Type',
    "property_id": "Property ID",
    "parent_property_id": "Parent Property ID",
    "parent_property_name": 'Parent Property Name',
    "address": 'Address',
    "city": 'City',
    "postal_code": 'Postal Code',
    "floor_area_m2": 'Self-Reported GFA (m²)',
    "property_use_gfa_m2": 'Property-Use GFA Total (m²)',
    "building_count": 'Number of Buildings',
    "electricity_kwh": 'Electricity (kWh)',
    "electricity_gj": 'Electricity (GJ)',
    "natural_gas_therms": 'Natural Gas (therms)',
    "natural_gas_gj": 'Natural Gas (GJ)',
    "fuel_oil_1_gj": 'Fuel Oil #1 (GJ)',
    "fuel_oil_2_gj": 'Fuel Oil #2 (GJ)',
    "fuel_oil_4_gj": 'Fuel Oil #4 (GJ)',
    "fuel_oil_5_6_gj": 'Fuel Oil #5 & #6 (GJ)',
    "diesel_gj": 'Diesel (GJ)',
    "kerosene_gj": 'Kerosene (GJ)',
    "propane_gj": 'Propane (GJ)',
    "district_steam_gj": 'District Steam (GJ)',
    "district_hot_water_gj": 'District Hot Water (GJ)',
    "district_chilled_water_gj": 'District Chilled Water (GJ)',
    "wood_gj": 'Wood (GJ)',
    "tracked_component_energy_gj": 'Tracked Energy Components (GJ)',
    "site_energy_gj": 'Site Energy (GJ)',
    "source_energy_gj": 'Source Energy (GJ)',
    "ghg_emissions_tco2e": "GHG (tCO2e)",
    "reported_site_eui_ekwh_sqft": 'Reported EUI (ekWh/sqft)',
    "calc_site_eui_ekwh_sqft": 'Recalculated EUI (ekWh/sqft)',
    "reported_ghg_intensity_kg_m2": 'Reported GHG Intensity (kgCO2e/m²)',
    "calc_ghg_intensity_kg_m2": 'Recalculated GHG Intensity (kgCO2e/m²)',
    "source_to_site_ratio": 'Source-to-Site Ratio',
    "included_in_adjusted_totals": 'Included in Adjusted Totals',
    "valid_for_eui": 'Included in EUI Benchmark',
    "valid_for_ghg_intensity": 'Included in GHG Intensity Benchmark',
    "high_impact_top5_flag": 'Top 5% GHG (Adjusted)',
    "high_peer_eui_top10_flag": 'Top 10% Peer EUI',
    "dqc_run_flag": 'DQC Run',
    "candidate_duplicate_flag": 'Potential Duplicate',
    "issue_count": 'Issue Count',
    "quality_status": 'Quality Status',
    "quality_reasons": 'Quality Reasons',
    "report_submission_date": 'Report Submission Date',
}


def select_and_rename(frame: pd.DataFrame, header_map: dict[str, str]) -> pd.DataFrame:
    available = [col for col in header_map if col in frame.columns]
    return frame[available].rename(columns={col: header_map[col] for col in available}).copy()


def table_ref(first_row: int, first_col: int, last_row: int, last_col: int) -> str:
    return f"{get_column_letter(first_col)}{first_row}:{get_column_letter(last_col)}{last_row}"


def add_excel_table(
    ws,
    name: str,
    header_row: int,
    first_col: int,
    last_row: int,
    last_col: int,
    style: str = "TableStyleMedium2",
) -> None:
    if last_row <= header_row:
        return
    tab = Table(displayName=name, ref=table_ref(header_row, first_col, last_row, last_col))
    tab.tableStyleInfo = TableStyleInfo(
        name=style,
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tab)


def style_title(ws, title: str, subtitle: str, last_col: int) -> None:
    last_letter = get_column_letter(max(last_col, 8))
    ws.merge_cells(f"A1:{last_letter}1")
    ws["A1"] = title
    ws["A1"].font = Font(name="Aptos", size=18, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last_letter}2")
    ws["A2"] = subtitle
    ws["A2"].font = Font(name="Aptos", size=10, color="51606F")
    ws["A2"].fill = PatternFill("solid", fgColor=LIGHT_GREY)
    ws["A2"].alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 28
    ws.sheet_view.showGridLines = False


def style_header_row(ws, row: int, first_col: int, last_col: int) -> None:
    for cell in ws.iter_cols(min_col=first_col, max_col=last_col, min_row=row, max_row=row):
        c = cell[0]
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.font = Font(name="Aptos", bold=True, color=WHITE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(bottom=MEDIUM_NAVY)
    ws.row_dimensions[row].height = 34


def autosize_columns(ws, header_row: int, last_col: int, sample_rows: int = 250) -> None:
    for col_idx in range(1, last_col + 1):
        values: list[str] = []
        max_row = min(ws.max_row, header_row + sample_rows)
        for row_idx in range(header_row, max_row + 1):
            value = ws.cell(row_idx, col_idx).value
            if value is not None:
                values.append(str(value))
        max_len = max((len(v) for v in values), default=8)
        width = min(max(max_len * 1.05 + 2, 10), 38)
        header = str(ws.cell(header_row, col_idx).value or "")
        if any(token in header for token in ['Facility Name', 'Organization', 'Quality Reasons', 'Recommended Action', 'Current Approach', 'Recommendation']):
            width = min(max(width, 24), 48)
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def apply_number_formats(ws, header_row: int, last_row: int, first_col: int, last_col: int) -> None:
    for col_idx in range(first_col, last_col + 1):
        header = str(ws.cell(header_row, col_idx).value or "")
        if any(token in header for token in ['Share', 'Rate', 'Percentile']):
            fmt = "0.0%"
        elif any(token in header for token in ['Area', 'Energy', '(GJ)', 'GHG(t', 'tCO2e']):
            fmt = "#,##0.0"
        elif any(token in header for token in ['EUI', 'Intensity', 'Ratio', 'Difference']):
            fmt = "0.00"
        elif any(token in header for token in ['Count', 'Rank', 'Row Number']):
            fmt = "#,##0"
        else:
            continue
        for row_idx in range(header_row + 1, last_row + 1):
            ws.cell(row_idx, col_idx).number_format = fmt



EDITED_COLUMN_WIDTHS: dict[str, list[tuple[int, int, float]]] = {'Instructions': [(1, 1, 24.0), (2, 10, 15.0)],
 'Executive Dashboard': [(1, 16, 12.0), (17, 17, 61.06640625), (18, 20, 31.9296875)],
 'Analysis Review': [(1, 1, 12.46484375), (2, 2, 38.0), (3, 3, 10.0), (4, 4, 23.0), (5, 5, 28.265625)],
 'Sector Summary': [(1, 1, 29.796875),
                    (2, 2, 33.06640625),
                    (3, 3, 39.19921875),
                    (4, 4, 29.86328125),
                    (5, 5, 49.0),
                    (6, 6, 45.06640625),
                    (7, 7, 32.3984375),
                    (8, 8, 42.1328125),
                    (9, 9, 30.06640625),
                    (10, 10, 36.0),
                    (11, 11, 37.1328125),
                    (12, 12, 44.59765625),
                    (13, 13, 46.86328125),
                    (14, 14, 48.1328125),
                    (15, 15, 45.86328125),
                    (16, 16, 48.1328125),
                    (17, 17, 48.265625),
                    (18, 18, 40.86328125),
                    (19, 19, 34.0),
                    (20, 20, 46.9296875),
                    (21, 21, 45.796875),
                    (22, 22, 49.46484375),
                    (23, 23, 40.19921875),
                    (24, 24, 37.265625)],
 'Property Types': [(1, 1, 38.0),
                    (2, 2, 10.0),
                    (3, 3, 24.0),
                    (4, 4, 10.0),
                    (5, 6, 19.86328125),
                    (7, 7, 24.06640625),
                    (8, 8, 19.86328125),
                    (9, 10, 24.06640625),
                    (11, 11, 10.0),
                    (12, 13, 20.86328125),
                    (14, 14, 11.46484375),
                    (15, 16, 23.0),
                    (17, 17, 19.86328125),
                    (18, 19, 20.86328125),
                    (20, 20, 12.46484375),
                    (21, 21, 10.0),
                    (22, 22, 23.0),
                    (28, 28, 38.0),
                    (29, 33, 20.0)],
 'Organizations': [(1, 1, 17.73046875),
                   (2, 2, 38.0),
                   (3, 3, 10.0),
                   (4, 4, 24.0),
                   (5, 5, 10.0),
                   (6, 7, 19.86328125),
                   (8, 8, 24.06640625),
                   (9, 9, 19.86328125),
                   (10, 11, 24.06640625),
                   (12, 12, 10.0),
                   (13, 14, 20.86328125),
                   (15, 15, 11.46484375),
                   (16, 17, 23.0),
                   (18, 18, 19.86328125),
                   (19, 20, 20.86328125),
                   (21, 21, 12.46484375),
                   (22, 22, 10.0),
                   (23, 23, 21.9296875)],
 'Cities': [(1, 1, 21.9296875),
            (2, 2, 10.0),
            (3, 3, 24.0),
            (4, 4, 10.0),
            (5, 6, 19.86328125),
            (7, 7, 24.06640625),
            (8, 8, 19.86328125),
            (9, 10, 24.06640625),
            (11, 11, 10.0),
            (12, 13, 20.86328125),
            (14, 14, 11.46484375),
            (15, 16, 23.0),
            (17, 17, 19.86328125),
            (18, 19, 20.86328125),
            (20, 20, 12.46484375),
            (21, 21, 10.0),
            (22, 22, 21.9296875)],
 'Energy Mix': [(1, 1, 17.73046875),
                (2, 2, 13.53125),
                (3, 3, 16.19921875),
                (4, 4, 20.86328125),
                (5, 5, 17.86328125),
                (6, 6, 20.86328125),
                (7, 7, 14.73046875),
                (8, 8, 21.9296875),
                (9, 9, 19.86328125),
                (10, 10, 24.06640625),
                (11, 11, 19.86328125),
                (12, 12, 24.06640625),
                (13, 13, 19.86328125),
                (14, 14, 20.86328125),
                (15, 15, 16.59765625)],
 'Priority Facilities': [(1, 1, 15.6640625),
                         (2, 2, 10.0),
                         (3, 3, 11.46484375),
                         (4, 4, 17.73046875),
                         (5, 7, 38.0),
                         (8, 8, 21.9296875),
                         (9, 9, 13.53125),
                         (10, 10, 10.3984375),
                         (11, 11, 11.46484375),
                         (12, 12, 12.46484375),
                         (13, 14, 19.86328125),
                         (15, 18, 20.86328125),
                         (19, 19, 10.0),
                         (20, 20, 38.0),
                         (21, 21, 10.3984375),
                         (25, 25, 44.0)],
 'Data Quality': [(1, 2, 10.0),
                  (3, 3, 38.0),
                  (4, 4, 17.73046875),
                  (5, 7, 38.0),
                  (8, 8, 15.6640625),
                  (9, 9, 13.53125),
                  (10, 10, 10.3984375),
                  (11, 11, 12.46484375),
                  (12, 12, 19.0),
                  (13, 13, 14.59765625),
                  (14, 14, 20.86328125),
                  (15, 15, 19.86328125),
                  (16, 17, 20.86328125),
                  (18, 18, 10.0),
                  (19, 19, 10.3984375)],
 'Clean Data': [(1, 1, 10.3984375),
                (2, 2, 10.0),
                (3, 3, 17.73046875),
                (4, 4, 15.6640625),
                (5, 8, 38.0),
                (9, 9, 13.53125),
                (10, 11, 38.0),
                (12, 12, 35.59765625),
                (13, 13, 15.6640625),
                (14, 14, 10.0),
                (15, 15, 10.3984375),
                (16, 16, 19.86328125),
                (17, 17, 10.0),
                (18, 18, 12.46484375),
                (19, 19, 10.3984375),
                (20, 20, 13.53125),
                (21, 24, 10.3984375),
                (25, 25, 12.46484375),
                (26, 28, 10.0),
                (29, 31, 10.3984375),
                (32, 32, 10.0),
                (33, 33, 19.86328125),
                (34, 35, 10.3984375),
                (36, 36, 12.46484375),
                (37, 39, 20.86328125),
                (40, 40, 21.9296875),
                (41, 41, 19.86328125),
                (42, 43, 10.0),
                (44, 44, 11.46484375),
                (45, 45, 12.46484375),
                (46, 46, 14.59765625),
                (47, 50, 10.0),
                (51, 51, 38.0),
                (52, 52, 21.9296875)],
 'Data Dictionary': [(1, 1, 14.59765625),
                     (2, 2, 31.3984375),
                     (3, 3, 11.46484375),
                     (4, 4, 38.0),
                     (5, 5, 15.6640625)],
 'Validation': [(1, 1, 18.796875), (2, 2, 10.0), (3, 3, 20.86328125), (4, 4, 19.86328125)]}

EDITED_ROW_HEIGHTS: dict[str, dict[int, float]] = {'Instructions': {1: 30.0,
                  2: 28.05,
                  4: 20.25,
                  6: 34.05,
                  7: 34.05,
                  8: 34.05,
                  9: 34.05,
                  10: 34.05,
                  11: 34.05,
                  12: 34.05,
                  13: 34.05,
                  16: 20.25,
                  18: 15.75,
                  19: 15.75,
                  20: 15.75,
                  21: 15.75,
                  22: 15.75,
                  23: 15.75,
                  24: 15.75,
                  25: 15.75,
                  26: 15.75,
                  27: 15.75,
                  28: 15.75,
                  29: 15.75},
 'Executive Dashboard': {3: 24.0, 5: 14.65, 6: 31.8, 7: 31.8, 8: 31.05, 9: 31.05, 10: 31.05, 11: 31.05},
 'Analysis Review': {1: 30.0, 2: 28.05, 4: 34.05},
 'Sector Summary': {1: 30.0, 2: 28.05, 4: 47.55, 5: 31.05, 6: 31.05, 7: 31.05},
 'Property Types': {1: 30.0, 2: 28.05, 4: 50.35},
 'Organizations': {1: 30.0, 2: 28.05, 4: 48.4},
 'Cities': {1: 30.0, 2: 28.05, 4: 34.05},
 'Energy Mix': {1: 30.0, 2: 28.05, 4: 47.35},
 'Priority Facilities': {1: 30.0, 2: 28.05, 4: 34.05},
 'Data Quality': {1: 30.0, 2: 28.05, 4: 34.05, 18: 16.9, 19: 16.9, 20: 16.9, 22: 34.05, 26: 16.9, 28: 34.05},
 'Clean Data': {1: 30.0, 2: 28.05, 4: 34.05},
 'Data Dictionary': {1: 30.0, 2: 28.05, 4: 34.05},
 'Validation': {1: 30.0, 2: 28.05, 4: 34.05}}


def apply_edited_dimensions(wb) -> None:
    # Apply the column widths and row heights from the manually refined workbook.
    for sheet_name, dimensions in EDITED_COLUMN_WIDTHS.items():
        ws = wb[sheet_name]
        ws.column_dimensions.clear()
        for min_col, max_col, width in dimensions:
            for col_idx in range(min_col, max_col + 1):
                ws.column_dimensions[get_column_letter(col_idx)].width = width

    for sheet_name, dimensions in EDITED_ROW_HEIGHTS.items():
        ws = wb[sheet_name]
        for row_dim in ws.row_dimensions.values():
            row_dim.height = None
        for row_idx, height in dimensions.items():
            ws.row_dimensions[row_idx].height = height

def make_bar_chart(
    source_ws,
    target_ws,
    category_col: int,
    data_cols: Iterable[int],
    min_row: int,
    max_row: int,
    title: str,
    anchor: str,
    horizontal: bool = False,
    stacked: bool = False,
    percent_axis: bool = False,
    width: float = 14.5,
    height: float = 8.0,
    colors: list[str] | None = None,
) -> BarChart:
    data_cols = list(data_cols)
    chart = BarChart()
    chart.type = "bar" if horizontal else "col"
    chart.style = 2
    chart.title = title
    chart.title.overlay = False
    chart.height = height
    chart.width = width
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.gapWidth = 55 if horizontal else 75
    chart.grouping = "stacked" if stacked else "clustered"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.tickLblPos = "nextTo"
    chart.y_axis.tickLblPos = "nextTo"
    if horizontal:
        chart.x_axis.axPos = "l"
        chart.x_axis.scaling.orientation = "maxMin"
        chart.y_axis.axPos = "b"
        chart.y_axis.crosses = "max"
    else:
        chart.x_axis.axPos = "b"
        chart.y_axis.axPos = "l"
    if stacked:
        chart.overlap = 100
    cats = Reference(source_ws, min_col=category_col, min_row=min_row + 1, max_row=max_row)
    for col in data_cols:
        values = Reference(source_ws, min_col=col, min_row=min_row, max_row=max_row)
        chart.add_data(values, titles_from_data=True)
    chart.set_categories(cats)
    chart.visible_cells_only = False
    if len(data_cols) == 1:
        chart.legend = None
    value_axis = chart.x_axis if horizontal else chart.y_axis
    if percent_axis:
        value_axis.scaling.min = 0
        value_axis.scaling.max = 1.1 if stacked and not horizontal else 1
        value_axis.numFmt = "0%"
    if colors:
        for series, color in zip(chart.series, colors):
            series.graphicalProperties.solidFill = color
            series.graphicalProperties.line.solidFill = color
    target_ws.add_chart(chart, anchor)
    return chart


def make_pareto_chart(ws, header_row: int, last_row: int, first_col: int, anchor: str) -> None:
    bar = BarChart()
    bar.type = "col"
    bar.style = 10
    bar.title = 'Top 20 Facilities by GHG and Cumulative Share (Adjusted)'
    bar.title.overlay = False
    bar.height = 9
    bar.width = 18
    bar.y_axis.title = "GHG (tCO2e)"
    bar.x_axis.title = 'Facility'
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    bar.x_axis.tickLblPos = "nextTo"
    bar.y_axis.tickLblPos = "nextTo"
    bar.x_axis.axPos = "b"
    bar.y_axis.axPos = "l"
    facility_col = first_col + 1
    ghg_col = first_col + 2
    cumulative_col = first_col + 3
    data = Reference(ws, min_col=ghg_col, min_row=header_row, max_row=last_row)
    cats = Reference(ws, min_col=facility_col, min_row=header_row + 1, max_row=last_row)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.series[0].graphicalProperties.solidFill = BLUE
    bar.series[0].graphicalProperties.line.solidFill = BLUE
    bar.legend = None

    line = LineChart()
    cumulative = Reference(ws, min_col=cumulative_col, min_row=header_row, max_row=last_row)
    line.add_data(cumulative, titles_from_data=True)
    line.set_categories(cats)
    line.y_axis.axId = 200
    line.y_axis.axPos = "r"
    line.y_axis.tickLblPos = "nextTo"
    line.y_axis.delete = False
    line.y_axis.title = 'Cumulative Share'
    line.y_axis.scaling.min = 0
    line.y_axis.scaling.max = 1
    line.y_axis.numFmt = "0%"
    line.y_axis.crosses = "max"
    line.series[0].graphicalProperties.line.solidFill = RED
    line.series[0].graphicalProperties.line.width = 28000
    line.legend.position = "b"
    bar += line
    bar.visible_cells_only = False
    ws.add_chart(bar, anchor)


def write_basic_sheet(
    writer: pd.ExcelWriter,
    sheet_name: str,
    frame: pd.DataFrame,
    startrow: int = 3,
) -> None:
    frame.to_excel(writer, sheet_name=sheet_name, index=False, startrow=startrow)


def build_dictionary() -> pd.DataFrame:
    rows = [
        ('Source Excel Row', 'Worksheet row number in the source Data1.xlsx file', "row", 'Source record location', 'Traceability'),
        ('Year', 'Reporting year', "year", 'Source field: Year', 'Filtering'),
        ('Sector / Subsector', 'BPS sector and subsector', "category", 'Source fields: Sector / Subsector', 'Grouping'),
        ('Organization / Facility Name', 'Reported organization and facility names', "text", 'Source field', 'Grouping / detail'),
        ("Property ID", 'Unique Portfolio Manager facility identifier', "id", 'Source field', 'Unique key'),
        ('Self-Reported GFA', "Property GFA - Self-Reported", "m\u00b2", 'Source field', 'Denominator for recalculated intensity'),
        ('Property-Use GFA Total', 'Sum of floor areas parsed from property-use text in parentheses', "m\u00b2", 'Sum after regular-expression parsing', 'Floor-area reconciliation'),
        ('Site Energy', 'Total energy used on site by the facility', "GJ", 'Source field', 'Core KPI'),
        ('Source Energy', 'Energy including upstream conversion losses', "GJ", 'Source field', 'Source-to-site analysis'),
        ("GHG", 'Location-based greenhouse gas emissions', "tCO2e", 'Source field', 'Core KPI'),
        ('Recalculated EUI', 'Site Energy divided by self-reported GFA with unit conversion', "ekWh/sqft", "Site Energy / GFA × 25.8064", 'Intensity benchmark'),
        ('Recalculated GHG Intensity', 'GHG divided by self-reported GFA', "kgCO2e/m\u00b2", "GHG × 1000 / GFA", 'Intensity benchmark'),
        ('Reported EUI / Intensity', 'Intensity fields reported in the source data', "various", 'Source field', 'For reconciliation only; not used in primary charts.'),
        ('Source-to-Site Ratio', 'Source Energy to Site Energy ratio', "ratio", "Source Energy / Site Energy", 'Energy-conversion analysis'),
        ('Included in Adjusted Totals', 'Whether the record is included in sensitivity-adjusted total KPIs', "boolean", 'No catastrophic magnitude anomaly triggered', 'Reporting scope'),
        ('Included in EUI Benchmark', 'Whether the record is included in building EUI comparisons', "boolean", 'Included in adjusted totals, with GFA ≥ 10 and energy > 0', 'Reporting scope'),
        ('Included in GHG Intensity Benchmark', 'Whether the record is included in building GHG intensity comparisons', "boolean", 'Included in adjusted totals, with GFA ≥ 10 and GHG ≥ 0', 'Reporting scope'),
        ('Catastrophic Magnitude Anomaly', 'Energy or GHG exceeds a conservative hard threshold', "boolean", f"Site Energy > {CRITICAL_SITE_ENERGY_GJ:,} or GHG > {CRITICAL_GHG_TCO2E:,}", 'Quarantined - Pending Verification'),
        ('Top 5% GHG', 'Highest 5% of absolute GHG emissions within the adjusted scope', "boolean", 'GHG ≥ adjusted 95th percentile', 'High impact; not equivalent to low efficiency'),
        ('Top 10% Peer EUI', 'Top 10% of recalculated EUI within the same property type', "boolean", 'Peer percentile ≥ 90%, with sample size ≥ 10', 'Efficiency opportunity'),
        ('Quality Status', 'Composite label from rule-based checks', "text", 'Quarantined - Pending Verification / Review Required / No Rule-Based Issues Found', 'Data governance'),
        ('Quality Reasons', 'All data-quality rules triggered by a record', "text", 'Concatenated rule descriptions', 'Traceability'),
    ]
    return pd.DataFrame(rows, columns=['Field', 'Definition', 'Unit / Type', 'Calculation / Source', 'Recommended Use'])


def build_review_table() -> pd.DataFrame:
    rows = [
        ('Analysis Scope', 'Sectors, property types, energy mix, source/site energy, and anomalous facilities are all covered.', 'Strong', 'The topic coverage is complete and already provides a sound management-analysis framework.', 'Retained and expanded into a multi-sheet Excel dashboard.'),
        ('Missing Values', "Blank values were counted before 'Not Available' was converted to missing; some numeric fields were considered for median imputation.", 'Needs Improvement', 'Initial missingness was understated, and imputation would change totals.', 'Standardize missing-value markers first; do not impute energy or emissions, and report valid sample counts.'),
        ('Field Removal', 'Sparse energy fields were dropped based on whole-table missingness.', 'Needs Improvement', 'This can remove fuel or district-energy fields that legitimately apply to only a small number of facilities.', 'Retain energy components and interpret coverage among applicable facilities.'),
        ("Sector EUI", 'Primarily uses the simple average of facility EUI.', 'High Risk', 'Extreme floor-area values can inflate the mean into the tens of thousands.', 'Recalculate using self-reported GFA and focus on median and weighted values.'),
        ('GHG Intensity', 'Uses the reported intensity field directly.', 'High Risk', 'About one-tenth of records are inconsistent with the self-reported GFA scope.', 'Recalculate consistently as GHG × 1,000 / self-reported GFA.'),
        ('Energy Mix', 'Uses a simple average of facility electricity shares and labels 100% minus electricity as fossil energy.', 'Needs Improvement', 'A simple average does not represent the portfolio, and non-electric energy includes district energy and other sources.', 'Weight by component totals and label natural gas, district energy, other fuels, and unallocated difference separately.'),
        ('Outliers', 'Identifies the top 5% by absolute emissions and labels them Super-Polluters.', 'Needs Improvement', 'High totals may simply reflect scale and do not automatically indicate low efficiency.', 'Separate high impact, high peer-relative intensity, and data anomalies.'),
        ('Critical Anomaly Governance', 'The anomalous record was flagged but still included in all KPIs.', 'High Risk', 'One record drives more than 99% of total energy and emissions.', 'Retain the raw scope and provide a sensitivity-adjusted scope with the anomaly quarantined.'),
        ('Time Trends', 'A year-sector summary already exists.', 'Limited', 'The dataset covers 2024 only, so year-over-year trends cannot be interpreted.', 'Do not show a trend chart until historical data is added.'),
        ('Visualization', 'The notebook contains one chart, and the existing Excel deliverable is a flat data pack.', 'Needs Improvement', 'The analysis is not easy for management to read at a glance.', 'Add native Excel charts, KPI cards, filterable tables, and conditional formatting.'),
        ('Reproducibility', 'The notebook, follow-on scripts, and existing outputs have drifted into separate workflows.', 'Needs Improvement', 'The current notebook cannot directly rebuild all outputs.', 'Rebuild this workbook from Data1.xlsx with a single script.'),
    ]
    return pd.DataFrame(rows, columns=['Analysis Area', 'Current Approach', 'Assessment', 'Key Impact', 'Improvement Applied'])


def build_validation_table(df: pd.DataFrame, outputs: dict[str, object]) -> pd.DataFrame:
    raw_kpi = outputs["raw_kpi"]
    adj_kpi = outputs["adj_kpi"]
    sector = outputs["sector"]
    mix = outputs["energy_mix"]
    checks = [
        ('Source Record Count', len(df) == 11857, len(df), 11857),
        ('Unique Property ID Count', df["property_id"].nunique() == len(df), df["property_id"].nunique(), len(df)),
        (
            'Data Year Is 2024 Only',
            set(df["year"].dropna().astype(int)) == {2024},
            sorted(int(value) for value in df["year"].dropna().unique()),
            [2024],
        ),
        ('Quarantined Critical Record Count', int(df["critical_extreme_flag"].sum()) == 1, int(df["critical_extreme_flag"].sum()), 1),
        (
            'Adjusted Energy = Raw Energy - Quarantined Record',
            math.isclose(
                adj_kpi["site_energy_gj"],
                raw_kpi["site_energy_gj"] - df.loc[df["critical_extreme_flag"], "site_energy_gj"].sum(),
                rel_tol=1e-12,
            ),
            adj_kpi["site_energy_gj"],
            raw_kpi["site_energy_gj"] - df.loc[df["critical_extreme_flag"], "site_energy_gj"].sum(),
        ),
        (
            'Adjusted GHG = Raw GHG - Quarantined Record',
            math.isclose(
                adj_kpi["ghg_emissions_tco2e"],
                raw_kpi["ghg_emissions_tco2e"] - df.loc[df["critical_extreme_flag"], "ghg_emissions_tco2e"].sum(),
                rel_tol=1e-12,
            ),
            adj_kpi["ghg_emissions_tco2e"],
            raw_kpi["ghg_emissions_tco2e"] - df.loc[df["critical_extreme_flag"], "ghg_emissions_tco2e"].sum(),
        ),
        ('Sum of Sector Floor Area Shares', math.isclose(sector["area_share_pct"].sum(), 1, abs_tol=1e-10), sector["area_share_pct"].sum(), 1),
        ('Sum of Sector Energy Shares', math.isclose(sector["energy_share_pct"].sum(), 1, abs_tol=1e-10), sector["energy_share_pct"].sum(), 1),
        ('Sum of Sector GHG Shares', math.isclose(sector["ghg_share_pct"].sum(), 1, abs_tol=1e-10), sector["ghg_share_pct"].sum(), 1),
        (
            'Energy Mix Shares Sum to 100% Within Each Sector',
            bool(
                np.allclose(
                    mix[[
                        "electricity_share_pct",
                        "natural_gas_share_pct",
                        "district_energy_share_pct",
                        "other_fuels_share_pct",
                        "unallocated_energy_share_pct",
                    ]].sum(axis=1),
                    1,
                )
            ),
            'All Sectors',
            1,
        ),
    ]
    return pd.DataFrame(
        [
            {'Validation Check': name, 'Result': "PASS" if passed else "FAIL", 'Actual': actual, 'Expected': expected}
            for name, passed, actual, expected in checks
        ]
    )


def write_workbook(df: pd.DataFrame, outputs: dict[str, object]) -> None:
    OUTPUT_DIR.mkdir(exist_ok=True)

    sector_out = select_and_rename(outputs["sector"], SECTOR_HEADERS)
    property_out = select_and_rename(outputs["property_type"], PROPERTY_HEADERS)
    org_out = select_and_rename(outputs["organization"], ORG_HEADERS)
    city_out = select_and_rename(outputs["city"], CITY_HEADERS)
    mix_out = select_and_rename(outputs["energy_mix"], ENERGY_MIX_HEADERS)
    priority_out = select_and_rename(outputs["priority"], PRIORITY_HEADERS)
    quality_detail_out = select_and_rename(outputs["quality_detail"], QUALITY_DETAIL_HEADERS)
    critical_out = select_and_rename(outputs["critical"], QUALITY_DETAIL_HEADERS)
    clean_out = select_and_rename(df, CLEAN_HEADERS)
    for col in [
        'Included in Adjusted Totals',
        'Included in EUI Benchmark',
        'Included in GHG Intensity Benchmark',
        'Top 5% GHG (Adjusted)',
        'Top 10% Peer EUI',
        'DQC Run',
        'Potential Duplicate',
    ]:
        if col in clean_out:
            clean_out[col] = bool_to_yes_no(clean_out[col])

    review = build_review_table()
    dictionary = build_dictionary()
    validation = build_validation_table(df, outputs)

    intensity_top = outputs["property_intensity_top"].rename(
        columns={
            "property_type": 'Property Types',
            "facility_count": 'Facility Count',
            "valid_eui_count": 'Valid EUI Records',
            "median_eui_ekwh_sqft": 'Median Recalculated EUI (ekWh/sqft)',
            "weighted_eui_ekwh_sqft": 'Weighted Recalculated EUI (ekWh/sqft)',
            "median_ghgi_kg_m2": 'Median Recalculated GHG Intensity (kgCO2e/m²)',
        }
    )
    pareto = outputs["pareto"][["rank", "facility_label", "ghg_emissions_tco2e", "cumulative_share"]].rename(
        columns={
            "rank": 'Rank',
            "facility_label": 'Facility',
            "ghg_emissions_tco2e": "GHG (tCO2e)",
            "cumulative_share": 'Cumulative Share',
        }
    )

    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        pd.DataFrame({'Notes': [""]}).to_excel(writer, sheet_name='Instructions', index=False)
        pd.DataFrame({"Dashboard": [""]}).to_excel(writer, sheet_name='Executive Dashboard', index=False)
        write_basic_sheet(writer, 'Analysis Review', review)
        write_basic_sheet(writer, 'Sector Summary', sector_out)
        write_basic_sheet(writer, 'Property Types', property_out)
        intensity_top.to_excel(writer, sheet_name='Property Types', index=False, startrow=3, startcol=27)
        write_basic_sheet(writer, 'Organizations', org_out)
        write_basic_sheet(writer, 'Cities', city_out)
        write_basic_sheet(writer, 'Energy Mix', mix_out)
        write_basic_sheet(writer, 'Priority Facilities', priority_out)
        pareto.to_excel(writer, sheet_name='Priority Facilities', index=False, startrow=3, startcol=23)
        outputs["quality_summary"].to_excel(writer, sheet_name='Data Quality', index=False, startrow=3)
        critical_out.to_excel(writer, sheet_name='Data Quality', index=False, startrow=21)
        quality_detail_out.to_excel(writer, sheet_name='Data Quality', index=False, startrow=27)
        write_basic_sheet(writer, 'Clean Data', clean_out)
        write_basic_sheet(writer, 'Data Dictionary', dictionary)
        write_basic_sheet(writer, 'Validation', validation)

    wb = load_workbook(OUTPUT_PATH)
    wb.properties.creator = "OpenAI Codex"
    wb.properties.title = "2024 BPS Energy Use and GHG Analysis Dashboard"
    wb.properties.subject = "Energy, emissions, intensity, opportunities, and data quality"
    wb.properties.description = "Generated from Data1.xlsx with raw and sensitivity-adjusted views."

    # Order sheets deliberately for a reader-first flow.
    desired_order = [
        'Instructions',
        'Executive Dashboard',
        'Analysis Review',
        'Sector Summary',
        'Property Types',
        'Organizations',
        'Cities',
        'Energy Mix',
        'Priority Facilities',
        'Data Quality',
        'Clean Data',
        'Data Dictionary',
        'Validation',
    ]
    wb._sheets = [wb[name] for name in desired_order]

    raw_kpi = outputs["raw_kpi"]
    adj_kpi = outputs["adj_kpi"]

    # Usage and navigation sheet.
    ws = wb['Instructions']
    ws.delete_rows(1, ws.max_row)
    style_title(ws, '2024 BPS Energy and Greenhouse Gas Analysis', 'Reading Guide, Reporting Scope, and Limitations', 10)
    ws["A4"] = 'Start Here'
    ws["A4"].font = Font(name="Aptos", size=14, bold=True, color=NAVY)
    instructions = [
        ('Data Source', 'Data1.xlsx / 2024 BPS ODC final data set, with 11,857 facility records and 58 source fields.'),
        ('Primary View', 'The Executive Dashboard primarily uses a sensitivity-adjusted scope: one catastrophic magnitude anomaly is temporarily quarantined, while source values remain unchanged and are not imputed.'),
        ('Raw View', 'Retains all reported values for traceability and to show how the anomaly affects conclusions.'),
        ('Totals Scope', 'Retains all usable energy and emissions values except the catastrophic anomaly; missing values are not replaced with zero or a median.'),
        ('Intensity Scope', f"Recalculates intensity as Site Energy or GHG divided by self-reported GFA; only records with GFA ≥ {MIN_BENCHMARK_AREA_M2} m\u00b2 and a valid numerator enter intensity comparisons."),
        ('High Impact vs Low Efficiency', 'High absolute emissions indicate greater reduction potential; high peer-relative EUI indicates an efficiency issue. Neither automatically means the data is wrong.'),
        ('Time Limitation', 'The dataset covers 2024 only, so this workbook does not include trend or year-over-year charts.'),
        ('How to Use', 'Every detail and summary range is an Excel Table that can be filtered and sorted; all charts are native Excel charts.'),
    ]
    for idx, (label, text) in enumerate(instructions, start=6):
        ws[f"A{idx}"] = label
        ws[f"A{idx}"].font = Font(name="Aptos", bold=True, color=TEAL)
        ws[f"B{idx}"] = text
        ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=10)
        ws[f"B{idx}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[idx].height = 34

    ws["A16"] = 'Worksheet Navigation'
    ws["A16"].font = Font(name="Aptos", size=14, bold=True, color=NAVY)
    nav = [
        ('Executive Dashboard', 'KPIs and four core charts'),
        ('Analysis Review', 'Strengths, risks, and improvements in the existing analysis'),
        ('Sector Summary', 'Sector totals, shares, intensities, and coverage'),
        ('Property Types', 'Property type contribution and intensity ranking'),
        ('Organizations', 'Organization-level energy and emissions ranking'),
        ('Cities', 'City-level energy and emissions ranking'),
        ('Energy Mix', 'Electricity, natural gas, district energy, other fuels, and unallocated difference'),
        ('Priority Facilities', 'High-impact and high peer-intensity facilities'),
        ('Data Quality', 'Anomaly impact, issue frequency, and review details'),
        ('Clean Data', 'Complete filterable facility-level analysis table'),
        ('Data Dictionary', 'Metric definitions and calculation formulas'),
        ('Validation', 'Integrity checks performed when the workbook was generated'),
    ]
    for idx, (name, desc) in enumerate(nav, start=18):
        ws[f"A{idx}"] = name
        ws[f"A{idx}"].hyperlink = f"#'{name}'!A1"
        ws[f"A{idx}"].style = "Hyperlink"
        ws[f"B{idx}"] = desc
        ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=6)
    ws.column_dimensions["A"].width = 24
    for col in range(2, 11):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.freeze_panes = "A5"

    # Dashboard.
    ws = wb['Executive Dashboard']
    ws.delete_rows(1, ws.max_row)
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:P2")
    ws["A1"] = '2024 BPS Energy and Greenhouse Gas Executive Dashboard'
    ws["A1"].font = Font(name="Aptos", size=22, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("A3:P3")
    ws["A3"] = 'Primary values use the sensitivity-adjusted scope; one catastrophic magnitude anomaly is temporarily quarantined. All intensity metrics are recalculated using self-reported GFA.'
    ws["A3"].fill = PatternFill("solid", fgColor=GOLD)
    ws["A3"].font = Font(name="Aptos", bold=True, color=TEXT)
    ws["A3"].alignment = Alignment(vertical="center")
    ws.row_dimensions[3].height = 24
    for col in range(1, 17):
        ws.column_dimensions[get_column_letter(col)].width = 12

    def card(start_col: int, end_col: int, start_row: int, title: str, value: float, fmt: str, foot: str, color: str) -> None:
        ws.merge_cells(start_row=start_row, start_column=start_col, end_row=start_row, end_column=end_col)
        ws.merge_cells(start_row=start_row + 1, start_column=start_col, end_row=start_row + 2, end_column=end_col)
        ws.merge_cells(start_row=start_row + 3, start_column=start_col, end_row=start_row + 3, end_column=end_col)
        title_cell = ws.cell(start_row, start_col)
        value_cell = ws.cell(start_row + 1, start_col)
        foot_cell = ws.cell(start_row + 3, start_col)
        for row in range(start_row, start_row + 4):
            for col in range(start_col, end_col + 1):
                ws.cell(row, col).fill = PatternFill("solid", fgColor=LIGHT_GREY)
                ws.cell(row, col).border = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
        title_cell.value = title
        title_cell.font = Font(name="Aptos", size=10, bold=True, color=color)
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        value_cell.value = value
        value_cell.number_format = fmt
        value_cell.font = Font(name="Aptos", size=19, bold=True, color=NAVY)
        value_cell.alignment = Alignment(horizontal="center", vertical="center")
        foot_cell.value = foot
        foot_cell.font = Font(name="Aptos", size=8, color="5F6B76")
        foot_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    energy_diff = adj_kpi["site_energy_gj"] / raw_kpi["site_energy_gj"] - 1
    ghg_diff = adj_kpi["ghg_emissions_tco2e"] / raw_kpi["ghg_emissions_tco2e"] - 1
    cards = [
        (1, 4, 5, 'Reported Facilities', raw_kpi["facility_count"], "#,##0", f"{adj_kpi['facility_count']:,} included in adjusted scope", BLUE),
        (5, 8, 5, 'Adjusted Site Energy', adj_kpi["site_energy_gj"], '0.00,," million GJ"', f"{energy_diff:.1%} vs raw", TEAL),
        (9, 12, 5, 'Adjusted GHG Emissions', adj_kpi["ghg_emissions_tco2e"], '0.000,," million tCO2e"', f"{ghg_diff:.1%} vs raw", ORANGE),
        (13, 16, 5, 'Adjusted Self-Reported GFA', adj_kpi["floor_area_m2"], '0.00,," million m²"', 'Totals scope; valid intensity is not required', PURPLE),
        (1, 4, 10, 'Typical Facility EUI (Median)', adj_kpi["median_eui_ekwh_sqft"], "0.0", "ekWh/sqft; GFA≥10m\u00b2", GREEN),
        (5, 8, 10, 'Typical GHG Intensity (Median)', adj_kpi["median_ghgi_kg_m2"], "0.0", 'kgCO2e/m²; recalculated using self-reported GFA', ORANGE),
        (9, 12, 10, 'GHG Contribution of Top 5%', adj_kpi["top5_ghg_share"], "0.0%", f"Raw scope: {raw_kpi['top5_ghg_share']:.1%}", BLUE),
        (13, 16, 10, 'Critical Anomaly Quarantined', int(df["critical_extreme_flag"].sum()), "#,##0", 'Pending unit or decimal-point verification; source value unchanged', RED),
    ]
    for args in cards:
        card(*args)

    # Edited dashboard layout: comparison table is positioned to the right of the KPI cards.
    comparison_table_headers = [
        'Raw vs Adjusted Scope Comparison',
        'Column1',
        'Column2',
        'Column3',
    ]
    for col, label in enumerate(comparison_table_headers, start=17):
        ws.cell(6, col, label)
    ws["Q6"].font = Font(name="Aptos", size=11, bold=True, color=NAVY)
    ws["Q6"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    comp_headers = ['Metric', 'Raw View', 'Adjusted Scope', 'Change']
    for col, label in enumerate(comp_headers, start=17):
        cell = ws.cell(7, col, label)
        cell.fill = PatternFill("solid", fgColor=TEAL)
        cell.font = Font(name="Aptos", size=11, bold=True, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    comp_rows = [
        ('Site Energy (GJ)', raw_kpi["site_energy_gj"], adj_kpi["site_energy_gj"]),
        ('GHG (tCO2e)', raw_kpi["ghg_emissions_tco2e"], adj_kpi["ghg_emissions_tco2e"]),
        ('Self-Reported GFA (m²)', raw_kpi["floor_area_m2"], adj_kpi["floor_area_m2"]),
        ('Top 5% GHG Contribution', raw_kpi["top5_ghg_share"], adj_kpi["top5_ghg_share"]),
    ]
    for row_idx, (metric, raw_val, adj_val) in enumerate(comp_rows, start=8):
        ws.cell(row_idx, 17, metric)
        ws.cell(row_idx, 18, raw_val)
        ws.cell(row_idx, 19, adj_val)
        ws.cell(row_idx, 20, adj_val / raw_val - 1 if raw_val else np.nan)
        ws.cell(row_idx, 18).number_format = "0.00%" if "Top 5%" in metric else "#,##0.0"
        ws.cell(row_idx, 19).number_format = "0.00%" if "Top 5%" in metric else "#,##0.0"
        ws.cell(row_idx, 20).number_format = "0.0%"
        for col in range(17, 21):
            ws.cell(row_idx, col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.cell(row_idx, col).font = Font(name="Aptos", size=11)
    add_excel_table(ws, "Table1", 6, 17, 11, 20, "TableStyleMedium11")

    ws.row_dimensions[5].height = 14.65
    ws.row_dimensions[6].height = 31.8
    ws.row_dimensions[7].height = 31.8
    for row_idx in range(8, 12):
        ws.row_dimensions[row_idx].height = 31.05
    ws.column_dimensions["Q"].width = 61.06640625
    for col in ("R", "S", "T"):
        ws.column_dimensions[col].width = 31.9296875

    ws.merge_cells("F15:P20")
    ws["F15"] = (
        'Key finding: after quarantining the catastrophic anomaly, Municipal facilities account for about 42.8% of site energy. '
        'Public Hospitals represent only about 26.3% of floor area but about 36.1% of GHG emissions and have the highest typical EUI. '
        'The top 5% of facilities still contribute about 79% of emissions, showing genuine concentration without the artificial 99.95% created by one erroneous record.'
    )
    ws["F15"].alignment = Alignment(wrap_text=True, vertical="center")
    ws["F15"].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    ws["F15"].font = Font(name="Aptos", size=11, color=TEXT)
    ws.freeze_panes = "A4"

    # Generic styling and tables for data sheets.
    sheet_specs = {
        'Analysis Review': ('Existing Analysis Review and Improvements in This Version', 'Overall assessment: the analysis covers the right dimensions, but outlier handling, floor-area scope, simple averages, and visualization require correction.', len(review), len(review.columns), "tblAnalysisReview"),
        'Sector Summary': ('Sector Comparison', 'Adjusted totals, shares, coverage, and median and weighted intensities recalculated from self-reported GFA.', len(sector_out), len(sector_out.columns), "tblSectorSummary"),
        'Property Types': ('Property Type Analysis', 'The main table is sorted by adjusted GHG; the right side shows the top 15 median EUI values for property types with at least 20 valid records.', len(property_out), len(property_out.columns), "tblPropertyType"),
        'Organizations': ('Organizations', 'Sorted by adjusted GHG; filter by sector and compare totals, shares, and intensities.', len(org_out), len(org_out.columns), "tblOrganization"),
        'Cities': ('Cities', 'Sorted by adjusted GHG; city names were not geographically standardized, so no map is generated here.', len(city_out), len(city_out.columns), "tblCity"),
        'Energy Mix': ('Sector Energy Mix', 'Based on energy-component totals; unallocated differences are shown separately, and non-electric energy is not labeled collectively as fossil fuel.', len(mix_out), len(mix_out.columns), "tblEnergyMix"),
        'Priority Facilities': ('Priority Facilities: High Impact and High Peer-Relative Intensity', 'High absolute emissions indicate greater reduction impact; high peer-relative EUI indicates an efficiency opportunity; data-quality issues are listed separately.', len(priority_out), len(priority_out.columns), "tblPriorityFacilities"),
        'Clean Data': ('Facility-Level Clean Data', 'Energy and emissions were not median-imputed; includes recalculated metrics, scope flags, and quality reasons.', len(clean_out), len(clean_out.columns), "tblCleanFacilities"),
        'Data Dictionary': ('Field and Metric Definitions', 'Key fields, units, calculation methods, and recommended uses.', len(dictionary), len(dictionary.columns), "tblDictionary"),
        'Validation': ('Validation', 'Data-integrity and scope-consistency checks performed when this workbook was generated.', len(validation), len(validation.columns), "tblValidation"),
    }
    for name, (title, subtitle, nrows, ncols, table_name) in sheet_specs.items():
        target = wb[name]
        style_title(target, title, subtitle, ncols)
        style_header_row(target, 4, 1, ncols)
        if name == 'Sector Summary':
            add_excel_table(target, "Table2", 4, 1, 4 + nrows, ncols, "TableStyleDark4")
        else:
            target.auto_filter.ref = table_ref(4, 1, 4 + nrows, ncols)
        target.freeze_panes = "A5"
        autosize_columns(target, 4, ncols)
        apply_number_formats(target, 4, 4 + nrows, 1, ncols)

    # Review status colors.
    review_ws = wb['Analysis Review']
    status_col = 3
    status_letter = get_column_letter(status_col)
    review_range = f"A5:E{4 + len(review)}"
    review_ws.conditional_formatting.add(
        review_range,
        FormulaRule(formula=[f'${status_letter}5="High Risk"'], fill=PatternFill("solid", fgColor=LIGHT_RED)),
    )
    review_ws.conditional_formatting.add(
        review_range,
        FormulaRule(formula=[f'${status_letter}5="Strong"'], fill=PatternFill("solid", fgColor=LIGHT_GREEN)),
    )

    # Extra property-intensity helper table and charts.
    ws = wb['Property Types']
    intensity_header_row = 4
    intensity_first_col = 28
    intensity_last_col = intensity_first_col + len(intensity_top.columns) - 1
    style_header_row(ws, intensity_header_row, intensity_first_col, intensity_last_col)
    add_excel_table(
        ws,
        "tblPropertyIntensityTop",
        intensity_header_row,
        intensity_first_col,
        intensity_header_row + len(intensity_top),
        intensity_last_col,
        "TableStyleMedium4",
    )
    for col in range(intensity_first_col, intensity_last_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 20 if col > intensity_first_col else 38
    apply_number_formats(ws, intensity_header_row, intensity_header_row + len(intensity_top), intensity_first_col, intensity_last_col)
    make_bar_chart(
        ws,
        ws,
        category_col=intensity_first_col,
        data_cols=[intensity_first_col + 3],
        min_row=intensity_header_row,
        max_row=intensity_header_row + len(intensity_top),
        title='Top 15 Property Types by Median Recalculated EUI (n ≥ 20)',
        anchor="AB22",
        horizontal=True,
        width=16,
        height=9,
        colors=[ORANGE],
    )
    make_bar_chart(
        ws,
        ws,
        category_col=1,
        data_cols=[8],
        min_row=4,
        max_row=min(4 + 12, 4 + len(property_out)),
        title='Top 12 Property Types by Adjusted GHG',
        anchor="AB40",
        horizontal=True,
        width=16,
        height=9,
        colors=[BLUE],
    )

    # Organization and city ranking charts.
    make_bar_chart(
        wb['Organizations'], wb['Organizations'], 2, [9], 4, min(19, 4 + len(org_out)),
        'Top 15 Organizations by Adjusted GHG', "AB4", horizontal=True, width=16, height=9, colors=[BLUE]
    )
    make_bar_chart(
        wb['Cities'], wb['Cities'], 1, [8], 4, min(19, 4 + len(city_out)),
        'Top 15 Cities by Adjusted GHG', "AA4", horizontal=True, width=16, height=9, colors=[PURPLE]
    )

    # Pareto helper table and chart on priority sheet.
    ws = wb['Priority Facilities']
    pareto_header_row = 4
    pareto_first_col = 24
    pareto_last_col = 27
    style_header_row(ws, pareto_header_row, pareto_first_col, pareto_last_col)
    add_excel_table(
        ws,
        "tblFacilityPareto",
        pareto_header_row,
        pareto_first_col,
        pareto_header_row + len(pareto),
        pareto_last_col,
        "TableStyleMedium4",
    )
    apply_number_formats(ws, pareto_header_row, pareto_header_row + len(pareto), pareto_first_col, pareto_last_col)
    ws.column_dimensions[get_column_letter(pareto_first_col + 1)].width = 44
    make_pareto_chart(
        ws,
        pareto_header_row,
        pareto_header_row + len(pareto),
        pareto_first_col,
        f"{get_column_letter(pareto_first_col)}27",
    )

    # Data quality: three tables and issue chart.
    ws = wb['Data Quality']
    style_title(
        ws,
        'Data Quality and Anomaly Impact',
        'Issue counts may overlap; DQC not run is an informational flag only. The source value of the catastrophic anomaly is retained but temporarily quarantined from the sensitivity-adjusted scope.',
        max(len(QUALITY_DETAIL_HEADERS), 14),
    )
    quality_summary = outputs["quality_summary"]
    style_header_row(ws, 4, 1, len(quality_summary.columns))
    add_excel_table(ws, "tblQualitySummary", 4, 1, 4 + len(quality_summary), len(quality_summary.columns))
    apply_number_formats(ws, 4, 4 + len(quality_summary), 1, len(quality_summary.columns))
    quality_chart = make_bar_chart(
        ws,
        ws,
        category_col=1,
        data_cols=[2],
        min_row=4,
        max_row=4 + len(quality_summary),
        title='Data Quality Issue Counts (Overlapping)',
        anchor="G4",
        horizontal=True,
        width=16,
        height=9,
        colors=[RED],
    )
    quality_chart.anchor = OneCellAnchor(
        _from=AnchorMarker(col=6, row=2, colOff=1_222_375, rowOff=158_750),
        ext=XDRPositiveSize2D(cx=5_760_000, cy=3_240_000),
    )
    ws["A18"] = 'Catastrophic Anomaly Record (Raw Values, Unchanged)'
    ws["A18"].font = Font(name="Aptos", size=12, bold=True, color=RED)
    critical_header_row = 22
    style_header_row(ws, critical_header_row, 1, len(critical_out.columns))
    add_excel_table(
        ws,
        "tblCriticalRecord",
        critical_header_row,
        1,
        critical_header_row + len(critical_out),
        len(critical_out.columns),
        "TableStyleMedium10",
    )
    apply_number_formats(ws, critical_header_row, critical_header_row + len(critical_out), 1, len(critical_out.columns))
    ws["A26"] = 'All Records Requiring Review (Excluding DQC-Only Flags)'
    ws["A26"].font = Font(name="Aptos", size=12, bold=True, color=NAVY)
    detail_header_row = 28
    style_header_row(ws, detail_header_row, 1, len(quality_detail_out.columns))
    add_excel_table(
        ws,
        "tblQualityDetails",
        detail_header_row,
        1,
        detail_header_row + len(quality_detail_out),
        len(quality_detail_out.columns),
        "TableStyleMedium9",
    )
    apply_number_formats(ws, detail_header_row, detail_header_row + len(quality_detail_out), 1, len(quality_detail_out.columns))
    autosize_columns(ws, detail_header_row, len(quality_detail_out.columns))
    ws.freeze_panes = "A29"

    quality_status_col = list(quality_detail_out.columns).index('Quality Status') + 1
    quality_status_letter = get_column_letter(quality_status_col)
    quality_range = f"A29:{get_column_letter(len(quality_detail_out.columns))}{28 + len(quality_detail_out)}"
    ws.conditional_formatting.add(
        quality_range,
        FormulaRule(formula=[f'${quality_status_letter}29="Quarantined - Pending Verification"'], fill=PatternFill("solid", fgColor=LIGHT_RED)),
    )

    # Conditional formatting on main summary tables.
    for sheet_name in ['Sector Summary', 'Property Types', 'Organizations', 'Cities']:
        target = wb[sheet_name]
        headers = {target.cell(4, col).value: col for col in range(1, target.max_column + 1)}
        for header in ['Adjusted GHG (tCO2e)', 'Median Recalculated EUI (ekWh/sqft)', 'Median Recalculated GHG Intensity (kgCO2e/m²)']:
            col_idx = headers.get(header)
            if col_idx:
                rng = f"{get_column_letter(col_idx)}5:{get_column_letter(col_idx)}{target.max_row}"
                target.conditional_formatting.add(
                    rng,
                    ColorScaleRule(start_type="min", start_color="FFFFFF", mid_type="percentile", mid_value=60, mid_color="FEE9A9", end_type="max", end_color="E76F51"),
                )

    # Clean data status row highlighting.
    ws = wb['Clean Data']
    headers = {ws.cell(4, col).value: col for col in range(1, ws.max_column + 1)}
    status_col = headers['Quality Status']
    status_letter = get_column_letter(status_col)
    last_col_letter = get_column_letter(len(clean_out.columns))
    ws.conditional_formatting.add(
        f"A5:{last_col_letter}{4 + len(clean_out)}",
        FormulaRule(formula=[f'${status_letter}5="Quarantined - Pending Verification"'], fill=PatternFill("solid", fgColor=LIGHT_RED)),
    )
    ws.conditional_formatting.add(
        f"A5:{last_col_letter}{4 + len(clean_out)}",
        FormulaRule(formula=[f'${status_letter}5="Review Required"'], fill=PatternFill("solid", fgColor=LIGHT_ORANGE)),
    )

    # Automatic validation status coloring.
    ws = wb['Validation']
    ws.conditional_formatting.add(
        f"A5:D{4 + len(validation)}",
        FormulaRule(formula=['$B5="PASS"'], fill=PatternFill("solid", fgColor=LIGHT_GREEN)),
    )
    ws.conditional_formatting.add(
        f"A5:D{4 + len(validation)}",
        FormulaRule(formula=['$B5="FAIL"'], fill=PatternFill("solid", fgColor=LIGHT_RED)),
    )

    # Dashboard charts mirror the manually refined presentation layout.
    dashboard_ws = wb['Executive Dashboard']
    sector_ws = wb['Sector Summary']
    sector_headers = {sector_ws.cell(4, col).value: col for col in range(1, sector_ws.max_column + 1)}

    share_chart = BarChart3D()
    share_chart.type = "col"
    share_chart.style = 42
    share_chart.title = 'Sector Floor Area, Energy, and GHG Shares'
    share_chart.height = 10.936
    share_chart.width = 17.639
    share_chart.legend.position = "b"
    share_chart.legend.overlay = False
    share_chart.title.overlay = False
    share_chart.varyColors = True
    share_chart.x_axis.delete = False
    share_chart.y_axis.delete = False
    share_chart.x_axis.axPos = "b"
    share_chart.y_axis.axPos = "l"
    share_chart.x_axis.tickLblPos = "nextTo"
    share_chart.y_axis.tickLblPos = "nextTo"
    share_categories = Reference(
        sector_ws,
        min_col=sector_headers['Sector'],
        min_row=5,
        max_row=4 + len(sector_out),
    )
    share_columns = [
        sector_headers['Floor Area Share'],
        sector_headers['Energy Share'],
        sector_headers['GHG Share'],
    ]
    for col_idx in share_columns:
        share_values = Reference(
            sector_ws,
            min_col=col_idx,
            min_row=4,
            max_row=4 + len(sector_out),
        )
        share_chart.add_data(share_values, titles_from_data=True)
    share_chart.set_categories(share_categories)
    share_chart.y_axis.scaling.min = 0
    share_chart.y_axis.scaling.max = 1
    share_chart.y_axis.numFmt = "0%"
    for series, color in zip(share_chart.series, [BLUE, "C00000", "9BBB59"]):
        series.graphicalProperties.solidFill = color
        series.graphicalProperties.line.solidFill = color
    share_chart.anchor = OneCellAnchor(
        _from=AnchorMarker(col=0, row=21),
        ext=XDRPositiveSize2D(cx=6_350_000, cy=3_937_000),
    )
    dashboard_ws.add_chart(share_chart)

    eui_chart = make_bar_chart(
        sector_ws,
        dashboard_ws,
        sector_headers['Sector'],
        [
            sector_headers['Median Recalculated EUI (ekWh/sqft)'],
            sector_headers['Weighted Recalculated EUI (ekWh/sqft)'],
        ],
        4,
        4 + len(sector_out),
        'Recalculated Sector EUI: Typical Facility vs Weighted Portfolio',
        "I22",
        width=22.49,
        height=11.068,
        colors=[BLUE, "C00000"],
    )
    eui_chart.style = 2
    eui_chart.anchor = OneCellAnchor(
        _from=AnchorMarker(col=8, row=21, colOff=103_188, rowOff=90_487),
        ext=XDRPositiveSize2D(cx=8_096_250, cy=3_984_625),
    )
    eui_chart.dLbls = DataLabelList()
    eui_chart.dLbls.showLegendKey = False
    eui_chart.dLbls.showSerName = False
    eui_chart.dLbls.showCatName = False
    eui_chart.dLbls.showPercent = False
    eui_chart.dLbls.showBubbleSize = False
    eui_chart.dLbls.showVal = True
    eui_chart.dLbls.dLblPos = "outEnd"
    eui_chart.dLbls.numFmt = "0.00"

    mix_ws = wb['Energy Mix']
    mix_headers = {mix_ws.cell(4, col).value: col for col in range(1, mix_ws.max_column + 1)}
    mix_chart = DoughnutChart()
    mix_chart.title = 'Sector Energy Mix (Component Totals)'
    mix_chart.height = 11.642
    mix_chart.width = 18.034
    mix_chart.style = 2
    mix_chart.holeSize = 50
    mix_chart.firstSliceAng = 0
    mix_chart.varyColors = True
    mix_chart.title.overlay = False
    mix_chart.legend.position = "t"
    mix_chart.legend.overlay = False
    mix_values = Reference(
        mix_ws,
        min_col=mix_headers['Electricity Share'],
        min_row=4,
        max_row=4 + len(mix_out),
    )
    mix_categories = Reference(
        mix_ws,
        min_col=mix_headers['Sector'],
        min_row=5,
        max_row=4 + len(mix_out),
    )
    mix_chart.add_data(mix_values, titles_from_data=True)
    mix_chart.set_categories(mix_categories)
    mix_chart.dLbls = DataLabelList()
    mix_chart.dLbls.showLegendKey = False
    mix_chart.dLbls.showSerName = False
    mix_chart.dLbls.showCatName = True
    mix_chart.dLbls.showVal = True
    mix_chart.dLbls.showPercent = False
    mix_chart.dLbls.showLeaderLines = True
    mix_chart.dLbls.numFmt = "0.0%"
    mix_chart.dLbls.separator = "\n"
    mix_chart.anchor = OneCellAnchor(
        _from=AnchorMarker(col=0, row=49, colOff=103_188, rowOff=111_760),
        ext=XDRPositiveSize2D(cx=6_492_240, cy=4_191_000),
    )
    dashboard_ws.add_chart(mix_chart)

    property_ws = wb['Property Types']
    property_headers = {
        property_ws.cell(4, col).value: col
        for col in range(1, len(property_out.columns) + 1)
    }
    property_chart = PieChart()
    property_chart.title = 'Top 12 Property Types by GHG Emissions'
    property_chart.height = 19.398
    property_chart.width = 26.233
    property_chart.style = 10
    property_chart.varyColors = True
    property_chart.title.overlay = False
    property_chart.legend.position = "b"
    property_chart.legend.overlay = False
    property_values = Reference(
        property_ws,
        min_col=property_headers['Adjusted GHG (tCO2e)'],
        min_row=4,
        max_row=min(16, 4 + len(property_out)),
    )
    property_categories = Reference(
        property_ws,
        min_col=property_headers['Property Types'],
        min_row=5,
        max_row=min(16, 4 + len(property_out)),
    )
    property_chart.add_data(property_values, titles_from_data=True)
    property_chart.set_categories(property_categories)
    property_chart.dLbls = DataLabelList()
    property_chart.dLbls.showLegendKey = False
    property_chart.dLbls.showSerName = False
    property_chart.dLbls.showCatName = True
    property_chart.dLbls.showVal = False
    property_chart.dLbls.showPercent = True
    property_chart.dLbls.showLeaderLines = True
    property_chart.dLbls.dLblPos = "bestFit"
    property_chart.dLbls.separator = "\n"
    property_chart.anchor = OneCellAnchor(
        _from=AnchorMarker(col=8, row=49, colOff=97_029, rowOff=9_542),
        ext=XDRPositiveSize2D(cx=9_443_846, cy=6_983_395),
    )
    dashboard_ws.add_chart(property_chart)

    apply_edited_dimensions(wb)

    # Tab colors and print-friendly settings.
    tab_colors = {
        'Instructions': GOLD,
        'Executive Dashboard': NAVY,
        'Analysis Review': ORANGE,
        'Sector Summary': TEAL,
        'Property Types': GREEN,
        'Organizations': BLUE,
        'Cities': PURPLE,
        'Energy Mix': ORANGE,
        'Priority Facilities': RED,
        'Data Quality': RED,
        'Clean Data': MID_GREY,
        'Data Dictionary': GOLD,
        'Validation': GREEN,
    }
    for name, color in tab_colors.items():
        target = wb[name]
        target.sheet_properties.tabColor = color
        target.sheet_properties.pageSetUpPr.fitToPage = True
        target.page_setup.fitToWidth = 1
        target.page_setup.fitToHeight = 0
        target.page_margins.left = 0.25
        target.page_margins.right = 0.25
        target.page_margins.top = 0.5
        target.page_margins.bottom = 0.5

    wb.active = wb.sheetnames.index('Executive Dashboard')
    wb.save(OUTPUT_PATH)


def main() -> None:
    if not SOURCE_PATH.exists():
        raise FileNotFoundError(f"Source workbook not found: {SOURCE_PATH}")
    df = load_and_prepare()
    outputs = create_outputs(df)
    write_workbook(df, outputs)
    print(f"Created: {OUTPUT_PATH}")
    print(f"Rows: {len(df):,}; charts and tables added; critical records isolated: {int(df['critical_extreme_flag'].sum())}")


if __name__ == "__main__":
    main()
