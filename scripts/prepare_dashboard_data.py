"""Build compact, reproducible data snapshots for the Streamlit dashboard.

The public application never calls IESO at runtime. This script is the explicit,
offline refresh step: it downloads pinned IESO reports, validates and joins them,
then writes small gzip-compressed CSV files plus a data manifest. The BPS data
remains a 2024 reporting-year snapshot; selected grid indicators extend through
the latest mutually complete comparison period (January-June 2026).
"""

from __future__ import annotations

import argparse
import gzip
import hashlib
import io
import json
import sys
import urllib.request
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_WORKBOOK = ROOT / "excel_outputs" / "BPS_2024_Energy_GHG_Dashboard_English.xlsx"
DEFAULT_OUTPUT_DIR = ROOT / "data" / "processed"

IESO_URLS = {
    "demand": "https://reports-public.ieso.ca/public/Demand/PUB_Demand_2024_v395.csv",
    "generation": (
        "https://reports-public.ieso.ca/public/GenOutputbyFuelHourly/"
        "PUB_GenOutputbyFuelHourly_2024_v364.xml"
    ),
    "generation_monthly": (
        "https://reports-public.ieso.ca/public/GenOutputbyFuelMonthly/"
        "PUB_GenOutputbyFuelMonthly_2024_v16.xml"
    ),
    "price": (
        "https://reports-public.ieso.ca/public/PriceHOEPPredispOR/"
        "PUB_PriceHOEPPredispOR_2024_v395.csv"
    ),
}

# Versioned report URLs make the refresh reproducible. The OEMP web table is the
# one exception: IESO publishes its confirmed/preliminary monthly series on a
# maintained page rather than as a single annual archive. Its downloaded bytes
# are hashed in the manifest, and rows are capped at the common complete-month
# cutoff below.
IESO_COMPARISON_URLS = {
    "demand_2024": IESO_URLS["demand"],
    "demand_2025": "https://reports-public.ieso.ca/public/Demand/PUB_Demand_2025_v396.csv",
    "demand_2026": "https://reports-public.ieso.ca/public/Demand/PUB_Demand_2026_v238.csv",
    "generation_monthly_2024": IESO_URLS["generation_monthly"],
    "generation_monthly_2025": (
        "https://reports-public.ieso.ca/public/GenOutputbyFuelMonthly/"
        "PUB_GenOutputbyFuelMonthly_2025_v14.xml"
    ),
    "generation_monthly_2026": (
        "https://reports-public.ieso.ca/public/GenOutputbyFuelMonthly/"
        "PUB_GenOutputbyFuelMonthly_2026_v6.xml"
    ),
    "legacy_price_2024": IESO_URLS["price"],
    "legacy_price_2025": (
        "https://reports-public.ieso.ca/public/PriceHOEPPredispOR/"
        "PUB_PriceHOEPPredispOR_2025_v119.csv"
    ),
    "oemp_weighted_monthly": (
        "https://www.ieso.ca/power-data/Price-Overview/Ontario-Market-Prices"
    ),
}

COMPARISON_CUTOFF = pd.Timestamp("2026-06-30 23:00:00")
MARKET_RENEWAL_DATE = pd.Timestamp("2025-05-01 00:00:00")
MATCHED_COMPARISON_MONTHS = tuple(range(1, COMPARISON_CUTOFF.month + 1))

EXPECTED_FUELS = ("BIOFUEL", "GAS", "HYDRO", "NUCLEAR", "SOLAR", "WIND")

BPS_COLUMN_MAP = {
    "Year": "year",
    "Sector": "sector",
    "Subsector": "subsector",
    "Organization": "organization",
    "Facility Name": "facility_name",
    "Self-Selected Property Type": "property_type",
    "Property ID": "property_id",
    "City": "city",
    "Self-Reported GFA (m²)": "gfa_m2",
    "Electricity (GJ)": "electricity_gj",
    "Natural Gas (GJ)": "natural_gas_gj",
    "District Steam (GJ)": "district_steam_gj",
    "District Hot Water (GJ)": "district_hot_water_gj",
    "District Chilled Water (GJ)": "district_chilled_water_gj",
    "Tracked Energy Components (GJ)": "tracked_energy_gj",
    "Site Energy (GJ)": "site_energy_gj",
    "Source Energy (GJ)": "source_energy_gj",
    "GHG (tCO2e)": "ghg_tco2e",
    "Recalculated EUI (ekWh/sqft)": "eui_ekwh_sqft",
    "Recalculated GHG Intensity (kgCO2e/m²)": "ghgi_kg_m2",
    "Included in Adjusted Totals": "included_adjusted",
    "Included in EUI Benchmark": "included_eui_benchmark",
    "Included in GHG Intensity Benchmark": "included_ghg_benchmark",
    "Top 5% GHG (Adjusted)": "top5_ghg",
    "Top 10% Peer EUI": "top10_peer_eui",
    "Issue Count": "issue_count",
    "Quality Status": "quality_status",
}


def sha256_bytes(payload: bytes) -> str:
    return hashlib.sha256(payload).hexdigest()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def download(url: str) -> bytes:
    request = urllib.request.Request(
        url,
        headers={"User-Agent": "Ontario-BPS-Energy-Dashboard/1.0 (historical snapshot)"},
    )
    with urllib.request.urlopen(request, timeout=120) as response:
        return response.read()


def write_csv_gz(frame: pd.DataFrame, destination: Path) -> None:
    """Write a deterministic gzip CSV so unchanged inputs produce stable bytes."""

    destination.parent.mkdir(parents=True, exist_ok=True)
    csv_bytes = frame.to_csv(index=False, lineterminator="\n", float_format="%.6f").encode("utf-8")
    with destination.open("wb") as raw_handle:
        with gzip.GzipFile(filename="", mode="wb", fileobj=raw_handle, compresslevel=9, mtime=0) as zipped:
            zipped.write(csv_bytes)


def build_bps_snapshot(workbook: Path) -> pd.DataFrame:
    if not workbook.exists():
        raise FileNotFoundError(f"BPS workbook not found: {workbook}")

    frame = pd.read_excel(
        workbook,
        sheet_name="Clean Data",
        skiprows=3,
        usecols=list(BPS_COLUMN_MAP),
    ).rename(columns=BPS_COLUMN_MAP)

    text_columns = [
        "sector",
        "subsector",
        "organization",
        "facility_name",
        "property_type",
        "city",
        "quality_status",
    ]
    for column in text_columns:
        frame[column] = frame[column].fillna("Not reported").astype(str).str.strip()

    yes_no_columns = [
        "included_adjusted",
        "included_eui_benchmark",
        "included_ghg_benchmark",
        "top5_ghg",
        "top10_peer_eui",
    ]
    for column in yes_no_columns:
        frame[column] = frame[column].eq("Yes")

    numeric_columns = frame.columns.difference(text_columns + yes_no_columns)
    frame[numeric_columns] = frame[numeric_columns].apply(pd.to_numeric, errors="coerce")

    frame = frame.sort_values(["sector", "organization", "facility_name"], kind="stable").reset_index(drop=True)
    validate_bps(frame)
    return frame


def validate_bps(frame: pd.DataFrame) -> None:
    if len(frame) != 11_857:
        raise ValueError(f"Expected 11,857 BPS rows, found {len(frame):,}")
    if int(frame["included_adjusted"].sum()) != 11_856:
        raise ValueError("Expected exactly one quarantined BPS record")
    if set(frame["year"].dropna().astype(int)) != {2024}:
        raise ValueError("BPS snapshot must contain only reporting year 2024")


def parse_ieso_demand(payload: bytes) -> pd.DataFrame:
    frame = pd.read_csv(io.BytesIO(payload), skiprows=3)
    frame.columns = [column.strip() for column in frame.columns]
    frame["Date"] = pd.to_datetime(frame["Date"], errors="raise")
    frame["Hour"] = pd.to_numeric(frame["Hour"], errors="raise").astype(int)
    frame["timestamp"] = frame["Date"] + pd.to_timedelta(frame["Hour"] - 1, unit="h")
    frame = frame.rename(
        columns={"Market Demand": "market_demand_mw", "Ontario Demand": "ontario_demand_mw"}
    )[["timestamp", "market_demand_mw", "ontario_demand_mw"]]
    frame[["market_demand_mw", "ontario_demand_mw"]] = frame[
        ["market_demand_mw", "ontario_demand_mw"]
    ].apply(pd.to_numeric, errors="raise")
    return frame


def csv_report_created_at(payload: bytes) -> str | None:
    """Return IESO's source-local Created-at text without inventing a timezone."""

    for line in payload.decode("utf-8", errors="replace").splitlines()[:5]:
        if "Created at " in line:
            return line.split("Created at ", 1)[1].split(",", 1)[0].strip()
    return None


def xml_report_created_at(payload: bytes) -> str | None:
    root = ET.fromstring(payload)
    namespace = {"ieso": "http://www.ieso.ca/schema"}
    return root.findtext(".//ieso:CreatedAt", namespaces=namespace)


def parse_ieso_price(payload: bytes) -> pd.DataFrame:
    frame = pd.read_csv(io.BytesIO(payload), skiprows=3)
    frame.columns = [column.strip() for column in frame.columns]
    frame["Date"] = pd.to_datetime(frame["Date"], errors="raise")
    frame["Hour"] = pd.to_numeric(frame["Hour"], errors="raise").astype(int)
    frame["timestamp"] = frame["Date"] + pd.to_timedelta(frame["Hour"] - 1, unit="h")
    frame["HOEP"] = pd.to_numeric(frame["HOEP"], errors="raise")
    return frame.rename(columns={"HOEP": "hoep_cad_mwh"})[["timestamp", "hoep_cad_mwh"]]


def parse_ieso_generation(payload: bytes) -> pd.DataFrame:
    root = ET.fromstring(payload)
    namespace = {"ieso": "http://www.ieso.ca/schema"}
    records: list[dict[str, object]] = []

    for daily in root.findall(".//ieso:DailyData", namespace):
        day_text = daily.findtext("ieso:Day", namespaces=namespace)
        if not day_text:
            continue
        day = pd.Timestamp(day_text)
        for hourly in daily.findall("ieso:HourlyData", namespace):
            hour_text = hourly.findtext("ieso:Hour", namespaces=namespace)
            if not hour_text:
                continue
            timestamp = day + pd.Timedelta(hours=int(hour_text) - 1)
            row: dict[str, object] = {"timestamp": timestamp}
            for fuel_total in hourly.findall("ieso:FuelTotal", namespace):
                fuel = fuel_total.findtext("ieso:Fuel", namespaces=namespace)
                output = fuel_total.findtext("ieso:EnergyValue/ieso:Output", namespaces=namespace)
                if fuel and output is not None:
                    row[f"{fuel.lower()}_mwh"] = float(output)
            records.append(row)

    frame = pd.DataFrame.from_records(records)
    expected_columns = [f"{fuel.lower()}_mwh" for fuel in EXPECTED_FUELS]
    missing_columns = sorted(set(expected_columns).difference(frame.columns))
    if missing_columns:
        raise ValueError(f"IESO generation report is missing fuels: {missing_columns}")
    return frame[["timestamp", *expected_columns]].sort_values("timestamp").reset_index(drop=True)


def parse_ieso_monthly_generation(
    payload: bytes,
    *,
    include_year: bool = False,
    expected_months: int = 12,
) -> pd.DataFrame:
    """Parse the more complete monthly transmission-connected generation mix.

    The legacy 2024 output intentionally keeps its original four-column schema.
    Multi-year callers opt into ``include_year`` and can validate a complete YTD
    report by supplying ``expected_months``.
    """

    root = ET.fromstring(payload)
    namespace = {"ieso": "http://www.ieso.ca/schema"}
    records: list[dict[str, object]] = []
    month_lookup = {
        name: number
        for number, name in enumerate(
            pd.date_range("2024-01-01", periods=12, freq="MS").month_name(), 1
        )
    }
    delivery_year_text = root.findtext(".//ieso:DeliveryYear", namespaces=namespace)
    if not delivery_year_text:
        raise ValueError("IESO monthly generation report is missing DeliveryYear")
    delivery_year = int(delivery_year_text)

    for month_data in root.findall(".//ieso:MonthData", namespace):
        month_name = month_data.findtext("ieso:Month", namespaces=namespace)
        if not month_name or month_name not in month_lookup:
            continue
        for fuel_total in month_data.findall("ieso:FuelTotal", namespace):
            fuel = fuel_total.findtext("ieso:Fuel", namespaces=namespace)
            energy = fuel_total.findtext("ieso:EnergyGW", namespaces=namespace)
            if fuel and energy is not None:
                records.append(
                    {
                        "year": delivery_year,
                        "month": month_lookup[month_name],
                        "month_name": month_name,
                        "fuel": fuel.title(),
                        "energy_gwh": float(energy),
                    }
                )

    frame = pd.DataFrame.from_records(records).sort_values(["month", "fuel"]).reset_index(drop=True)
    expected_rows = expected_months * len(EXPECTED_FUELS)
    if len(frame) != expected_rows:
        raise ValueError(f"Expected {expected_rows} monthly fuel rows, found {len(frame):,}")
    expected_month_numbers = set(range(1, expected_months + 1))
    if set(frame["month"]) != expected_month_numbers:
        raise ValueError(
            "IESO monthly generation report must contain contiguous complete months "
            f"1-{expected_months}"
        )
    if set(frame["fuel"].str.upper()) != set(EXPECTED_FUELS):
        raise ValueError("Unexpected fuel categories in the IESO monthly generation report")
    if frame.groupby("month")["fuel"].nunique().ne(len(EXPECTED_FUELS)).any():
        raise ValueError("Each IESO generation month must contain every expected fuel")
    columns = ["year", "month", "month_name", "fuel", "energy_gwh"]
    return frame[columns] if include_year else frame[columns[1:]]


class _TargetHTMLTableParser(HTMLParser):
    """Minimal dependency-free parser for one table inside a named div."""

    def __init__(self, target_div_id: str) -> None:
        super().__init__(convert_charrefs=True)
        self.target_div_id = target_div_id
        self.target_div_depth = 0
        self.table_depth = 0
        self.current_row: list[str] | None = None
        self.current_cell: list[str] | None = None
        self.rows: list[list[str]] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = dict(attrs)
        if tag == "div":
            if self.target_div_depth:
                self.target_div_depth += 1
            elif attributes.get("id") == self.target_div_id:
                self.target_div_depth = 1

        if self.target_div_depth and tag == "table":
            self.table_depth += 1
        elif self.table_depth and tag == "tr":
            self.current_row = []
        elif self.current_row is not None and tag in {"th", "td"}:
            self.current_cell = []

    def handle_data(self, data: str) -> None:
        if self.current_cell is not None:
            self.current_cell.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag in {"th", "td"} and self.current_cell is not None:
            value = " ".join("".join(self.current_cell).split())
            if self.current_row is not None:
                self.current_row.append(value)
            self.current_cell = None
        elif tag == "tr" and self.current_row is not None:
            if self.current_row:
                self.rows.append(self.current_row)
            self.current_row = None
        elif tag == "table" and self.table_depth:
            self.table_depth -= 1

        if tag == "div" and self.target_div_depth:
            self.target_div_depth -= 1


def parse_oemp_weighted_monthly(payload: bytes) -> pd.DataFrame:
    """Parse IESO's weighted monthly Ontario Price table (renewed market)."""

    parser = _TargetHTMLTableParser("WA")
    parser.feed(payload.decode("utf-8", errors="replace"))
    records: list[dict[str, object]] = []
    for row in parser.rows:
        if len(row) != 4 or row[0].strip().lower() == "date":
            continue
        month_start = pd.to_datetime(row[0].strip(), format="%b %Y", errors="coerce")
        if pd.isna(month_start):
            continue
        da_ozp, lfda, oemp = (float(value.replace(",", "")) for value in row[1:])
        if abs((da_ozp + lfda) - oemp) > 0.02:
            raise ValueError(f"OEMP components do not add to Ontario Price for {row[0]}")
        records.append(
            {
                "year": int(month_start.year),
                "month": int(month_start.month),
                "month_start": month_start,
                "da_ozp_cad_mwh": da_ozp,
                "lfda_cad_mwh": lfda,
                "price_cad_mwh": oemp,
            }
        )

    frame = pd.DataFrame.from_records(records)
    if frame.empty:
        raise ValueError("Could not find IESO weighted OEMP monthly rows")
    if frame[["year", "month"]].duplicated().any():
        raise ValueError("IESO weighted OEMP table contains duplicate months")
    return frame.sort_values(["year", "month"]).reset_index(drop=True)


def build_monthly_demand_comparison(payloads_by_year: dict[int, bytes]) -> pd.DataFrame:
    """Aggregate hourly Ontario demand into complete calendar months."""

    records: list[dict[str, object]] = []
    for year, payload in sorted(payloads_by_year.items()):
        hourly = parse_ieso_demand(payload)
        if hourly["timestamp"].duplicated().any():
            raise ValueError(f"IESO demand report for {year} contains duplicate timestamps")
        expected_last_month = COMPARISON_CUTOFF.month if year == COMPARISON_CUTOFF.year else 12
        period_end = pd.Timestamp(year, expected_last_month, 1) + pd.offsets.MonthEnd(1)
        hourly = hourly.loc[
            (hourly["timestamp"] >= pd.Timestamp(year, 1, 1))
            & (hourly["timestamp"] < period_end + pd.Timedelta(days=1))
        ].copy()
        if hourly.empty:
            raise ValueError(f"IESO demand report has no retained observations for {year}")
        hourly["month"] = hourly["timestamp"].dt.month

        for month, group in hourly.groupby("month", sort=True):
            month_start = pd.Timestamp(year, int(month), 1)
            expected_hours = int(month_start.days_in_month * 24)
            month_end = month_start + pd.offsets.MonthEnd(1) + pd.Timedelta(hours=23)
            expected_index = pd.date_range(month_start, month_end, freq="h")
            missing_timestamps = expected_index.difference(group["timestamp"])
            known_market_renewal_gap = (
                year == 2025
                and int(month) == 5
                and missing_timestamps.equals(pd.DatetimeIndex([MARKET_RENEWAL_DATE]))
            )
            if len(group) != expected_hours and not known_market_renewal_gap:
                raise ValueError(
                    f"IESO demand month {year}-{int(month):02d} has {len(group)} hours; "
                    f"expected {expected_hours}"
                )
            peak_row = group.loc[group["ontario_demand_mw"].idxmax()]
            records.append(
                {
                    "year": year,
                    "month": int(month),
                    "month_start": month_start,
                    "month_name": month_start.month_name(),
                    "ontario_energy_gwh": float(group["ontario_demand_mw"].sum() / 1_000),
                    "average_demand_mw": float(group["ontario_demand_mw"].mean()),
                    "peak_demand_mw": float(peak_row["ontario_demand_mw"]),
                    "peak_timestamp": peak_row["timestamp"],
                    "hours_observed": int(len(group)),
                    "hours_expected": expected_hours,
                    "missing_hours": int(len(missing_timestamps)),
                    "coverage_ratio": float(len(group) / expected_hours),
                    "is_complete_month": len(group) == expected_hours,
                    "is_matched_ytd": int(month) in MATCHED_COMPARISON_MONTHS,
                    "source_key": f"demand_{year}",
                }
            )

        observed_months = set(hourly["month"].unique())
        expected_months = set(range(1, expected_last_month + 1))
        if observed_months != expected_months:
            raise ValueError(
                f"IESO demand months for {year} are {sorted(observed_months)}, "
                f"expected {sorted(expected_months)}"
            )

    frame = pd.DataFrame.from_records(records).sort_values(["year", "month"]).reset_index(drop=True)
    return frame


def build_monthly_generation_comparison(payloads_by_year: dict[int, bytes]) -> pd.DataFrame:
    """Combine pinned annual/monthly reports into a long, complete-month series."""

    frames: list[pd.DataFrame] = []
    for year, payload in sorted(payloads_by_year.items()):
        expected_months = COMPARISON_CUTOFF.month if year == COMPARISON_CUTOFF.year else 12
        frame = parse_ieso_monthly_generation(
            payload,
            include_year=True,
            expected_months=expected_months,
        )
        if set(frame["year"]) != {year}:
            raise ValueError(f"Monthly generation payload key {year} disagrees with DeliveryYear")
        frame["month_start"] = pd.to_datetime(
            {"year": frame["year"], "month": frame["month"], "day": 1}
        )
        frame["is_matched_ytd"] = frame["month"].isin(MATCHED_COMPARISON_MONTHS)
        frame["source_key"] = f"generation_monthly_{year}"
        frames.append(frame)
    return pd.concat(frames, ignore_index=True).sort_values(
        ["year", "month", "fuel"], kind="stable"
    ).reset_index(drop=True)


def build_monthly_price_comparison(
    demand_payloads_by_year: dict[int, bytes],
    legacy_price_payloads_by_year: dict[int, bytes],
    oemp_payload: bytes,
) -> pd.DataFrame:
    """Create regime-aware monthly price rows without joining HOEP to OEMP.

    HOEP rows are demand-weighted from the pinned hourly legacy reports. OEMP
    rows are the weighted monthly values published by IESO. ``comparability_group``
    is a hard contract for consumers: values may be trended only within the same
    group unless the chart explicitly explains the methodology break.
    """

    records: list[dict[str, object]] = []
    for year, price_payload in sorted(legacy_price_payloads_by_year.items()):
        demand = parse_ieso_demand(demand_payloads_by_year[year])
        price = parse_ieso_price(price_payload)
        hourly = demand.merge(price, on="timestamp", how="inner", validate="one_to_one")
        if year == MARKET_RENEWAL_DATE.year:
            hourly = hourly.loc[hourly["timestamp"] < MARKET_RENEWAL_DATE]
        hourly["month"] = hourly["timestamp"].dt.month
        for month, group in hourly.groupby("month", sort=True):
            weights = group["ontario_demand_mw"]
            weighted_price = float((group["hoep_cad_mwh"] * weights).sum() / weights.sum())
            month_start = pd.Timestamp(year, int(month), 1)
            records.append(
                {
                    "year": year,
                    "month": int(month),
                    "month_start": month_start,
                    "price_name": "Hourly Ontario Energy Price (HOEP)",
                    "price_regime": "Legacy market",
                    "average_method": "Ontario-demand weighted hourly HOEP",
                    "price_cad_mwh": weighted_price,
                    "da_ozp_cad_mwh": None,
                    "lfda_cad_mwh": None,
                    "comparability_group": "legacy_hoep",
                    "source_key": f"legacy_price_{year}",
                }
            )

    oemp = parse_oemp_weighted_monthly(oemp_payload)
    oemp = oemp.loc[
        (oemp["month_start"] >= MARKET_RENEWAL_DATE)
        & (oemp["month_start"] <= COMPARISON_CUTOFF.normalize())
    ]
    for row in oemp.itertuples(index=False):
        records.append(
            {
                "year": int(row.year),
                "month": int(row.month),
                "month_start": row.month_start,
                "price_name": "Ontario Electricity Market Price (OEMP)",
                "price_regime": "Renewed market",
                "average_method": "Day-ahead-demand weighted monthly OEMP",
                "price_cad_mwh": float(row.price_cad_mwh),
                "da_ozp_cad_mwh": float(row.da_ozp_cad_mwh),
                "lfda_cad_mwh": float(row.lfda_cad_mwh),
                "comparability_group": "renewed_oemp",
                "source_key": "oemp_weighted_monthly",
            }
        )

    frame = pd.DataFrame.from_records(records).sort_values(["year", "month"]).reset_index(drop=True)
    if frame[["year", "month"]].duplicated().any():
        raise ValueError("Regime-aware IESO price snapshot contains duplicate months")
    expected_months = {
        (year, month)
        for year in (2024, 2025, 2026)
        for month in range(1, COMPARISON_CUTOFF.month + 1 if year == 2026 else 13)
    }
    actual_months = set(zip(frame["year"], frame["month"], strict=True))
    if actual_months != expected_months:
        raise ValueError("Regime-aware IESO price snapshot has incomplete month coverage")
    frame["is_matched_ytd"] = frame["month"].isin(MATCHED_COMPARISON_MONTHS)
    frame["is_market_renewal_boundary"] = frame["month_start"].eq(MARKET_RENEWAL_DATE)
    return frame


def build_matched_period_summary(
    monthly_demand: pd.DataFrame,
    monthly_generation: pd.DataFrame,
) -> pd.DataFrame:
    """Summarize the common January-June window; price is excluded by design."""

    demand = monthly_demand.loc[monthly_demand["is_matched_ytd"]]
    generation = monthly_generation.loc[monthly_generation["is_matched_ytd"]]
    records: list[dict[str, object]] = []
    for year in sorted(demand["year"].unique()):
        year_demand = demand.loc[demand["year"].eq(year)]
        year_generation = generation.loc[generation["year"].eq(year)]
        peak_row = year_demand.loc[year_demand["peak_demand_mw"].idxmax()]
        fuel_totals = year_generation.groupby("fuel")["energy_gwh"].sum()
        total_generation = float(fuel_totals.sum())
        non_emitting = float(
            fuel_totals.reindex(["Nuclear", "Hydro", "Wind", "Solar"]).fillna(0).sum()
        )
        records.append(
            {
                "year": int(year),
                "comparison_period": "January-June (complete months)",
                "period_start": pd.Timestamp(int(year), 1, 1),
                "period_end": pd.Timestamp(int(year), 6, 30),
                "ontario_energy_twh": float(year_demand["ontario_energy_gwh"].sum() / 1_000),
                "demand_hours_observed": int(year_demand["hours_observed"].sum()),
                "demand_hours_expected": int(year_demand["hours_expected"].sum()),
                "demand_coverage_ratio": float(
                    year_demand["hours_observed"].sum()
                    / year_demand["hours_expected"].sum()
                ),
                "peak_demand_mw": float(peak_row["peak_demand_mw"]),
                "peak_timestamp": peak_row["peak_timestamp"],
                "reported_generation_twh": total_generation / 1_000,
                "non_emitting_generation_share": (
                    non_emitting / total_generation if total_generation else float("nan")
                ),
                "gas_generation_share": (
                    float(fuel_totals.get("Gas", 0.0)) / total_generation
                    if total_generation
                    else float("nan")
                ),
            }
        )
    return pd.DataFrame.from_records(records)


def build_ieso_snapshot(payloads: dict[str, bytes]) -> pd.DataFrame:
    demand = parse_ieso_demand(payloads["demand"])
    price = parse_ieso_price(payloads["price"])
    generation = parse_ieso_generation(payloads["generation"])

    frame = demand.merge(price, on="timestamp", how="outer", validate="one_to_one")
    frame = frame.merge(generation, on="timestamp", how="outer", validate="one_to_one")
    frame = frame.sort_values("timestamp").reset_index(drop=True)
    frame.insert(1, "date", frame["timestamp"].dt.strftime("%Y-%m-%d"))
    frame.insert(2, "month", frame["timestamp"].dt.month)
    frame.insert(3, "hour_ending", frame["timestamp"].dt.hour + 1)
    frame["total_reported_generation_mwh"] = frame[
        [f"{fuel.lower()}_mwh" for fuel in EXPECTED_FUELS]
    ].sum(axis=1, min_count=1)
    validate_ieso(frame)
    frame["timestamp"] = frame["timestamp"].dt.strftime("%Y-%m-%d %H:%M:%S")
    return frame


def validate_ieso(frame: pd.DataFrame) -> None:
    expected_hours = 366 * 24
    if len(frame) != expected_hours:
        raise ValueError(f"Expected {expected_hours:,} IESO hours for leap year 2024, found {len(frame):,}")
    if frame["timestamp"].duplicated().any():
        raise ValueError("IESO hourly snapshot contains duplicate timestamps")
    if frame["timestamp"].min() != pd.Timestamp("2024-01-01 00:00:00"):
        raise ValueError("IESO snapshot does not start at the beginning of 2024")
    if frame["timestamp"].max() != pd.Timestamp("2024-12-31 23:00:00"):
        raise ValueError("IESO snapshot does not end at the end of 2024")
    required = ["ontario_demand_mw", "market_demand_mw", "hoep_cad_mwh"]
    if frame[required].isna().any().any():
        raise ValueError("Demand or HOEP has missing values after the hourly merge")
    if (frame[["ontario_demand_mw", "market_demand_mw"]] < 0).any().any():
        raise ValueError("Demand values must be non-negative")


def build_manifest(
    workbook: Path,
    bps: pd.DataFrame,
    ieso: pd.DataFrame,
    monthly_generation: pd.DataFrame,
    payloads: dict[str, bytes],
    monthly_demand_comparison: pd.DataFrame,
    monthly_generation_comparison: pd.DataFrame,
    monthly_price_comparison: pd.DataFrame,
    matched_period_summary: pd.DataFrame,
    comparison_payloads: dict[str, bytes],
) -> dict[str, object]:
    timestamps = pd.to_datetime(ieso["timestamp"])
    adjusted = bps.loc[bps["included_adjusted"]]
    generated_at = datetime.now(timezone.utc).replace(microsecond=0).isoformat()

    oemp_raw = parse_oemp_weighted_monthly(comparison_payloads["oemp_weighted_monthly"])

    comparison_sources = {
        name: {
            "url": IESO_COMPARISON_URLS[name],
            "sha256": sha256_bytes(payload),
            "version_pinned": "_v" in IESO_COMPARISON_URLS[name],
        }
        for name, payload in comparison_payloads.items()
    }
    for year in (2024, 2025, 2026):
        demand_key = f"demand_{year}"
        demand_raw = parse_ieso_demand(comparison_payloads[demand_key])
        comparison_sources[demand_key].update(
            {
                "source_created_at_local": csv_report_created_at(
                    comparison_payloads[demand_key]
                ),
                "raw_coverage_start": demand_raw["timestamp"].min().isoformat(),
                "raw_coverage_end": demand_raw["timestamp"].max().isoformat(),
                "raw_missing_hours": int(
                    len(
                        pd.date_range(
                            demand_raw["timestamp"].min(),
                            demand_raw["timestamp"].max(),
                            freq="h",
                        ).difference(demand_raw["timestamp"])
                    )
                ),
            }
        )

        generation_key = f"generation_monthly_{year}"
        expected_months = COMPARISON_CUTOFF.month if year == 2026 else 12
        generation_raw = parse_ieso_monthly_generation(
            comparison_payloads[generation_key],
            include_year=True,
            expected_months=expected_months,
        )
        comparison_sources[generation_key].update(
            {
                "source_created_at_local": xml_report_created_at(
                    comparison_payloads[generation_key]
                ),
                "raw_coverage_start": f"{year}-01-01",
                "raw_coverage_end": (
                    pd.Timestamp(
                        year,
                        int(generation_raw["month"].max()),
                        1,
                    )
                    + pd.offsets.MonthEnd(1)
                ).date().isoformat(),
            }
        )

    for year in (2024, 2025):
        price_key = f"legacy_price_{year}"
        price_raw = parse_ieso_price(comparison_payloads[price_key])
        comparison_sources[price_key].update(
            {
                "source_created_at_local": csv_report_created_at(
                    comparison_payloads[price_key]
                ),
                "raw_coverage_start": price_raw["timestamp"].min().isoformat(),
                "raw_coverage_end": price_raw["timestamp"].max().isoformat(),
            }
        )
    comparison_sources["oemp_weighted_monthly"].update(
        {
            "raw_coverage_start": oemp_raw["month_start"].min().date().isoformat(),
            "raw_coverage_end": (
                oemp_raw["month_start"].max() + pd.offsets.MonthEnd(1)
            ).date().isoformat(),
            "captured_at_utc": generated_at,
        }
    )

    return {
        "schema_version": 2,
        "snapshot_year": 2024,
        "generated_at_utc": generated_at,
        "runtime_network_access": False,
        "bps": {
            "source": workbook.relative_to(ROOT).as_posix(),
            "sha256": sha256_file(workbook),
            "rows": int(len(bps)),
            "adjusted_rows": int(bps["included_adjusted"].sum()),
            "adjusted_site_energy_gj": round(float(adjusted["site_energy_gj"].sum()), 3),
            "adjusted_ghg_tco2e": round(float(adjusted["ghg_tco2e"].sum()), 3),
        },
        "ieso": {
            "rows": int(len(ieso)),
            "monthly_generation_rows": int(len(monthly_generation)),
            "coverage_start": timestamps.min().isoformat(),
            "coverage_end": timestamps.max().isoformat(),
            "fuel_types": [fuel.title() for fuel in EXPECTED_FUELS],
            "units": {
                "demand": "MW",
                "hourly_generation": "MWh",
                "monthly_generation": "GWh",
                "hoep": "CAD/MWh",
            },
            "sources": {
                name: {"url": IESO_URLS[name], "sha256": sha256_bytes(payload)}
                for name, payload in payloads.items()
            },
            "notes": [
                "Historical 2024 snapshot; the Streamlit app performs no runtime IESO requests.",
                "HOEP is the legacy 2024 Hourly Ontario Energy Price in CAD/MWh.",
                "Generator output covers registered IESO-market generators represented in the source report; it is not a complete inventory of embedded generation.",
            ],
            "comparison": {
                "years": [2024, 2025, 2026],
                "complete_month_cutoff": COMPARISON_CUTOFF.date().isoformat(),
                "matched_period": {
                    "label": "January-June (complete months)",
                    "months": list(MATCHED_COMPARISON_MONTHS),
                },
                "year_completeness": {
                    "2024": "full year",
                    "2025": "full year",
                    "2026": "January-June completed calendar months; later raw observations intentionally excluded",
                },
                "rows": {
                    "monthly_demand": int(len(monthly_demand_comparison)),
                    "monthly_generation": int(len(monthly_generation_comparison)),
                    "monthly_price": int(len(monthly_price_comparison)),
                    "matched_period_summary": int(len(matched_period_summary)),
                },
                "files": {
                    "monthly_demand": "data/processed/ieso_demand_monthly_2024_2026.csv.gz",
                    "monthly_generation": "data/processed/ieso_generation_monthly_2024_2026.csv.gz",
                    "monthly_price": "data/processed/ieso_price_monthly_2024_2026.csv.gz",
                    "matched_period_summary": "data/processed/ieso_matched_h1_summary_2024_2026.csv.gz",
                },
                "price_regime_boundary": MARKET_RENEWAL_DATE.date().isoformat(),
                "price_comparability_policy": (
                    "HOEP retired on 2025-04-30 and OEMP began on 2025-05-01. "
                    "Use comparability_group to trend prices only within legacy_hoep "
                    "or renewed_oemp; do not present the two as one unchanged series."
                ),
                "market_price_regimes": [
                    {
                        "comparability_group": "legacy_hoep",
                        "coverage_end": "2025-04-30",
                        "definition": "Ontario-demand weighted hourly HOEP",
                    },
                    {
                        "comparability_group": "renewed_oemp",
                        "coverage_start": "2025-05-01",
                        "definition": (
                            "IESO weighted monthly Ontario Price (OEMP), equal to "
                            "Day-Ahead Ontario Zonal Price plus LFDA"
                        ),
                    },
                ],
                "derived_metrics": {
                    "non_emitting_generation_share": (
                        "Nuclear + Hydro + Wind + Solar divided by all six reported "
                        "fuel categories; embedded generation is excluded by source scope."
                    )
                },
                "sources": comparison_sources,
                "notes": [
                    "All comparison CSVs are committed snapshots; the Streamlit runtime makes no IESO requests.",
                    "2026 demand source contains later observations, but comparison output is deliberately capped at the latest month also complete in the monthly fuel report.",
                    "The official 2025 hourly demand archive omits HE1 on 2025-05-01; it is not imputed. Monthly and H1 rows expose missing_hours and coverage_ratio so the 743/744-hour May coverage is visible.",
                    "Generator Output by Fuel Type Monthly covers transmission-connected generation and excludes embedded generation.",
                    "The OEMP page is maintained rather than versioned; its exact captured bytes are identified by SHA-256 and capture timestamp.",
                ],
            },
        },
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, default=DEFAULT_WORKBOOK)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT_DIR)
    args = parser.parse_args()

    workbook = args.workbook.resolve()
    output_dir = args.output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    print("Preparing BPS facility snapshot...")
    bps = build_bps_snapshot(workbook)

    print("Downloading pinned IESO reports...")
    payloads = {name: download(url) for name, url in IESO_URLS.items()}
    ieso = build_ieso_snapshot(payloads)
    monthly_generation = parse_ieso_monthly_generation(payloads["generation_monthly"])

    comparison_payloads = {
        "demand_2024": payloads["demand"],
        "generation_monthly_2024": payloads["generation_monthly"],
        "legacy_price_2024": payloads["price"],
    }
    comparison_payloads.update(
        {
            name: download(url)
            for name, url in IESO_COMPARISON_URLS.items()
            if name not in comparison_payloads
        }
    )
    demand_payloads_by_year = {
        year: comparison_payloads[f"demand_{year}"] for year in (2024, 2025, 2026)
    }
    generation_payloads_by_year = {
        year: comparison_payloads[f"generation_monthly_{year}"]
        for year in (2024, 2025, 2026)
    }
    legacy_price_payloads_by_year = {
        year: comparison_payloads[f"legacy_price_{year}"] for year in (2024, 2025)
    }
    monthly_demand_comparison = build_monthly_demand_comparison(demand_payloads_by_year)
    monthly_generation_comparison = build_monthly_generation_comparison(
        generation_payloads_by_year
    )
    monthly_price_comparison = build_monthly_price_comparison(
        demand_payloads_by_year,
        legacy_price_payloads_by_year,
        comparison_payloads["oemp_weighted_monthly"],
    )
    matched_period_summary = build_matched_period_summary(
        monthly_demand_comparison,
        monthly_generation_comparison,
    )

    bps_path = output_dir / "bps_facilities_2024.csv.gz"
    ieso_path = output_dir / "ieso_hourly_2024.csv.gz"
    monthly_generation_path = output_dir / "ieso_generation_monthly_2024.csv.gz"
    monthly_demand_comparison_path = output_dir / "ieso_demand_monthly_2024_2026.csv.gz"
    monthly_generation_comparison_path = output_dir / "ieso_generation_monthly_2024_2026.csv.gz"
    monthly_price_comparison_path = output_dir / "ieso_price_monthly_2024_2026.csv.gz"
    matched_period_summary_path = output_dir / "ieso_matched_h1_summary_2024_2026.csv.gz"
    manifest_path = output_dir / "data_manifest.json"
    write_csv_gz(bps, bps_path)
    write_csv_gz(ieso, ieso_path)
    write_csv_gz(monthly_generation, monthly_generation_path)
    write_csv_gz(monthly_demand_comparison, monthly_demand_comparison_path)
    write_csv_gz(monthly_generation_comparison, monthly_generation_comparison_path)
    write_csv_gz(monthly_price_comparison, monthly_price_comparison_path)
    write_csv_gz(matched_period_summary, matched_period_summary_path)

    manifest = build_manifest(
        workbook,
        bps,
        ieso,
        monthly_generation,
        payloads,
        monthly_demand_comparison,
        monthly_generation_comparison,
        monthly_price_comparison,
        matched_period_summary,
        comparison_payloads,
    )
    manifest_path.write_text(
        json.dumps(manifest, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )

    print(f"Wrote {len(bps):,} BPS rows to {bps_path.relative_to(ROOT)}")
    print(f"Wrote {len(ieso):,} IESO hourly rows to {ieso_path.relative_to(ROOT)}")
    print(
        f"Wrote {len(monthly_generation):,} IESO monthly fuel rows to "
        f"{monthly_generation_path.relative_to(ROOT)}"
    )
    print(
        f"Wrote {len(monthly_demand_comparison):,} multi-year demand rows to "
        f"{monthly_demand_comparison_path.relative_to(ROOT)}"
    )
    print(
        f"Wrote {len(monthly_generation_comparison):,} multi-year generation rows to "
        f"{monthly_generation_comparison_path.relative_to(ROOT)}"
    )
    print(
        f"Wrote {len(monthly_price_comparison):,} regime-aware price rows to "
        f"{monthly_price_comparison_path.relative_to(ROOT)}"
    )
    print(
        f"Wrote {len(matched_period_summary):,} matched-period summary rows to "
        f"{matched_period_summary_path.relative_to(ROOT)}"
    )
    print(f"Wrote data provenance to {manifest_path.relative_to(ROOT)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
