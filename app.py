"""Ontario BPS energy, emissions, and multi-year grid context dashboard."""

from __future__ import annotations

import html
from datetime import date
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st

from dashboard.charts import (
    bps_energy_mix_figure,
    daily_demand_figure,
    daily_price_figure,
    demand_comparison_figure,
    facility_scatter_figure,
    generation_mix_figure,
    hourly_generation_profile_figure,
    market_price_regime_figure,
    matched_generation_mix_figure,
    monthly_generation_figure,
    sector_share_figure,
)
from dashboard.data import (
    bps_energy_mix,
    filter_bps,
    grid_daily,
    load_bps_snapshot,
    load_ieso_demand_comparison,
    load_ieso_generation_comparison,
    load_ieso_hourly,
    load_ieso_matched_summary,
    load_ieso_monthly_generation,
    load_ieso_price_comparison,
    load_manifest,
    portfolio_metrics,
    sector_summary,
)


ROOT = Path(__file__).resolve().parent
PLOTLY_CONFIG = {
    "displaylogo": False,
    "responsive": True,
    "modeBarButtonsToRemove": ["lasso2d", "select2d"],
}

st.set_page_config(
    page_title="Ontario BPS Energy & Grid Explorer",
    page_icon="🌿",
    layout="wide",
    initial_sidebar_state="expanded",
)


@st.cache_data(show_spinner=False)
def get_data() -> tuple[
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    pd.DataFrame,
    dict[str, object],
]:
    return (
        load_bps_snapshot(),
        load_ieso_hourly(),
        load_ieso_monthly_generation(),
        load_ieso_demand_comparison(),
        load_ieso_generation_comparison(),
        load_ieso_price_comparison(),
        load_ieso_matched_summary(),
        load_manifest(),
    )


def inject_styles() -> None:
    css = (ROOT / "assets" / "dashboard.css").read_text(encoding="utf-8")
    st.markdown(f"<style>{css}</style>", unsafe_allow_html=True)


def hero(eyebrow: str, title: str, summary: str, badge: str) -> None:
    st.markdown(
        f"""
        <section class="eco-hero">
          <div class="eco-eyebrow">{html.escape(eyebrow)}</div>
          <h1>{html.escape(title)}</h1>
          <p>{html.escape(summary)}</p>
          <div class="eco-badge"><span class="eco-badge-dot"></span>{html.escape(badge)}</div>
        </section>
        """,
        unsafe_allow_html=True,
    )


def section_heading(title: str, copy: str) -> None:
    st.markdown(
        f"""
        <div class="eco-section">
          <h2>{html.escape(title)}</h2>
          <p>{html.escape(copy)}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def plot(figure, key: str) -> None:
    st.plotly_chart(figure, width="stretch", config=PLOTLY_CONFIG, key=key)


def finite_or_dash(value: float, pattern: str = ".1f") -> str:
    return format(value, pattern) if np.isfinite(value) else "—"


def render_overview(
    bps: pd.DataFrame,
    demand_comparison: pd.DataFrame,
    generation_comparison: pd.DataFrame,
    matched_summary: pd.DataFrame,
) -> None:
    hero(
        "BPS 2024 · Ontario grid 2024–2026",
        "Public-sector buildings in the context of the provincial grid",
        (
            "Explore 2024 facility energy use and greenhouse-gas emissions alongside carefully "
            "matched Ontario demand and generator-output trends through June 2026."
        ),
        "Static · Compressed · Zero runtime polling",
    )

    adjusted = bps.loc[bps["included_adjusted"]]
    bps_kpis = portfolio_metrics(adjusted)
    comparison = matched_summary.set_index("year")
    latest = comparison.loc[2026]
    prior = comparison.loc[2025]
    demand_change = latest["ontario_energy_twh"] / prior["ontario_energy_twh"] - 1
    non_emitting_change = (
        latest["non_emitting_generation_share"] - prior["non_emitting_generation_share"]
    )

    section_heading(
        "Two timescales, one disciplined view",
        "BPS remains a 2024 disclosure portfolio; grid comparisons use the same January–June period in every year.",
    )
    columns = st.columns(4)
    columns[0].metric("BPS facilities", f"{bps_kpis['facilities']:,}", "Adjusted scope")
    columns[1].metric("BPS site energy", f"{bps_kpis['site_energy_gj'] / 1_000_000:.2f}M GJ")
    columns[2].metric(
        "2026 Jan–Jun demand",
        f"{latest['ontario_energy_twh']:.2f} TWh",
        f"{demand_change:+.1%} vs 2025",
        delta_color="off",
    )
    columns[3].metric(
        "2026 non-emitting share",
        f"{latest['non_emitting_generation_share']:.1%}",
        f"{non_emitting_change * 100:+.1f} pp vs 2025",
    )

    left, right = st.columns([1.03, 0.97], gap="large")
    with left:
        st.subheader("BPS footprint by sector")
        st.caption("Floor area, adjusted site energy, and GHG shares within the reported portfolio.")
        plot(sector_share_figure(sector_summary(adjusted)), "overview-sector-share")
    with right:
        st.subheader("Ontario monthly demand")
        st.caption("2024 and 2025 are complete years; 2026 is intentionally capped at June.")
        plot(demand_comparison_figure(demand_comparison), "overview-demand-comparison")

    left, right = st.columns([0.95, 1.05], gap="large")
    with left:
        st.subheader("BPS site energy mix")
        st.caption("Reported components by sector; unallocated differences remain visible.")
        plot(bps_energy_mix_figure(bps_energy_mix(adjusted)), "overview-bps-energy-mix")
    with right:
        st.subheader("Reported generation mix · matched Jan–Jun")
        st.caption("The same six months are used for all three years; embedded generation is excluded.")
        plot(
            matched_generation_mix_figure(generation_comparison),
            "overview-generation-comparison",
        )

    st.markdown(
        """
        <div class="eco-note">
          Low-footprint publishing is part of the design: compressed historical snapshots are prepared once,
          and public page visits create no live requests to IESO. Grid data remains provincial context only;
          the dashboard does not infer facility-level timing, price exposure, or fuel attribution.
        </div>
        """,
        unsafe_allow_html=True,
    )


def sidebar_bps_filters(bps: pd.DataFrame) -> dict[str, object]:
    st.sidebar.markdown("### BPS filters")
    st.sidebar.caption("Choose values, then apply once for a smoother refresh.")
    with st.sidebar.form("bps-filter-form", border=False):
        adjusted_only = st.checkbox(
            "Adjusted scope only",
            value=True,
            help="Excludes the single catastrophic-magnitude anomaly pending source verification.",
        )
        sectors = st.multiselect("Sector", sorted(bps["sector"].unique()))
        property_types = st.multiselect(
            "Property type",
            sorted(bps["property_type"].unique()),
            placeholder="All property types",
        )
        cities = st.multiselect(
            "City",
            sorted(bps["city"].unique()),
            placeholder="All cities",
        )
        organization_query = st.text_input(
            "Organization contains",
            placeholder="e.g. Toronto",
        )
        st.form_submit_button("Apply filters", width="stretch")
    return {
        "sectors": sectors,
        "property_types": property_types,
        "cities": cities,
        "organization_query": organization_query,
        "adjusted_only": adjusted_only,
    }


def render_bps_explorer(bps: pd.DataFrame, filters: dict[str, object]) -> None:
    hero(
        "Broader Public Sector",
        "Facility portfolio explorer",
        "Filter 11,857 public-sector disclosures, compare sectors, and inspect high-impact facilities.",
        "2024 disclosure year · Quality-adjusted by default",
    )
    filtered = filter_bps(bps, **filters)
    if filtered.empty:
        st.warning("No facilities match the current filters. Broaden one or more selections in the sidebar.")
        return

    if not filters["adjusted_only"]:
        st.warning(
            "Raw scope includes one extreme source record that dominates totals. Use it for data-quality review, not portfolio benchmarking."
        )

    metrics = portfolio_metrics(filtered)
    baseline = portfolio_metrics(bps.loc[bps["included_adjusted"]])
    section_heading(
        "Filtered portfolio",
        f"{metrics['facilities']:,} facilities across {metrics['organizations']:,} organizations.",
    )
    columns = st.columns(5)
    columns[0].metric("Facilities", f"{metrics['facilities']:,}")
    columns[1].metric("Site energy (million GJ)", f"{metrics['site_energy_gj'] / 1_000_000:.2f}")
    columns[2].metric("GHG emissions (MtCO₂e)", f"{metrics['ghg_tco2e'] / 1_000_000:.2f}")
    columns[3].metric(
        "Median EUI",
        finite_or_dash(metrics["median_eui"]),
        help="Recalculated energy-use intensity in ekWh/sqft.",
    )
    columns[4].metric(
        "Median GHG intensity",
        finite_or_dash(metrics["median_ghgi"]),
        help="Recalculated greenhouse-gas intensity in kgCO₂e/m².",
    )
    st.caption(
        f"Selection represents {metrics['site_energy_gj'] / baseline['site_energy_gj']:.1%} of adjusted BPS site energy "
        f"and {metrics['ghg_tco2e'] / baseline['ghg_tco2e']:.1%} of adjusted BPS GHG emissions."
    )

    portfolio_tab, facilities_tab = st.tabs(["Portfolio patterns", "Facility table"])
    with portfolio_tab:
        left, right = st.columns(2, gap="large")
        with left:
            st.subheader("Sector footprint")
            st.caption("Relative shares within the current filter selection.")
            plot(sector_share_figure(sector_summary(filtered)), "bps-sector-share")
        with right:
            st.subheader("Site energy mix")
            st.caption("Component totals; unallocated differences are kept visible.")
            plot(bps_energy_mix_figure(bps_energy_mix(filtered)), "bps-energy-mix")

        st.subheader("Energy intensity and emissions")
        st.caption(
            "Each active sector has its own panel and independent log scales, so extreme values stay visible without compressing the portfolio. "
            "The balanced sample retains the highest emitters; bubble area reflects site energy."
        )
        plot(facility_scatter_figure(filtered), "bps-facility-scatter")

    with facilities_tab:
        controls = st.columns([1.4, 0.8, 1.8])
        metric_options = {
            "GHG emissions": "ghg_tco2e",
            "Site energy": "site_energy_gj",
            "Recalculated EUI": "eui_ekwh_sqft",
            "GHG intensity": "ghgi_kg_m2",
        }
        ranking_label = controls[0].selectbox("Rank facilities by", list(metric_options))
        row_limit = controls[1].select_slider("Rows", options=[25, 50, 100, 250], value=50)
        controls[2].caption(
            "High absolute emissions indicate reduction scale; high intensity indicates peer-relative efficiency opportunity."
        )
        ranking_column = metric_options[ranking_label]
        ranked = filtered.dropna(subset=[ranking_column]).nlargest(row_limit, ranking_column)
        display_columns = [
            "facility_name",
            "organization",
            "sector",
            "property_type",
            "city",
            "site_energy_gj",
            "ghg_tco2e",
            "eui_ekwh_sqft",
            "ghgi_kg_m2",
            "quality_status",
        ]
        display = ranked[display_columns].rename(
            columns={
                "facility_name": "Facility",
                "organization": "Organization",
                "sector": "Sector",
                "property_type": "Property type",
                "city": "City",
                "site_energy_gj": "Site energy (GJ)",
                "ghg_tco2e": "GHG (tCO₂e)",
                "eui_ekwh_sqft": "EUI (ekWh/sqft)",
                "ghgi_kg_m2": "GHG intensity (kgCO₂e/m²)",
                "quality_status": "Quality status",
            }
        )
        st.dataframe(
            display,
            width="stretch",
            hide_index=True,
            column_config={
                "Site energy (GJ)": st.column_config.NumberColumn(format="%.0f"),
                "GHG (tCO₂e)": st.column_config.NumberColumn(format="%.2f"),
                "EUI (ekWh/sqft)": st.column_config.NumberColumn(format="%.2f"),
                "GHG intensity (kgCO₂e/m²)": st.column_config.NumberColumn(format="%.2f"),
            },
        )
        st.download_button(
            "Download current ranking (CSV)",
            data=display.to_csv(index=False).encode("utf-8-sig"),
            file_name="bps_2024_filtered_facilities.csv",
            mime="text/csv",
        )


def render_grid(
    ieso: pd.DataFrame,
    monthly_generation: pd.DataFrame,
    demand_comparison: pd.DataFrame,
    generation_comparison: pd.DataFrame,
    price_comparison: pd.DataFrame,
    matched_summary: pd.DataFrame,
) -> None:
    hero(
        "IESO historical reports",
        "Ontario grid context",
        "Compare the Ontario system across 2024–2026, then inspect the detailed 2024 hourly snapshot.",
        "Comparison through Jun 2026 · Served locally",
    )
    comparison = matched_summary.set_index("year")
    latest = comparison.loc[2026]
    prior = comparison.loc[2025]
    demand_change = latest["ontario_energy_twh"] / prior["ontario_energy_twh"] - 1
    peak_change = latest["peak_demand_mw"] / prior["peak_demand_mw"] - 1
    generation_change = latest["reported_generation_twh"] / prior["reported_generation_twh"] - 1
    non_emitting_change = (
        latest["non_emitting_generation_share"] - prior["non_emitting_generation_share"]
    )
    columns = st.columns(4)
    columns[0].metric(
        "2026 Jan–Jun demand",
        f"{latest['ontario_energy_twh']:.2f} TWh",
        f"{demand_change:+.1%} vs 2025",
        delta_color="off",
    )
    columns[1].metric(
        "2026 Jan–Jun peak",
        f"{latest['peak_demand_mw']:,.0f} MW",
        f"{peak_change:+.1%} vs 2025",
        delta_color="off",
    )
    columns[2].metric(
        "Reported generation",
        f"{latest['reported_generation_twh']:.2f} TWh",
        f"{generation_change:+.1%} vs 2025",
        delta_color="off",
    )
    columns[3].metric(
        "Non-emitting generation",
        f"{latest['non_emitting_generation_share']:.1%}",
        f"{non_emitting_change * 100:+.1f} pp vs 2025",
    )

    comparison_tab, demand_tab, generation_tab, price_tab = st.tabs(
        ["Compare", "Demand 2024", "Generation 2024", "Prices"]
    )
    daily = grid_daily(ieso)

    with comparison_tab:
        section_heading(
            "Matched system indicators",
            "Monthly demand keeps the available full-year context; fuel shares use the common January–June window.",
        )
        left, right = st.columns([1.08, 0.92], gap="large")
        with left:
            st.subheader("Monthly Ontario demand")
            plot(demand_comparison_figure(demand_comparison), "grid-demand-comparison")
        with right:
            st.subheader("Generation mix · Jan–Jun")
            plot(
                matched_generation_mix_figure(generation_comparison),
                "grid-generation-comparison",
            )
        st.markdown(
            """
            <div class="eco-note">
              The 2026 comparison stops at June, the latest month complete in both demand and monthly fuel reports.
              The official 2025 demand archive contains 743 of 744 hours in May; the missing hour is disclosed and not imputed.
            </div>
            """,
            unsafe_allow_html=True,
        )

    with demand_tab:
        section_heading(
            "2024 demand through the year",
            "Daily peak demand and a seven-day rolling average reveal the seasonal profile without real-time polling.",
        )
        start, end = st.date_input(
            "Demand date range",
            value=(date(2024, 1, 1), date(2024, 12, 31)),
            min_value=date(2024, 1, 1),
            max_value=date(2024, 12, 31),
            key="demand-date-range",
        )
        mask = daily["date"].between(pd.Timestamp(start), pd.Timestamp(end))
        plot(daily_demand_figure(daily.loc[mask]), "grid-demand-daily")
        st.caption(
            "Ontario Demand represents electricity supplied from the IESO-administered market for Ontario load, including applicable losses."
        )

    with generation_tab:
        section_heading(
            "2024 generation by fuel",
            "Monthly energy uses the more complete IESO monthly fuel report; hourly profiles use the ≥20 MW registered-generator report.",
        )
        left, right = st.columns([1.2, 0.8], gap="large")
        with left:
            plot(monthly_generation_figure(monthly_generation), "grid-generation-monthly")
        with right:
            plot(generation_mix_figure(monthly_generation), "grid-generation-mix")

        month_names = list(pd.date_range("2024-01-01", periods=12, freq="MS").month_name())
        selected_month_name = st.select_slider(
            "Typical hourly profile month",
            options=month_names,
            value="July",
        )
        selected_month = month_names.index(selected_month_name) + 1
        plot(
            hourly_generation_profile_figure(ieso, selected_month),
            "grid-generation-hourly-profile",
        )
        st.caption(
            "Reported generator output and Ontario demand should not be subtracted directly: imports, exports, losses, embedded generation, and report coverage differ."
        )

    with price_tab:
        section_heading(
            "One unit, two market regimes",
            "HOEP ended on April 30, 2025; OEMP began on May 1. The two measures are deliberately separated.",
        )
        plot(market_price_regime_figure(price_comparison), "grid-price-regimes")
        st.caption(
            "Both panels use CAD/MWh, but definitions and weighting differ. OEMP equals weighted DA-OZP plus LFDA; neither measure is a retail bill rate."
        )
        with st.expander("Inspect daily 2024 legacy HOEP"):
            start, end = st.date_input(
                "Price date range",
                value=(date(2024, 1, 1), date(2024, 12, 31)),
                min_value=date(2024, 1, 1),
                max_value=date(2024, 12, 31),
                key="price-date-range",
            )
            mask = daily["date"].between(pd.Timestamp(start), pd.Timestamp(end))
            plot(daily_price_figure(daily.loc[mask]), "grid-price-daily")


def render_methodology(manifest: dict[str, object]) -> None:
    hero(
        "Transparent by design",
        "Data, method, and limitations",
        "Every public source is version-pinned or capture-hashed before deployment; the live app makes no IESO requests.",
        "Reproducible · Source-linked · Low-footprint",
    )

    bps_meta = manifest["bps"]
    ieso_meta = manifest["ieso"]
    comparison_meta = ieso_meta["comparison"]
    section_heading("Snapshot status", "Coverage and provenance carried with the deployed data.")
    columns = st.columns(4)
    columns[0].metric("BPS records", f"{bps_meta['rows']:,}")
    columns[1].metric("Adjusted records", f"{bps_meta['adjusted_rows']:,}")
    columns[2].metric("Grid comparison", "3 years", "Through Jun 2026", delta_color="off")
    columns[3].metric("Runtime network calls", "None")

    section_heading(
        "Official sources",
        "Versioned reports and the capture-hashed IESO price table used by the offline build step.",
    )
    cards = []
    source_titles = {
        "demand": "2024 hourly demand",
        "generation": "2024 hourly output by fuel",
        "generation_monthly": "2024 monthly output by fuel",
        "price": "2024 hourly HOEP",
        "demand_2025": "2025 hourly demand",
        "demand_2026": "2026 hourly demand snapshot",
        "generation_monthly_2025": "2025 monthly output by fuel",
        "generation_monthly_2026": "2026 monthly output by fuel",
        "legacy_price_2025": "2025 legacy HOEP",
        "oemp_weighted_monthly": "2025–2026 weighted OEMP",
    }
    source_items = list(ieso_meta["sources"].items())
    source_items.extend(
        (name, comparison_meta["sources"][name])
        for name in [
            "demand_2025",
            "demand_2026",
            "generation_monthly_2025",
            "generation_monthly_2026",
            "legacy_price_2025",
            "oemp_weighted_monthly",
        ]
    )
    for name, metadata in source_items:
        cards.append(
            f'<div class="eco-source-card"><strong><a href="{html.escape(metadata["url"])}" '
            f'target="_blank">{html.escape(source_titles[name])}</a></strong>'
            f'<span>SHA-256 · {html.escape(metadata["sha256"][:16])}…</span></div>'
        )
    st.markdown(f"<div class='eco-source-grid'>{''.join(cards)}</div>", unsafe_allow_html=True)

    section_heading("How to read the BPS results", "The dashboard preserves source values while separating data quality from performance.")
    st.markdown(
        """
        - **Adjusted totals** exclude one catastrophic-magnitude record pending verification; the raw value remains in the source workbook.
        - **Recalculated EUI** = Site Energy (GJ) ÷ self-reported GFA (m²) × 25.8064, using records with valid GFA of at least 10 m².
        - **Recalculated GHG intensity** = GHG (tCO₂e) × 1,000 ÷ self-reported GFA (m²).
        - **High impact** (absolute GHG) and **high peer-relative intensity** are distinct management questions.
        - The facility scatter uses sector-specific panels and logarithmic axes; compare patterns within each panel rather than raw screen position across panels.
        """
    )

    section_heading("IESO reporting boundaries", "System data has its own definitions and should not be treated as facility telemetry.")
    st.markdown(
        """
        - **Ontario Demand** and **Market Demand** are different IESO measures; the dashboard uses Ontario Demand for provincial energy and peak metrics.
        - Multi-year comparisons are capped at **June 30, 2026** and use January–June when comparing annual totals or fuel shares.
        - The official 2025 demand archive omits one hour on May 1 (743/744 hours); the dashboard discloses the gap and does not impute it.
        - Monthly generation includes transmission-connected generators in the IESO fuel report but excludes embedded generation.
        - The hourly fuel profile covers registered generators represented in the hourly report (generally 20 MW or greater).
        - HOEP ended on April 30, 2025; OEMP began on May 1. They are shown as separate market regimes, not one unchanged time series.
        - Demand and generation totals are not a direct balance because imports, exports, losses, embedded generation, and reporting coverage differ.
        """
    )

    st.markdown(
        f"""
        <div class="eco-note">
          Snapshot built {html.escape(manifest['generated_at_utc'])}. Source workbook hash:
          <code>{html.escape(bps_meta['sha256'][:24])}…</code>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(
        "[View the project on GitHub](https://github.com/necromancer118/ontario-bps-energy-ghg-analysis-2024) · "
        "[IESO Data Directory](https://www.ieso.ca/Power-Data/Data-Directory) · "
        "[Ontario BPS data catalogue](https://data.ontario.ca/en/dataset/energy-use-and-greenhouse-gas-emissions-for-the-broader-public-sector)"
    )


inject_styles()
(
    bps_data,
    ieso_data,
    monthly_generation_data,
    demand_comparison_data,
    generation_comparison_data,
    price_comparison_data,
    matched_summary_data,
    data_manifest,
) = get_data()

with st.sidebar:
    st.markdown(
        """
        <div class="eco-brand">
          <div class="eco-brand-mark">◒</div>
          <div class="eco-brand-copy"><strong>Ontario Energy</strong><span>BPS + grid explorer</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    page = st.radio(
        "Explore",
        ["Overview", "BPS Explorer", "Ontario Grid", "Data & Method"],
        label_visibility="collapsed",
    )
    st.divider()
    st.caption("BPS 2024 · IESO through Jun 2026 · No live polling")

filters: dict[str, object] | None = None
if page == "BPS Explorer":
    filters = sidebar_bps_filters(bps_data)

if page == "Overview":
    render_overview(
        bps_data,
        demand_comparison_data,
        generation_comparison_data,
        matched_summary_data,
    )
elif page == "BPS Explorer":
    render_bps_explorer(bps_data, filters or {})
elif page == "Ontario Grid":
    render_grid(
        ieso_data,
        monthly_generation_data,
        demand_comparison_data,
        generation_comparison_data,
        price_comparison_data,
        matched_summary_data,
    )
else:
    render_methodology(data_manifest)
