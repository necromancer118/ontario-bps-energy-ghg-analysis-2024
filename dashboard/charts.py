"""Plotly chart builders with a shared, accessible visual language."""

from __future__ import annotations

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots


PRIMARY = "#0F766E"
SECONDARY = "#2A9D8F"
INK = "#16324F"
MUTED = "#667085"
GRID = "#DDE7E4"
AMBER = "#E9C46A"
ORANGE = "#E07A5F"

SECTOR_COLORS = {
    "Municipal": PRIMARY,
    "Post-Secondary": "#3B82F6",
    "Public Hospital": ORANGE,
}

FUEL_COLORS = {
    "Nuclear": "#7C5CC4",
    "Hydro": "#2F80ED",
    "Gas": ORANGE,
    "Wind": SECONDARY,
    "Solar": AMBER,
    "Biofuel": "#6B8E23",
}

ENERGY_COLORS = {
    "Electricity": "#2F80ED",
    "Natural gas": ORANGE,
    "District energy": "#7C5CC4",
    "Other fuels": AMBER,
    "Unallocated / difference": "#98A2B3",
}

YEAR_COLORS = {
    2024: "#7AA99B",
    2025: "#3B82F6",
    2026: PRIMARY,
}

YEAR_DASHES = {
    2024: "dot",
    2025: "dash",
    2026: "solid",
}

YEAR_SYMBOLS = {
    2024: "circle-open",
    2025: "diamond-open",
    2026: "circle",
}


def finish_figure(
    figure: go.Figure,
    *,
    height: int = 410,
    x_title: str | None = None,
    y_title: str | None = None,
    legend_title: str | None = None,
) -> go.Figure:
    figure.update_layout(
        height=height,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font={"family": "Segoe UI, system-ui, sans-serif", "color": INK, "size": 13},
        margin={"l": 20, "r": 20, "t": 30, "b": 46},
        hoverlabel={"bgcolor": "white", "font_color": INK, "bordercolor": GRID},
        legend={
            "title_text": legend_title,
            "orientation": "h",
            "yanchor": "bottom",
            "y": 1.02,
            "xanchor": "left",
            "x": 0,
        },
        transition={"duration": 220, "easing": "cubic-in-out"},
    )
    figure.update_xaxes(title_text=x_title, gridcolor=GRID, zeroline=False, showline=False)
    figure.update_yaxes(title_text=y_title, gridcolor=GRID, zeroline=False, showline=False)
    return figure


def sector_share_figure(summary: pd.DataFrame) -> go.Figure:
    labels = {
        "gfa_share": "Floor area",
        "energy_share": "Site energy",
        "ghg_share": "GHG emissions",
    }
    long = summary.melt(
        id_vars="sector",
        value_vars=list(labels),
        var_name="measure",
        value_name="share",
    )
    long["measure"] = long["measure"].map(labels)
    figure = px.bar(
        long,
        x="share",
        y="sector",
        color="measure",
        orientation="h",
        barmode="group",
        text=long["share"].map(lambda value: f"{value:.1%}"),
        color_discrete_map={
            "Floor area": "#A7C7C1",
            "Site energy": PRIMARY,
            "GHG emissions": ORANGE,
        },
        category_orders={"sector": summary["sector"].tolist()},
    )
    figure.update_traces(textposition="outside", cliponaxis=False, hovertemplate="%{y}<br>%{fullData.name}: %{x:.1%}<extra></extra>")
    figure.update_xaxes(tickformat=".0%", range=[0, max(0.5, float(long["share"].max()) * 1.18)])
    return finish_figure(figure, x_title="Share of filtered portfolio", y_title=None, legend_title=None)


def bps_energy_mix_figure(mix: pd.DataFrame) -> go.Figure:
    component_order = list(ENERGY_COLORS)
    figure = px.bar(
        mix,
        x="sector",
        y="share",
        color="component",
        barmode="stack",
        color_discrete_map=ENERGY_COLORS,
        category_orders={"component": component_order},
        custom_data=["energy_gj"],
    )
    figure.update_traces(
        hovertemplate=(
            "%{x}<br>%{fullData.name}: %{y:.1%}"
            "<br>%{customdata[0]:,.0f} GJ<extra></extra>"
        )
    )
    figure.update_yaxes(tickformat=".0%", range=[0, 1])
    return finish_figure(figure, x_title=None, y_title="Share of tracked site energy", legend_title=None)


def _sample_facilities_by_sector(frame: pd.DataFrame, max_points: int) -> pd.DataFrame:
    """Return a deterministic, sector-balanced sample that retains large emitters."""
    if max_points <= 0:
        raise ValueError("max_points must be greater than zero")
    if len(frame) <= max_points:
        return frame.copy()

    sector_order = [sector for sector in SECTOR_COLORS if sector in set(frame["sector"])]
    sector_order.extend(sorted(set(frame["sector"]) - set(sector_order)))
    counts = frame["sector"].value_counts().to_dict()
    quotas = {sector: 0 for sector in sector_order}
    active = [sector for sector in sector_order if counts.get(sector, 0)]
    remaining = max_points

    # Water-fill the sample allocation so smaller sectors remain fully visible,
    # then give unused capacity to the larger sectors.
    while active and remaining:
        increment = max(1, remaining // len(active))
        for sector in list(active):
            available = counts[sector] - quotas[sector]
            take = min(increment, available, remaining)
            quotas[sector] += take
            remaining -= take
            if quotas[sector] == counts[sector]:
                active.remove(sector)
            if not remaining:
                break

    samples: list[pd.DataFrame] = []
    for seed_offset, sector in enumerate(sector_order):
        sector_frame = frame.loc[frame["sector"].eq(sector)]
        quota = quotas[sector]
        if len(sector_frame) <= quota:
            samples.append(sector_frame)
            continue

        priority_count = min(quota, max(24, quota // 4))
        priority = sector_frame.nlargest(priority_count, "ghg_tco2e")
        remainder = sector_frame.drop(priority.index)
        random_sample = remainder.sample(
            quota - priority_count,
            random_state=2024 + seed_offset,
        )
        samples.append(pd.concat([priority, random_sample]))

    return pd.concat(samples, ignore_index=True)


def facility_scatter_figure(frame: pd.DataFrame, max_points: int = 2_500) -> go.Figure:
    """Compare facility EUI and emissions in one uncluttered panel per sector."""
    working = frame.loc[
        frame["included_eui_benchmark"]
        & frame["eui_ekwh_sqft"].gt(0)
        & frame["ghg_tco2e"].gt(0)
    ].copy()
    working = _sample_facilities_by_sector(working, max_points)

    sector_order = [sector for sector in SECTOR_COLORS if sector in set(working["sector"])]
    sector_order.extend(sorted(set(working["sector"]) - set(sector_order)))
    if not sector_order:
        figure = go.Figure()
        figure.add_annotation(
            text="No facilities with valid EUI and emissions in this selection.",
            x=0.5,
            y=0.5,
            xref="paper",
            yref="paper",
            showarrow=False,
            font={"color": MUTED, "size": 14},
        )
        return finish_figure(figure, height=320, x_title=None, y_title=None)

    figure = make_subplots(
        rows=len(sector_order),
        cols=1,
        shared_xaxes=False,
        shared_yaxes=False,
        vertical_spacing=0.08 if len(sector_order) > 1 else 0,
        subplot_titles=[
            f"{sector} · {(working['sector'] == sector).sum():,} facilities shown"
            for sector in sector_order
        ],
    )

    working["bubble_size"] = working["site_energy_gj"].clip(lower=1).pow(0.45)
    size_reference = 2 * float(working["bubble_size"].max()) / (20**2)
    hover_template = (
        "<b>%{hovertext}</b><br>%{customdata[0]}"
        "<br>%{customdata[1]} · %{customdata[2]}"
        "<br>EUI: %{x:,.1f} ekWh/sqft"
        "<br>GHG: %{y:,.1f} tCO₂e"
        "<br>Site energy: %{customdata[3]:,.0f} GJ<extra></extra>"
    )

    for row, sector in enumerate(sector_order, start=1):
        sector_frame = working.loc[working["sector"].eq(sector)]
        custom_data = sector_frame[["organization", "property_type", "city", "site_energy_gj"]].to_numpy()
        figure.add_trace(
            go.Scattergl(
                x=sector_frame["eui_ekwh_sqft"],
                y=sector_frame["ghg_tco2e"],
                mode="markers",
                name=sector,
                showlegend=False,
                text=sector_frame["facility_name"],
                customdata=custom_data,
                hovertemplate=hover_template,
                marker={
                    "color": SECTOR_COLORS.get(sector, SECONDARY),
                    "opacity": 0.58,
                    "size": sector_frame["bubble_size"],
                    "sizemode": "area",
                    "sizeref": size_reference,
                    "sizemin": 3,
                },
            ),
            row=row,
            col=1,
        )

    height = 470 if len(sector_order) == 1 else 285 * len(sector_order)
    finish_figure(figure, height=height, x_title=None, y_title=None, legend_title=None)
    figure.update_layout(
        margin={"l": 78, "r": 24, "t": 54, "b": 62},
        hovermode="closest",
    )
    figure.update_annotations(font={"color": INK, "size": 14}, x=0, xanchor="left")
    figure.update_xaxes(
        type="log",
        dtick=1,
        title_text=None,
        gridcolor=GRID,
        zeroline=False,
        showline=False,
        exponentformat="SI",
        showexponent="all",
    )
    figure.update_yaxes(
        type="log",
        dtick=1,
        title_text=None,
        automargin=True,
        gridcolor=GRID,
        zeroline=False,
        showline=False,
        exponentformat="SI",
        showexponent="all",
    )
    figure.update_xaxes(title_text="Recalculated EUI (ekWh/sqft, log scale)", row=len(sector_order), col=1)
    figure.update_yaxes(
        title_text="GHG emissions (tCO₂e, log scale)",
        title_standoff=8,
        row=(len(sector_order) + 1) // 2,
        col=1,
    )
    return figure


def daily_demand_figure(daily: pd.DataFrame) -> go.Figure:
    working = daily.copy()
    working["seven_day_average_mw"] = working["average_demand_mw"].rolling(7, min_periods=1).mean()
    figure = go.Figure()
    figure.add_trace(
        go.Scatter(
            x=working["date"],
            y=working["peak_demand_mw"],
            mode="lines",
            name="Daily peak",
            line={"color": "#A7C7C1", "width": 1.4},
            hovertemplate="%{x|%b %d}<br>Peak: %{y:,.0f} MW<extra></extra>",
        )
    )
    figure.add_trace(
        go.Scatter(
            x=working["date"],
            y=working["seven_day_average_mw"],
            mode="lines",
            name="7-day average demand",
            line={"color": PRIMARY, "width": 3},
            hovertemplate="%{x|%b %d}<br>7-day average: %{y:,.0f} MW<extra></extra>",
        )
    )
    return finish_figure(figure, height=430, x_title=None, y_title="Demand (MW)", legend_title=None)


def demand_comparison_figure(monthly_demand: pd.DataFrame) -> go.Figure:
    """Compare monthly Ontario energy demand without loading later-year hourly data."""

    figure = go.Figure()
    for year in sorted(monthly_demand["year"].unique()):
        annual = monthly_demand.loc[monthly_demand["year"].eq(year)].sort_values("month")
        figure.add_trace(
            go.Scatter(
                x=annual["month"],
                y=annual["ontario_energy_gwh"] / 1_000,
                mode="lines+markers",
                name=str(year),
                line={
                    "color": YEAR_COLORS.get(int(year), SECONDARY),
                    "width": 3.2 if int(year) == 2026 else 2.2,
                    "dash": YEAR_DASHES.get(int(year), "solid"),
                },
                marker={
                    "size": 8,
                    "symbol": YEAR_SYMBOLS.get(int(year), "circle"),
                    "line": {"width": 1.2},
                },
                customdata=annual[["month_name", "peak_demand_mw", "coverage_ratio"]].to_numpy(),
                hovertemplate=(
                    f"<b>{int(year)} · %{{customdata[0]}}</b>"
                    "<br>Ontario demand: %{y:.2f} TWh"
                    "<br>Monthly peak: %{customdata[1]:,.0f} MW"
                    "<br>Hourly coverage: %{customdata[2]:.2%}<extra></extra>"
                ),
            )
        )
    month_names = list(pd.date_range("2024-01-01", periods=12, freq="MS").month_name())
    figure.update_xaxes(
        tickmode="array",
        tickvals=list(range(1, 13)),
        ticktext=[month[:3] for month in month_names],
        range=[0.75, 12.25],
    )
    return finish_figure(
        figure,
        height=430,
        x_title=None,
        y_title="Ontario demand (TWh)",
        legend_title=None,
    )


def matched_generation_mix_figure(monthly_generation: pd.DataFrame) -> go.Figure:
    """Compare reported fuel shares over the common January–June period."""

    working = monthly_generation.loc[monthly_generation["is_matched_ytd"]].copy()
    grouped = (
        working.groupby(["year", "fuel"], as_index=False)["energy_gwh"]
        .sum()
        .sort_values(["year", "fuel"])
    )
    grouped["share"] = grouped["energy_gwh"] / grouped.groupby("year")["energy_gwh"].transform("sum")
    grouped["year_label"] = grouped["year"].astype(str)
    grouped["label"] = grouped["share"].map(lambda value: f"{value:.0%}" if value >= 0.045 else "")
    fuel_order = ["Nuclear", "Hydro", "Wind", "Solar", "Biofuel", "Gas"]
    figure = px.bar(
        grouped,
        x="year_label",
        y="share",
        color="fuel",
        text="label",
        barmode="stack",
        color_discrete_map=FUEL_COLORS,
        category_orders={"fuel": fuel_order, "year_label": ["2024", "2025", "2026"]},
        custom_data=["energy_gwh"],
    )
    figure.update_traces(
        textposition="inside",
        hovertemplate=(
            "%{x} Jan–Jun<br>%{fullData.name}: %{customdata[0]:,.0f} GWh"
            "<br>Share: %{y:.1%}<extra></extra>"
        ),
    )
    figure.update_yaxes(tickformat=".0%", range=[0, 1])
    figure.update_layout(uniformtext_minsize=11, uniformtext_mode="hide")
    return finish_figure(
        figure,
        height=430,
        x_title=None,
        y_title="Share of reported generation",
        legend_title=None,
    )


def market_price_regime_figure(monthly_price: pd.DataFrame) -> go.Figure:
    """Keep legacy HOEP and renewed-market OEMP in separate visual panels."""

    legacy = monthly_price.loc[monthly_price["comparability_group"].eq("legacy_hoep")].sort_values(
        "month_start"
    )
    renewed = monthly_price.loc[monthly_price["comparability_group"].eq("renewed_oemp")].sort_values(
        "month_start"
    )
    figure = make_subplots(
        rows=2,
        cols=1,
        shared_xaxes=False,
        vertical_spacing=0.16,
        subplot_titles=[
            "Legacy market · HOEP through April 2025",
            "Renewed market · OEMP from May 2025",
        ],
    )
    figure.add_trace(
        go.Scatter(
            x=legacy["month_start"],
            y=legacy["price_cad_mwh"],
            mode="lines+markers",
            name="Demand-weighted HOEP",
            showlegend=False,
            line={"color": ORANGE, "width": 2.5},
            marker={"size": 7, "symbol": "diamond-open"},
            customdata=legacy[["average_method"]].to_numpy(),
            hovertemplate=(
                "%{x|%b %Y}<br>HOEP: $%{y:.2f}/MWh"
                "<br>%{customdata[0]}<extra></extra>"
            ),
        ),
        row=1,
        col=1,
    )
    figure.add_trace(
        go.Scatter(
            x=renewed["month_start"],
            y=renewed["price_cad_mwh"],
            mode="lines+markers",
            name="Weighted OEMP",
            showlegend=False,
            line={"color": PRIMARY, "width": 3},
            marker={"size": 8, "symbol": "circle"},
            customdata=renewed[["da_ozp_cad_mwh", "lfda_cad_mwh"]].to_numpy(),
            hovertemplate=(
                "%{x|%b %Y}<br>OEMP: $%{y:.2f}/MWh"
                "<br>DA-OZP: $%{customdata[0]:.2f}"
                "<br>LFDA: $%{customdata[1]:.2f}<extra></extra>"
            ),
        ),
        row=2,
        col=1,
    )
    finish_figure(figure, height=610, x_title=None, y_title=None, legend_title=None)
    figure.update_layout(margin={"l": 72, "r": 24, "t": 56, "b": 48})
    figure.update_annotations(font={"color": INK, "size": 14}, x=0, xanchor="left")
    figure.update_xaxes(tickformat="%b\n%Y", dtick="M3", row=1, col=1)
    figure.update_xaxes(tickformat="%b\n%Y", dtick="M2", row=2, col=1)
    figure.update_yaxes(title_text="HOEP (CAD/MWh)", rangemode="tozero", row=1, col=1)
    figure.update_yaxes(title_text="OEMP (CAD/MWh)", rangemode="tozero", row=2, col=1)
    return figure


def monthly_generation_figure(monthly_generation: pd.DataFrame) -> go.Figure:
    full_months = list(pd.date_range("2024-01-01", periods=12, freq="MS").month_name())
    figure = px.bar(
        monthly_generation,
        x="month_name",
        y="energy_gwh",
        color="fuel",
        barmode="stack",
        color_discrete_map=FUEL_COLORS,
        category_orders={
            "month_name": full_months,
            "fuel": list(FUEL_COLORS),
        },
    )
    figure.update_traces(hovertemplate="%{x}<br>%{fullData.name}: %{y:,.0f} GWh<extra></extra>")
    figure.update_xaxes(
        tickmode="array",
        tickvals=full_months[::2],
        ticktext=[month[:3] for month in full_months[::2]],
        tickangle=0,
    )
    return finish_figure(figure, height=450, x_title=None, y_title="Generation (GWh)", legend_title=None)


def generation_mix_figure(monthly_generation: pd.DataFrame) -> go.Figure:
    annual = (
        monthly_generation.groupby("fuel", as_index=False)["energy_gwh"]
        .sum()
        .sort_values("energy_gwh", ascending=False)
    )
    figure = px.pie(
        annual,
        values="energy_gwh",
        names="fuel",
        hole=0.62,
        color="fuel",
        color_discrete_map=FUEL_COLORS,
    )
    figure.update_traces(
        textinfo="percent",
        textposition="inside",
        hovertemplate="%{label}<br>%{value:,.0f} GWh · %{percent}<extra></extra>",
        sort=False,
    )
    figure.update_layout(uniformtext_minsize=11, uniformtext_mode="hide")
    figure.add_annotation(
        text=f"{annual['energy_gwh'].sum() / 1_000:.1f}<br><span style='font-size:12px'>TWh reported</span>",
        x=0.5,
        y=0.5,
        showarrow=False,
        font={"color": INK, "size": 20},
    )
    return finish_figure(figure, height=450, legend_title=None)


def monthly_demand_price_figure(monthly: pd.DataFrame) -> go.Figure:
    figure = make_subplots(specs=[[{"secondary_y": True}]])
    figure.add_trace(
        go.Bar(
            x=monthly["month_name"],
            y=monthly["ontario_energy_gwh"] / 1_000,
            name="Ontario demand",
            marker_color="#A7C7C1",
            hovertemplate="%{x}<br>Demand: %{y:.2f} TWh<extra></extra>",
        ),
        secondary_y=False,
    )
    figure.add_trace(
        go.Scatter(
            x=monthly["month_name"],
            y=monthly["weighted_hoep_cad_mwh"],
            name="Demand-weighted HOEP",
            mode="lines+markers",
            line={"color": ORANGE, "width": 3},
            marker={"size": 8, "symbol": "diamond"},
            hovertemplate="%{x}<br>Weighted HOEP: $%{y:.2f}/MWh<extra></extra>",
        ),
        secondary_y=True,
    )
    finish_figure(figure, height=430, x_title=None, y_title=None, legend_title=None)
    figure.update_xaxes(
        tickmode="array",
        tickvals=monthly["month_name"].tolist()[::2],
        ticktext=monthly["month_name"].str.slice(stop=3).tolist()[::2],
        tickangle=0,
    )
    figure.update_yaxes(title_text="Ontario demand (TWh)", secondary_y=False, gridcolor=GRID)
    figure.update_yaxes(title_text="HOEP (CAD/MWh)", secondary_y=True, showgrid=False)
    return figure


def daily_price_figure(daily: pd.DataFrame) -> go.Figure:
    figure = go.Figure()
    figure.add_trace(
        go.Scatter(
            x=daily["date"],
            y=daily["average_hoep_cad_mwh"],
            mode="lines",
            name="Daily average HOEP",
            line={"color": ORANGE, "width": 2.4},
            hovertemplate="%{x|%b %d}<br>Average HOEP: $%{y:.2f}/MWh<extra></extra>",
        )
    )
    return finish_figure(figure, height=420, x_title=None, y_title="HOEP (CAD/MWh)", legend_title=None)


def hourly_generation_profile_figure(hourly: pd.DataFrame, month: int) -> go.Figure:
    fuel_columns = {column: fuel for fuel, column in {
        "Nuclear": "nuclear_mwh",
        "Hydro": "hydro_mwh",
        "Gas": "gas_mwh",
        "Wind": "wind_mwh",
        "Solar": "solar_mwh",
        "Biofuel": "biofuel_mwh",
    }.items()}
    profile = hourly.loc[hourly["month"].eq(month)].groupby("hour_ending")[list(fuel_columns)].mean()
    long = profile.reset_index().melt(id_vars="hour_ending", var_name="fuel_column", value_name="average_output_mwh")
    long["fuel"] = long["fuel_column"].map(fuel_columns)
    figure = px.area(
        long,
        x="hour_ending",
        y="average_output_mwh",
        color="fuel",
        color_discrete_map=FUEL_COLORS,
        category_orders={"fuel": list(FUEL_COLORS)},
    )
    figure.update_traces(hovertemplate="HE %{x}<br>%{fullData.name}: %{y:,.0f} MW<extra></extra>")
    figure.update_xaxes(dtick=2, range=[1, 24])
    return finish_figure(
        figure,
        height=430,
        x_title="Hour ending (Eastern prevailing time)",
        y_title="Average hourly output (MWh)",
        legend_title=None,
    )
