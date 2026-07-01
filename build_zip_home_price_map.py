from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
import zipfile

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import requests


ZILLOW_ZIP_ZHVI_URL = (
    "https://files.zillowstatic.com/research/public_csvs/zhvi/"
    "Zip_zhvi_uc_sfr_tier_0.33_0.67_sm_sa_month.csv"
)
CENSUS_ZCTA_GAZETTEER_URL = (
    "https://www2.census.gov/geo/docs/maps-data/data/gazetteer/"
    "2025_Gazetteer/2025_Gaz_zcta_national.zip"
)
OUTPUT_FILE = "zip_home_price_map.html"
CHANGE_COL = "1Y Home Price Change %"
NOW_COL = "Home Price Now"
PRIOR_COL = "Home Price 12mo Ago"
VISUAL_MIN = -0.08
VISUAL_MAX = 0.08


@dataclass(frozen=True)
class SummaryStats:
    zip_count: int
    median_change: float
    positive_share: float
    negative_share: float
    latest_month: str
    coordinate_match_share: float


def download_bytes(url: str, label: str) -> bytes:
    print(f"Downloading {label}...", flush=True)
    response = requests.get(url, timeout=240)
    response.raise_for_status()
    size_mb = len(response.content) / 1024 / 1024
    print(f"Downloaded {label}: {size_mb:,.1f} MB", flush=True)
    return response.content


def load_zillow_zip_zhvi() -> pd.DataFrame:
    content = download_bytes(ZILLOW_ZIP_ZHVI_URL, "Zillow ZIP single-family ZHVI data")
    return pd.read_csv(
        BytesIO(content),
        dtype={
            "RegionID": "string",
            "RegionName": "string",
            "RegionType": "string",
            "StateName": "string",
            "State": "string",
            "City": "string",
            "Metro": "string",
            "CountyName": "string",
        },
        low_memory=False,
    )


def load_census_zcta_centroids() -> pd.DataFrame:
    content = download_bytes(CENSUS_ZCTA_GAZETTEER_URL, "Census ZCTA centroids")
    with zipfile.ZipFile(BytesIO(content)) as zipped:
        txt_members = [name for name in zipped.namelist() if name.lower().endswith(".txt")]
        if not txt_members:
            raise RuntimeError("Census Gazetteer zip did not contain a text file.")
        with zipped.open(txt_members[0]) as handle:
            centroids = pd.read_csv(
                handle,
                sep="|",
                dtype={"GEOID": "string"},
                usecols=["GEOID", "INTPTLAT", "INTPTLONG"],
            )

    centroids = centroids.rename(
        columns={"GEOID": "ZIP", "INTPTLAT": "Latitude", "INTPTLONG": "Longitude"}
    )
    centroids["ZIP"] = centroids["ZIP"].astype("string").str.zfill(5)
    centroids["Latitude"] = pd.to_numeric(centroids["Latitude"], errors="coerce")
    centroids["Longitude"] = pd.to_numeric(centroids["Longitude"], errors="coerce")
    return centroids.dropna(subset=["ZIP", "Latitude", "Longitude"]).drop_duplicates("ZIP")


def find_date_columns(columns: list[str]) -> tuple[list[str], pd.DatetimeIndex]:
    dated: list[tuple[pd.Timestamp, str]] = []
    for column in columns:
        parsed = pd.to_datetime(str(column), format="%Y-%m-%d", errors="coerce")
        if pd.notna(parsed):
            dated.append((parsed, column))

    if len(dated) < 13:
        raise RuntimeError("Zillow ZIP file does not contain enough monthly columns.")

    dated.sort(key=lambda item: item[0])
    return [column for _, column in dated], pd.DatetimeIndex([date for date, _ in dated])


def calculate_zip_changes(raw: pd.DataFrame, centroids: pd.DataFrame) -> tuple[pd.DataFrame, str]:
    date_cols, parsed_dates = find_date_columns(raw.columns.tolist())
    values = raw[date_cols].apply(pd.to_numeric, errors="coerce")
    arr = values.to_numpy(dtype=float)
    valid = np.isfinite(arr)
    row_count = arr.shape[0]

    latest_pos = np.full(row_count, -1, dtype=int)
    has_any_value = valid.any(axis=1)
    latest_pos[has_any_value] = arr.shape[1] - 1 - np.argmax(
        valid[has_any_value, ::-1], axis=1
    )

    row_idx = np.arange(row_count)
    now_values = np.full(row_count, np.nan)
    prior_values = np.full(row_count, np.nan)

    has_latest = latest_pos >= 0
    now_values[has_latest] = arr[row_idx[has_latest], latest_pos[has_latest]]

    prior_pos = latest_pos - 12
    has_prior = prior_pos >= 0
    prior_values[has_prior] = arr[row_idx[has_prior], prior_pos[has_prior]]

    with np.errstate(divide="ignore", invalid="ignore"):
        changes = np.where(
            np.isfinite(now_values) & np.isfinite(prior_values) & (prior_values != 0),
            now_values / prior_values - 1,
            np.nan,
        )

    latest_dates = pd.Series(pd.NaT, index=raw.index, dtype="datetime64[ns]")
    latest_dates.loc[has_latest] = parsed_dates[latest_pos[has_latest]].to_numpy()

    keep_cols = [
        column
        for column in ["RegionID", "RegionName", "State", "City", "Metro", "CountyName"]
        if column in raw.columns
    ]
    output = raw[keep_cols].copy()
    output["ZIP"] = (
        output["RegionName"]
        .astype("string")
        .str.extract(r"(\d{1,5})", expand=False)
        .str.zfill(5)
    )
    output["Latest Month"] = latest_dates.dt.strftime("%Y-%m-%d")
    output[NOW_COL] = now_values
    output[PRIOR_COL] = prior_values
    output[CHANGE_COL] = changes

    merged = output.merge(centroids, how="left", on="ZIP", validate="many_to_one")
    merged["Coordinate Source"] = np.where(
        merged["Latitude"].notna() & merged["Longitude"].notna(),
        "U.S. Census Bureau 2025 Gazetteer ZCTA internal point",
        "No matching Census ZCTA centroid",
    )

    latest_month = parsed_dates.max().strftime("%B %Y")
    return merged, latest_month


def prepare_plot_data(data: pd.DataFrame) -> pd.DataFrame:
    plot_data = data.dropna(
        subset=["ZIP", "Latitude", "Longitude", NOW_COL, PRIOR_COL, CHANGE_COL]
    ).copy()
    plot_data = plot_data[
        plot_data["Latitude"].between(-90, 90) & plot_data["Longitude"].between(-180, 180)
    ]
    plot_data = plot_data.sort_values(CHANGE_COL, ascending=True)
    plot_data["Location"] = (
        plot_data["City"].fillna("").astype(str).str.strip()
        + np.where(plot_data["CountyName"].notna(), ", ", "")
        + plot_data["CountyName"].fillna("").astype(str).str.strip()
    ).str.strip(", ")
    plot_data["Location"] = plot_data["Location"].replace("", "ZIP centroid")
    return plot_data


def summarize(plot_data: pd.DataFrame, all_data: pd.DataFrame, latest_month: str) -> SummaryStats:
    changes = plot_data[CHANGE_COL]
    matched = all_data["Latitude"].notna() & all_data["Longitude"].notna()
    valid_change = all_data[CHANGE_COL].notna()
    coordinate_match_share = float((matched & valid_change).sum() / max(valid_change.sum(), 1))
    return SummaryStats(
        zip_count=int(len(plot_data)),
        median_change=float(changes.median()),
        positive_share=float((changes > 0).mean()),
        negative_share=float((changes < 0).mean()),
        latest_month=latest_month,
        coordinate_match_share=coordinate_match_share,
    )


def format_percent(value: float) -> str:
    return f"{value:.1%}"


def format_signed_percent(value: float) -> str:
    return f"{value:+.1%}"


def build_figure(
    plot_data: pd.DataFrame,
    stats: SummaryStats,
    build_version: str | None = None,
) -> go.Figure:
    color_scale = [
        [0.0, "#b2182b"],
        [0.24, "#ef8a62"],
        [0.50, "#f7f7f7"],
        [0.76, "#67a9cf"],
        [1.0, "#2166ac"],
    ]
    custom_data = np.column_stack(
        [
            plot_data["ZIP"].astype(str),
            plot_data["Location"].astype(str),
            plot_data["State"].fillna("").astype(str),
            plot_data[NOW_COL],
            plot_data[PRIOR_COL],
            plot_data[CHANGE_COL],
            plot_data["Latest Month"].astype(str),
        ]
    )

    fig = go.Figure(
        go.Scattergeo(
            lon=plot_data["Longitude"],
            lat=plot_data["Latitude"],
            mode="markers",
            customdata=custom_data,
            hovertemplate=(
                "<b>ZIP %{customdata[0]}</b><br>"
                "%{customdata[1]}<br>"
                "State: %{customdata[2]}<br>"
                "Latest month: %{customdata[6]}<br>"
                "Home Price Now: %{customdata[3]:$,.0f}<br>"
                "Home Price 12mo Ago: %{customdata[4]:$,.0f}<br>"
                "1Y Change: %{customdata[5]:+.1%}"
                "<extra></extra>"
            ),
            marker={
                "size": 4.2,
                "opacity": 0.72,
                "color": plot_data[CHANGE_COL],
                "cmin": VISUAL_MIN,
                "cmax": VISUAL_MAX,
                "colorscale": color_scale,
                "line": {"width": 0.35, "color": "rgba(255,255,255,0.35)"},
                "colorbar": {
                    "title": {"text": "1Y change", "font": {"color": "#e5eef8", "size": 13}},
                    "tickmode": "array",
                    "tickvals": [-0.08, -0.04, 0, 0.04, 0.08],
                    "ticktext": ["-8%", "-4%", "0%", "+4%", "+8%"],
                    "tickfont": {"color": "#c7d2df", "size": 12},
                    "len": 0.58,
                    "thickness": 16,
                    "outlinewidth": 0,
                    "y": 0.38,
                },
            },
        )
    )

    fig.update_geos(
        domain={"x": [0.0, 1.0], "y": [0.0, 0.82]},
        scope="usa",
        projection_type="albers usa",
        bgcolor="rgba(0,0,0,0)",
        showland=True,
        landcolor="#111923",
        showlakes=True,
        lakecolor="#09111c",
        showocean=True,
        oceancolor="#09111c",
        showsubunits=True,
        subunitcolor="rgba(205,217,230,0.42)",
        subunitwidth=0.65,
        showcoastlines=True,
        coastlinecolor="rgba(205,217,230,0.36)",
        coastlinewidth=0.7,
        showcountries=False,
        showframe=False,
    )
    stat_annotations = [
        ("ZIPs", f"{stats.zip_count:,}", 0.54),
        ("Median 1Y", format_signed_percent(stats.median_change), 0.65),
        ("Positive", format_percent(stats.positive_share), 0.76),
        ("Negative", format_percent(stats.negative_share), 0.87),
    ]
    annotations = [
        {
            "text": f"<b>{label}</b><br><span style='font-size:19px'>{value}</span>",
            "x": x,
            "y": 0.98,
            "xref": "paper",
            "yref": "paper",
            "showarrow": False,
            "align": "left",
            "xanchor": "left",
            "yanchor": "top",
            "bgcolor": "rgba(16,27,41,0.94)",
            "bordercolor": "rgba(190,210,231,0.28)",
            "borderwidth": 1,
            "borderpad": 8,
            "font": {"family": "Inter, Segoe UI, Arial, sans-serif", "size": 12, "color": "#d9e5f2"},
        }
        for label, value, x in stat_annotations
    ]
    if build_version:
        annotations.append(
            {
                "text": f"Build {build_version}",
                "x": 0.02,
                "y": 0.845,
                "xref": "paper",
                "yref": "paper",
                "showarrow": False,
                "align": "left",
                "xanchor": "left",
                "yanchor": "top",
                "font": {
                    "family": "Inter, Segoe UI, Arial, sans-serif",
                    "size": 12,
                    "color": "#9fb0c3",
                },
            }
        )
    fig.update_layout(
        autosize=True,
        height=850,
        margin={"l": 6, "r": 6, "t": 24, "b": 6},
        paper_bgcolor="#070c13",
        plot_bgcolor="#070c13",
        font={"family": "Inter, Segoe UI, Arial, sans-serif", "color": "#d9e5f2"},
        title={
            "text": (
                "<b>One-year change in ZIP-code-level home prices</b><br>"
                "<span style='font-size:16px;color:#9fb0c3'>"
                "Zillow ZHVI Single-Family Homes, ZIP Code Geography"
                "</span>"
            ),
            "x": 0.02,
            "y": 0.97,
            "xanchor": "left",
            "yanchor": "top",
            "font": {"size": 31, "color": "#eef5fc"},
        },
        annotations=annotations,
        hoverlabel={
            "bgcolor": "#101826",
            "bordercolor": "#8da2b8",
            "font": {"family": "Inter, Segoe UI, Arial, sans-serif", "size": 13},
        },
    )
    return fig


def write_html(fig: go.Figure, output_path: Path) -> None:
    fig.write_html(
        output_path,
        full_html=True,
        include_plotlyjs=True,
    )


def build_zip_home_price_map(
    output_dir: Path | str | None = None,
    build_version: str | None = None,
) -> tuple[Path, SummaryStats]:
    resolved_output_dir = Path(output_dir) if output_dir is not None else Path(__file__).resolve().parent
    resolved_output_dir.mkdir(parents=True, exist_ok=True)
    output_path = resolved_output_dir / OUTPUT_FILE

    zillow = load_zillow_zip_zhvi()
    centroids = load_census_zcta_centroids()
    all_data, latest_month = calculate_zip_changes(zillow, centroids)
    plot_data = prepare_plot_data(all_data)
    if plot_data.empty:
        raise RuntimeError("No valid ZIP records were available to plot.")

    stats = summarize(plot_data, all_data, latest_month)
    fig = build_figure(plot_data, stats, build_version)
    write_html(fig, output_path)
    print(f"Created {output_path}", flush=True)
    print(f"ZIP codes plotted: {stats.zip_count:,}", flush=True)
    print(f"Median 1Y change: {format_signed_percent(stats.median_change)}", flush=True)
    print(f"Latest month: {stats.latest_month}", flush=True)
    return output_path, stats


def main() -> None:
    build_zip_home_price_map()


if __name__ == "__main__":
    main()
