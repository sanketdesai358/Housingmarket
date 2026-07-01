from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any
import base64
import html
import json
import re

import numpy as np
import pandas as pd

from build_zip_home_price_map import build_zip_home_price_map


BUILD_VERSION = "20260630-v5"
WORKBOOK_FILE = "Housing Market Dashboard.xlsx"
OUTPUT_FILE = "housing_market_dashboard.html"
ZIP_MAP_FILE = "zip_home_price_map.html"
NA = "N/A"
NEIGHBORHOOD_SHEET = "Neighborhood Home Price Map"
HTML_EXCLUDED_SHEETS = {NEIGHBORHOOD_SHEET}
DISPLAY_LABEL_REPLACEMENTS = {
    "MFR Home Prices": "MFR Rents",
}


SECTION_TABS = {
    "home-prices": ["SFR Home Prices", "Monthly Housing Pmt (20% Down)"],
    "rents": ["SFR Rents", "MFR Rents"],
    "affordability": ["New Homeowner Affordability", "New Renter Affordability"],
    "inventory-sales": ["For-Sale Inventory", "Zillow Sales", "Redfin Homes Sold", "Redfin Buyer Seller Ratio"],
    "investor-credit": ["Redfin Investor Purchases", "Redfin Investor Share Purchases", "Redfin Conv Conforming"],
    "moody-cre": ["Moody Employment", "Moody Households", "Moody Population", "Moody Avg Household Income"],
    "census-permits": ["Census Permits"],
}


NAV_ITEMS = [
    ("summary", "Summary"),
    ("zip-home-price-map", "Detailed Home Price Map"),
    ("home-prices", "Home Prices"),
    ("rents", "Rents"),
    ("affordability", "Affordability"),
    ("inventory-sales", "Inventory & Sales"),
    ("investor-credit", "Investor & Credit"),
    ("moody-cre", "Moody CRE"),
    ("census-permits", "Census Permits"),
    ("raw-data", "Raw Data Explorer"),
]


@dataclass(frozen=True)
class HeatMetric:
    label: str
    column: str
    group: str
    mode: str
    aliases: tuple[str, ...] = ()


HEAT_METRICS = [
    HeatMetric("SFR Price 12mo", "SFR Home Prices % Change vs 12mo Ago", "Price/Rent", "growth"),
    HeatMetric("SFR Price 3yrs", "SFR Home Prices % Change vs 3yrs Ago", "Price/Rent", "growth"),
    HeatMetric("SFR Max Drawdown", "SFR Home Prices Max Drawdown", "Price/Rent", "drawdown"),
    HeatMetric("SFR Rent 12mo", "SFR Rents % Change vs 12mo Ago", "Price/Rent", "growth"),
    HeatMetric(
        "MFR Rents 12mo",
        "MFR Rents % Change vs 12mo Ago",
        "Price/Rent",
        "growth",
        aliases=("MFR Home Prices % Change vs 12mo Ago",),
    ),
    HeatMetric("Payment 12mo", "Monthly Housing Payment 20% Down % Change vs 12mo Ago", "Affordability", "burden_change"),
    HeatMetric("Inventory 3yrs", "For-Sale Inventory % Change vs 3yrs Ago", "Supply/Inventory", "growth"),
    HeatMetric("Inventory vs 2019", "For-Sale Inventory Change versus 2019", "Supply/Inventory", "growth"),
    HeatMetric("Homeowner Burden", "New Homeowner Affordability Percentage of Median Income", "Affordability", "burden"),
    HeatMetric("Renter Burden", "New Renter Affordability Percentage of Median Income", "Affordability", "burden"),
    HeatMetric("Employment 3yrs", "Moody Employment % Change vs 3yrs Ago", "Macro/Demographics", "growth"),
    HeatMetric("Population 3yrs", "Moody Population % Change vs 3yrs Ago", "Macro/Demographics", "growth"),
    HeatMetric("HH Income 3yrs", "Moody Avg Household Income % Change vs 3yrs Ago", "Macro/Demographics", "growth"),
    HeatMetric("SFR Permits / Pop", "Census T12 SFR Permits / Population", "Supply/Inventory", "permit"),
    HeatMetric("MF Permits / Pop", "Census T12 Multifamily Permits / Population", "Supply/Inventory", "permit"),
    HeatMetric("Total Permits / Pop", "Census T12 Total Permits / Population", "Supply/Inventory", "permit"),
]


def slugify(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-")


def display_label(text: Any) -> str:
    label = str(text)
    for old, new in DISPLAY_LABEL_REPLACEMENTS.items():
        label = label.replace(old, new)
    return label


def load_workbook(path: Path | None = None) -> tuple[dict[str, pd.DataFrame], list[str]]:
    """Load all workbook sheets as DataFrames."""
    workbook_path = path or Path(__file__).resolve().parent / WORKBOOK_FILE
    warnings: list[str] = []
    if not workbook_path.exists():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    xls = pd.ExcelFile(workbook_path, engine="openpyxl")
    sheets: dict[str, pd.DataFrame] = {}
    for sheet_name in xls.sheet_names:
        if sheet_name in HTML_EXCLUDED_SHEETS:
            continue
        try:
            sheets[sheet_name] = clean_dataframe(pd.read_excel(xls, sheet_name=sheet_name))
        except Exception as exc:
            warnings.append(f"Could not read sheet '{sheet_name}': {exc}")
    return sheets, warnings


def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Remove empty rows/columns and normalize missing values for display."""
    cleaned = df.dropna(axis=0, how="all").dropna(axis=1, how="all").copy()
    cleaned.columns = [str(column).strip() for column in cleaned.columns]
    return cleaned.replace({np.nan: None})


def detect_percentage_columns(df: pd.DataFrame, sheet_name: str = "") -> set[str]:
    keywords = (
        "% change",
        "percentage",
        "affordability",
        "max drawdown",
        "change versus",
        "/ population",
        "market share",
        "percent conventional",
    )
    return {column for column in df.columns if any(keyword in column.lower() for keyword in keywords)}


def detect_currency_columns(df: pd.DataFrame, sheet_name: str = "") -> set[str]:
    if sheet_name in {
        "SFR Home Prices",
        "SFR Rents",
        "MFR Rents",
        "Monthly Housing Pmt (20% Down)",
        "New Homeowner Income Needed",
        "New Renter Income Needed",
        "Moody Avg Household Income",
    }:
        return {
            column
            for column in df.columns
            if (
                column.startswith("Value")
                or column in {"Peak Value", "Trough Value", "Current Avg Household Income"}
                or "Income" in column
                or "Payment" in column
                or "Rent" in column
                or "Price" in column
            )
            and "% Change" not in column
        }
    return {
        column
        for column in df.columns
        if any(term in column for term in ["Home Price", "Rent", "Payment", "Income"])
        and "% Change" not in column
        and "Affordability" not in column
    }


def detect_count_columns(df: pd.DataFrame, sheet_name: str = "") -> set[str]:
    count_terms = (
        "Inventory",
        "Sales",
        "Permits",
        "Employment",
        "Population",
        "Households",
        "Homes Sold",
        "Purchases",
        "Row Count",
        "Rows",
    )
    return {
        column
        for column in df.columns
        if any(term.lower() in column.lower() for term in count_terms)
        and column not in detect_percentage_columns(df, sheet_name)
    }


def is_date_column(column: str) -> bool:
    return "date" in column.lower() or column.lower().endswith("month")


def format_value(value: Any, column: str = "", sheet_name: str = "") -> str:
    if value is None or value == "" or str(value) == "nan":
        return NA
    if isinstance(value, pd.Timestamp):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y-%m-%d")

    percent_cols = detect_percentage_columns(pd.DataFrame(columns=[column]), sheet_name)
    currency_cols = detect_currency_columns(pd.DataFrame(columns=[column]), sheet_name)
    count_cols = detect_count_columns(pd.DataFrame(columns=[column]), sheet_name)

    if isinstance(value, (int, float, np.integer, np.floating)) and not isinstance(value, bool):
        number = float(value)
        if column in percent_cols:
            return f"{number:.1%}"
        if column in currency_cols:
            return f"${number:,.0f}"
        if column in count_cols:
            return f"{number:,.0f}"
        if abs(number) >= 1000:
            return f"{number:,.0f}"
        if abs(number) >= 100:
            return f"{number:,.1f}"
        return f"{number:,.2f}".rstrip("0").rstrip(".")
    return str(value)


def raw_sort_value(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, pd.Timestamp):
        return value.isoformat()
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, (int, float, np.integer, np.floating)) and not isinstance(value, bool):
        return f"{float(value):.15g}"
    return str(value)


def find_column(df: pd.DataFrame, column: str, aliases: tuple[str, ...] = ()) -> str | None:
    for candidate in (column, *aliases):
        if candidate in df.columns:
            return candidate
    return None


def median_value(df: pd.DataFrame, column: str) -> float | None:
    if column not in df.columns:
        return None
    values = pd.to_numeric(df[column], errors="coerce").dropna()
    if values.empty:
        return None
    return float(values.median())


def compact_number(value: Any, currency: bool = False) -> str:
    number = pd.to_numeric(value, errors="coerce")
    if pd.isna(number):
        return NA
    number = float(number)
    prefix = "$" if currency else ""
    suffixes = ((1_000_000_000_000, "T"), (1_000_000_000, "B"), (1_000_000, "M"), (1_000, "K"))
    for divisor, suffix in suffixes:
        if abs(number) >= divisor:
            return f"{prefix}{number / divisor:,.1f}{suffix}"
    return f"{prefix}{number:,.0f}"


def create_kpi_cards(summary: pd.DataFrame, warnings: list[str]) -> str:
    kpis = [
        ("Number of MSAs", len(summary), "count"),
        ("Median SFR Home Price", median_value(summary, "SFR Home Prices Value Now"), "currency"),
        ("Median SFR Price 12mo", median_value(summary, "SFR Home Prices % Change vs 12mo Ago"), "percent"),
        ("Median Inventory vs 2019", median_value(summary, "For-Sale Inventory Change versus 2019"), "percent"),
        ("Median Homeowner Burden", median_value(summary, "New Homeowner Affordability Percentage of Median Income"), "percent"),
        ("Median Permits / Population", median_value(summary, "Census T12 Total Permits / Population"), "percent"),
    ]
    cards = []
    for label, value, kind in kpis:
        if value is None:
            warnings.append(f"Summary KPI missing source column for '{label}'.")
            display = NA
        elif kind == "currency":
            display = f"${value:,.0f}"
        elif kind == "percent":
            display = f"{value:.2%}"
        else:
            display = f"{value:,.0f}"
        cards.append(
            f"""
            <article class="kpi-card">
              <span>{html.escape(label)}</span>
              <strong>{html.escape(display)}</strong>
            </article>
            """
        )
    return "\n".join(cards)


def create_csv_download_link(table_id: str) -> str:
    return f'<button class="table-action" type="button" data-download="{table_id}">Download CSV</button>'


def create_table_section(sheet_name: str, df: pd.DataFrame | None, title: str | None = None) -> str:
    if df is None:
        return f"""
        <section class="table-card warning-card">
          <h3>{html.escape(title or sheet_name)}</h3>
          <p>Sheet not available in the workbook.</p>
        </section>
        """
    table_id = f"tbl-{slugify(sheet_name)}"
    title_text = title or sheet_name
    headers = "".join(
        f'<th scope="col" data-sort-col="{idx}">{html.escape(display_label(column))}<span class="sort-mark"></span></th>'
        for idx, column in enumerate(df.columns)
    )
    rows = []
    pct_cols = detect_percentage_columns(df, sheet_name)
    cur_cols = detect_currency_columns(df, sheet_name)
    count_cols = detect_count_columns(df, sheet_name)
    for _, record in df.iterrows():
        cells = []
        for column in df.columns:
            value = record[column]
            sheet_for_format = sheet_name
            display = format_value(value, column, sheet_for_format)
            raw = raw_sort_value(value)
            class_name = ""
            if column in pct_cols:
                class_name = " numeric percent"
            elif column in cur_cols or column in count_cols or isinstance(value, (int, float, np.integer, np.floating)):
                class_name = " numeric"
            cells.append(f'<td class="{class_name}" data-sort="{html.escape(raw)}">{html.escape(display)}</td>')
        rows.append(f"<tr>{''.join(cells)}</tr>")
    return f"""
    <section class="table-card" id="card-{slugify(sheet_name)}">
      <div class="table-card-head">
        <div>
          <h3>{html.escape(title_text)}</h3>
          <p>{len(df):,} rows / {len(df.columns):,} columns</p>
        </div>
        <div class="table-tools">
          <input class="table-search" type="search" data-search="{table_id}" placeholder="Search table">
          {create_csv_download_link(table_id)}
        </div>
      </div>
      <div class="table-wrap">
        <table class="data-table" id="{table_id}">
          <thead><tr>{headers}</tr></thead>
          <tbody>{''.join(rows)}</tbody>
        </table>
      </div>
    </section>
    """


def heatmap_payload(summary: pd.DataFrame, warnings: list[str], sheets: dict[str, pd.DataFrame] | None = None) -> dict[str, Any]:
    metrics: list[dict[str, str]] = []
    rows: list[dict[str, Any]] = []
    available_columns: dict[str, str] = {}
    dimension_columns = [
        {"label": "Total Population", "kind": "count"},
        {"label": "HH Income", "kind": "currency"},
    ]
    for metric in HEAT_METRICS:
        source_column = find_column(summary, metric.column, metric.aliases)
        if source_column is None:
            warnings.append(f"Heat map column missing: {metric.label}")
            continue
        available_columns[metric.label] = source_column
        metrics.append({"label": metric.label, "group": metric.group, "mode": metric.mode})

    for _, row in summary.iterrows():
        values = {}
        msa = row.get("MSA", NA)
        population = pd.to_numeric(row.get("Moody Current Population"), errors="coerce")
        avg_income = pd.to_numeric(row.get("Moody Current Avg Household Income"), errors="coerce")
        dimensions = {
            "Total Population": {
                "raw": None if pd.isna(population) else float(population),
                "display": compact_number(population),
            },
            "HH Income": {
                "raw": None if pd.isna(avg_income) else float(avg_income),
                "display": compact_number(avg_income, currency=True),
            },
        }
        for metric in metrics:
            source_column = available_columns[metric["label"]]
            raw = row[source_column]
            number = None if raw is None else pd.to_numeric(raw, errors="coerce")
            values[metric["label"]] = None if pd.isna(number) else float(number)
        rows.append({"msa": msa, "dimensions": dimensions, "values": values})
    return {"dimensions": dimension_columns, "metrics": metrics, "rows": rows}


def create_heatmap(summary: pd.DataFrame, warnings: list[str], sheets: dict[str, pd.DataFrame] | None = None) -> str:
    payload = heatmap_payload(summary, warnings, sheets)
    groups = sorted({metric["group"] for metric in payload["metrics"]})
    group_buttons = "\n".join(
        f'<button type="button" class="segmented-button" data-heat-group="{html.escape(group)}">{html.escape(group)}</button>'
        for group in groups
    )
    dimension_options = "\n".join(
        f'<option value="{html.escape(dimension["label"])}">{html.escape(dimension["label"])}</option>'
        for dimension in payload["dimensions"]
    )
    sort_options = "\n".join(
        f'<option value="{html.escape(metric["label"])}">{html.escape(metric["label"])}</option>'
        for metric in payload["metrics"]
    )
    return f"""
    <section class="heatmap-card">
      <div class="section-heading compact">
        <div>
          <h2>Summary Heat Map</h2>
          <p>Color intensity is based on relative values within each metric. Hover any cell for the raw value.</p>
        </div>
        <div class="heatmap-controls">
          <input id="heatmap-search" type="search" placeholder="Filter by MSA">
          <select id="heatmap-sort"><option value="">Sort by MSA</option>{dimension_options}{sort_options}</select>
        </div>
      </div>
      <div class="segmented" id="heatmap-groups">
        <button type="button" class="segmented-button active" data-heat-group="All">All</button>
        {group_buttons}
      </div>
      <div class="legend">
        <span><i class="legend-red"></i>Weaker / higher burden</span>
        <span><i class="legend-neutral"></i>Neutral</span>
        <span><i class="legend-green"></i>Stronger / lower burden</span>
        <span><i class="legend-blue"></i>Higher permit intensity</span>
      </div>
      <div class="heatmap-wrap">
        <table class="heatmap-table" id="summary-heatmap"></table>
      </div>
    </section>
    <script id="heatmap-data" type="application/json">{json.dumps(payload, default=str)}</script>
    """


def ranking_table(summary: pd.DataFrame, title: str, column: str, ascending: bool, value_kind: str = "percent", aliases: tuple[str, ...] = ()) -> str:
    source_column = find_column(summary, column, aliases)
    if source_column is None:
        return f"<article class='ranking-card'><h3>{html.escape(title)}</h3><p class='muted'>Column unavailable.</p></article>"
    working = summary[["MSA", source_column]].copy()
    working[source_column] = pd.to_numeric(working[source_column], errors="coerce")
    working = working.dropna().sort_values(source_column, ascending=ascending).head(10)
    rows = []
    for _, row in working.iterrows():
        if value_kind == "currency":
            value = f"${row[source_column]:,.0f}"
        elif value_kind == "count":
            value = f"{row[source_column]:,.0f}"
        else:
            value = f"{row[source_column]:.1%}"
        rows.append(f"<tr><td>{html.escape(str(row['MSA']))}</td><td>{html.escape(value)}</td></tr>")
    return f"""
    <article class="ranking-card">
      <h3>{html.escape(title)}</h3>
      <table><tbody>{''.join(rows)}</tbody></table>
    </article>
    """


def create_ranking_panels(summary: pd.DataFrame) -> str:
    cards = [
        ranking_table(summary, "Top 10 SFR Home Price Growth", "SFR Home Prices % Change vs 12mo Ago", ascending=False),
        ranking_table(summary, "Bottom 10 SFR Home Price Growth", "SFR Home Prices % Change vs 12mo Ago", ascending=True),
        ranking_table(summary, "Highest Inventory Change versus 2019", "For-Sale Inventory Change versus 2019", ascending=False),
        ranking_table(summary, "Lowest Inventory Change versus 2019", "For-Sale Inventory Change versus 2019", ascending=True),
        ranking_table(summary, "Highest Census T12 Total Permits / Population", "Census T12 Total Permits / Population", ascending=False),
        ranking_table(summary, "Worst New Homeowner Affordability", "New Homeowner Affordability Percentage of Median Income", ascending=False),
        ranking_table(summary, "Fastest Moody Population Growth", "Moody Population % Change vs 3yrs Ago", ascending=False),
        ranking_table(summary, "Fastest Moody Employment Growth", "Moody Employment % Change vs 3yrs Ago", ascending=False),
    ]
    return f"<section class='ranking-grid'>{''.join(cards)}</section>"


def json_text(value: Any) -> str:
    if value is None or pd.isna(value):
        return ""
    return str(value)


def json_number(value: Any) -> float | None:
    number = pd.to_numeric(value, errors="coerce")
    if pd.isna(number):
        return None
    return float(number)


def raw_data_payload(sheets: dict[str, pd.DataFrame]) -> dict[str, Any]:
    payload: dict[str, Any] = {}
    for sheet_name, df in sheets.items():
        columns = list(df.columns)
        display_columns = [display_label(column) for column in columns]
        rows = []
        for _, row in df.iterrows():
            rows.append([format_value(row[column], column, sheet_name) for column in columns])
        payload[sheet_name] = {"columns": display_columns, "rows": rows}
    return payload


def create_raw_data_explorer(sheets: dict[str, pd.DataFrame]) -> str:
    options = "\n".join(f'<option value="{html.escape(sheet)}">{html.escape(sheet)}</option>' for sheet in sheets)
    return f"""
    <div class="raw-controls">
      <label for="raw-sheet-select">Workbook sheet</label>
      <select id="raw-sheet-select">{options}</select>
      <input id="raw-search" type="search" placeholder="Search selected sheet">
      <button class="table-action" type="button" id="raw-download">Download CSV</button>
    </div>
    <div class="table-card">
      <div class="table-wrap">
        <table class="data-table" id="raw-table"></table>
      </div>
    </div>
    <script id="raw-data-json" type="application/json">{json.dumps(raw_data_payload(sheets), default=str)}</script>
    """


def create_zip_price_map_section() -> str:
    map_href = f"./{ZIP_MAP_FILE}?v={BUILD_VERSION}"

    return f"""
    <section class="zip-map-panel">
      <div class="zip-map-toolbar">
        <span class="zip-map-meta">Build {html.escape(BUILD_VERSION)}</span>
        <div class="table-tools">
          <a class="table-action link-button" href="{html.escape(map_href)}" target="_blank" rel="noopener">Standalone map</a>
        </div>
      </div>
      <iframe
        src="{html.escape(map_href)}"
        loading="lazy"
        style="width:100%; height:850px; border:0;"
      ></iframe>
    </section>
    """


def warning_html(warnings: list[str]) -> str:
    if not warnings:
        return ""
    items = "".join(f"<li>{html.escape(warning)}</li>" for warning in warnings)
    return f"""
    <section class="warning-panel">
      <h2>Warnings</h2>
      <ul>{items}</ul>
    </section>
    """


def section_html(section_id: str, title: str, body: str, active: bool = False) -> str:
    return f"""
    <main class="dashboard-section {'active' if active else ''}" id="{section_id}">
      <div class="section-heading">
        <div>
          <p class="eyebrow">Housing Market Dashboard</p>
          <h1>{html.escape(title)}</h1>
        </div>
      </div>
      {body}
    </main>
    """


def build_detail_section(section_id: str, title: str, tabs: list[str], sheets: dict[str, pd.DataFrame], warnings: list[str]) -> str:
    cards = []
    for sheet_name in tabs:
        df = sheets.get(sheet_name)
        if df is None:
            warnings.append(f"Optional sheet missing for {title}: {sheet_name}")
        cards.append(create_table_section(sheet_name, df))
    return section_html(section_id, title, "\n".join(cards))


def build_html() -> str:
    sheets, warnings = load_workbook()
    summary = sheets.get("Summary", pd.DataFrame())
    if summary.empty:
        warnings.append("Summary sheet is missing or empty.")

    summary_body = warning_html(warnings)
    if not summary.empty:
        summary_body += f"""
        <section class="kpi-grid">{create_kpi_cards(summary, warnings)}</section>
        {create_heatmap(summary, warnings, sheets)}
        <div class="section-heading compact"><h2>Ranking Panels</h2></div>
        {create_ranking_panels(summary)}
        <div class="section-heading compact"><h2>Summary Detail Table</h2></div>
        {create_table_section("Summary", summary, "Summary Detail")}
        """

    sections = [section_html("summary", "Housing Market Dashboard", summary_body, active=True)]
    for section_id, label in NAV_ITEMS[1:]:
        if section_id == "raw-data":
            sections.append(section_html(section_id, label, create_raw_data_explorer(sheets)))
        elif section_id == "zip-home-price-map":
            sections.append(section_html(section_id, label, create_zip_price_map_section()))
        else:
            sections.append(build_detail_section(section_id, label, SECTION_TABS[section_id], sheets, warnings))

    nav = "\n".join(
        f'<a href="#{section_id}" class="nav-link {"active" if section_id == "summary" else ""}" data-target="{section_id}">{html.escape(label)}</a>'
        for section_id, label in NAV_ITEMS
    )
    return f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Housing Market Dashboard</title>
  <style>{CSS}</style>
</head>
<body>
  <aside class="sidebar">
    <div class="brand">
      <strong>Housing Market Dashboard</strong>
      <span>Zillow, Redfin, Moody CRE, and Census indicators by MSA</span>
      <span>Build {html.escape(BUILD_VERSION)}</span>
    </div>
    <nav>{nav}</nav>
  </aside>
  <div class="content">
    {''.join(sections)}
  </div>
  <script>{JS}</script>
</body>
</html>
"""


CSS = r"""
:root {
  --bg: #f4f6f8;
  --panel: #ffffff;
  --text: #17202a;
  --muted: #637083;
  --line: #d9e0e7;
  --blue: #1f4e78;
  --blue2: #2f75b5;
  --green: #d9ead3;
  --red: #f4cccc;
  --shadow: 0 8px 24px rgba(27, 39, 51, 0.08);
}
* { box-sizing: border-box; }
body {
  margin: 0;
  background: var(--bg);
  color: var(--text);
  font-family: "Segoe UI", Arial, sans-serif;
}
.sidebar {
  position: fixed;
  inset: 0 auto 0 0;
  width: 280px;
  background: #102b43;
  color: #fff;
  padding: 24px 18px;
  display: flex;
  flex-direction: column;
  gap: 22px;
}
.brand strong { display: block; font-size: 20px; line-height: 1.15; margin-bottom: 8px; }
.brand span { color: #c6d4df; font-size: 12px; line-height: 1.45; }
nav { display: grid; gap: 6px; }
.nav-link {
  color: #e9f1f7;
  text-decoration: none;
  padding: 10px 12px;
  border-radius: 6px;
  font-size: 14px;
}
.nav-link:hover, .nav-link.active { background: rgba(255,255,255,0.14); }
.content { margin-left: 280px; padding: 28px; }
.dashboard-section { display: none; max-width: 1560px; margin: 0 auto; }
.dashboard-section.active { display: block; }
.section-heading {
  display: flex;
  align-items: end;
  justify-content: space-between;
  gap: 16px;
  margin-bottom: 18px;
}
.section-heading.compact { align-items: center; margin-top: 22px; }
.eyebrow { margin: 0 0 4px; color: var(--blue2); font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: .08em; }
h1 { margin: 0; font-size: 30px; line-height: 1.15; }
h2 { margin: 0 0 4px; font-size: 20px; }
h3 { margin: 0; font-size: 16px; }
p { color: var(--muted); }
.kpi-grid {
  display: grid;
  grid-template-columns: repeat(6, minmax(145px, 1fr));
  gap: 12px;
  margin-bottom: 18px;
}
.kpi-card, .table-card, .heatmap-card, .ranking-card, .warning-panel {
  background: var(--panel);
  border: 1px solid var(--line);
  border-radius: 8px;
  box-shadow: var(--shadow);
}
.kpi-card { padding: 16px; }
.kpi-card span { color: var(--muted); font-size: 12px; display: block; min-height: 32px; }
.kpi-card strong { display: block; font-size: 24px; margin-top: 8px; }
.heatmap-card { padding: 18px; margin-bottom: 18px; }
.heatmap-controls, .table-tools, .raw-controls { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
input, select, button {
  border: 1px solid var(--line);
  background: #fff;
  border-radius: 6px;
  padding: 8px 10px;
  font: inherit;
  font-size: 13px;
}
button, .table-action { cursor: pointer; color: var(--blue); font-weight: 600; }
.segmented { display: flex; flex-wrap: wrap; gap: 6px; margin: 12px 0; }
.segmented-button.active { background: var(--blue); color: #fff; border-color: var(--blue); }
.legend { display: flex; flex-wrap: wrap; gap: 14px; color: var(--muted); font-size: 12px; margin-bottom: 10px; }
.legend i { display: inline-block; width: 18px; height: 10px; border: 1px solid var(--line); margin-right: 5px; vertical-align: -1px; }
.legend-red { background: var(--red); }
.legend-neutral { background: #fff; }
.legend-green { background: var(--green); }
.legend-blue { background: #cfe2f3; }
.heatmap-wrap, .table-wrap { overflow: auto; border: 1px solid var(--line); border-radius: 6px; max-height: 72vh; }
.heatmap-table, .data-table, .ranking-card table {
  border-collapse: separate;
  border-spacing: 0;
  width: 100%;
  font-size: 12px;
}
th {
  position: sticky;
  top: 0;
  background: var(--blue);
  color: #fff;
  text-align: left;
  z-index: 2;
  cursor: pointer;
}
th, td { padding: 8px 9px; border-bottom: 1px solid var(--line); white-space: nowrap; }
td.numeric { text-align: right; font-variant-numeric: tabular-nums; }
.heatmap-table th:first-child, .heatmap-table td:first-child {
  position: sticky;
  left: 0;
  z-index: 1;
  background: #fff;
  font-weight: 600;
}
.heatmap-table th:first-child { background: var(--blue); z-index: 3; }
.heatmap-table th.sorted { background: #173b5b; }
.heatmap-dimension {
  background: #fff;
  color: var(--text);
  font-weight: 600;
  text-align: right;
  font-variant-numeric: tabular-nums;
  min-width: 122px;
}
.heatmap-table th.heatmap-dimension-head {
  min-width: 122px;
  text-align: right;
}
.heat-cell { text-align: center; font-variant-numeric: tabular-nums; min-width: 92px; }
.table-card { margin-bottom: 18px; overflow: hidden; }
.table-card-head {
  padding: 14px 16px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  border-bottom: 1px solid var(--line);
}
.table-card-head p { margin: 4px 0 0; font-size: 12px; }
.ranking-grid {
  display: grid;
  grid-template-columns: repeat(4, minmax(270px, 1fr));
  gap: 12px;
}
.ranking-card { padding: 14px; }
.ranking-card h3 { margin-bottom: 8px; }
.ranking-card table { table-layout: fixed; }
.ranking-card td {
  white-space: normal;
  vertical-align: top;
}
.ranking-card td:first-child {
  overflow-wrap: anywhere;
  padding-right: 12px;
}
.ranking-card td:last-child {
  text-align: right;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
  width: 74px;
}
.zip-map-panel {
  background: #07101a;
  border: 1px solid #1d3144;
  border-radius: 8px;
  box-shadow: var(--shadow);
  overflow: hidden;
}
.zip-map-toolbar {
  min-height: 54px;
  padding: 10px 14px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 14px;
  background: #0d1b28;
  border-bottom: 1px solid #1d3144;
}
.zip-map-meta {
  color: #a7b7c8;
  font-size: 12px;
  font-variant-numeric: tabular-nums;
}
.link-button {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  text-decoration: none;
  background: #ffffff;
  border: 1px solid var(--line);
  border-radius: 6px;
  padding: 8px 10px;
  font-size: 13px;
}
.zip-map-frame {
  display: block;
  width: 100%;
  height: 1040px;
  min-height: 900px;
  border: 0;
  background: #070c13;
}
.warning-panel { padding: 14px 18px; border-color: #f0c36d; background: #fff8e8; margin-bottom: 16px; }
.warning-card { padding: 16px; }
.raw-controls { margin-bottom: 12px; background: var(--panel); border: 1px solid var(--line); border-radius: 8px; padding: 12px; }
.muted { color: var(--muted); }
@media (max-width: 1100px) {
  .sidebar { position: static; width: auto; }
  .content { margin-left: 0; padding: 18px; }
  .kpi-grid, .ranking-grid { grid-template-columns: repeat(2, minmax(180px, 1fr)); }
  .zip-map-toolbar { align-items: flex-start; flex-direction: column; }
  .zip-map-frame { height: 980px; min-height: 820px; }
}
"""


JS = r"""
function parseSortValue(value) {
  if (value === null || value === undefined || value === '') return '';
  const num = Number(String(value).replace(/[$,%]/g, '').replace(/,/g, ''));
  if (!Number.isNaN(num) && String(value).trim() !== '') return num;
  return String(value).toLowerCase();
}

function showSection(target) {
  document.querySelectorAll('.dashboard-section').forEach(section => section.classList.remove('active'));
  document.querySelectorAll('.nav-link').forEach(link => link.classList.remove('active'));
  const section = document.getElementById(target) || document.getElementById('summary');
  section.classList.add('active');
  const link = document.querySelector(`.nav-link[data-target="${section.id}"]`);
  if (link) link.classList.add('active');
}

document.querySelectorAll('.nav-link').forEach(link => {
  link.addEventListener('click', event => {
    event.preventDefault();
    const target = link.dataset.target;
    history.replaceState(null, '', `#${target}`);
    showSection(target);
  });
});
showSection(location.hash ? location.hash.slice(1) : 'summary');

function tableToCsv(table) {
  const rows = Array.from(table.querySelectorAll('tr')).filter(row => row.style.display !== 'none');
  return rows.map(row => Array.from(row.cells).map(cell => `"${cell.textContent.replaceAll('"', '""')}"`).join(',')).join('\n');
}

function downloadText(filename, text) {
  const blob = new Blob([text], {type: 'text/csv;charset=utf-8;'});
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

function setupTable(table) {
  if (!table) return;
  table.querySelectorAll('th').forEach((th, idx) => {
    if (th.dataset.sortReady === 'true') return;
    th.dataset.sortReady = 'true';
    th.addEventListener('click', () => {
      const tbody = table.querySelector('tbody');
      if (!tbody) return;
      const rows = Array.from(tbody.rows);
      const ascending = th.dataset.asc !== 'true';
      table.querySelectorAll('th').forEach(h => h.dataset.asc = '');
      th.dataset.asc = ascending ? 'true' : 'false';
      rows.sort((a, b) => {
        const av = parseSortValue(a.cells[idx]?.dataset.sort || a.cells[idx]?.textContent || '');
        const bv = parseSortValue(b.cells[idx]?.dataset.sort || b.cells[idx]?.textContent || '');
        if (av < bv) return ascending ? -1 : 1;
        if (av > bv) return ascending ? 1 : -1;
        return 0;
      });
      rows.forEach(row => tbody.appendChild(row));
    });
  });
}

document.querySelectorAll('.data-table').forEach(setupTable);
document.querySelectorAll('.table-search').forEach(input => {
  input.addEventListener('input', () => {
    const table = document.getElementById(input.dataset.search);
    const query = input.value.toLowerCase();
    table.querySelectorAll('tbody tr').forEach(row => {
      row.style.display = row.textContent.toLowerCase().includes(query) ? '' : 'none';
    });
  });
});
document.querySelectorAll('[data-download]').forEach(button => {
  button.addEventListener('click', () => {
    const table = document.getElementById(button.dataset.download);
    downloadText(`${button.dataset.download}.csv`, tableToCsv(table));
  });
});

function blend(a, b, t) {
  const ah = a.match(/\w\w/g).map(x => parseInt(x, 16));
  const bh = b.match(/\w\w/g).map(x => parseInt(x, 16));
  const rh = ah.map((v, i) => Math.round(v + (bh[i] - v) * t).toString(16).padStart(2, '0'));
  return `#${rh.join('')}`;
}

function metricRange(rows, label) {
  const vals = rows.map(r => r.values[label]).filter(v => typeof v === 'number' && !Number.isNaN(v));
  return {min: Math.min(...vals), max: Math.max(...vals), maxAbs: Math.max(...vals.map(v => Math.abs(v)))};
}

function heatmapSortValue(row, key) {
  if (key === 'MSA') return row.msa;
  if (row.dimensions && row.dimensions[key]) return row.dimensions[key].raw;
  return row.values[key];
}

function heatColor(value, metric, range) {
  if (typeof value !== 'number' || Number.isNaN(value)) return '#f3f5f7';
  if (metric.mode === 'permit') {
    const t = range.max === range.min ? 0.5 : (value - range.min) / (range.max - range.min);
    return blend('ffffff', '9fc5e8', Math.max(0, Math.min(1, t)));
  }
  if (metric.mode === 'burden' || metric.mode === 'burden_change') {
    const t = range.max === range.min ? 0.5 : (value - range.min) / (range.max - range.min);
    return blend('d9ead3', 'f4cccc', Math.max(0, Math.min(1, t)));
  }
  if (metric.mode === 'drawdown') {
    const t = range.max === range.min ? 0.5 : (value - range.min) / (range.max - range.min);
    return blend('f4cccc', 'd9ead3', Math.max(0, Math.min(1, t)));
  }
  const maxAbs = range.maxAbs || 1;
  if (value >= 0) return blend('ffffff', 'd9ead3', Math.min(1, value / maxAbs));
  return blend('ffffff', 'f4cccc', Math.min(1, Math.abs(value) / maxAbs));
}

function formatHeatValue(value) {
  if (typeof value !== 'number' || Number.isNaN(value)) return 'N/A';
  return `${(value * 100).toFixed(1)}%`;
}

const heatmapSortState = { key: 'MSA', ascending: true };

function compareHeatValues(a, b, ascending) {
  const aMissing = a === null || a === undefined || Number.isNaN(a);
  const bMissing = b === null || b === undefined || Number.isNaN(b);
  if (aMissing && bMissing) return 0;
  if (aMissing) return 1;
  if (bMissing) return -1;
  let result;
  if (typeof a === 'string' || typeof b === 'string') {
    result = String(a).localeCompare(String(b));
  } else {
    result = a - b;
  }
  return ascending ? result : -result;
}

function heatmapHeader(label) {
  const active = heatmapSortState.key === label;
  const marker = active ? (heatmapSortState.ascending ? ' ^' : ' v') : '';
  const className = active ? ' class="sorted"' : '';
  return `<th${className} data-heat-sort="${label}">${label}${marker}</th>`;
}

function heatmapDimensionHeader(label) {
  const active = heatmapSortState.key === label;
  const marker = active ? (heatmapSortState.ascending ? ' ^' : ' v') : '';
  const className = active ? 'heatmap-dimension-head sorted' : 'heatmap-dimension-head';
  return `<th class="${className}" data-heat-sort="${label}">${label}${marker}</th>`;
}

function renderHeatmap() {
  const payloadEl = document.getElementById('heatmap-data');
  if (!payloadEl) return;
  const payload = JSON.parse(payloadEl.textContent);
  const table = document.getElementById('summary-heatmap');
  const activeGroup = document.querySelector('.segmented-button.active')?.dataset.heatGroup || 'All';
  const query = document.getElementById('heatmap-search').value.toLowerCase();
  const sortSelect = document.getElementById('heatmap-sort');
  let metrics = payload.metrics.filter(m => activeGroup === 'All' || m.group === activeGroup);
  let rows = payload.rows.filter(r => r.msa.toLowerCase().includes(query));
  const dimensionKeys = payload.dimensions.map(d => d.label);
  if (heatmapSortState.key !== 'MSA' && !dimensionKeys.includes(heatmapSortState.key) && !metrics.some(m => m.label === heatmapSortState.key)) {
    heatmapSortState.key = 'MSA';
    heatmapSortState.ascending = true;
    if (sortSelect) sortSelect.value = '';
  }
  if (heatmapSortState.key !== 'MSA') {
    rows.sort((a, b) => compareHeatValues(heatmapSortValue(a, heatmapSortState.key), heatmapSortValue(b, heatmapSortState.key), heatmapSortState.ascending));
  } else {
    rows.sort((a, b) => compareHeatValues(a.msa, b.msa, heatmapSortState.ascending));
  }
  const ranges = Object.fromEntries(metrics.map(m => [m.label, metricRange(payload.rows, m.label)]));
  table.innerHTML = `<thead><tr>${heatmapHeader('MSA')}${payload.dimensions.map(d => heatmapDimensionHeader(d.label)).join('')}${metrics.map(m => heatmapHeader(m.label)).join('')}</tr></thead>`;
  const body = document.createElement('tbody');
  rows.forEach(row => {
    const tr = document.createElement('tr');
    const dimensionCells = payload.dimensions.map(d => {
      const item = row.dimensions[d.label] || {display: 'N/A', raw: null};
      return `<td class="heatmap-dimension" title="${d.label}: ${item.display}">${item.display}</td>`;
    }).join('');
    tr.innerHTML = `<td>${row.msa}</td>${dimensionCells}` + metrics.map(m => {
      const value = row.values[m.label];
      const color = heatColor(value, m, ranges[m.label]);
      const display = formatHeatValue(value);
      return `<td class="heat-cell" title="${m.label}: ${display}" style="background:${color}">${display}</td>`;
    }).join('');
    body.appendChild(tr);
  });
  table.appendChild(body);
  table.querySelectorAll('[data-heat-sort]').forEach(header => {
    header.addEventListener('click', () => {
      const key = header.dataset.heatSort;
      if (heatmapSortState.key === key) {
        heatmapSortState.ascending = !heatmapSortState.ascending;
      } else {
        heatmapSortState.key = key;
        heatmapSortState.ascending = key === 'MSA';
      }
      if (sortSelect) sortSelect.value = key === 'MSA' ? '' : key;
      renderHeatmap();
    });
  });
}
document.querySelectorAll('[data-heat-group]').forEach(button => {
  button.addEventListener('click', () => {
    document.querySelectorAll('[data-heat-group]').forEach(b => b.classList.remove('active'));
    button.classList.add('active');
    renderHeatmap();
  });
});
['heatmap-search', 'heatmap-sort'].forEach(id => {
  const el = document.getElementById(id);
  if (el && id === 'heatmap-search') el.addEventListener('input', renderHeatmap);
  if (el && id === 'heatmap-sort') el.addEventListener('change', () => {
    heatmapSortState.key = el.value || 'MSA';
    heatmapSortState.ascending = el.value ? false : true;
    renderHeatmap();
  });
});
renderHeatmap();

function renderRawTable() {
  const dataEl = document.getElementById('raw-data-json');
  if (!dataEl) return;
  const data = JSON.parse(dataEl.textContent);
  const sheet = document.getElementById('raw-sheet-select').value;
  const query = document.getElementById('raw-search').value.toLowerCase();
  const table = document.getElementById('raw-table');
  const payload = data[sheet];
  const rows = payload.rows.filter(row => row.join(' ').toLowerCase().includes(query));
  table.innerHTML = `<thead><tr>${payload.columns.map((c, i) => `<th data-sort-col="${i}">${c}</th>`).join('')}</tr></thead><tbody>${rows.map(row => `<tr>${row.map(cell => `<td>${cell}</td>`).join('')}</tr>`).join('')}</tbody>`;
  setupTable(table);
}
const rawSelect = document.getElementById('raw-sheet-select');
if (rawSelect) {
  rawSelect.addEventListener('change', renderRawTable);
  document.getElementById('raw-search').addEventListener('input', renderRawTable);
  document.getElementById('raw-download').addEventListener('click', () => downloadText(`${rawSelect.value}.csv`, tableToCsv(document.getElementById('raw-table'))));
  renderRawTable();
}
"""


def main() -> None:
    output_dir = Path(__file__).resolve().parent
    build_zip_home_price_map(output_dir=output_dir, build_version=BUILD_VERSION)

    output_path = output_dir / OUTPUT_FILE
    output_path.write_text(build_html(), encoding="utf-8")
    print(output_path)
    print()
    print("Files generated:")
    print(f"- {OUTPUT_FILE}")
    print(f"- {ZIP_MAP_FILE}")
    print()
    print("Commit both files to GitHub Pages.")


if __name__ == "__main__":
    main()
