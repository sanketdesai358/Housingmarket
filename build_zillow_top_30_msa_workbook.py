from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


SOURCE_URL = (
    "https://files.zillowstatic.com/research/public_csvs/zhvi/"
    "Metro_zhvi_uc_sfrcondo_tier_0.33_0.67_sm_sa_month.csv"
)
OUTPUT_FILE = "zillow_top_30_msa_returns_drawdowns.xlsx"
TOP_N = 30
RETURN_WINDOWS = {
    "1Y Return": 12,
    "3Y Return": 36,
    "5Y Return": 60,
    "10Y Return": 120,
    "20Y Return": 240,
}


def detect_date_columns(columns: Iterable[str]) -> list[str]:
    """Return Zillow monthly date columns, sorted chronologically."""
    date_columns: list[tuple[pd.Timestamp, str]] = []
    for column in columns:
        parsed = pd.to_datetime(column, format="%Y-%m-%d", errors="coerce")
        if not pd.isna(parsed):
            date_columns.append((parsed, column))
    date_columns.sort(key=lambda item: item[0])
    return [column for _, column in date_columns]


def calculate_return(series: pd.Series, latest_index: int, months_back: int) -> float | None:
    target_index = latest_index - months_back
    if target_index < 0:
        return None

    latest_value = series.iloc[latest_index]
    prior_value = series.iloc[target_index]
    if pd.isna(latest_value) or pd.isna(prior_value) or prior_value == 0:
        return None

    return (latest_value / prior_value) - 1


def calculate_max_drawdown(series: pd.Series) -> dict[str, object]:
    clean = series.dropna()
    if clean.empty:
        return {
            "Max Drawdown": None,
            "Drawdown Start Date": None,
            "Drawdown Trough Date": None,
            "Peak ZHVI": None,
            "Trough ZHVI": None,
        }

    running_peak_value = None
    running_peak_date = None
    worst_drawdown = 0.0
    worst_peak_value = clean.iloc[0]
    worst_trough_value = clean.iloc[0]
    worst_peak_date = clean.index[0]
    worst_trough_date = clean.index[0]

    for date, value in clean.items():
        if running_peak_value is None or value > running_peak_value:
            running_peak_value = value
            running_peak_date = date

        drawdown = (value / running_peak_value) - 1
        if drawdown < worst_drawdown:
            worst_drawdown = drawdown
            worst_peak_value = running_peak_value
            worst_trough_value = value
            worst_peak_date = running_peak_date
            worst_trough_date = date

    return {
        "Max Drawdown": worst_drawdown,
        "Drawdown Start Date": worst_peak_date,
        "Drawdown Trough Date": worst_trough_date,
        "Peak ZHVI": worst_peak_value,
        "Trough ZHVI": worst_trough_value,
    }


def build_summary(top_30: pd.DataFrame, date_columns: list[str]) -> pd.DataFrame:
    summary_rows: list[dict[str, object]] = []
    date_index = pd.to_datetime(date_columns, format="%Y-%m-%d")

    for _, row in top_30.iterrows():
        values = pd.to_numeric(row[date_columns], errors="coerce")
        values.index = date_index

        valid_positions = values[values.notna()].index
        if valid_positions.empty:
            latest_date = None
            latest_value = None
            latest_position = -1
        else:
            latest_date = valid_positions[-1]
            latest_position = values.index.get_loc(latest_date)
            latest_value = values.iloc[latest_position]

        result = {
            "SizeRank": row["SizeRank"],
            "RegionName": row.get("RegionName"),
            "StateName": row.get("StateName"),
            "Latest Date": latest_date,
            "Latest ZHVI": latest_value,
        }

        for column_name, months_back in RETURN_WINDOWS.items():
            result[column_name] = (
                calculate_return(values, latest_position, months_back)
                if latest_position >= 0
                else None
            )

        result.update(calculate_max_drawdown(values))
        summary_rows.append(result)

    return pd.DataFrame(summary_rows).sort_values("SizeRank").reset_index(drop=True)


def prepare_data() -> tuple[pd.DataFrame, pd.DataFrame, str]:
    download_timestamp = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    raw = pd.read_csv(SOURCE_URL)

    date_columns = detect_date_columns(raw.columns)
    if not date_columns:
        raise ValueError("No monthly YYYY-MM-DD date columns were found in the Zillow CSV.")

    raw["SizeRank"] = pd.to_numeric(raw["SizeRank"], errors="coerce")

    if "RegionType" in raw.columns:
        msa_rows = raw[raw["RegionType"].str.lower().eq("msa")].copy()
    else:
        msa_rows = raw[raw["RegionName"].ne("United States")].copy()

    top_30 = msa_rows.sort_values("SizeRank", na_position="last").head(TOP_N).copy()
    summary = build_summary(top_30, date_columns)

    metadata_columns = [
        column
        for column in [
            "RegionID",
            "SizeRank",
            "RegionName",
            "RegionType",
            "StateName",
            "State",
            "Metro",
            "CountyName",
        ]
        if column in top_30.columns
    ]
    raw_top_30 = top_30[metadata_columns + date_columns].sort_values("SizeRank")

    return summary, raw_top_30, download_timestamp


def add_assumptions_sheet(writer: pd.ExcelWriter, download_timestamp: str) -> None:
    assumptions = pd.DataFrame(
        [
            ("Source URL", SOURCE_URL),
            ("Download timestamp", download_timestamp),
            ("Data selection", "RegionType = msa; top 30 rows by ascending Zillow SizeRank."),
            ("Date columns", "Automatically detected by parsing column names as YYYY-MM-DD."),
            ("Latest value", "Latest non-null monthly ZHVI value for each MSA."),
            ("Return formula", "Latest ZHVI / ZHVI N months ago - 1."),
            ("Return windows", "1Y=12 months; 3Y=36; 5Y=60; 10Y=120; 20Y=240."),
            (
                "Unavailable history",
                "If the required lookback month is unavailable or blank for an MSA, the return is left blank.",
            ),
            (
                "Max drawdown",
                "Minimum Current ZHVI / running prior peak ZHVI - 1 across the full available monthly series.",
            ),
            (
                "Drawdown dates",
                "Start date is the running prior peak date associated with the largest drawdown; trough date is the bottom.",
            ),
        ],
        columns=["Item", "Assumption / Methodology"],
    )
    assumptions.to_excel(writer, sheet_name="Assumptions", index=False)


def autofit_worksheet_columns(ws, max_width: int = 60) -> None:
    for column_cells in ws.columns:
        column_letter = get_column_letter(column_cells[0].column)
        max_length = 0
        for cell in column_cells:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[column_letter].width = min(max(max_length + 2, 10), max_width)


def format_workbook(path: Path) -> None:
    wb = load_workbook(path)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    negative_fill = PatternFill("solid", fgColor="FFC7CE")

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
        autofit_worksheet_columns(ws)

    summary_ws = wb["Summary"]
    header_lookup = {cell.value: cell.column for cell in summary_ws[1]}
    max_row = summary_ws.max_row

    date_columns = ["Latest Date", "Drawdown Start Date", "Drawdown Trough Date"]
    currency_columns = ["Latest ZHVI", "Peak ZHVI", "Trough ZHVI"]
    percent_columns = [
        "1Y Return",
        "3Y Return",
        "5Y Return",
        "10Y Return",
        "20Y Return",
        "Max Drawdown",
    ]

    for column_name in date_columns:
        column = header_lookup[column_name]
        for row in range(2, max_row + 1):
            summary_ws.cell(row, column).number_format = "yyyy-mm-dd"

    for column_name in currency_columns:
        column = header_lookup[column_name]
        for row in range(2, max_row + 1):
            summary_ws.cell(row, column).number_format = '$#,##0'

    for column_name in percent_columns:
        column = header_lookup[column_name]
        column_letter = get_column_letter(column)
        range_ref = f"{column_letter}2:{column_letter}{max_row}"
        for row in range(2, max_row + 1):
            summary_ws.cell(row, column).number_format = "0.0%"
        summary_ws.conditional_formatting.add(
            range_ref,
            CellIsRule(operator="lessThan", formula=["0"], fill=negative_fill),
        )

    drawdown_col = get_column_letter(header_lookup["Max Drawdown"])
    summary_ws.conditional_formatting.add(
        f"{drawdown_col}2:{drawdown_col}{max_row}",
        ColorScaleRule(
            start_type="min",
            start_color="F8696B",
            mid_type="percentile",
            mid_value=50,
            mid_color="FFEB84",
            end_type="max",
            end_color="63BE7B",
        ),
    )

    raw_ws = wb["Raw_Top_30_TimeSeries"]
    raw_date_columns = set()
    for cell in raw_ws[1]:
        parsed = pd.to_datetime(cell.value, format="%Y-%m-%d", errors="coerce")
        if not pd.isna(parsed):
            raw_date_columns.add(cell.column)
    for row in raw_ws.iter_rows(min_row=2):
        for cell in row:
            if cell.column in raw_date_columns and isinstance(cell.value, (int, float)):
                cell.number_format = '$#,##0'

    assumptions_ws = wb["Assumptions"]
    assumptions_ws.column_dimensions["A"].width = 24
    assumptions_ws.column_dimensions["B"].width = 120

    wb.save(path)


def main() -> None:
    output_path = Path(__file__).resolve().parent / OUTPUT_FILE
    summary, raw_top_30, download_timestamp = prepare_data()

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        raw_top_30.to_excel(writer, sheet_name="Raw_Top_30_TimeSeries", index=False)
        add_assumptions_sheet(writer, download_timestamp)

    format_workbook(output_path)
    print(f"Saved {output_path}")


if __name__ == "__main__":
    main()
