from __future__ import annotations

from pathlib import Path
from shutil import copy2
from typing import Any

import numpy as np
import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


WORKBOOK_FILE = "Housing Market Dashboard.xlsx"
SHEET_NAME = "Neighborhood Home Price Map"
TMP_DIR = Path("tmp")
CENTROID_CACHE_FILE = TMP_DIR / "zillow_epa_neighborhood_centroids.csv"
ZILLOW_NEIGHBORHOOD_URL = (
    "https://files.zillowstatic.com/research/public_csvs/zhvi/"
    "Neighborhood_zhvi_uc_sfr_tier_0.33_0.67_sm_sa_month.csv"
)
EPA_CENTROID_QUERY_URL = (
    "https://gispub.epa.gov/arcgis/rest/services/OEI/"
    "Zillow_Neighborhoods/MapServer/2/query"
)
GEOMETRY_SOURCE = "EPA Zillow Neighborhood Centroids 2017"
NA = "N/A"


def parse_date_columns(columns: list[str]) -> list[str]:
    dated: list[tuple[pd.Timestamp, str]] = []
    for column in columns:
        parsed = pd.to_datetime(column, errors="coerce")
        if pd.notna(parsed):
            dated.append((parsed, column))
    return [column for _, column in sorted(dated)]


def download_centroids(batch_size: int = 1000) -> pd.DataFrame:
    if CENTROID_CACHE_FILE.exists():
        print(f"Using cached centroids: {CENTROID_CACHE_FILE}", flush=True)
        return pd.read_csv(CENTROID_CACHE_FILE, dtype={"RegionID": str})

    id_response = requests.get(
        EPA_CENTROID_QUERY_URL,
        params={"f": "json", "where": "1=1", "returnIdsOnly": "true"},
        timeout=60,
    )
    id_response.raise_for_status()
    id_payload = id_response.json()
    object_ids = id_payload.get("objectIds") or []
    if not object_ids:
        raise RuntimeError(f"No centroid object IDs returned: {id_payload}")

    print(f"Centroid object IDs: {len(object_ids):,}", flush=True)
    records: list[dict[str, Any]] = []
    for start in range(0, len(object_ids), batch_size):
        batch = object_ids[start : start + batch_size]
        print(f"Downloading centroid records {start + 1:,}-{start + len(batch):,}...", flush=True)
        response = requests.get(
            EPA_CENTROID_QUERY_URL,
            params={
                "f": "json",
                "objectIds": ",".join(str(object_id) for object_id in batch),
                "outFields": "OBJECTID,State,County,City,Name,RegionID,ORIG_FID",
                "returnGeometry": "true",
                "outSR": "4326",
                "geometryPrecision": 6,
            },
            timeout=60,
        )
        response.raise_for_status()
        payload = response.json()
        if payload.get("error"):
            raise RuntimeError(f"Centroid query failed: {payload['error']}")
        for feature in payload.get("features", []):
            attrs = feature.get("attributes") or {}
            geometry = feature.get("geometry") or {}
            records.append(
                {
                    "RegionID": str(attrs.get("RegionID")),
                    "Centroid State": attrs.get("State"),
                    "Centroid City": attrs.get("City"),
                    "Centroid Name": attrs.get("Name"),
                    "Longitude": geometry.get("x"),
                    "Latitude": geometry.get("y"),
                }
            )
    centroids = pd.DataFrame(records)
    centroids = centroids.dropna(subset=["RegionID"]).drop_duplicates("RegionID")
    TMP_DIR.mkdir(exist_ok=True)
    centroids.to_csv(CENTROID_CACHE_FILE, index=False)
    return centroids


def calculate_neighborhood_changes(raw: pd.DataFrame, centroids: pd.DataFrame) -> pd.DataFrame:
    date_cols = parse_date_columns(raw.columns.tolist())
    if len(date_cols) < 13:
        raise RuntimeError("Zillow neighborhood file does not contain enough monthly columns.")

    values = raw[date_cols].apply(pd.to_numeric, errors="coerce")
    arr = values.to_numpy(dtype=float)
    valid = ~np.isnan(arr)
    any_valid = valid.any(axis=1)
    latest_pos = np.full(arr.shape[0], -1, dtype=int)
    latest_pos[any_valid] = arr.shape[1] - 1 - np.argmax(valid[any_valid, ::-1], axis=1)

    now_values: list[float | None] = []
    prior_values: list[float | None] = []
    latest_dates: list[pd.Timestamp | None] = []
    changes: list[float | None] = []
    parsed_dates = pd.to_datetime(date_cols)

    for row_idx, pos in enumerate(latest_pos):
        if pos < 0:
            now_values.append(None)
            prior_values.append(None)
            latest_dates.append(None)
            changes.append(None)
            continue

        now = arr[row_idx, pos]
        prior_pos = pos - 12
        prior = arr[row_idx, prior_pos] if prior_pos >= 0 else np.nan
        latest_dates.append(parsed_dates[pos])
        now_values.append(None if np.isnan(now) else float(now))
        prior_values.append(None if np.isnan(prior) else float(prior))
        if not np.isnan(now) and not np.isnan(prior) and prior != 0:
            changes.append(float(now / prior - 1))
        else:
            changes.append(None)

    output = raw[
        [
            "RegionID",
            "SizeRank",
            "RegionName",
            "StateName",
            "State",
            "City",
            "Metro",
            "CountyName",
        ]
    ].copy()
    output["RegionID"] = output["RegionID"].astype(str)
    output["Latest Date"] = latest_dates
    output["Home Price Now"] = now_values
    output["Home Price 12mo Ago"] = prior_values
    output["1Y Home Price Change %"] = changes

    merged = output.merge(
        centroids[["RegionID", "Latitude", "Longitude"]],
        how="left",
        on="RegionID",
    )
    matched = merged["Latitude"].notna() & merged["Longitude"].notna()
    merged["Geometry Source"] = np.where(matched, GEOMETRY_SOURCE, NA)
    merged["Boundary Match Confidence"] = np.where(matched, "High", "Unmatched")
    merged["Notes"] = np.where(
        matched,
        "RegionID matched to Zillow/EPA 2017 centroid layer; polygon boundary is available from the same service.",
        "No RegionID match in Zillow/EPA 2017 centroid layer; not plotted on the map.",
    )
    merged["Coordinate Source"] = merged["Geometry Source"]
    merged["Coordinate Confidence"] = merged["Boundary Match Confidence"]
    merged["Mapping Notes"] = merged["Notes"]

    ordered_columns = [
        "RegionID",
        "SizeRank",
        "RegionName",
        "StateName",
        "State",
        "City",
        "Metro",
        "CountyName",
        "Latest Date",
        "Home Price Now",
        "Home Price 12mo Ago",
        "1Y Home Price Change %",
        "Latitude",
        "Longitude",
        "Geometry Source",
        "Boundary Match Confidence",
        "Notes",
        "Coordinate Source",
        "Coordinate Confidence",
        "Mapping Notes",
    ]
    return merged[ordered_columns]


def write_neighborhood_sheet(workbook_path: Path, output: pd.DataFrame) -> None:
    backup_path = workbook_path.with_name(f"{workbook_path.stem} pre_neighborhood_map_backup{workbook_path.suffix}")
    if not backup_path.exists():
        copy2(workbook_path, backup_path)

    workbook = load_workbook(workbook_path)
    existing_sheets = workbook.sheetnames[:]
    if SHEET_NAME in workbook.sheetnames:
        del workbook[SHEET_NAME]
    worksheet = workbook.create_sheet(SHEET_NAME)

    headers = list(output.columns)
    worksheet.append(headers)
    for row in output.itertuples(index=False, name=None):
        worksheet.append([NA if pd.isna(value) else value for value in row])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    widths_by_header = {
        "RegionID": 12,
        "SizeRank": 10,
        "RegionName": 26,
        "StateName": 12,
        "State": 10,
        "City": 22,
        "Metro": 34,
        "CountyName": 22,
        "Latest Date": 13,
        "Home Price Now": 16,
        "Home Price 12mo Ago": 19,
        "1Y Home Price Change %": 20,
        "Latitude": 12,
        "Longitude": 12,
        "Geometry Source": 34,
        "Boundary Match Confidence": 24,
        "Notes": 72,
        "Coordinate Source": 34,
        "Coordinate Confidence": 24,
        "Mapping Notes": 72,
    }
    header_lookup = {cell.value: cell.column for cell in worksheet[1]}
    for header, width in widths_by_header.items():
        column_idx = header_lookup.get(header)
        if column_idx is not None:
            worksheet.column_dimensions[get_column_letter(column_idx)].width = width

    format_by_header = {
        "SizeRank": "#,##0",
        "Latest Date": "yyyy-mm-dd",
        "Home Price Now": '"$"#,##0',
        "Home Price 12mo Ago": '"$"#,##0',
        "1Y Home Price Change %": "0.0%",
        "Latitude": "0.000000",
        "Longitude": "0.000000",
    }
    for header, number_format in format_by_header.items():
        column_idx = header_lookup.get(header)
        if column_idx is None:
            continue
        for row in worksheet.iter_rows(min_row=2, min_col=column_idx, max_col=column_idx):
            cell = row[0]
            if cell.value != NA:
                cell.number_format = number_format

    for idx in range(1, worksheet.max_column + 1):
        column_letter = get_column_letter(idx)
        worksheet.column_dimensions[column_letter].bestFit = True

    workbook.save(workbook_path)

    after_workbook = load_workbook(workbook_path, read_only=True, data_only=False)
    after_sheets = after_workbook.sheetnames
    expected = [sheet for sheet in existing_sheets if sheet != SHEET_NAME] + [SHEET_NAME]
    if after_sheets != expected:
        raise RuntimeError(f"Unexpected workbook sheet order after save: {after_sheets}")


def main() -> None:
    workbook_path = Path(__file__).resolve().parent / WORKBOOK_FILE
    if not workbook_path.exists():
        raise FileNotFoundError(workbook_path)

    print("Downloading Zillow neighborhood ZHVI...", flush=True)
    raw = pd.read_csv(ZILLOW_NEIGHBORHOOD_URL)
    print(f"Zillow neighborhood rows: {len(raw):,}; columns: {len(raw.columns):,}", flush=True)

    print("Downloading Zillow/EPA neighborhood centroids...", flush=True)
    centroids = download_centroids()
    print(f"Centroid rows: {len(centroids):,}", flush=True)

    output = calculate_neighborhood_changes(raw, centroids)
    mapped_count = int(output["Latitude"].notna().sum())
    print(f"Mapped by RegionID: {mapped_count:,} of {len(output):,}", flush=True)
    print(f"Latest global Zillow date column: {parse_date_columns(raw.columns.tolist())[-1]}", flush=True)

    write_neighborhood_sheet(workbook_path, output)
    print(f"Added/updated sheet: {SHEET_NAME}", flush=True)
    print(f"Workbook: {workbook_path}", flush=True)


if __name__ == "__main__":
    main()
