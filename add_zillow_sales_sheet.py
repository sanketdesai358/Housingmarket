from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Any
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile
import html
import os
import re
import shutil

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


WORKBOOK_NAME = "Housing Market Dashboard.xlsx"
SHEET_NAME = "Zillow Sales"
SALES_URL = "https://files.zillowstatic.com/research/public_csvs/sales_count_now/Metro_sales_count_now_uc_sfrcondo_month.csv"
NA = "N/A"

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
EXT_PROPS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

SALES_COLUMNS = [
    "MSA",
    "Current T12 Sales",
    "Existing Sales 3yrs Ago",
    "% Change vs 3yrs Ago",
    "Existing Sales 5yrs Ago",
    "% Change vs 5yrs Ago",
    "Existing Sales 10yrs Ago",
    "% Change vs 10yrs Ago",
]

SALES_LOOKBACKS = {
    "Existing Sales 3yrs Ago": 36,
    "Existing Sales 5yrs Ago": 60,
    "Existing Sales 10yrs Ago": 120,
}


def detect_date_columns(columns: list[object]) -> list[str]:
    detected: list[tuple[pd.Timestamp, str]] = []
    for column in columns:
        parsed = pd.to_datetime(str(column), format="%Y-%m-%d", errors="coerce")
        if not pd.isna(parsed):
            detected.append((parsed, str(column)))
    detected.sort(key=lambda item: item[0])
    return [label for _, label in detected]


def pct_change(current: object, prior: object) -> object:
    if current == NA or prior == NA or pd.isna(current) or pd.isna(prior) or float(prior) == 0:
        return NA
    return float(current) / float(prior) - 1


def trailing_12_sum_ending(values: pd.Series, end_date: pd.Timestamp) -> object:
    window = values[values.notna() & (values.index <= end_date)].tail(12)
    if len(window) != 12:
        return NA
    return float(window.sum())


def historical_t12_sum(values: pd.Series, latest_date: pd.Timestamp, months_back: int) -> object:
    target_date = latest_date - pd.DateOffset(months=months_back)
    eligible = values[values.notna() & (values.index <= target_date)]
    if eligible.empty:
        return NA
    return trailing_12_sum_ending(values, eligible.index[-1])


def top_150_msa_names(workbook_path: Path) -> list[str]:
    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    ws = wb["SFR Home Prices"]
    rows = ws.iter_rows(values_only=True)
    headers = [str(value) if value is not None else "" for value in next(rows)]
    region_idx = headers.index("RegionName")
    return [str(row[region_idx]).strip() for row in rows if row[region_idx] not in (None, "", NA)]


def build_sales_rows(workbook_path: Path) -> tuple[list[dict[str, Any]], dict[str, pd.Series]]:
    msa_names = top_150_msa_names(workbook_path)
    raw = pd.read_csv(SALES_URL)
    date_columns = detect_date_columns(list(raw.columns))
    date_index = pd.to_datetime(date_columns, format="%Y-%m-%d")
    raw = raw[raw["RegionName"].astype(str).str.lower().ne("united states")]
    source_by_name = {
        str(row["RegionName"]).strip(): row
        for _, row in raw.iterrows()
        if str(row.get("RegionType", "")).lower() == "msa"
    }
    source_series: dict[str, pd.Series] = {}
    rows: list[dict[str, Any]] = []

    for msa in msa_names:
        source_row = source_by_name.get(msa)
        if source_row is None:
            continue
        values = pd.to_numeric(source_row[date_columns], errors="coerce")
        values.index = date_index
        source_series[msa] = values
        valid = values.dropna()
        if valid.empty:
            continue

        latest_date = valid.index[-1]
        current = trailing_12_sum_ending(values, latest_date)
        row_out = {"MSA": msa, "Current T12 Sales": current}
        for column_name, months_back in SALES_LOOKBACKS.items():
            prior = historical_t12_sum(values, latest_date, months_back)
            row_out[column_name] = prior
            row_out[column_name.replace("Existing Sales", "% Change vs")] = pct_change(current, prior)
        if any(row_out.get(column) in (None, "", NA) for column in SALES_COLUMNS):
            continue
        rows.append(row_out)

    return rows, source_series


def parse_sheet_names(workbook_xml: bytes) -> list[str]:
    root = ET.fromstring(workbook_xml)
    return [sheet.attrib["name"] for sheet in root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet")]


def worksheet_paths(files: dict[str, bytes]) -> dict[str, str]:
    workbook_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rels = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}
    paths: dict[str, str] = {}
    for sheet in workbook_root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet"):
        target = rels[sheet.attrib[f"{{{REL_NS}}}id"]]
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            path = target if target.startswith("xl/") else f"xl/{target.lstrip('/')}"
        paths[sheet.attrib["name"]] = path
    return paths


def style_id(files: dict[str, bytes], sheet_name: str, cell_ref: str) -> str | None:
    path = worksheet_paths(files)[sheet_name]
    root = ET.fromstring(files[path])
    cell = root.find(f".//{{{MAIN_NS}}}c[@r='{cell_ref}']")
    return None if cell is None else cell.attrib.get("s")


def inline_cell(ref: str, value: str, style: str | None = None) -> str:
    style_attr = f' s="{style}"' if style else ""
    safe = html.escape(value, quote=False)
    preserve = ' xml:space="preserve"' if safe != safe.strip() else ""
    return f'<c r="{ref}" t="inlineStr"{style_attr}><is><t{preserve}>{safe}</t></is></c>'


def value_cell(ref: str, value: object, style: str | None = None) -> str:
    if value == NA or value is None or pd.isna(value):
        return inline_cell(ref, NA, style)
    style_attr = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{style_attr}><v>{float(value):.15g}</v></c>'


def worksheet_xml(rows: list[dict[str, Any]], styles: dict[str, str | None]) -> bytes:
    widths = [30, 18, 22, 18, 22, 18, 22, 18]
    xml = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<worksheet xmlns="{MAIN_NS}" xmlns:r="{REL_NS}">',
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A1" sqref="A1"/></sheetView></sheetViews>',
        '<sheetFormatPr defaultRowHeight="15"/>',
        '<cols>',
    ]
    for idx, width in enumerate(widths, start=1):
        xml.append(f'<col min="{idx}" max="{idx}" width="{width}" customWidth="1"/>')
    xml.append("</cols><sheetData>")
    xml.append(build_row_xml(1, dict(zip(SALES_COLUMNS, SALES_COLUMNS)), styles, header=True))
    for row_idx, row in enumerate(rows, start=2):
        xml.append(build_row_xml(row_idx, row, styles, header=False))
    xml.append("</sheetData>")
    max_row = len(rows) + 1
    xml.append(f'<autoFilter ref="A1:H{max_row}"/>')
    priority = 1
    for column_letter in ["D", "F", "H"]:
        xml.append(
            f'<conditionalFormatting sqref="{column_letter}2:{column_letter}{max_row}">'
            f'<cfRule type="colorScale" priority="{priority}"><colorScale>'
            '<cfvo type="min"/><cfvo type="num" val="0"/><cfvo type="max"/>'
            '<color rgb="FFF4CCCC"/><color rgb="FFFFFFFF"/><color rgb="FFD9EAD3"/>'
            '</colorScale></cfRule></conditionalFormatting>'
        )
        priority += 1
    xml.append('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>')
    xml.append("</worksheet>")
    return "".join(xml).encode("utf-8")


def build_row_xml(row_idx: int, row: dict[str, Any], styles: dict[str, str | None], header: bool) -> str:
    cells = []
    for col_idx, column in enumerate(SALES_COLUMNS, start=1):
        ref = f"{get_column_letter(col_idx)}{row_idx}"
        if header:
            cells.append(inline_cell(ref, column, styles["header"]))
            continue
        style = styles["percent"] if column.startswith("% Change") else (None if column == "MSA" else styles["count"])
        value = row.get(column, NA)
        cells.append(inline_cell(ref, str(value), style) if column == "MSA" else value_cell(ref, value, style))
    return f'<row r="{row_idx}">{"".join(cells)}</row>'


def xml_bytes(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def update_app_properties(app_xml: bytes, sheet_names: list[str]) -> bytes:
    root = ET.fromstring(app_xml)
    heading_pairs = root.find(f"{{{EXT_PROPS_NS}}}HeadingPairs/{{{VT_NS}}}vector")
    if heading_pairs is not None and len(heading_pairs) >= 2:
        heading_pairs[1].text = None
        count_node = heading_pairs[1].find(f"{{{VT_NS}}}i4")
        if count_node is None:
            count_node = ET.SubElement(heading_pairs[1], f"{{{VT_NS}}}i4")
        count_node.text = str(len(sheet_names))
    titles = root.find(f"{{{EXT_PROPS_NS}}}TitlesOfParts/{{{VT_NS}}}vector")
    if titles is not None:
        titles.attrib["size"] = str(len(sheet_names))
        for child in list(titles):
            titles.remove(child)
        for sheet_name in sheet_names:
            item = ET.SubElement(titles, f"{{{VT_NS}}}lpstr")
            item.text = sheet_name
    return xml_bytes(root)


def replace_workbook_file(tmp_path: Path, workbook_path: Path) -> None:
    try:
        os.replace(tmp_path, workbook_path)
        return
    except PermissionError:
        pass

    backup_path = workbook_path.with_name(f"{workbook_path.stem}.pre_zillow_sales_backup{workbook_path.suffix}")
    shutil.copy2(workbook_path, backup_path)
    try:
        with tmp_path.open("rb") as src, workbook_path.open("wb") as dst:
            shutil.copyfileobj(src, dst)
    except Exception:
        shutil.copy2(backup_path, workbook_path)
        raise
    finally:
        if backup_path.exists():
            backup_path.unlink()


def append_zillow_sales_sheet(workbook_path: Path, rows: list[dict[str, Any]]) -> dict[str, Any]:
    ET.register_namespace("", MAIN_NS)
    ET.register_namespace("r", REL_NS)
    ET.register_namespace("vt", VT_NS)

    with ZipFile(workbook_path, "r") as zin:
        files = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        infos = {item.filename: item for item in zin.infolist()}

    original_sheet_names = parse_sheet_names(files["xl/workbook.xml"])
    workbook_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    content_types_root = ET.fromstring(files["[Content_Types].xml"])
    existing_sheet_names, files, infos = remove_existing_zillow_sales_sheet(
        workbook_root,
        rels_root,
        content_types_root,
        files,
        infos,
        original_sheet_names,
    )
    existing_sheet_hashes = {
        name: content
        for name, content in files.items()
        if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name)
    }
    styles = {
        "header": style_id(files, "SFR Home Prices", "A1"),
        "count": style_id(files, "For-Sale Inventory", "D2"),
        "percent": style_id(files, "SFR Home Prices", "J2"),
    }

    sheet_elements = workbook_root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet")
    next_sheet_id = max(int(sheet.attrib["sheetId"]) for sheet in sheet_elements) + 1
    existing_sheet_numbers = [
        int(match.group(1))
        for filename in files
        for match in [re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", filename)]
        if match
    ]
    next_sheet_number = max(existing_sheet_numbers) + 1
    new_sheet_path = f"xl/worksheets/sheet{next_sheet_number}.xml"
    rel_ids = [rel.attrib["Id"] for rel in rels_root]
    rel_numbers = [int(match.group(1)) for rid in rel_ids for match in [re.fullmatch(r"rId(\d+)", rid)] if match]
    next_rel_id = f"rId{max(rel_numbers) + 1}"

    sheets_node = workbook_root.find(f".//{{{MAIN_NS}}}sheets")
    sheets_node.append(
        ET.Element(
            f"{{{MAIN_NS}}}sheet",
            {"name": SHEET_NAME, "sheetId": str(next_sheet_id), f"{{{REL_NS}}}id": next_rel_id},
        )
    )
    rels_root.append(
        ET.Element(
            f"{{{PKG_REL_NS}}}Relationship",
            {
                "Id": next_rel_id,
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                "Target": f"worksheets/sheet{next_sheet_number}.xml",
            },
        )
    )
    content_types_root.append(
        ET.Element(
            f"{{{CONTENT_TYPES_NS}}}Override",
            {
                "PartName": f"/{new_sheet_path}",
                "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
            },
        )
    )

    final_sheet_names = existing_sheet_names + [SHEET_NAME]
    files["xl/workbook.xml"] = xml_bytes(workbook_root)
    files["xl/_rels/workbook.xml.rels"] = xml_bytes(rels_root)
    files["[Content_Types].xml"] = xml_bytes(content_types_root)
    files[new_sheet_path] = worksheet_xml(rows, styles)
    if "docProps/app.xml" in files:
        files["docProps/app.xml"] = update_app_properties(files["docProps/app.xml"], final_sheet_names)

    with NamedTemporaryFile(delete=False, suffix=".xlsx", dir=workbook_path.parent) as tmp:
        tmp_path = Path(tmp.name)
    try:
        with ZipFile(tmp_path, "w", ZIP_DEFLATED) as zout:
            for filename, content in files.items():
                info = deepcopy(infos[filename]) if filename in infos else None
                zout.writestr(info if info is not None else filename, content)
        replace_workbook_file(tmp_path, workbook_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()

    with ZipFile(workbook_path, "r") as zcheck:
        new_files = {item.filename: zcheck.read(item.filename) for item in zcheck.infolist()}
    changed_existing_sheets = [
        name
        for name, content in existing_sheet_hashes.items()
        if new_files.get(name) != content
    ]
    return {
        "original_sheet_names": original_sheet_names,
        "final_sheet_names": final_sheet_names,
        "changed_existing_sheets": changed_existing_sheets,
    }


def remove_existing_zillow_sales_sheet(
    workbook_root: ET.Element,
    rels_root: ET.Element,
    content_types_root: ET.Element,
    files: dict[str, bytes],
    infos: dict[str, Any],
    sheet_names: list[str],
) -> tuple[list[str], dict[str, bytes], dict[str, Any]]:
    if SHEET_NAME not in sheet_names:
        return sheet_names, files, infos

    sheets_node = workbook_root.find(f".//{{{MAIN_NS}}}sheets")
    sales_rel_id = None
    for sheet in list(sheets_node):  # type: ignore[arg-type]
        if sheet.attrib.get("name") == SHEET_NAME:
            sales_rel_id = sheet.attrib.get(f"{{{REL_NS}}}id")
            sheets_node.remove(sheet)  # type: ignore[union-attr]
            break

    target_path = None
    for rel in list(rels_root):
        if rel.attrib.get("Id") == sales_rel_id:
            target = rel.attrib.get("Target", "")
            target_path = target.lstrip("/") if target.startswith("/") else (target if target.startswith("xl/") else f"xl/{target.lstrip('/')}")
            rels_root.remove(rel)
            break
    if target_path:
        files.pop(target_path, None)
        infos.pop(target_path, None)
        for override in list(content_types_root):
            if override.attrib.get("PartName") == f"/{target_path}":
                content_types_root.remove(override)
                break

    return [name for name in sheet_names if name != SHEET_NAME], files, infos


def validate(workbook_path: Path, expected_sheet_names: list[str], source_series: dict[str, pd.Series]) -> None:
    wb = load_workbook(workbook_path, read_only=False, data_only=True)
    if wb.sheetnames != expected_sheet_names:
        raise RuntimeError("Sheet names or order changed unexpectedly.")
    ws = wb[SHEET_NAME]
    headers = [cell.value for cell in ws[1]]
    if headers != SALES_COLUMNS:
        raise RuntimeError(f"{SHEET_NAME} columns are {headers}.")
    if ws.max_row - 1 > 150:
        raise RuntimeError(f"{SHEET_NAME} has {ws.max_row - 1} rows.")
    if ws.freeze_panes != "A2":
        raise RuntimeError("Freeze panes are not A2.")
    if ws.auto_filter.ref != f"A1:H{ws.max_row}":
        raise RuntimeError(f"Unexpected filter range: {ws.auto_filter.ref}.")
    if ws["B2"].number_format != "#,##0":
        raise RuntimeError(f"Sales count format is {ws['B2'].number_format}.")
    if ws["D2"].number_format not in {"0.0%", "0.00%", "0%"}:
        raise RuntimeError(f"Percent format is {ws['D2'].number_format}.")

    first_msa = ws["A2"].value
    values = source_series[first_msa]
    latest = values.dropna().index[-1]
    expected_current = trailing_12_sum_ending(values, latest)
    expected_3yr = historical_t12_sum(values, latest, 36)
    expected_change = pct_change(expected_current, expected_3yr)
    if abs(ws["B2"].value - expected_current) > 0.0001:
        raise RuntimeError("Current T12 Sales validation failed for row 2.")
    if abs(ws["C2"].value - expected_3yr) > 0.0001:
        raise RuntimeError("Existing Sales 3yrs Ago validation failed for row 2.")
    if abs(ws["D2"].value - expected_change) > 0.0000001:
        raise RuntimeError("% Change vs 3yrs Ago validation failed for row 2.")


def main() -> None:
    workbook_path = Path(__file__).resolve().parent / WORKBOOK_NAME
    rows, source_series = build_sales_rows(workbook_path)
    result = append_zillow_sales_sheet(workbook_path, rows)
    if result["changed_existing_sheets"]:
        raise RuntimeError(f"Existing worksheet XML changed: {result['changed_existing_sheets']}")
    validate(workbook_path, result["final_sheet_names"], source_series)
    missing_values = sum(1 for row in rows for value in row.values() if value == NA)
    print(f"Added {SHEET_NAME}: rows={len(rows)}, missing cells={missing_values}")
    print("Existing worksheet XML files were preserved byte-for-byte. Zillow Sales was appended as a new sheet.")


if __name__ == "__main__":
    main()
