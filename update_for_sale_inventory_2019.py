from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile
import os
import re
import shutil

import pandas as pd
from openpyxl import load_workbook


WORKBOOK_NAME = "Housing Market Dashboard.xlsx"
SHEET_NAME = "For-Sale Inventory"
ZILLOW_INVENTORY_URL = "https://files.zillowstatic.com/research/public_csvs/invt_fs/Metro_invt_fs_uc_sfrcondo_sm_month.csv"
NA = "N/A"

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def detect_date_columns(columns) -> list[str]:
    detected: list[tuple[pd.Timestamp, str]] = []
    for column in columns:
        parsed = pd.to_datetime(str(column), format="%Y-%m-%d", errors="coerce")
        if not pd.isna(parsed):
            detected.append((parsed, str(column)))
    detected.sort(key=lambda item: item[0])
    return [label for _, label in detected]


def pct_change(current: object, prior: object) -> object:
    if current in (None, NA) or prior in (None, NA) or pd.isna(current) or pd.isna(prior) or float(prior) == 0:
        return NA
    return (float(current) / float(prior)) - 1


def matching_2019_value(values: pd.Series, latest_date: pd.Timestamp) -> object:
    target = pd.Timestamp(year=2019, month=latest_date.month, day=1) + pd.offsets.MonthEnd(0)
    eligible = values[values.notna() & (values.index.year == 2019) & (values.index <= target)]
    if eligible.empty:
        return NA
    return float(eligible.iloc[-1])


def build_2019_values_by_msa() -> dict[str, object]:
    raw = pd.read_csv(ZILLOW_INVENTORY_URL)
    date_columns = detect_date_columns(raw.columns)
    date_index = pd.to_datetime(date_columns, format="%Y-%m-%d")
    rows = raw.copy()
    if "RegionType" in rows.columns:
        rows = rows[rows["RegionType"].astype(str).str.lower().eq("msa")]

    out: dict[str, object] = {}
    for _, row in rows.iterrows():
        region_name = str(row.get("RegionName", "")).strip()
        if not region_name or region_name.lower() == "united states":
            continue
        values = pd.to_numeric(row[date_columns], errors="coerce")
        values.index = date_index
        valid = values.dropna()
        if valid.empty:
            out[region_name] = NA
            continue
        out[region_name] = matching_2019_value(values, valid.index[-1])
    return out


def get_sheet_names(workbook_xml: bytes) -> list[str]:
    root = ET.fromstring(workbook_xml)
    return [sheet.attrib["name"] for sheet in root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet")]


def worksheet_path_for_sheet(files: dict[str, bytes], sheet_name: str) -> str:
    workbook_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rels = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}
    for sheet in workbook_root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet"):
        if sheet.attrib.get("name") == sheet_name:
            target = rels[sheet.attrib[f"{{{REL_NS}}}id"]]
            if target.startswith("/"):
                return target.lstrip("/")
            return target if target.startswith("xl/") else f"xl/{target.lstrip('/')}"
    raise RuntimeError(f"{sheet_name} sheet is missing.")


def get_cell_text(cell: ET.Element) -> str:
    if cell.attrib.get("t") == "inlineStr":
        node = cell.find(f".//{{{MAIN_NS}}}t")
        return "" if node is None or node.text is None else node.text
    node = cell.find(f"{{{MAIN_NS}}}v")
    return "" if node is None or node.text is None else node.text


def set_inline_string(cell: ET.Element, value: str) -> None:
    style = cell.attrib.get("s")
    ref = cell.attrib.get("r")
    cell.clear()
    if ref:
        cell.attrib["r"] = ref
    if style:
        cell.attrib["s"] = style
    cell.attrib["t"] = "inlineStr"
    inline = ET.SubElement(cell, f"{{{MAIN_NS}}}is")
    text = ET.SubElement(inline, f"{{{MAIN_NS}}}t")
    text.text = value


def set_numeric(cell: ET.Element, value: float) -> None:
    style = cell.attrib.get("s")
    ref = cell.attrib.get("r")
    cell.clear()
    if ref:
        cell.attrib["r"] = ref
    if style:
        cell.attrib["s"] = style
    node = ET.SubElement(cell, f"{{{MAIN_NS}}}v")
    node.text = f"{value:.15g}"


def set_cell_value(cell: ET.Element, value: object) -> None:
    if value == NA or value is None or pd.isna(value):
        set_inline_string(cell, NA)
    else:
        set_numeric(cell, float(value))


def replace_workbook_file(tmp_path: Path, workbook_path: Path) -> None:
    try:
        os.replace(tmp_path, workbook_path)
        return
    except PermissionError:
        pass

    backup_path = workbook_path.with_name(f"{workbook_path.stem}.pre_inventory_2019_backup{workbook_path.suffix}")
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


def update_inventory_sheet(workbook_path: Path, values_2019: dict[str, object]) -> dict[str, object]:
    ET.register_namespace("", MAIN_NS)
    ET.register_namespace("r", REL_NS)
    with ZipFile(workbook_path, "r") as zin:
        files = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        infos = {item.filename: item for item in zin.infolist()}

    original_sheet_names = get_sheet_names(files["xl/workbook.xml"])
    sheet_path = worksheet_path_for_sheet(files, SHEET_NAME)
    existing_other_sheet_hashes = {
        name: content
        for name, content in files.items()
        if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name) and name != sheet_path
    }

    root = ET.fromstring(files[sheet_path])
    cells = {cell.attrib.get("r"): cell for cell in root.findall(f".//{{{MAIN_NS}}}c") if cell.attrib.get("r")}
    set_inline_string(cells["O1"], "2019")
    set_inline_string(cells["P1"], "Change versus 2019")

    changed_rows = 0
    missing_2019 = 0
    sample: list[tuple[str, object, object]] = []
    for row_num in range(2, 10000):
        name_cell = cells.get(f"A{row_num}")
        if name_cell is None:
            break
        region_name = get_cell_text(name_cell)
        current_text = get_cell_text(cells[f"D{row_num}"])
        current = pd.to_numeric(current_text, errors="coerce")
        value_2019 = values_2019.get(region_name, NA)
        change = pct_change(current, value_2019)
        set_cell_value(cells[f"O{row_num}"], value_2019)
        set_cell_value(cells[f"P{row_num}"], change)
        if value_2019 == NA:
            missing_2019 += 1
        if len(sample) < 5:
            sample.append((region_name, value_2019, change))
        changed_rows += 1

    files[sheet_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with NamedTemporaryFile(delete=False, suffix=".xlsx", dir=workbook_path.parent) as tmp:
        tmp_path = Path(tmp.name)
    try:
        with ZipFile(tmp_path, "w", ZIP_DEFLATED) as zout:
            for filename, content in files.items():
                zout.writestr(deepcopy(infos[filename]), content)
        replace_workbook_file(tmp_path, workbook_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()

    with ZipFile(workbook_path, "r") as zcheck:
        new_files = {item.filename: zcheck.read(item.filename) for item in zcheck.infolist()}
    changed_other_sheets = [
        name
        for name, content in existing_other_sheet_hashes.items()
        if new_files.get(name) != content
    ]
    return {
        "original_sheet_names": original_sheet_names,
        "new_sheet_names": get_sheet_names(new_files["xl/workbook.xml"]),
        "changed_rows": changed_rows,
        "missing_2019": missing_2019,
        "sample": sample,
        "changed_other_sheets": changed_other_sheets,
    }


def validate_workbook(workbook_path: Path, expected_sheet_names: list[str]) -> None:
    wb = load_workbook(workbook_path, read_only=False, data_only=True)
    if wb.sheetnames != expected_sheet_names:
        raise RuntimeError("Sheet names or order changed.")
    ws = wb[SHEET_NAME]
    headers = [cell.value for cell in ws[1]]
    if "Value 120mo Ago" in headers or "% Change vs 120mo Ago" in headers:
        raise RuntimeError("For-Sale Inventory still has 120-month columns.")
    if headers[-2:] != ["2019", "Change versus 2019"]:
        raise RuntimeError(f"For-Sale Inventory ending columns are {headers[-2:]}.")
    change_cell = ws["P2"]
    if change_cell.number_format not in {"0.0%", "0.00%", "0%"}:
        raise RuntimeError(f"Change versus 2019 is not percent-formatted: {change_cell.number_format}")
    current = ws["D2"].value
    value_2019 = ws["O2"].value
    change = ws["P2"].value
    if isinstance(current, (int, float)) and isinstance(value_2019, (int, float)) and value_2019:
        expected = current / value_2019 - 1
        if abs(expected - change) > 0.0000001:
            raise RuntimeError("Change versus 2019 does not equal current divided by 2019 minus 1 for row 2.")


def main() -> None:
    workbook_path = Path(__file__).resolve().parent / WORKBOOK_NAME
    values_2019 = build_2019_values_by_msa()
    result = update_inventory_sheet(workbook_path, values_2019)
    if result["changed_other_sheets"]:
        raise RuntimeError(f"Unexpected non-inventory worksheet XML changes: {result['changed_other_sheets']}")
    validate_workbook(workbook_path, result["original_sheet_names"])
    print(f"Updated {SHEET_NAME}: rows={result['changed_rows']}, missing 2019 values={result['missing_2019']}")
    for region_name, value_2019, change in result["sample"]:
        print(f"  {region_name}: 2019={value_2019}, Change versus 2019={change}")
    print("Only the For-Sale Inventory worksheet XML was changed; all other worksheet XML files were preserved byte-for-byte.")


if __name__ == "__main__":
    main()
