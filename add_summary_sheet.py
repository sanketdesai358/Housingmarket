from __future__ import annotations

from copy import deepcopy
from datetime import date, datetime
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Any
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile
import html
import os
import re
import shutil

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel


WORKBOOK_NAME = "Housing Market Dashboard.xlsx"
SUMMARY_SHEET_NAME = "Summary"
NA = "N/A"

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
EXT_PROPS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

SUMMARY_COLUMNS = [
    "MSA",
    "SFR Home Prices Value Now",
    "SFR Home Prices % Change vs 12mo Ago",
    "SFR Home Prices % Change vs 3yrs Ago",
    "SFR Home Prices Max Drawdown",
    "SFR Home Prices Drawdown Start Date",
    "SFR Rents Value Now",
    "SFR Rents % Change vs 12mo Ago",
    "SFR Rents % Change vs 3yrs Ago",
    "MFR Home Prices Value Now",
    "MFR Home Prices % Change vs 12mo Ago",
    "MFR Home Prices % Change vs 3yrs Ago",
    "Monthly Housing Payment 20% Down Value Now",
    "Monthly Housing Payment 20% Down % Change vs 12mo Ago",
    "Monthly Housing Payment 20% Down % Change vs 3yrs Ago",
    "For-Sale Inventory Value Now",
    "For-Sale Inventory % Change vs 3yrs Ago",
    "For-Sale Inventory Change versus 2019",
    "New Homeowner Affordability Percentage of Median Income",
    "New Homeowner Affordability 3yrs Ago",
    "New Homeowner Affordability 10yrs Ago",
    "New Renter Affordability Percentage of Median Income",
    "New Renter Affordability 3yrs Ago",
    "New Renter Affordability 10yrs Ago",
    "Moody Current Total Employment",
    "Moody Employment % Change vs 3yrs Ago",
    "Moody Employment % Change vs 5yrs Ago",
    "Moody Current Population",
    "Moody Population % Change vs 3yrs Ago",
    "Moody Population % Change vs 5yrs Ago",
    "Moody Current Avg Household Income",
    "Moody Avg Household Income % Change vs 3yrs Ago",
    "Moody Avg Household Income % Change vs 5yrs Ago",
    "Census T12 SFR Permits",
    "Census T12 Multifamily Permits",
    "Census T12 Total Permits",
    "Census T12 SFR Permits / Population",
    "Census T12 Multifamily Permits / Population",
    "Census T12 Total Permits / Population",
]

CURRENCY_COLUMNS = {
    "SFR Home Prices Value Now",
    "SFR Rents Value Now",
    "MFR Home Prices Value Now",
    "Monthly Housing Payment 20% Down Value Now",
    "Moody Current Avg Household Income",
}
COUNT_COLUMNS = {
    "For-Sale Inventory Value Now",
    "Moody Current Total Employment",
    "Moody Current Population",
    "Census T12 SFR Permits",
    "Census T12 Multifamily Permits",
    "Census T12 Total Permits",
}
DATE_COLUMNS = {"SFR Home Prices Drawdown Start Date"}
PERCENT_COLUMNS = {
    column
    for column in SUMMARY_COLUMNS
    if "% Change" in column
    or "Percentage of Median Income" in column
    or "Change versus 2019" in column
    or "Max Drawdown" in column
    or "/ Population" in column
}
CONDITIONAL_PERCENT_COLUMNS = {
    column
    for column in SUMMARY_COLUMNS
    if "% Change" in column or "Change versus 2019" in column or "Max Drawdown" in column
}


def first_part(value: Any) -> str:
    if value in (None, "", NA):
        return ""
    return str(value).split("|")[0].strip()


def load_sheet_records(wb, sheet_name: str, key_column: str) -> dict[str, dict[str, Any]]:
    ws = wb[sheet_name]
    rows = ws.iter_rows(values_only=True)
    headers = [str(value) if value is not None else "" for value in next(rows)]
    key_index = headers.index(key_column)
    records: dict[str, dict[str, Any]] = {}
    for row in rows:
        key = row[key_index]
        if key in (None, "", NA):
            continue
        records.setdefault(str(key).strip(), dict(zip(headers, row)))
    return records


def source_rows_from_matcher(wb) -> list[dict[str, Any]]:
    ws = wb["MSA Matcher"]
    rows = ws.iter_rows(values_only=True)
    headers = [str(value) if value is not None else "" for value in next(rows)]
    idx = {header: index for index, header in enumerate(headers)}
    out: list[dict[str, Any]] = []
    for row in rows:
        zillow = first_part(row[idx["Zillow MSA"]])
        moody = first_part(row[idx["Moody CRE MSA"]])
        census = first_part(row[idx["Census MSA"]])
        cbsa = first_part(row[idx["Census CBSA"]])
        if not (zillow and moody and census):
            continue
        out.append(
            {
                "summary_msa": first_part(row[idx["Standardized MSA"]]) or zillow,
                "zillow_msa": zillow,
                "moody_msa": moody,
                "census_msa": census,
                "census_cbsa": cbsa,
            }
        )
    return out


def pick(record: dict[str, Any] | None, column: str) -> Any:
    if record is None:
        return NA
    value = record.get(column, NA)
    return NA if value in (None, "") else value


def build_summary_rows(workbook_path: Path) -> list[dict[str, Any]]:
    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    shared_msas = source_rows_from_matcher(wb)

    zillow_sheets = {
        "sfr_prices": load_sheet_records(wb, "SFR Home Prices", "RegionName"),
        "sfr_rents": load_sheet_records(wb, "SFR Rents", "RegionName"),
        "mfr_rents": load_sheet_records(wb, "MFR Rents", "RegionName"),
        "payments": load_sheet_records(wb, "Monthly Housing Pmt (20% Down)", "RegionName"),
        "inventory": load_sheet_records(wb, "For-Sale Inventory", "RegionName"),
        "homeowner_affordability": load_sheet_records(wb, "New Homeowner Affordability", "MSA"),
        "renter_affordability": load_sheet_records(wb, "New Renter Affordability", "MSA"),
    }
    moody_sheets = {
        "employment": load_sheet_records(wb, "Moody Employment", "MSA"),
        "population": load_sheet_records(wb, "Moody Population", "MSA"),
        "income": load_sheet_records(wb, "Moody Avg Household Income", "MSA"),
    }
    census_by_cbsa = load_sheet_records(wb, "Census Permits", "CBSA")
    census_by_msa = load_sheet_records(wb, "Census Permits", "MSA")

    rows: list[dict[str, Any]] = []
    for msa in shared_msas:
        zillow_key = msa["zillow_msa"]
        moody_key = msa["moody_msa"]
        census_record = census_by_cbsa.get(msa["census_cbsa"]) or census_by_msa.get(zillow_key) or census_by_msa.get(msa["census_msa"])

        sfr_prices = zillow_sheets["sfr_prices"].get(zillow_key)
        sfr_rents = zillow_sheets["sfr_rents"].get(zillow_key)
        mfr_rents = zillow_sheets["mfr_rents"].get(zillow_key)
        payments = zillow_sheets["payments"].get(zillow_key)
        inventory = zillow_sheets["inventory"].get(zillow_key)
        homeowner = zillow_sheets["homeowner_affordability"].get(zillow_key)
        renter = zillow_sheets["renter_affordability"].get(zillow_key)
        employment = moody_sheets["employment"].get(moody_key)
        population = moody_sheets["population"].get(moody_key)
        income = moody_sheets["income"].get(moody_key)

        row = {
            "MSA": msa["summary_msa"],
            "SFR Home Prices Value Now": pick(sfr_prices, "Value Now"),
            "SFR Home Prices % Change vs 12mo Ago": pick(sfr_prices, "% Change vs 12mo Ago"),
            "SFR Home Prices % Change vs 3yrs Ago": pick(sfr_prices, "% Change vs 3yrs Ago"),
            "SFR Home Prices Max Drawdown": pick(sfr_prices, "Max Drawdown"),
            "SFR Home Prices Drawdown Start Date": pick(sfr_prices, "Drawdown Start Date"),
            "SFR Rents Value Now": pick(sfr_rents, "Value Now"),
            "SFR Rents % Change vs 12mo Ago": pick(sfr_rents, "% Change vs 12mo Ago"),
            "SFR Rents % Change vs 3yrs Ago": pick(sfr_rents, "% Change vs 3yrs Ago"),
            "MFR Home Prices Value Now": pick(mfr_rents, "Value Now"),
            "MFR Home Prices % Change vs 12mo Ago": pick(mfr_rents, "% Change vs 12mo Ago"),
            "MFR Home Prices % Change vs 3yrs Ago": pick(mfr_rents, "% Change vs 3yrs Ago"),
            "Monthly Housing Payment 20% Down Value Now": pick(payments, "Value Now"),
            "Monthly Housing Payment 20% Down % Change vs 12mo Ago": pick(payments, "% Change vs 12mo Ago"),
            "Monthly Housing Payment 20% Down % Change vs 3yrs Ago": pick(payments, "% Change vs 3yrs Ago"),
            "For-Sale Inventory Value Now": pick(inventory, "Value Now"),
            "For-Sale Inventory % Change vs 3yrs Ago": pick(inventory, "% Change vs 3yrs Ago"),
            "For-Sale Inventory Change versus 2019": pick(inventory, "Change versus 2019"),
            "New Homeowner Affordability Percentage of Median Income": pick(homeowner, "Percentage of Median Income"),
            "New Homeowner Affordability 3yrs Ago": pick(homeowner, "Affordability 3yrs Ago"),
            "New Homeowner Affordability 10yrs Ago": pick(homeowner, "Affordability 10yrs Ago"),
            "New Renter Affordability Percentage of Median Income": pick(renter, "Percentage of Median Income"),
            "New Renter Affordability 3yrs Ago": pick(renter, "Affordability 3yrs Ago"),
            "New Renter Affordability 10yrs Ago": pick(renter, "Affordability 10yrs Ago"),
            "Moody Current Total Employment": pick(employment, "Current Total Employment"),
            "Moody Employment % Change vs 3yrs Ago": pick(employment, "% Change vs 3yrs Ago"),
            "Moody Employment % Change vs 5yrs Ago": pick(employment, "% Change vs 5yrs Ago"),
            "Moody Current Population": pick(population, "Current Population"),
            "Moody Population % Change vs 3yrs Ago": pick(population, "% Change vs 3yrs Ago"),
            "Moody Population % Change vs 5yrs Ago": pick(population, "% Change vs 5yrs Ago"),
            "Moody Current Avg Household Income": pick(income, "Current Avg Household Income"),
            "Moody Avg Household Income % Change vs 3yrs Ago": pick(income, "% Change vs 3yrs Ago"),
            "Moody Avg Household Income % Change vs 5yrs Ago": pick(income, "% Change vs 5yrs Ago"),
            "Census T12 SFR Permits": pick(census_record, "T12 SFR Permits"),
            "Census T12 Multifamily Permits": pick(census_record, "T12 Multifamily Permits"),
            "Census T12 Total Permits": pick(census_record, "T12 Total Permits"),
            "Census T12 SFR Permits / Population": pick(census_record, "T12 SFR Permits / Population"),
            "Census T12 Multifamily Permits / Population": pick(census_record, "T12 Multifamily Permits / Population"),
            "Census T12 Total Permits / Population": pick(census_record, "T12 Total Permits / Population"),
        }
        if any(row.get(column) in (None, "", NA) for column in SUMMARY_COLUMNS):
            continue
        rows.append(row)
    rows.sort(key=lambda row: str(row["MSA"]).lower())
    return rows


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


def xml_bytes(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def value_to_cell_xml(ref: str, value: Any, style: str | None = None) -> str:
    style_attr = f' s="{style}"' if style else ""
    if value in (None, "", NA):
        return inline_cell_xml(ref, NA, style)
    if isinstance(value, (datetime, date)):
        return f'<c r="{ref}"{style_attr}><v>{to_excel(value):.10f}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{style_attr}><v>{float(value):.15g}</v></c>'
    return inline_cell_xml(ref, str(value), style)


def inline_cell_xml(ref: str, value: str, style: str | None = None) -> str:
    style_attr = f' s="{style}"' if style else ""
    safe = html.escape(value, quote=False)
    preserve = ' xml:space="preserve"' if safe != safe.strip() else ""
    return f'<c r="{ref}" t="inlineStr"{style_attr}><is><t{preserve}>{safe}</t></is></c>'


def summary_worksheet_xml(rows: list[dict[str, Any]], styles: dict[str, str | None]) -> str:
    widths = []
    for column in SUMMARY_COLUMNS:
        values = [str(row.get(column, "")) for row in rows[:40]]
        widths.append(min(max([len(column), *[len(value) for value in values]] + [10]) + 2, 36))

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
    xml.append(build_summary_row_xml(1, dict(zip(SUMMARY_COLUMNS, SUMMARY_COLUMNS)), styles, header=True))
    for row_idx, row in enumerate(rows, start=2):
        xml.append(build_summary_row_xml(row_idx, row, styles, header=False))
    xml.append("</sheetData>")
    max_row = len(rows) + 1
    max_col = get_column_letter(len(SUMMARY_COLUMNS))
    xml.append(f'<autoFilter ref="A1:{max_col}{max_row}"/>')
    xml.extend(conditional_formatting_xml(max_row))
    xml.append('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>')
    xml.append("</worksheet>")
    return "".join(xml)


def build_summary_row_xml(row_idx: int, row: dict[str, Any], styles: dict[str, str | None], header: bool) -> str:
    cells = []
    for col_idx, column in enumerate(SUMMARY_COLUMNS, start=1):
        ref = f"{get_column_letter(col_idx)}{row_idx}"
        if header:
            style = styles["header"]
            cells.append(inline_cell_xml(ref, column, style))
            continue
        if column in CURRENCY_COLUMNS:
            style = styles["currency"]
        elif column in COUNT_COLUMNS:
            style = styles["count"]
        elif column in PERCENT_COLUMNS:
            style = styles["percent"]
        elif column in DATE_COLUMNS:
            style = styles["date"]
        else:
            style = None
        cells.append(value_to_cell_xml(ref, row.get(column, NA), style))
    return f'<row r="{row_idx}">{"".join(cells)}</row>'


def conditional_formatting_xml(max_row: int) -> list[str]:
    xml: list[str] = []
    priority = 1
    for idx, column in enumerate(SUMMARY_COLUMNS, start=1):
        if column not in CONDITIONAL_PERCENT_COLUMNS:
            continue
        letter = get_column_letter(idx)
        xml.append(
            f'<conditionalFormatting sqref="{letter}2:{letter}{max_row}">'
            f'<cfRule type="colorScale" priority="{priority}"><colorScale>'
            '<cfvo type="min"/><cfvo type="num" val="0"/><cfvo type="max"/>'
            '<color rgb="FFF4CCCC"/><color rgb="FFFFFFFF"/><color rgb="FFD9EAD3"/>'
            '</colorScale></cfRule></conditionalFormatting>'
        )
        priority += 1
    return xml


def remove_existing_summary(
    workbook_root: ET.Element,
    rels_root: ET.Element,
    content_types_root: ET.Element,
    files: dict[str, bytes],
    infos: dict[str, Any],
    sheet_names: list[str],
) -> tuple[list[str], dict[str, bytes], dict[str, Any]]:
    if SUMMARY_SHEET_NAME not in sheet_names:
        return sheet_names, files, infos

    sheets_node = workbook_root.find(f".//{{{MAIN_NS}}}sheets")
    summary_rel_id = None
    for sheet in list(sheets_node):  # type: ignore[arg-type]
        if sheet.attrib.get("name") == SUMMARY_SHEET_NAME:
            summary_rel_id = sheet.attrib.get(f"{{{REL_NS}}}id")
            sheets_node.remove(sheet)  # type: ignore[union-attr]
            break

    target_path = None
    for rel in list(rels_root):
        if rel.attrib.get("Id") == summary_rel_id:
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

    return [name for name in sheet_names if name != SUMMARY_SHEET_NAME], files, infos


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

    backup_path = workbook_path.with_name(f"{workbook_path.stem}.pre_summary_backup{workbook_path.suffix}")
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


def add_summary_sheet(workbook_path: Path, rows: list[dict[str, Any]]) -> dict[str, Any]:
    ET.register_namespace("", MAIN_NS)
    ET.register_namespace("r", REL_NS)
    ET.register_namespace("vt", VT_NS)

    with ZipFile(workbook_path, "r") as zin:
        files = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        infos = {item.filename: item for item in zin.infolist()}

    workbook_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    content_types_root = ET.fromstring(files["[Content_Types].xml"])
    original_sheet_names = parse_sheet_names(files["xl/workbook.xml"])

    existing_sheet_names, files, infos = remove_existing_summary(
        workbook_root, rels_root, content_types_root, files, infos, original_sheet_names
    )
    existing_sheet_hashes = {
        name: content
        for name, content in files.items()
        if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name)
    }

    styles = {
        "header": style_id(files, "SFR Home Prices", "A1"),
        "currency": style_id(files, "SFR Home Prices", "D2"),
        "percent": style_id(files, "SFR Home Prices", "J2"),
        "count": style_id(files, "For-Sale Inventory", "D2"),
        "date": style_id(files, "SFR Home Prices", "R2"),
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
    new_sheet = ET.Element(
        f"{{{MAIN_NS}}}sheet",
        {"name": SUMMARY_SHEET_NAME, "sheetId": str(next_sheet_id), f"{{{REL_NS}}}id": next_rel_id},
    )
    sheets_node.insert(0, new_sheet)  # type: ignore[union-attr]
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
    final_sheet_names = [SUMMARY_SHEET_NAME] + existing_sheet_names
    files["xl/workbook.xml"] = xml_bytes(workbook_root)
    files["xl/_rels/workbook.xml.rels"] = xml_bytes(rels_root)
    files["[Content_Types].xml"] = xml_bytes(content_types_root)
    files[new_sheet_path] = summary_worksheet_xml(rows, styles).encode("utf-8")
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
        "existing_sheet_names": existing_sheet_names,
        "final_sheet_names": final_sheet_names,
        "changed_existing_sheets": changed_existing_sheets,
        "new_sheet_path": new_sheet_path,
    }


def validate(workbook_path: Path, expected_sheet_names: list[str]) -> None:
    wb = load_workbook(workbook_path, read_only=False, data_only=True)
    if wb.sheetnames != expected_sheet_names:
        raise RuntimeError("Existing sheet order changed or Summary was not inserted first.")
    ws = wb[SUMMARY_SHEET_NAME]
    headers = [cell.value for cell in ws[1]]
    if headers != SUMMARY_COLUMNS:
        raise RuntimeError(f"Summary headers do not match requirements: {headers}")
    data_rows = list(ws.iter_rows(min_row=2, values_only=True))
    if not data_rows:
        raise RuntimeError("Summary has no data rows.")
    na_rows = [
        index
        for index, row in enumerate(data_rows, start=2)
        if any(value in (None, "", NA) for value in row)
    ]
    if na_rows:
        raise RuntimeError(f"Summary still has rows with N/A/blank values: {na_rows[:10]}.")
    if ws.freeze_panes != "A2":
        raise RuntimeError("Summary freeze panes are not set to A2.")
    if ws.auto_filter.ref != f"A1:{get_column_letter(len(SUMMARY_COLUMNS))}{ws.max_row}":
        raise RuntimeError(f"Summary filter range is {ws.auto_filter.ref}.")
    for column_name in ["SFR Home Prices % Change vs 12mo Ago", "Census T12 Total Permits / Population"]:
        col_idx = headers.index(column_name) + 1
        if ws.cell(2, col_idx).number_format not in {"0.0%", "0.00%", "0%"}:
            raise RuntimeError(f"{column_name} is not percent formatted.")
    for column_name in ["SFR Home Prices Value Now", "Moody Current Avg Household Income"]:
        col_idx = headers.index(column_name) + 1
        if "$" not in ws.cell(2, col_idx).number_format:
            raise RuntimeError(f"{column_name} is not currency formatted.")
    date_idx = headers.index("SFR Home Prices Drawdown Start Date") + 1
    if "y" not in ws.cell(2, date_idx).number_format.lower():
        raise RuntimeError("Drawdown start date is not date formatted.")
    if "Census T12 Total Permits / Population" not in headers:
        raise RuntimeError("Census T12 Total Permits / Population is missing.")


def main() -> None:
    workbook_path = Path(__file__).resolve().parent / WORKBOOK_NAME
    rows = build_summary_rows(workbook_path)
    result = add_summary_sheet(workbook_path, rows)
    if result["changed_existing_sheets"]:
        raise RuntimeError(f"Existing worksheet XML changed: {result['changed_existing_sheets']}")
    validate(workbook_path, result["final_sheet_names"])
    print(f"Added {SUMMARY_SHEET_NAME}: rows={len(rows)}, columns={len(SUMMARY_COLUMNS)}")
    print("Existing worksheet XML files were preserved byte-for-byte. Summary was inserted as the first sheet.")


if __name__ == "__main__":
    main()
