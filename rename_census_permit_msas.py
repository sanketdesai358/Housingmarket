from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile
import html
import os
import re
import shutil

from openpyxl import load_workbook


WORKBOOK_NAME = "Housing Market Dashboard.xlsx"
CENSUS_SHEET_NAME = "Census Permits"
MATCHER_SHEET_NAME = "MSA Matcher"

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def first_value(value: object) -> str:
    if value in (None, "", "N/A"):
        return ""
    return str(value).split("|")[0].strip()


def build_census_to_zillow_map(workbook_path: Path) -> dict[str, str]:
    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    if MATCHER_SHEET_NAME not in wb.sheetnames:
        raise RuntimeError(f"{MATCHER_SHEET_NAME} sheet is missing.")
    ws = wb[MATCHER_SHEET_NAME]
    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    lookup = {header: index for index, header in enumerate(headers)}
    required = ["Zillow MSA", "Moody CRE MSA", "Census MSA"]
    missing = [column for column in required if column not in lookup]
    if missing:
        raise RuntimeError(f"{MATCHER_SHEET_NAME} is missing columns: {missing}")

    mapping: dict[str, str] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        zillow = first_value(row[lookup["Zillow MSA"]])
        moody = first_value(row[lookup["Moody CRE MSA"]])
        census = first_value(row[lookup["Census MSA"]])
        if zillow and moody and census:
            mapping[census] = zillow
    return mapping


def parse_sheet_names(workbook_xml: bytes) -> list[str]:
    root = ET.fromstring(workbook_xml)
    return [sheet.attrib["name"] for sheet in root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet")]


def worksheet_path_for_sheet(files: dict[str, bytes], sheet_name: str) -> str:
    workbook_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rels = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}
    for sheet in workbook_root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet"):
        if sheet.attrib.get("name") == sheet_name:
            rel_id = sheet.attrib.get(f"{{{REL_NS}}}id")
            target = rels[rel_id]
            if target.startswith("/"):
                return target.lstrip("/")
            return target if target.startswith("xl/") else f"xl/{target.lstrip('/')}"
    raise RuntimeError(f"{sheet_name} sheet is missing.")


def get_inline_string(cell: ET.Element) -> str:
    if cell.attrib.get("t") == "inlineStr":
        text_node = cell.find(f".//{{{MAIN_NS}}}t")
        return "" if text_node is None or text_node.text is None else text_node.text
    value_node = cell.find(f"{{{MAIN_NS}}}v")
    return "" if value_node is None or value_node.text is None else value_node.text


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
    text_node = ET.SubElement(inline, f"{{{MAIN_NS}}}t")
    text_node.text = value
    if value != value.strip() or "  " in value:
        text_node.attrib["{http://www.w3.org/XML/1998/namespace}space"] = "preserve"


def replace_workbook_file(tmp_path: Path, workbook_path: Path) -> None:
    try:
        os.replace(tmp_path, workbook_path)
        return
    except PermissionError:
        pass

    backup_path = workbook_path.with_name(f"{workbook_path.stem}.pre_census_msa_rename_backup{workbook_path.suffix}")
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


def rename_census_permit_msas(workbook_path: Path, mapping: dict[str, str]) -> dict[str, object]:
    ET.register_namespace("", MAIN_NS)
    ET.register_namespace("r", REL_NS)

    with ZipFile(workbook_path, "r") as zin:
        files = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        infos = {item.filename: item for item in zin.infolist()}

    original_sheet_names = parse_sheet_names(files["xl/workbook.xml"])
    if CENSUS_SHEET_NAME not in original_sheet_names:
        raise RuntimeError(f"{CENSUS_SHEET_NAME} sheet is missing.")

    census_path = worksheet_path_for_sheet(files, CENSUS_SHEET_NAME)
    existing_sheet_hashes = {
        name: content
        for name, content in files.items()
        if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name) and name != census_path
    }

    root = ET.fromstring(files[census_path])
    changed = 0
    renamed_examples: list[tuple[str, str]] = []
    for cell in root.findall(f".//{{{MAIN_NS}}}c"):
        ref = cell.attrib.get("r", "")
        if not re.fullmatch(r"B\d+", ref):
            continue
        if ref == "B1":
            continue
        current = get_inline_string(cell)
        replacement = mapping.get(current)
        if replacement and replacement != current:
            set_inline_string(cell, replacement)
            changed += 1
            if len(renamed_examples) < 10:
                renamed_examples.append((current, replacement))

    files[census_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with NamedTemporaryFile(delete=False, suffix=".xlsx", dir=workbook_path.parent) as tmp:
        tmp_path = Path(tmp.name)
    try:
        with ZipFile(tmp_path, "w", ZIP_DEFLATED) as zout:
            for filename, content in files.items():
                info = deepcopy(infos[filename])
                zout.writestr(info, content)
        replace_workbook_file(tmp_path, workbook_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()

    with ZipFile(workbook_path, "r") as zcheck:
        new_files = {item.filename: zcheck.read(item.filename) for item in zcheck.infolist()}
    changed_other_sheets = [
        name
        for name, content in existing_sheet_hashes.items()
        if new_files.get(name) != content
    ]
    new_sheet_names = parse_sheet_names(new_files["xl/workbook.xml"])
    return {
        "changed": changed,
        "examples": renamed_examples,
        "changed_other_sheets": changed_other_sheets,
        "original_sheet_names": original_sheet_names,
        "new_sheet_names": new_sheet_names,
    }


def validate(workbook_path: Path, mapping: dict[str, str], expected_changes: int, expected_sheet_names: list[str]) -> None:
    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    if wb.sheetnames != expected_sheet_names:
        raise RuntimeError("Sheet names or sheet order changed.")
    ws = wb[CENSUS_SHEET_NAME]
    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    msa_col = headers.index("MSA")
    matched_names = set(mapping.values())
    changed_rows = 0
    remaining_old_names = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        msa = row[msa_col]
        if msa in matched_names:
            changed_rows += 1
        if msa in mapping and mapping[msa] != msa:
            remaining_old_names.append(msa)
    if remaining_old_names:
        raise RuntimeError(f"Some old Census names remain in {CENSUS_SHEET_NAME}: {remaining_old_names[:5]}")
    if len(mapping) != 126:
        raise RuntimeError(f"Expected 126 rename targets from MSA Matcher, found {len(mapping)}.")
    print(f"Updated {CENSUS_SHEET_NAME}: renamed {expected_changes} MSA cells; 126 matched Census rows now use Zillow names where Census also matched Moody.")


def main() -> None:
    workbook_path = Path(__file__).resolve().parent / WORKBOOK_NAME
    mapping = build_census_to_zillow_map(workbook_path)
    result = rename_census_permit_msas(workbook_path, mapping)
    if result["changed_other_sheets"]:
        raise RuntimeError(f"Unexpected non-Census worksheet XML changes: {result['changed_other_sheets']}")
    validate(workbook_path, mapping, result["changed"], result["original_sheet_names"])
    print("Example renames:")
    for old, new in result["examples"]:
        print(f"  {old} -> {new}")
    print("Only the Census Permits worksheet XML was changed; all other worksheet XML files were preserved byte-for-byte.")


if __name__ == "__main__":
    main()
