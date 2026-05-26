from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile
import os
import re
import shutil

from openpyxl import load_workbook


WORKBOOK_NAME = "Housing Market Dashboard.xlsx"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

REPLACEMENTS = [
    ("240mo", "20 yrs"),
    ("240M", "20 yrs"),
    ("20Y", "20 yrs"),
    ("120mo", "10yrs"),
    ("120M", "10yrs"),
    ("10Y", "10yrs"),
    ("60mo", "5yrs"),
    ("60M", "5yrs"),
    ("5Y", "5yrs"),
    ("36mo", "3yrs"),
    ("36M", "3yrs"),
    ("3Y", "3yrs"),
]


def replacement_text(value: str) -> str:
    updated = value
    for old, new in REPLACEMENTS:
        updated = updated.replace(old, new)
    return updated


def get_sheet_names(workbook_xml: bytes) -> list[str]:
    root = ET.fromstring(workbook_xml)
    return [sheet.attrib["name"] for sheet in root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet")]


def workbook_relationships(files: dict[str, bytes]) -> dict[str, str]:
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    return {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}


def worksheet_paths(files: dict[str, bytes]) -> dict[str, str]:
    workbook_root = ET.fromstring(files["xl/workbook.xml"])
    rels = workbook_relationships(files)
    paths: dict[str, str] = {}
    for sheet in workbook_root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet"):
        target = rels[sheet.attrib[f"{{{REL_NS}}}id"]]
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            path = target if target.startswith("xl/") else f"xl/{target.lstrip('/')}"
        paths[sheet.attrib["name"]] = path
    return paths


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


def replace_workbook_file(tmp_path: Path, workbook_path: Path) -> None:
    try:
        os.replace(tmp_path, workbook_path)
        return
    except PermissionError:
        pass

    backup_path = workbook_path.with_name(f"{workbook_path.stem}.pre_header_labels_backup{workbook_path.suffix}")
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


def update_header_labels(workbook_path: Path) -> dict[str, object]:
    ET.register_namespace("", MAIN_NS)
    ET.register_namespace("r", REL_NS)
    with ZipFile(workbook_path, "r") as zin:
        files = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        infos = {item.filename: item for item in zin.infolist()}

    sheet_names = get_sheet_names(files["xl/workbook.xml"])
    paths = worksheet_paths(files)
    changed_sheets: list[str] = []
    changed_headers: list[tuple[str, str, str]] = []

    for sheet_name, path in paths.items():
        root = ET.fromstring(files[path])
        changed = False
        for cell in root.findall(f".//{{{MAIN_NS}}}sheetData/{{{MAIN_NS}}}row[@r='1']/{{{MAIN_NS}}}c"):
            old_value = get_cell_text(cell)
            new_value = replacement_text(old_value)
            if new_value != old_value:
                set_inline_string(cell, new_value)
                changed = True
                changed_headers.append((sheet_name, old_value, new_value))
        if changed:
            changed_sheets.append(sheet_name)
            files[path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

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

    return {
        "sheet_names": sheet_names,
        "changed_sheets": changed_sheets,
        "changed_headers": changed_headers,
    }


def validate(workbook_path: Path, expected_sheet_names: list[str]) -> None:
    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    if wb.sheetnames != expected_sheet_names:
        raise RuntimeError("Sheet names or order changed.")
    old_tokens = ["36mo", "60mo", "120mo", "240mo", "36M", "60M", "120M", "240M", "3Y", "5Y", "10Y", "20Y"]
    leftovers: list[tuple[str, str]] = []
    for ws in wb.worksheets:
        headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        for header in headers:
            if header and any(token in str(header) for token in old_tokens):
                leftovers.append((ws.title, str(header)))
    if leftovers:
        raise RuntimeError(f"Old lookback labels remain: {leftovers[:10]}")


def main() -> None:
    workbook_path = Path(__file__).resolve().parent / WORKBOOK_NAME
    result = update_header_labels(workbook_path)
    validate(workbook_path, result["sheet_names"])
    print(f"Updated lookback headers on {len(result['changed_sheets'])} sheets.")
    for sheet_name in result["changed_sheets"]:
        print(f"  {sheet_name}")
    print(f"Header cells changed: {len(result['changed_headers'])}")


if __name__ == "__main__":
    main()
