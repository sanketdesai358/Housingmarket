from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile
import os
import shutil

from openpyxl import load_workbook


WORKBOOK_NAME = "Housing Market Dashboard.xlsx"
OLD_SHEET_NAME = "20% Monthly Payments"
NEW_SHEET_NAME = "Monthly Housing Pmt (20% Down)"

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
EXT_PROPS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"


def parse_sheet_names(workbook_xml: bytes) -> list[str]:
    root = ET.fromstring(workbook_xml)
    return [sheet.attrib["name"] for sheet in root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet")]


def replace_workbook_file(tmp_path: Path, workbook_path: Path) -> None:
    try:
        os.replace(tmp_path, workbook_path)
        return
    except PermissionError:
        pass

    backup_path = workbook_path.with_name(f"{workbook_path.stem}.pre_monthly_payment_rename_backup{workbook_path.suffix}")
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


def update_app_properties(app_xml: bytes) -> bytes:
    root = ET.fromstring(app_xml)
    titles = root.find(f"{{{EXT_PROPS_NS}}}TitlesOfParts/{{{VT_NS}}}vector")
    if titles is not None:
        for item in titles:
            if item.text == OLD_SHEET_NAME:
                item.text = NEW_SHEET_NAME
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def rename_tab(workbook_path: Path) -> None:
    ET.register_namespace("", MAIN_NS)
    ET.register_namespace("vt", VT_NS)
    with ZipFile(workbook_path, "r") as zin:
        files = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        infos = {item.filename: item for item in zin.infolist()}

    original_sheet_names = parse_sheet_names(files["xl/workbook.xml"])
    if OLD_SHEET_NAME not in original_sheet_names:
        if NEW_SHEET_NAME in original_sheet_names:
            print(f"{NEW_SHEET_NAME} already exists; no rename needed.")
            return
        raise RuntimeError(f"{OLD_SHEET_NAME} sheet is missing.")
    if NEW_SHEET_NAME in original_sheet_names:
        raise RuntimeError(f"{NEW_SHEET_NAME} already exists.")

    root = ET.fromstring(files["xl/workbook.xml"])
    for sheet in root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet"):
        if sheet.attrib.get("name") == OLD_SHEET_NAME:
            sheet.attrib["name"] = NEW_SHEET_NAME
            break
    files["xl/workbook.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    if "docProps/app.xml" in files:
        files["docProps/app.xml"] = update_app_properties(files["docProps/app.xml"])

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

    wb = load_workbook(workbook_path, read_only=True)
    expected = [NEW_SHEET_NAME if name == OLD_SHEET_NAME else name for name in original_sheet_names]
    if wb.sheetnames != expected:
        raise RuntimeError("Sheet order changed unexpectedly.")
    print(f"Renamed {OLD_SHEET_NAME} to {NEW_SHEET_NAME}.")


def main() -> None:
    workbook_path = Path(__file__).resolve().parent / WORKBOOK_NAME
    rename_tab(workbook_path)


if __name__ == "__main__":
    main()
