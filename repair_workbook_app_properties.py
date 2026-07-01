from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile
import os
import shutil


WORKBOOK_NAME = "Housing Market Dashboard.xlsx"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
EXT_PROPS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"


def sheet_names(files: dict[str, bytes]) -> list[str]:
    workbook = ET.fromstring(files["xl/workbook.xml"])
    return [sheet.attrib["name"] for sheet in workbook.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet")]


def repaired_app_xml(app_xml: bytes, names: list[str]) -> bytes:
    ET.register_namespace("vt", VT_NS)
    root = ET.fromstring(app_xml)
    heading_pairs = root.find(f"{{{EXT_PROPS_NS}}}HeadingPairs/{{{VT_NS}}}vector")
    if heading_pairs is not None and len(heading_pairs) >= 2:
        heading_pairs[1].text = None
        count_node = heading_pairs[1].find(f"{{{VT_NS}}}i4")
        if count_node is None:
            count_node = ET.SubElement(heading_pairs[1], f"{{{VT_NS}}}i4")
        count_node.text = str(len(names))

    titles = root.find(f"{{{EXT_PROPS_NS}}}TitlesOfParts/{{{VT_NS}}}vector")
    if titles is not None:
        titles.attrib["size"] = str(len(names))
        for child in list(titles):
            titles.remove(child)
        for name in names:
            item = ET.SubElement(titles, f"{{{VT_NS}}}lpstr")
            item.text = name
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def replace_file(tmp_path: Path, workbook_path: Path) -> None:
    try:
        os.replace(tmp_path, workbook_path)
        return
    except PermissionError:
        pass
    backup_path = workbook_path.with_name(f"{workbook_path.stem}.pre_app_repair_backup{workbook_path.suffix}")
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


def main() -> None:
    workbook_path = Path(__file__).resolve().parent / WORKBOOK_NAME
    with ZipFile(workbook_path, "r") as zin:
        files = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        infos = {item.filename: item for item in zin.infolist()}
    names = sheet_names(files)
    files["docProps/app.xml"] = repaired_app_xml(files["docProps/app.xml"], names)
    with NamedTemporaryFile(delete=False, suffix=".xlsx", dir=workbook_path.parent) as tmp:
        tmp_path = Path(tmp.name)
    try:
        with ZipFile(tmp_path, "w", ZIP_DEFLATED) as zout:
            for filename, content in files.items():
                zout.writestr(deepcopy(infos[filename]), content)
        replace_file(tmp_path, workbook_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()
    print(f"Repaired docProps/app.xml worksheet count for {len(names)} sheets.")


if __name__ == "__main__":
    main()
