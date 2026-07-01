from __future__ import annotations

from collections import defaultdict
from copy import deepcopy
from difflib import SequenceMatcher
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Iterable
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile
import html
import os
import re
import shutil

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


WORKBOOK_NAME = "Housing Market Dashboard.xlsx"
MATCHER_SHEET_NAME = "MSA Matcher"
MATCHER_COLUMNS = [
    "Standardized MSA",
    "Zillow MSA",
    "Moody CRE MSA",
    "Census MSA",
    "Census CBSA",
    "Redfin MSA",
    "Match Confidence",
    "Match Method",
    "Manual Review Needed",
    "Notes",
]

ZILLOW_SHEETS = [
    "SFR Home Prices",
    "SFR Rents",
    "MFR Rents",
    "20% Monthly Payments",
    "For-Sale Inventory",
    "New Homeowner Income Needed",
    "New Renter Income Needed",
    "New Renter Affordability",
    "New Homeowner Affordability",
]
MOODY_SHEETS = [
    "Moody Employment",
    "Moody Households",
    "Moody Population",
    "Moody Avg Household Income",
]
REDFIN_SHEETS = [
    "Redfin Homes Sold",
    "Redfin Buyer Seller Ratio",
    "Redfin Investor Purchases",
    "Redfin Investor Share Purchases",
    "Redfin Conv Conforming",
]
CENSUS_SHEET = "Census Permits"

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
EXT_PROPS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"


def normalize_msa_name(name: object) -> str:
    text = "" if name is None else str(name)
    text = text.lower().strip()
    text = re.sub(r"^\.+", "", text)
    text = re.sub(r"\bmetro\s+area\b", "", text)
    text = re.sub(r"\bmetropolitan\s+statistical\s+area\b", "", text)
    text = re.sub(r"\bmsa\b", "", text)
    text = re.sub(r"\s*-\s*", " ", text)
    text = re.sub(r"[,.;:/()]+", " ", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def clean_standardized_name(name: object) -> str:
    text = "" if name is None else str(name).strip()
    text = re.sub(r"^\.+", "", text).strip()
    text = re.sub(r"\s+metro\s+area$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+metropolitan\s+statistical\s+area$", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text)
    return text


def token_sort_ratio(left: str, right: str) -> float:
    left_sorted = " ".join(sorted(left.split()))
    right_sorted = " ".join(sorted(right.split()))
    return 100 * SequenceMatcher(None, left_sorted, right_sorted).ratio()


def split_place_and_state_tokens(norm_name: str) -> tuple[list[str], list[str]]:
    tokens = norm_name.split()
    split_at = len(tokens)
    while split_at > 0 and len(tokens[split_at - 1]) == 2 and tokens[split_at - 1].isalpha():
        split_at -= 1
    return tokens[:split_at], tokens[split_at:]


def contiguous_token_position(haystack: list[str], needle: list[str]) -> int | None:
    if not needle or len(needle) > len(haystack):
        return None
    for index in range(0, len(haystack) - len(needle) + 1):
        if haystack[index:index + len(needle)] == needle:
            return index
    return None


def city_state_containment_score(left: str, right: str) -> tuple[float, str | None]:
    left_place, left_states = split_place_and_state_tokens(left)
    right_place, right_states = split_place_and_state_tokens(right)
    if not left_place or not right_place or not left_states or not right_states:
        return 0, None
    if set(left_states).isdisjoint(right_states):
        return 0, None

    shorter, longer = (left_place, right_place) if len(left_place) <= len(right_place) else (right_place, left_place)
    position = contiguous_token_position(longer, shorter)
    if position is None:
        return 0, None
    if position == 0:
        return 93, "Primary city/state overlap"
    return 84, "Secondary city/state overlap"


def msa_match_score(left: str, right: str) -> tuple[float, str]:
    containment_score, containment_reason = city_state_containment_score(left, right)
    sort_score = token_sort_ratio(left, right)
    if containment_score > sort_score:
        return containment_score, containment_reason or "City/state overlap"
    return sort_score, "Token-sort fuzzy match"


def unique_join(values: Iterable[object]) -> str:
    clean_values = sorted({str(value).strip() for value in values if value not in (None, "", "N/A") and str(value).strip()})
    return " | ".join(clean_values)


def get_header_map(ws) -> dict[str, int]:
    rows = ws.iter_rows(min_row=1, max_row=1, values_only=True)
    try:
        headers = next(rows)
    except StopIteration:
        return {}
    return {str(value): index + 1 for index, value in enumerate(headers) if value is not None}


def collect_source_names(workbook_path: Path) -> list[dict[str, str]]:
    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    entries: list[dict[str, str]] = []

    def append_from_sheet(sheet_name: str, source: str, column_name: str) -> None:
        if sheet_name not in wb.sheetnames:
            return
        ws = wb[sheet_name]
        headers = get_header_map(ws)
        column = headers.get(column_name)
        if column is None:
            return
        for row in ws.iter_rows(min_row=2, values_only=True):
            value = row[column - 1]
            if value in (None, "", "N/A") or str(value).startswith("*"):
                continue
            entries.append({"source": source, "name": str(value).strip(), "cbsa": ""})

    for sheet_name in ZILLOW_SHEETS:
        column_name = "RegionName" if sheet_name not in {"New Renter Affordability", "New Homeowner Affordability"} else "MSA"
        append_from_sheet(sheet_name, "Zillow", column_name)

    for sheet_name in MOODY_SHEETS:
        append_from_sheet(sheet_name, "Moody CRE", "MSA")

    for sheet_name in REDFIN_SHEETS:
        append_from_sheet(sheet_name, "Redfin", "MSA")

    if CENSUS_SHEET in wb.sheetnames:
        ws = wb[CENSUS_SHEET]
        headers = get_header_map(ws)
        msa_column = headers.get("MSA")
        cbsa_column = headers.get("CBSA")
        if msa_column is not None:
            for row in ws.iter_rows(min_row=2, values_only=True):
                value = row[msa_column - 1]
                if value in (None, "", "N/A"):
                    continue
                cbsa = "" if cbsa_column is None or row[cbsa_column - 1] is None else str(row[cbsa_column - 1]).strip()
                entries.append({"source": "Census", "name": str(value).strip(), "cbsa": cbsa})

    deduped: dict[tuple[str, str, str], dict[str, str]] = {}
    for entry in entries:
        key = (entry["source"], entry["name"], entry.get("cbsa", ""))
        deduped[key] = entry
    return list(deduped.values())


def make_group(entry: dict[str, str], method: str = "Unmatched", confidence: str = "Unmatched") -> dict[str, object]:
    return {
        "sources": defaultdict(set, {entry["source"]: {entry["name"]}}),
        "cbsas": {entry["cbsa"]} if entry.get("cbsa") else set(),
        "norms": {normalize_msa_name(entry["name"])},
        "method": method,
        "confidence": confidence,
        "manual": confidence in {"Low", "Unmatched"},
        "notes": set(),
    }


def merge_entry_into_group(
    group: dict[str, object],
    entry: dict[str, str],
    method: str,
    confidence: str,
    note: str | None = None,
) -> None:
    group["sources"][entry["source"]].add(entry["name"])  # type: ignore[index]
    if entry.get("cbsa"):
        group["cbsas"].add(entry["cbsa"])  # type: ignore[index]
    group["norms"].add(normalize_msa_name(entry["name"]))  # type: ignore[index]
    method_priority = {"Unmatched": 0, "Manual Needed": 1, "Fuzzy": 2, "CBSA": 3, "Normalized Exact": 4, "Exact": 5}
    confidence_priority = {"Unmatched": 0, "Low": 1, "Medium": 2, "High": 3}

    if method == "Fuzzy":
        if str(group["method"]) != "Fuzzy":
            group["method"] = "Fuzzy"
            group["confidence"] = confidence
        elif confidence_priority[confidence] < confidence_priority[str(group["confidence"])]:
            group["confidence"] = confidence
    elif str(group["method"]) != "Fuzzy" and method_priority[method] > method_priority[str(group["method"])]:
        group["method"] = method
    if str(group["method"]) != "Fuzzy" and confidence_priority[confidence] > confidence_priority[str(group["confidence"])]:
        group["confidence"] = confidence
    if confidence in {"Low", "Medium"} or method == "Manual Needed":
        group["manual"] = True
    if note:
        group["notes"].add(note)  # type: ignore[index]


def best_group_match(entry: dict[str, str], groups: list[dict[str, object]]) -> tuple[dict[str, object] | None, float, bool, str]:
    norm = normalize_msa_name(entry["name"])
    scored: list[tuple[float, dict[str, object], str]] = []
    for group in groups:
        if entry["source"] in group["sources"]:  # type: ignore[operator]
            continue
        best_score = 0.0
        best_reason = "Token-sort fuzzy match"
        for group_norm in group["norms"]:  # type: ignore[assignment]
            score, reason = msa_match_score(norm, group_norm)
            if score > best_score:
                best_score = score
                best_reason = reason
        scored.append((best_score, group, best_reason))
    if not scored:
        return None, 0, False, ""
    scored.sort(key=lambda item: item[0], reverse=True)
    best_score, best_group, best_reason = scored[0]
    ambiguous = len(scored) > 1 and (best_score - scored[1][0]) < 3
    return best_group, best_score, ambiguous, best_reason


def build_msa_matcher_rows(workbook_path: Path) -> list[dict[str, object]]:
    entries = collect_source_names(workbook_path)
    raw_to_group: dict[str, dict[str, object]] = {}
    norm_to_group: dict[str, dict[str, object]] = {}
    cbsa_to_group: dict[str, dict[str, object]] = {}
    groups: list[dict[str, object]] = []
    deferred: list[dict[str, str]] = []

    source_priority = {"Census": 0, "Zillow": 1, "Redfin": 2, "Moody CRE": 3}
    entries.sort(key=lambda item: (source_priority.get(item["source"], 9), item["name"]))

    for entry in entries:
        norm = normalize_msa_name(entry["name"])
        raw_key = entry["name"].lower().strip()
        cbsa = entry.get("cbsa", "")
        if cbsa and cbsa in cbsa_to_group:
            merge_entry_into_group(cbsa_to_group[cbsa], entry, "CBSA", "High")
        elif raw_key in raw_to_group:
            merge_entry_into_group(raw_to_group[raw_key], entry, "Exact", "High")
        elif norm in norm_to_group:
            merge_entry_into_group(norm_to_group[norm], entry, "Normalized Exact", "High")
        else:
            group = make_group(entry)
            groups.append(group)
            deferred.append(entry)
            raw_to_group[raw_key] = group
            norm_to_group[norm] = group
            if cbsa:
                cbsa_to_group[cbsa] = group

    for entry in deferred:
        source = entry["source"]
        entry_group = next((group for group in groups if entry["name"] in group["sources"].get(source, set())), None)  # type: ignore[union-attr]
        if entry_group is None or len(entry_group["sources"]) > 1:  # type: ignore[arg-type]
            continue
        candidate, score, ambiguous, reason = best_group_match(entry, [group for group in groups if group is not entry_group])
        if candidate is None:
            continue
        if score >= 95 and not ambiguous:
            groups.remove(entry_group)
            merge_entry_into_group(candidate, entry, "Fuzzy", "High", f"{reason}; fuzzy score {score:.0f}.")
        elif score >= 88 and not ambiguous:
            groups.remove(entry_group)
            merge_entry_into_group(candidate, entry, "Fuzzy", "Medium", f"{reason}; fuzzy score {score:.0f}; review recommended.")
        elif score >= 78:
            entry_group["confidence"] = "Low"
            entry_group["method"] = "Manual Needed"
            entry_group["manual"] = True
            candidate_name = choose_standardized_name(candidate)
            note = f"Possible match: {candidate_name} ({reason}; fuzzy score {score:.0f}); {'ambiguous' if ambiguous else 'below automatic threshold'}."
            entry_group["notes"].add(note)  # type: ignore[index]

    rows = [group_to_row(group) for group in groups]
    confidence_rank = {"High": 0, "Medium": 1, "Low": 2, "Unmatched": 3}
    rows.sort(key=lambda row: (str(row["Standardized MSA"]).lower(), confidence_rank.get(str(row["Match Confidence"]), 9)))
    return rows


def choose_standardized_name(group: dict[str, object]) -> str:
    sources = group["sources"]  # type: ignore[assignment]
    for source in ["Census", "Zillow", "Redfin", "Moody CRE"]:
        values = sorted(sources.get(source, set()))  # type: ignore[union-attr]
        if values:
            return clean_standardized_name(values[0])
    return ""


def group_to_row(group: dict[str, object]) -> dict[str, object]:
    sources = group["sources"]  # type: ignore[assignment]
    source_count = sum(1 for values in sources.values() if values)  # type: ignore[union-attr]
    confidence = str(group["confidence"])
    method = str(group["method"])
    manual = confidence in {"Low", "Unmatched"} or method == "Manual Needed" or (method == "Fuzzy" and confidence == "Medium")
    notes = set(group["notes"])  # type: ignore[arg-type]
    if source_count == 1 and confidence == "Unmatched":
        only_source = next(source for source, values in sources.items() if values)  # type: ignore[union-attr]
        notes.add(f"Unmatched {only_source} source name.")
        manual = True

    return {
        "Standardized MSA": choose_standardized_name(group),
        "Zillow MSA": unique_join(sources.get("Zillow", set())),  # type: ignore[union-attr]
        "Moody CRE MSA": unique_join(sources.get("Moody CRE", set())),  # type: ignore[union-attr]
        "Census MSA": unique_join(sources.get("Census", set())),  # type: ignore[union-attr]
        "Census CBSA": unique_join(group["cbsas"]),  # type: ignore[arg-type]
        "Redfin MSA": unique_join(sources.get("Redfin", set())),  # type: ignore[union-attr]
        "Match Confidence": confidence,
        "Match Method": method,
        "Manual Review Needed": "TRUE" if manual else "FALSE",
        "Notes": unique_join(notes),
    }


def worksheet_xml(rows: list[dict[str, object]], header_style: str | None) -> str:
    total_rows = len(rows) + 1
    column_widths = [32, 32, 34, 34, 14, 34, 18, 20, 22, 58]
    xml: list[str] = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<worksheet xmlns="{MAIN_NS}" xmlns:r="{REL_NS}">',
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A1" sqref="A1"/></sheetView></sheetViews>',
        '<sheetFormatPr defaultRowHeight="15"/>',
        '<cols>',
    ]
    for index, width in enumerate(column_widths, start=1):
        xml.append(f'<col min="{index}" max="{index}" width="{width}" customWidth="1"/>')
    xml.append("</cols>")
    xml.append("<sheetData>")
    xml.append(build_row_xml(1, MATCHER_COLUMNS, header_style))
    for row_index, row in enumerate(rows, start=2):
        xml.append(build_row_xml(row_index, [row[column] for column in MATCHER_COLUMNS], None))
    xml.append("</sheetData>")
    xml.append(f'<autoFilter ref="A1:J{total_rows}"/>')
    xml.append('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>')
    xml.append("</worksheet>")
    return "".join(xml)


def build_row_xml(row_index: int, values: list[object], style_id: str | None) -> str:
    cells = []
    for column_index, value in enumerate(values, start=1):
        ref = f"{get_column_letter(column_index)}{row_index}"
        style_attr = f' s="{style_id}"' if style_id else ""
        safe_value = html.escape("" if value is None else str(value), quote=False)
        preserve = ' xml:space="preserve"' if safe_value != safe_value.strip() else ""
        cells.append(f'<c r="{ref}" t="inlineStr"{style_attr}><is><t{preserve}>{safe_value}</t></is></c>')
    return f'<row r="{row_index}">{"".join(cells)}</row>'


def parse_sheet_names(workbook_xml: bytes) -> list[str]:
    root = ET.fromstring(workbook_xml)
    namespace = {"main": MAIN_NS}
    return [sheet.attrib["name"] for sheet in root.findall(".//main:sheets/main:sheet", namespace)]


def append_matcher_sheet(workbook_path: Path, rows: list[dict[str, object]]) -> dict[str, object]:
    ET.register_namespace("", MAIN_NS)
    ET.register_namespace("r", REL_NS)
    ET.register_namespace("rel", PKG_REL_NS)
    ET.register_namespace("ct", CONTENT_TYPES_NS)
    ET.register_namespace("vt", VT_NS)

    with ZipFile(workbook_path, "r") as zin:
        original_files = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        original_infos = {item.filename: item for item in zin.infolist()}

    workbook_root = ET.fromstring(original_files["xl/workbook.xml"])
    rels_root = ET.fromstring(original_files["xl/_rels/workbook.xml.rels"])
    content_types_root = ET.fromstring(original_files["[Content_Types].xml"])
    original_sheet_names = parse_sheet_names(original_files["xl/workbook.xml"])
    workbook_root, rels_root, content_types_root, original_files, original_infos, existing_sheet_names = remove_existing_matcher_sheet(
        workbook_root,
        rels_root,
        content_types_root,
        original_files,
        original_infos,
        original_sheet_names,
    )

    existing_sheet_hashes = {
        name: original_files[name]
        for name in original_files
        if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name)
    }

    sheet_elements = workbook_root.findall(f".//{{{MAIN_NS}}}sheets/{{{MAIN_NS}}}sheet")
    next_sheet_id = max(int(sheet.attrib["sheetId"]) for sheet in sheet_elements) + 1
    existing_sheet_numbers = [
        int(match.group(1))
        for filename in original_files
        for match in [re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", filename)]
        if match
    ]
    next_sheet_number = max(existing_sheet_numbers) + 1
    new_sheet_path = f"xl/worksheets/sheet{next_sheet_number}.xml"
    new_sheet_target = f"worksheets/sheet{next_sheet_number}.xml"

    rel_ids = [rel.attrib["Id"] for rel in rels_root]
    rel_numbers = [int(match.group(1)) for rid in rel_ids for match in [re.fullmatch(r"rId(\d+)", rid)] if match]
    next_rel_id = f"rId{max(rel_numbers) + 1}"

    sheets_node = workbook_root.find(f".//{{{MAIN_NS}}}sheets")
    new_sheet = ET.Element(f"{{{MAIN_NS}}}sheet", {"name": MATCHER_SHEET_NAME, "sheetId": str(next_sheet_id), f"{{{REL_NS}}}id": next_rel_id})
    sheets_node.append(new_sheet)  # type: ignore[union-attr]

    rels_root.append(
        ET.Element(
            f"{{{PKG_REL_NS}}}Relationship",
            {
                "Id": next_rel_id,
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                "Target": new_sheet_target,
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

    header_style = read_header_style(original_files)
    original_files["xl/workbook.xml"] = xml_bytes(workbook_root)
    original_files["xl/_rels/workbook.xml.rels"] = xml_bytes(rels_root)
    original_files["[Content_Types].xml"] = xml_bytes(content_types_root)
    original_files[new_sheet_path] = worksheet_xml(rows, header_style).encode("utf-8")
    if "docProps/app.xml" in original_files:
        original_files["docProps/app.xml"] = update_app_properties(original_files["docProps/app.xml"], original_sheet_names + [MATCHER_SHEET_NAME])

    with NamedTemporaryFile(delete=False, suffix=".xlsx", dir=workbook_path.parent) as tmp:
        tmp_path = Path(tmp.name)
    try:
        with ZipFile(tmp_path, "w", ZIP_DEFLATED) as zout:
            for filename, content in original_files.items():
                info = deepcopy(original_infos[filename]) if filename in original_infos else None
                if info is not None:
                    zout.writestr(info, content)
                else:
                    zout.writestr(filename, content)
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
    new_sheet_names = parse_sheet_names(new_files["xl/workbook.xml"])
    return {
        "original_sheet_names": existing_sheet_names,
        "new_sheet_names": new_sheet_names,
        "changed_existing_sheets": changed_existing_sheets,
        "new_sheet_path": new_sheet_path,
    }


def remove_existing_matcher_sheet(
    workbook_root: ET.Element,
    rels_root: ET.Element,
    content_types_root: ET.Element,
    files: dict[str, bytes],
    infos: dict[str, object],
    sheet_names: list[str],
) -> tuple[ET.Element, ET.Element, ET.Element, dict[str, bytes], dict[str, object], list[str]]:
    if MATCHER_SHEET_NAME not in sheet_names:
        return workbook_root, rels_root, content_types_root, files, infos, sheet_names

    sheets_node = workbook_root.find(f".//{{{MAIN_NS}}}sheets")
    matcher_element = None
    matcher_rel_id = None
    for sheet in list(sheets_node):  # type: ignore[arg-type]
        if sheet.attrib.get("name") == MATCHER_SHEET_NAME:
            matcher_element = sheet
            matcher_rel_id = sheet.attrib.get(f"{{{REL_NS}}}id")
            break
    if matcher_element is not None:
        sheets_node.remove(matcher_element)  # type: ignore[union-attr]

    matcher_target = None
    for rel in list(rels_root):
        if rel.attrib.get("Id") == matcher_rel_id:
            matcher_target = rel.attrib.get("Target")
            rels_root.remove(rel)
            break
    if matcher_target:
        matcher_path = matcher_target if matcher_target.startswith("xl/") else f"xl/{matcher_target.lstrip('/')}"
        files.pop(matcher_path, None)
        infos.pop(matcher_path, None)
        for override in list(content_types_root):
            if override.attrib.get("PartName") == f"/{matcher_path}":
                content_types_root.remove(override)
                break

    return workbook_root, rels_root, content_types_root, files, infos, [name for name in sheet_names if name != MATCHER_SHEET_NAME]


def replace_workbook_file(tmp_path: Path, workbook_path: Path) -> None:
    try:
        os.replace(tmp_path, workbook_path)
        return
    except PermissionError:
        pass

    backup_path = workbook_path.with_name(f"{workbook_path.stem}.pre_msa_matcher_backup{workbook_path.suffix}")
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


def read_header_style(files: dict[str, bytes]) -> str | None:
    sheet_xml = files.get("xl/worksheets/sheet1.xml")
    if not sheet_xml:
        return None
    root = ET.fromstring(sheet_xml)
    cell = root.find(f".//{{{MAIN_NS}}}c[@r='A1']")
    if cell is None:
        return None
    return cell.attrib.get("s")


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


def validate_matcher_sheet(workbook_path: Path, expected_existing_sheet_names: list[str]) -> None:
    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    if wb.sheetnames[:-1] != expected_existing_sheet_names:
        raise RuntimeError("Existing sheet order changed.")
    if wb.sheetnames[-1] != MATCHER_SHEET_NAME:
        raise RuntimeError(f"{MATCHER_SHEET_NAME} was not appended as the final sheet.")
    ws = wb[MATCHER_SHEET_NAME]
    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    if headers != MATCHER_COLUMNS:
        raise RuntimeError(f"{MATCHER_SHEET_NAME} headers are {headers}.")
    data_rows = list(ws.iter_rows(min_row=2, values_only=True))
    rows = len(data_rows)
    if rows <= 0:
        raise RuntimeError(f"{MATCHER_SHEET_NAME} has no data rows.")
    source_counts = {source: 0 for source in ["Zillow MSA", "Moody CRE MSA", "Census MSA", "Redfin MSA"]}
    review_count = 0
    for row in data_rows:
        values = dict(zip(MATCHER_COLUMNS, row))
        for source in source_counts:
            if values.get(source):
                source_counts[source] += 1
        if values.get("Manual Review Needed") == "TRUE":
            review_count += 1
    if any(count == 0 for count in source_counts.values()):
        raise RuntimeError(f"One or more sources were not represented: {source_counts}.")
    print(f"Added {MATCHER_SHEET_NAME}: rows={rows}, manual review rows={review_count}, source row coverage={source_counts}")


def main() -> None:
    workbook_path = Path(__file__).resolve().parent / WORKBOOK_NAME
    if not workbook_path.exists():
        raise FileNotFoundError(f"Could not find {workbook_path}")
    rows = build_msa_matcher_rows(workbook_path)
    result = append_matcher_sheet(workbook_path, rows)
    if result["changed_existing_sheets"]:
        raise RuntimeError(f"Existing worksheet XML changed: {result['changed_existing_sheets']}")
    validate_matcher_sheet(workbook_path, result["original_sheet_names"])
    print("Existing worksheet XML files were preserved byte-for-byte. Only workbook metadata and the new MSA Matcher sheet were added.")


if __name__ == "__main__":
    main()
