#!/usr/bin/env python3
"""List and update company research columns in an XLSX workbook without third-party libs."""

from __future__ import annotations

import argparse
import csv
import os
import sys
import tempfile
from pathlib import Path
from typing import Dict, Iterable, Optional
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"

ET.register_namespace("", MAIN_NS)
ET.register_namespace("r", REL_NS)

COLUMN_SPECS = (
    {
        "column": "C",
        "field": "industry",
        "headers": ("industry", "業種"),
        "source_headers": (),
    },
    {
        "column": "D",
        "field": "feature",
        "headers": ("feature", "企業特色"),
        "source_headers": (),
    },
    {
        "column": "E",
        "field": "digital_direction",
        "headers": ("digital_direction", "ITデジタルの方向性"),
        "source_headers": (
            "digital_direction_source",
            "ITデジタルの方向性_参照源",
            "direction_source",
        ),
    },
    {
        "column": "F",
        "field": "recent_initiatives",
        "headers": ("recent_initiatives", "最近の施策"),
        "source_headers": (
            "recent_initiatives_source",
            "最近の施策_参照源",
            "initiatives_source",
        ),
    },
    {
        "column": "G",
        "field": "nextgenai_feature",
        "headers": ("nextgenai_feature", "NextGenAIの特徴"),
        "source_headers": (),
    },
    {
        "column": "H",
        "field": "proposal_hypothesis",
        "headers": ("proposal_hypothesis", "提案仮説"),
        "source_headers": (),
    },
)


def qn(tag: str, ns: str = MAIN_NS) -> str:
    return f"{{{ns}}}{tag}"


def parse_xml(blob: bytes) -> ET.Element:
    return ET.fromstring(blob)


def xml_bytes(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def cell_text(cell: Optional[ET.Element], shared_strings: list[str]) -> str:
    if cell is None:
        return ""

    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        texts = [node.text or "" for node in cell.findall(".//" + qn("t"))]
        return "".join(texts)
    if cell_type == "s":
        value_node = cell.find(qn("v"))
        if value_node is None or value_node.text is None:
            return ""
        try:
            return shared_strings[int(value_node.text)]
        except (ValueError, IndexError):
            return ""
    if cell_type == "str":
        value_node = cell.find(qn("v"))
        return value_node.text or "" if value_node is not None else ""

    value_node = cell.find(qn("v"))
    if value_node is not None and value_node.text is not None:
        return value_node.text

    texts = [node.text or "" for node in cell.findall(".//" + qn("t"))]
    return "".join(texts)


def split_cell_ref(cell_ref: str) -> tuple[str, int]:
    letters = []
    digits = []
    for char in cell_ref:
        if char.isalpha():
            letters.append(char)
        elif char.isdigit():
            digits.append(char)
    if not letters or not digits:
        raise ValueError(f"Invalid cell reference: {cell_ref}")
    return ("".join(letters), int("".join(digits)))


def column_number(column_letters: str) -> int:
    value = 0
    for char in column_letters:
        value = value * 26 + (ord(char.upper()) - ord("A") + 1)
    return value


def find_cell(row: ET.Element, column_letters: str) -> Optional[ET.Element]:
    row_number = row.get("r")
    if row_number is None:
        return None
    target = f"{column_letters}{row_number}"
    for cell in row.findall(qn("c")):
        if cell.get("r") == target:
            return cell
    return None


def ensure_cell(row: ET.Element, column_letters: str, style: Optional[str]) -> ET.Element:
    existing = find_cell(row, column_letters)
    if existing is not None:
        return existing

    row_number = row.get("r")
    if row_number is None:
        raise ValueError("Row is missing row number")

    new_ref = f"{column_letters}{row_number}"
    new_cell = ET.Element(qn("c"), {"r": new_ref})
    if style is not None:
        new_cell.set("s", style)

    new_col_num = column_number(column_letters)
    inserted = False
    for index, cell in enumerate(list(row.findall(qn("c")))):
        ref = cell.get("r")
        if ref is None:
            continue
        col_letters, _ = split_cell_ref(ref)
        if column_number(col_letters) > new_col_num:
            row.insert(index, new_cell)
            inserted = True
            break
    if not inserted:
        row.append(new_cell)
    return new_cell


def set_inline_text(cell: ET.Element, value: str, style: Optional[str]) -> None:
    cell_ref = cell.get("r")
    cell.clear()
    if cell_ref is not None:
        cell.set("r", cell_ref)
    if style is not None:
        cell.set("s", style)
    cell.set("t", "inlineStr")
    is_node = ET.SubElement(cell, qn("is"))
    text_node = ET.SubElement(is_node, qn("t"))
    if value[:1].isspace() or value[-1:].isspace() or "\n" in value:
        text_node.set(f"{{{XML_NS}}}space", "preserve")
    text_node.text = value


def load_shared_strings(archive: ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    root = parse_xml(archive.read("xl/sharedStrings.xml"))
    values = []
    for item in root.findall(qn("si")):
        texts = [node.text or "" for node in item.findall(".//" + qn("t"))]
        values.append("".join(texts))
    return values


def first_sheet_path(archive: ZipFile) -> str:
    workbook_root = parse_xml(archive.read("xl/workbook.xml"))
    rels_root = parse_xml(archive.read("xl/_rels/workbook.xml.rels"))

    rel_map = {
        rel.get("Id"): rel.get("Target")
        for rel in rels_root.findall(qn("Relationship", PKG_REL_NS))
    }

    sheets = workbook_root.find(qn("sheets"))
    if sheets is None:
        raise ValueError("Workbook does not contain sheets")
    first_sheet = sheets.find(qn("sheet"))
    if first_sheet is None:
        raise ValueError("Workbook does not contain a worksheet")

    rel_id = first_sheet.get(f"{{{REL_NS}}}id")
    if not rel_id or rel_id not in rel_map:
        raise ValueError("Could not resolve first worksheet relationship")

    target = rel_map[rel_id] or ""
    if target.startswith("/"):
        return target.lstrip("/")
    if target.startswith("xl/"):
        return target
    return "xl/" + target.lstrip("/")


def read_sheet_rows(sheet_root: ET.Element) -> Iterable[ET.Element]:
    sheet_data = sheet_root.find(qn("sheetData"))
    if sheet_data is None:
        return []
    return sheet_data.findall(qn("row"))


def drop_cells_without_ref(row: ET.Element) -> None:
    for cell in list(row.findall(qn("c"))):
        if not cell.get("r"):
            row.remove(cell)


def find_header_key(fieldnames: list[str], options: tuple[str, ...]) -> str:
    for option in options:
        if option in fieldnames:
            return option
    raise ValueError(f"TSV is missing one of these headers: {', '.join(options)}")


def find_optional_header_key(fieldnames: list[str], options: tuple[str, ...]) -> Optional[str]:
    for option in options:
        if option in fieldnames:
            return option
    return None


def read_profiles(path: Path) -> Dict[str, Dict[str, str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle, delimiter="\t")
        if reader.fieldnames is None:
            raise ValueError("Profiles TSV must include a header row")

        name_keys = ("name", "お客様")
        fieldnames = list(reader.fieldnames)
        name_key = find_header_key(fieldnames, name_keys)

        key_map = {}
        source_key_map = {}
        for spec in COLUMN_SPECS:
            key_map[spec["field"]] = find_optional_header_key(fieldnames, spec["headers"])
            source_key_map[spec["field"]] = find_optional_header_key(
                fieldnames, spec["source_headers"]
            )

        profiles: Dict[str, Dict[str, str]] = {}
        for row in reader:
            name = (row.get(name_key) or "").strip()
            if not name:
                continue
            values: Dict[str, str] = {}
            for spec in COLUMN_SPECS:
                field = spec["field"]
                data_key = key_map[field]
                source_key = source_key_map[field]
                values[field] = (row.get(data_key) or "").strip() if data_key else ""
                values[field + "_source"] = (
                    (row.get(source_key) or "").strip() if source_key else ""
                )
            profiles[name] = values
        return profiles


def format_cell_value(values: Dict[str, str], spec: Dict[str, object]) -> str:
    field = str(spec["field"])
    text = values.get(field, "").strip()
    source = values.get(field + "_source", "").strip()
    if not text:
        return ""
    if source:
        return f"{text}\n出典: {source}"
    return text


def write_archive(
    workbook_path: Path,
    output_path: Path,
    updated_xml: Dict[str, bytes],
) -> None:
    with ZipFile(workbook_path, "r") as source:
        with ZipFile(output_path, "w", compression=ZIP_DEFLATED) as dest:
            for info in source.infolist():
                data = updated_xml.get(info.filename)
                if data is None:
                    data = source.read(info.filename)
                dest.writestr(info.filename, data)


def command_list(args: argparse.Namespace) -> int:
    workbook_path = Path(args.workbook)
    with ZipFile(workbook_path, "r") as archive:
        shared_strings = load_shared_strings(archive)
        sheet_path = first_sheet_path(archive)
        sheet_root = parse_xml(archive.read(sheet_path))

    headers = ["row", "name"] + [str(spec["field"]) for spec in COLUMN_SPECS]
    print("\t".join(headers))
    for row in read_sheet_rows(sheet_root):
        row_number = int(row.get("r", "0"))
        if row_number <= 1:
            continue
        name = cell_text(find_cell(row, "A"), shared_strings).strip()
        if not name:
            continue
        values = [str(row_number), name]
        for spec in COLUMN_SPECS:
            values.append(
                cell_text(find_cell(row, str(spec["column"])), shared_strings).strip()
            )
        print("\t".join(values))
    return 0


def command_apply(args: argparse.Namespace) -> int:
    workbook_path = Path(args.workbook)
    profiles_path = Path(args.profiles)
    output_path = Path(args.output) if args.output else workbook_path
    profiles = read_profiles(profiles_path)

    with ZipFile(workbook_path, "r") as archive:
        shared_strings = load_shared_strings(archive)
        sheet_path = first_sheet_path(archive)
        sheet_root = parse_xml(archive.read(sheet_path))

    matched_rows = 0
    written_cells = 0
    for row in read_sheet_rows(sheet_root):
        row_number = int(row.get("r", "0"))
        if row_number <= 1:
            continue

        drop_cells_without_ref(row)
        name_cell = find_cell(row, "A")
        name = cell_text(name_cell, shared_strings).strip()
        if not name or name not in profiles:
            continue

        matched_rows += 1
        style = name_cell.get("s") if name_cell is not None else None
        values = profiles[name]

        for spec in COLUMN_SPECS:
            column_letters = str(spec["column"])
            new_value = format_cell_value(values, spec)
            if not new_value:
                continue

            target_cell = ensure_cell(row, column_letters, style)
            current_value = cell_text(target_cell, shared_strings).strip()
            if current_value and not args.overwrite:
                continue

            target_style = target_cell.get("s") or style
            set_inline_text(target_cell, new_value, target_style)
            written_cells += 1

    if matched_rows == 0:
        raise ValueError("No customer names from the TSV matched column A in the workbook")

    updated_xml = {sheet_path: xml_bytes(sheet_root)}
    if args.in_place or output_path == workbook_path:
        fd, temp_name = tempfile.mkstemp(suffix=".xlsx")
        os.close(fd)
        temp_path = Path(temp_name)
        try:
            write_archive(workbook_path, temp_path, updated_xml)
            temp_path.replace(workbook_path)
        finally:
            if temp_path.exists():
                temp_path.unlink()
    else:
        write_archive(workbook_path, output_path, updated_xml)

    print(f"matched_rows={matched_rows}")
    print(f"written_cells={written_cells}")
    print(f"output={workbook_path if args.in_place or output_path == workbook_path else output_path}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Inspect and update company profile columns in an XLSX workbook."
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    list_parser = subparsers.add_parser("list", help="List customer rows from the first worksheet")
    list_parser.add_argument("workbook", help="Path to the .xlsx workbook")
    list_parser.set_defaults(func=command_list)

    apply_parser = subparsers.add_parser(
        "apply",
        help="Apply researched values to columns C through H",
    )
    apply_parser.add_argument("workbook", help="Path to the .xlsx workbook")
    apply_parser.add_argument(
        "profiles",
        help="UTF-8 TSV with a name column and any supported enrichment columns",
    )
    apply_parser.add_argument(
        "--output",
        help="Output workbook path. Defaults to overwriting the source workbook.",
    )
    apply_parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Replace existing values in columns C through H.",
    )
    apply_parser.add_argument(
        "--in-place",
        action="store_true",
        help="Explicitly overwrite the source workbook in place.",
    )
    apply_parser.set_defaults(func=command_apply)

    return parser


def main(argv: Optional[list[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return args.func(args)
    except Exception as exc:  # pragma: no cover - CLI error path
        print(f"error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
