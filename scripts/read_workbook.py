#!/usr/bin/env python3
"""Read and document values, formulas, and calculation chain in an Excel file."""

from __future__ import annotations

import argparse
import csv
import json
import re
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from posixpath import normpath
from xml.etree import ElementTree


DEFAULT_WORKBOOK = Path(__file__).resolve().parents[1] / "LCCA-cp2c-express-v0.xlsm"
NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel_doc": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel_pkg": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def column_number(cell_reference: str) -> int:
    letters = re.match(r"[A-Z]+", cell_reference)
    if letters is None:
        return 0
    result = 0
    for letter in letters.group():
        result = result * 26 + ord(letter) - ord("A") + 1
    return result


def read_workbook(path: Path) -> tuple[list[dict], list[dict]]:
    """Read populated cells and formulas from an Excel ZIP package."""
    with zipfile.ZipFile(path) as archive:
        workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        relationships = ElementTree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {
            item.attrib["Id"]: item.attrib["Target"]
            for item in relationships.findall("rel_pkg:Relationship", NS)
        }
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in archive.namelist():
            strings = ElementTree.fromstring(archive.read("xl/sharedStrings.xml"))
            shared_strings = [
                "".join(node.text or "" for node in item.findall(".//main:t", NS))
                for item in strings.findall("main:si", NS)
            ]

        sheets = []
        formula_records = []
        for sheet in workbook.findall("main:sheets/main:sheet", NS):
            name = sheet.attrib["name"]
            target = targets[sheet.attrib[f"{{{NS['rel_doc']}}}id"]]
            sheet_path = target.lstrip("/") if target.startswith("/") else f"xl/{target}"
            sheet_path = normpath(sheet_path)
            root = ElementTree.fromstring(archive.read(sheet_path))
            dimension = root.find("main:dimension", NS)
            max_row = max_column = 0
            if dimension is not None:
                endpoint = dimension.attrib.get("ref", "A1").split(":")[-1]
                match = re.fullmatch(r"([A-Z]+)(\d+)", endpoint)
                if match:
                    max_column = column_number(match.group(1))
                    max_row = int(match.group(2))

            rows: dict[int, list[tuple[int, str]]] = {}
            for cell in root.findall(".//main:sheetData/main:row/main:c", NS):
                reference = cell.attrib.get("r", "")
                row_match = re.search(r"\d+", reference)
                if row_match is None:
                    continue
                row_number = int(row_match.group())
                formula_node = cell.find("main:f", NS)
                value_node = cell.find("main:v", NS)
                if cell.attrib.get("t") == "inlineStr":
                    value = "".join(n.text or "" for n in cell.findall(".//main:t", NS))
                elif value_node is None:
                    value = ""
                elif cell.attrib.get("t") == "s":
                    value = shared_strings[int(value_node.text or "0")]
                else:
                    value = value_node.text or ""
                if value != "" or formula_node is not None:
                    rows.setdefault(row_number, []).append((column_number(reference), value))
                if formula_node is not None:
                    formula_records.append(
                        {
                            "sheet": name,
                            "cell": reference,
                            "formula": formula_node.text or "",
                            "cached_value": value,
                        }
                    )
            preview = [
                {"row": number, "cells": rows[number]} for number in sorted(rows)
            ]
            sheets.append(
                {"name": name, "max_row": max_row, "max_column": max_column, "preview": preview}
            )
        return sheets, formula_records


def write_audit(path: Path, output_dir: Path, sheets: list[dict], formulas: list[dict]) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    (output_dir / "workbook_structure.json").write_text(
        json.dumps(
            {
                "source_workbook": str(path.resolve()),
                "captured_at_utc": datetime.now(timezone.utc).isoformat(),
                "sheets": [
                    {key: value for key, value in sheet.items() if key != "preview"}
                    for sheet in sheets
                ],
            },
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )
    with (output_dir / "cell_values.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["sheet", "row", "column_number", "value"])
        for sheet in sheets:
            for row in sheet["preview"]:
                for column, value in row["cells"]:
                    writer.writerow([sheet["name"], row["row"], column, value])
    with (output_dir / "formulas.csv").open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=["sheet", "cell", "formula", "cached_value"])
        writer.writeheader()
        writer.writerows(formulas)
    calc_chain = {
        "source_workbook": str(path.resolve()),
        "note": "Excel calcChain.xml lists formula cells in calculation order; it does not explain formula logic.",
        "entries": [],
    }
    with zipfile.ZipFile(path) as archive:
        if "xl/calcChain.xml" in archive.namelist():
            root = ElementTree.fromstring(archive.read("xl/calcChain.xml"))
            sheet_names = {index: sheet["name"] for index, sheet in enumerate(sheets)}
            for cell in root.findall("main:c", NS):
                sheet_index = int(cell.attrib.get("i", "0"))
                calc_chain["entries"].append(
                    {"sheet": sheet_names.get(sheet_index, sheet_index), "cell": cell.attrib.get("r", "")}
                )
        else:
            calc_chain["note"] = "No calcChain.xml is stored in this workbook. Formulas are still listed in formulas.csv."
    (output_dir / "calculation_chain.json").write_text(
        json.dumps(calc_chain, indent=2) + "\n", encoding="utf-8"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "workbook",
        nargs="?",
        type=Path,
        default=DEFAULT_WORKBOOK,
        help=f"Excel file to inspect (default: {DEFAULT_WORKBOOK.name})",
    )
    parser.add_argument(
        "--rows",
        type=int,
        default=8,
        help="maximum non-empty rows to preview per sheet (default: 8)",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "output" / "workbook_audit",
        help="directory for the local audit files",
    )
    args = parser.parse_args()

    if args.rows < 1:
        parser.error("--rows must be at least 1")
    if not args.workbook.is_file():
        parser.error(f"workbook not found: {args.workbook}")

    sheets, formulas = read_workbook(args.workbook)
    write_audit(args.workbook, args.output_dir, sheets, formulas)
    print(f"Workbook: {args.workbook}")
    print(f"Sheets: {', '.join(sheet['name'] for sheet in sheets)}")

    for sheet in sheets:
        print(f"\n[{sheet['name']}] {sheet['max_row']} rows x {sheet['max_column']} columns")
        for row in sheet["preview"][: args.rows]:
            row_number, cells = row["row"], row["cells"]
            description = ", ".join(f"column {column}: {value!r}" for column, value in cells)
            print(f"  row {row_number}: {description}")
        if not sheet["preview"]:
            print("  (no populated cells)")
    print(f"\nCaptured {len(formulas)} formulas.")
    print(f"Audit files: {args.output_dir.resolve()}")


if __name__ == "__main__":
    main()
