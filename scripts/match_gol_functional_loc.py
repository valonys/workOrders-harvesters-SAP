"""Match Group-of-lines folder names to the Functional Loc. column.

Folder names such as AM-0619-01 and 0630-84 appear inside the line id of a
functional location, for example:

    DAL/FPSOT/COF/CHEM /IPN-_AM-0619-01-G600
    DAL/FPSOT/EXT/EWELL/IPN-_NH-0630-84-F513

A folder matches a row when its name (spaces treated as hyphens) is contained
in that line id. Parent locations such as IP_GVI_WH_LINES have no line id and
are skipped.

Usage:
    python scripts/match_gol_functional_loc.py
"""

from __future__ import annotations

import csv
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

FOLDER = (
    r"\\main.glb.corp.local\Data\EP\EMEA\AO\entity\db17\DAL"
    r"\09 MAINT-INSP\09.02-Work Docs\14-INSPEC\02 WORK DOCS"
    r"\3 PIPING\01 PIPING WSE\06 GOL REPORTS COMPLETE- BACK UP"
    r"\01 Group of lines"
)
WORKBOOK = r"c:\Users\J1125651\OneDrive - TotalEnergies\Documents\DAL_PG_Full.xlsx"
OUTPUT = r"c:\Users\J1125651\OneDrive - TotalEnergies\Documents\GOL_folder_functional_loc_match.csv"

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
LINE_ID = re.compile(r"_([A-Z0-9]+(?:-[A-Z0-9]+)+)-[A-Z][A-Z0-9]{2,}$", re.IGNORECASE)
CELL_REF = re.compile(r"^([A-Z]+)")


def folder_names(path: str) -> list[str]:
    root = Path(path)
    if not root.is_dir():
        raise SystemExit(f"Folder not found: {path}")
    return sorted(entry.name for entry in root.iterdir() if entry.is_dir())


def shared_strings(book: zipfile.ZipFile) -> list[str]:
    root = ET.fromstring(book.read("xl/sharedStrings.xml"))
    values: list[str] = []
    for item in root.findall("m:si", NS):
        parts = [
            node.text or ""
            for node in item.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")
        ]
        values.append("".join(parts))
    return values


def column_letters(cell_ref: str) -> str:
    match = CELL_REF.match(cell_ref)
    return match.group(1) if match else ""


def sheet_rows(book: zipfile.ZipFile, strings: list[str]) -> list[dict[str, str]]:
    root = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
    rows: list[dict[str, str]] = []
    for row in root.findall("m:sheetData/m:row", NS):
        values: dict[str, str] = {}
        for cell in row.findall("m:c", NS):
            letter = column_letters(cell.get("r", ""))
            node = cell.find("m:v", NS)
            if node is None or node.text is None:
                values[letter] = ""
                continue
            if cell.get("t") == "s":
                values[letter] = strings[int(node.text)]
            else:
                values[letter] = node.text
        rows.append(values)
    return rows


def line_id(functional_loc: str) -> str:
    tail = functional_loc.split("/")[-1].strip()
    match = LINE_ID.search(tail)
    return match.group(1).upper() if match else ""


def normalize(name: str) -> str:
    return name.strip().upper().replace(" ", "-")


def folder_hyperlink(name: str) -> str:
    """Excel formula that opens the group-of-lines folder when the CSV is opened."""
    target = str(Path(FOLDER) / name).replace('"', '""')
    label = name.replace('"', '""')
    return f'=HYPERLINK("{target}","{label}")'


def main() -> None:
    names = folder_names(FOLDER)
    with zipfile.ZipFile(WORKBOOK) as book:
        rows = sheet_rows(book, shared_strings(book))

    if not rows:
        raise SystemExit(f"No rows in {WORKBOOK}")

    header = rows[0]
    floc_col = next(col for col, title in header.items() if title.strip() == "Functional Loc.")
    desc_col = next(col for col, title in header.items() if title.strip() == "Description")

    locations: list[tuple[str, str, str]] = []
    for row in rows[1:]:
        floc = (row.get(floc_col) or "").strip()
        if not floc:
            continue
        ident = line_id(floc)
        if ident:
            locations.append((floc, ident, (row.get(desc_col) or "").strip()))

    matched_rows: list[dict[str, str]] = []
    unmatched: list[str] = []
    for name in names:
        key = normalize(name)
        hits = [
            (floc, ident, description)
            for floc, ident, description in locations
            if key in ident
        ]
        if not hits:
            unmatched.append(name)
            continue
        for floc, ident, description in hits:
            matched_rows.append(
                {
                    "Folder": folder_hyperlink(name),
                    "Functional Loc.": floc,
                    "Line id": ident,
                    "Description": description,
                    "Match": "Matched",
                }
            )

    out = Path(OUTPUT)
    with out.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=["Folder", "Functional Loc.", "Line id", "Description", "Match"],
        )
        writer.writeheader()
        writer.writerows(matched_rows)
        for name in unmatched:
            writer.writerow(
                {
                    "Folder": folder_hyperlink(name),
                    "Functional Loc.": "",
                    "Line id": "",
                    "Description": "",
                    "Match": "No match",
                }
            )

    print(f"Folders: {len(names)}")
    print(f"Functional locations with a line id: {len(locations)}")
    print(f"Matched folders: {len(names) - len(unmatched)}")
    print(f"Unmatched folders: {len(unmatched)}")
    print(f"Wrote {out}")


if __name__ == "__main__":
    main()
