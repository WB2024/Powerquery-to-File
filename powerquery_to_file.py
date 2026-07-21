#!/usr/bin/env python3
"""Extract every Power Query (M code) from an Excel workbook into individual .txt files.

Usage:
    python powerquery_to_file.py                  (prompts for a workbook path)
    python powerquery_to_file.py "C:\\path\\to\\Workbook.xlsx"

Each query is written as "<QueryName>.txt", containing just the query body
(no "shared Name =" wrapper, no trailing semicolon) -- the same text you'd
see in the Power Query Advanced Editor. Files are written into a subfolder
next to the workbook named "<Workbook> PQ text files".
"""

import base64
import re
import struct
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

DATAMASHUP_NS = "{http://schemas.microsoft.com/DataMashup}DataMashup"

QUERY_PATTERN = re.compile(
    r'^shared\s+(#"(?:[^"]|"")+"|[A-Za-z_][A-Za-z0-9_.]*)\s*=\s*',
    re.MULTILINE,
)

WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


class ExtractionError(Exception):
    pass


def unescape_m_identifier(name: str) -> str:
    if name.startswith('#"') and name.endswith('"'):
        return name[2:-1].replace('""', '"')
    return name


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]', "_", name).strip().rstrip(". ")
    if not cleaned:
        cleaned = "_"
    if cleaned.upper() in WINDOWS_RESERVED_NAMES:
        cleaned = f"_{cleaned}"
    return cleaned


def find_datamashup_blobs(workbook_zip: zipfile.ZipFile) -> list[bytes]:
    blobs = []
    for name in workbook_zip.namelist():
        if not re.fullmatch(r"customXml/item\d+\.xml", name):
            continue
        try:
            root = ET.fromstring(workbook_zip.read(name))
        except ET.ParseError:
            continue
        if root.tag == DATAMASHUP_NS and root.text:
            blobs.append(base64.b64decode(root.text, validate=False))
    return blobs


def extract_m_sections(blob: bytes) -> list[str]:
    """Parse the DataMashup binary layout and return the text of each Formulas/*.m section."""
    pos = 4  # skip 4-byte version field
    (package_len,) = struct.unpack_from("<I", blob, pos)
    pos += 4
    package_bytes = blob[pos : pos + package_len]

    sections = []
    with zipfile.ZipFile(__import__("io").BytesIO(package_bytes)) as pkg:
        for entry in pkg.namelist():
            if re.fullmatch(r"Formulas/.*\.m", entry):
                sections.append(pkg.read(entry).decode("utf-8-sig"))
    return sections


def parse_queries(section_text: str) -> list[tuple[str, str]]:
    matches = list(QUERY_PATTERN.finditer(section_text))
    queries = []
    for i, m in enumerate(matches):
        raw_name = m.group(1)
        start = m.end()
        end = matches[i + 1].start() if i + 1 < len(matches) else len(section_text)
        body = section_text[start:end].rstrip()
        if body.endswith(";"):
            body = body[:-1].rstrip()
        queries.append((unescape_m_identifier(raw_name), body))
    return queries


def extract_queries_from_workbook(workbook_path: Path) -> list[tuple[str, str]]:
    if not zipfile.is_zipfile(workbook_path):
        raise ExtractionError(
            f"'{workbook_path.name}' isn't a zip-based Excel file "
            "(old .xls format isn't supported -- resave as .xlsx/.xlsm/.xlsb)."
        )

    with zipfile.ZipFile(workbook_path) as wb_zip:
        blobs = find_datamashup_blobs(wb_zip)

    if not blobs:
        raise ExtractionError("No Power Query data found in this workbook.")

    all_queries = []
    for blob in blobs:
        for section_text in extract_m_sections(blob):
            all_queries.extend(parse_queries(section_text))
    return all_queries


def write_queries(queries: list[tuple[str, str]], output_dir: Path) -> None:
    seen = set()
    for name, body in queries:
        filename = sanitize_filename(name)
        if filename in seen:
            print(f"  ! Warning: duplicate query name '{name}' -- overwriting previous file")
        seen.add(filename)

        out_path = output_dir / f"{filename}.txt"
        out_path.write_text(body + "\n", encoding="utf-8")
        print(f"  Wrote {out_path.name}")


def prompt_for_workbook_path() -> Path:
    print("Power Query -> File extractor")
    print("Extracts every Power Query in a workbook into individual .txt files\n"
          "(saved into a 'PQ text files' subfolder next to the workbook,\n"
          "named after each query).\n")
    while True:
        raw = input("Path to Excel workbook: ").strip().strip('"').strip("'")
        if not raw:
            continue
        path = Path(raw).expanduser()
        if not path.is_file():
            print(f"  Not a file: {path}\n")
            continue
        return path


def run(workbook_path: Path) -> int:
    workbook_path = workbook_path.expanduser().resolve()
    if not workbook_path.is_file():
        print(f"Error: file not found: {workbook_path}")
        return 1

    print(f"Reading {workbook_path.name} ...")
    try:
        queries = extract_queries_from_workbook(workbook_path)
    except ExtractionError as e:
        print(f"Error: {e}")
        return 1
    except PermissionError:
        print(
            "Error: couldn't read the file (it may be exclusively locked). "
            "Try closing it in Excel and running again."
        )
        return 1

    if not queries:
        print("No queries found in this workbook.")
        return 0

    output_dir = workbook_path.parent / f"{workbook_path.stem} PQ text files"
    output_dir.mkdir(parents=True, exist_ok=True)

    print(f"Found {len(queries)} quer{'y' if len(queries) == 1 else 'ies'}. Writing to {output_dir}\n")
    write_queries(queries, output_dir)
    print("\nDone.")
    return 0


def main() -> int:
    if len(sys.argv) > 2:
        print("Usage: powerquery_to_file.py [path-to-workbook]")
        return 1

    if len(sys.argv) == 2:
        workbook_path = Path(sys.argv[1])
    else:
        try:
            workbook_path = prompt_for_workbook_path()
        except (KeyboardInterrupt, EOFError):
            print("\nCancelled.")
            return 1

    return run(workbook_path)


if __name__ == "__main__":
    sys.exit(main())
