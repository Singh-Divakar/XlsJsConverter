#!/usr/bin/env python3
from __future__ import annotations

import re
import sys
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path
from xml.etree import ElementTree as ET

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REQUIRED_HEADERS = {
    "organisation": "organisation",
    "role": "role",
    "url": "url",
    'startDate ("YYYY-MM-DD")': "startDate",
    'endDate ("YYYY-MM-DD")': "endDate",
}


def col_to_index(cell_ref: str) -> int:
    letters = "".join(ch for ch in cell_ref if ch.isalpha())
    value = 0
    for ch in letters:
        value = value * 26 + (ord(ch.upper()) - ord("A") + 1)
    return value - 1


def read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    out = []
    for si in root.findall("m:si", NS):
        out.append("".join(t.text or "" for t in si.findall(".//m:t", NS)))
    return out


def cell_value(cell: ET.Element, shared_strings: list[str]) -> str:
    t = cell.attrib.get("t")
    v = cell.find("m:v", NS)
    if v is None:
        inline = cell.find("m:is", NS)
        if inline is None:
            return ""
        return "".join(tn.text or "" for tn in inline.findall(".//m:t", NS))
    raw = v.text or ""
    if t == "s":
        idx = int(raw) if raw.isdigit() else -1
        return shared_strings[idx] if 0 <= idx < len(shared_strings) else raw
    return raw


def sheet_rows(xlsx_path: Path) -> list[dict[int, str]]:
    with zipfile.ZipFile(xlsx_path) as zf:
        shared_strings = read_shared_strings(zf)
        sheet = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))

    rows: list[dict[int, str]] = []
    for row in sheet.findall(".//m:sheetData/m:row", NS):
        row_map: dict[int, str] = {}
        for cell in row.findall("m:c", NS):
            ref = cell.attrib.get("r", "")
            if not ref:
                continue
            col_idx = col_to_index(ref)
            row_map[col_idx] = cell_value(cell, shared_strings).strip()
        rows.append(row_map)
    return rows


def normalize_date(value: str) -> str:
    if not value:
        return ""
    # Handles Excel serial dates if present in the sheet.
    if re.fullmatch(r"\d+(\.\d+)?", value):
        serial = float(value)
        excel_epoch = date(1899, 12, 30)
        converted = excel_epoch + timedelta(days=int(serial))
        return converted.isoformat()
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(value, fmt).date().isoformat()
        except ValueError:
            continue
    return value


def js_escape(value: str) -> str:
    return value.replace("\\", "\\\\").replace('"', '\\"')


def parse_existing_keys(js_text: str) -> set[tuple[str, str, str, str, str]]:
    pattern = re.compile(
        r'organisation:"(?P<org>.*?)",\s*'
        r'role:\s*"(?P<role>.*?)",\s*'
        r'url:\s*"(?P<url>.*?)",\s*'
        r'startDate:\s*"(?P<start>.*?)",\s*'
        r'endDate:\s*"(?P<end>.*?)",',
        re.DOTALL,
    )
    keys: set[tuple[str, str, str, str, str]] = set()
    for m in pattern.finditer(js_text):
        keys.add(
            (
                m.group("org"),
                m.group("role"),
                m.group("url"),
                m.group("start"),
                m.group("end"),
            )
        )
    return keys


def build_entries_from_xlsx(xlsx_path: Path) -> list[dict[str, str]]:
    rows = sheet_rows(xlsx_path)
    if not rows:
        return []

    header_row = rows[0]
    header_map = {idx: val for idx, val in header_row.items()}
    needed_indexes: dict[str, int] = {}
    for header_name, output_key in REQUIRED_HEADERS.items():
        match_index = next((i for i, h in header_map.items() if h == header_name), None)
        if match_index is None:
            raise ValueError(f"Missing required header: {header_name}")
        needed_indexes[output_key] = match_index

    entries: list[dict[str, str]] = []
    for row in rows[1:]:
        org = row.get(needed_indexes["organisation"], "").strip()
        role = row.get(needed_indexes["role"], "").strip()
        url = row.get(needed_indexes["url"], "").strip()
        start = normalize_date(row.get(needed_indexes["startDate"], "").strip())
        end = normalize_date(row.get(needed_indexes["endDate"], "").strip())
        if not all([org, role, url, start, end]):
            continue
        entries.append(
            {
                "organisation": org,
                "role": role,
                "url": url,
                "startDate": start,
                "endDate": end,
            }
        )
    return entries


def format_entry(entry: dict[str, str]) -> str:
    return (
        "    {\n"
        f'        organisation:"{js_escape(entry["organisation"])}",\n'
        f'        role: "{js_escape(entry["role"])}",\n'
        f'        url: "{js_escape(entry["url"])}",\n'
        f'        startDate: "{js_escape(entry["startDate"])}",\n'
        f'        endDate: "{js_escape(entry["endDate"])}",\n'
        "    },\n"
    )


def append_to_jobs_js(jobs_path: Path, entries: list[dict[str, str]]) -> int:
    if not entries:
        return 0

    text = jobs_path.read_text(encoding="utf-8")
    existing = parse_existing_keys(text)
    new_entries = []
    for e in entries:
        key = (e["organisation"], e["role"], e["url"], e["startDate"], e["endDate"])
        if key not in existing:
            new_entries.append(e)
            existing.add(key)

    if not new_entries:
        return 0

    closing = text.rfind("];")
    if closing == -1:
        raise ValueError('Could not find closing "];" in jobs.js')

    block = "".join(format_entry(e) for e in new_entries)
    updated = text[:closing] + block + text[closing:]
    jobs_path.write_text(updated, encoding="utf-8")
    return len(new_entries)


def main() -> int:
    xlsx_path = Path("Job Details (Responses).xlsx")
    jobs_path = Path("jobs.js")

    if len(sys.argv) >= 2:
        xlsx_path = Path(sys.argv[1])
    if len(sys.argv) >= 3:
        jobs_path = Path(sys.argv[2])

    entries = build_entries_from_xlsx(xlsx_path)
    added = append_to_jobs_js(jobs_path, entries)
    print(f"Added {added} new entr{'y' if added == 1 else 'ies'} to {jobs_path}.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
