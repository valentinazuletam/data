#!/usr/bin/env python3
"""Basic Excel GL dump analysis without third-party dependencies."""

from __future__ import annotations

import csv
import json
import math
import re
import statistics
import zipfile
from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path
import xml.etree.ElementTree as ET

NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
EXCEL_EPOCH = datetime(1899, 12, 30)


def col_to_idx(ref: str) -> int:
    letters = "".join(ch for ch in ref if ch.isalpha())
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def parse_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    values = []
    for si in root.findall("x:si", NS):
        text = "".join((t.text or "") for t in si.findall(".//x:t", NS))
        values.append(text)
    return values


def parse_date(value: str) -> str | None:
    if value is None or value == "":
        return None
    if re.fullmatch(r"\d{4}-\d{2}(-\d{2})?", value):
        return value
    try:
        num = float(value)
    except ValueError:
        return None
    dt = EXCEL_EPOCH + timedelta(days=num)
    return dt.date().isoformat()


def number_or_none(value: str):
    if value in (None, ""):
        return None
    try:
        num = float(value)
    except ValueError:
        return None
    if math.isnan(num) or math.isinf(num):
        return None
    return num


def summarize_column(values: list[str], header: str) -> dict:
    non_blank = [v for v in values if v not in (None, "")]
    unique_count = len(set(non_blank))
    summary = {
        "non_blank_count": len(non_blank),
        "blank_count": len(values) - len(non_blank),
        "unique_count": unique_count,
    }

    numeric = [n for n in (number_or_none(v) for v in values) if n is not None]
    if numeric:
        summary["numeric"] = {
            "min": min(numeric),
            "max": max(numeric),
            "mean": statistics.fmean(numeric),
            "median": statistics.median(numeric),
            "sum": sum(numeric),
        }

    if "date" in header.lower() or "period" in header.lower():
        dates = [d for d in (parse_date(v) for v in values) if d]
        if dates:
            summary["date_range"] = {"min": min(dates), "max": max(dates)}

    if non_blank and unique_count <= 25:
        summary["top_values"] = Counter(non_blank).most_common(10)

    return summary


def read_workbook(path: Path) -> dict:
    with zipfile.ZipFile(path) as zf:
        shared = parse_shared_strings(zf)

        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        relmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels.findall("Relationship", {"": "http://schemas.openxmlformats.org/package/2006/relationships"})}

        analyses = {}
        for sheet in wb.findall("x:sheets/x:sheet", NS):
            name = sheet.attrib["name"]
            rel_id = sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = relmap[rel_id]
            sheet_path = f"xl/{target}" if not target.startswith("xl/") else target
            root = ET.fromstring(zf.read(sheet_path))
            sheet_data = root.find("x:sheetData", NS)
            if sheet_data is None:
                analyses[name] = {"row_count": 0, "column_count": 0, "columns": {}}
                continue

            rows = sheet_data.findall("x:row", NS)
            if not rows:
                analyses[name] = {"row_count": 0, "column_count": 0, "columns": {}}
                continue

            header_map: dict[int, str] = {}
            for c in rows[0].findall("x:c", NS):
                idx = col_to_idx(c.attrib.get("r", "A1"))
                t = c.attrib.get("t")
                v = c.find("x:v", NS)
                val = v.text if v is not None else ""
                if t == "s" and val:
                    val = shared[int(val)]
                header_map[idx] = val.strip() if isinstance(val, str) else str(val)

            data_rows = rows[1:]
            col_values: dict[int, list[str]] = {idx: [] for idx in header_map}
            for row in data_rows:
                row_map = {}
                for c in row.findall("x:c", NS):
                    idx = col_to_idx(c.attrib.get("r", "A1"))
                    t = c.attrib.get("t")
                    v = c.find("x:v", NS)
                    val = v.text if v is not None else ""
                    if t == "s" and val:
                        val = shared[int(val)]
                    row_map[idx] = val

                for idx in header_map:
                    col_values[idx].append(row_map.get(idx, ""))

            col_summaries = {
                header_map[idx]: summarize_column(values, header_map[idx])
                for idx, values in sorted(col_values.items())
            }

            analyses[name] = {
                "row_count": len(data_rows),
                "column_count": len(header_map),
                "columns": col_summaries,
            }

        return {
            "source_file": str(path),
            "generated_at_utc": datetime.utcnow().isoformat() + "Z",
            "sheets": analyses,
        }


def write_outputs(results: dict, out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)

    with (out_dir / "summary.json").open("w", encoding="utf-8") as f:
        json.dump(results, f, indent=2)

    with (out_dir / "sheet_overview.csv").open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["sheet", "row_count", "column_count"])
        for sheet, data in results["sheets"].items():
            writer.writerow([sheet, data["row_count"], data["column_count"]])

    md_lines = [
        "# GL Dump Basic Analysis",
        "",
        f"Source file: `{results['source_file']}`",
        f"Generated at (UTC): `{results['generated_at_utc']}`",
        "",
    ]

    for sheet, data in results["sheets"].items():
        md_lines.extend(
            [
                f"## Sheet: {sheet}",
                f"- Rows: **{data['row_count']}**",
                f"- Columns: **{data['column_count']}**",
                "",
                "### Column highlights",
            ]
        )
        for col, col_data in data["columns"].items():
            md_lines.append(f"- `{col}`: non-blank={col_data['non_blank_count']}, unique={col_data['unique_count']}")
            if "date_range" in col_data:
                dr = col_data["date_range"]
                md_lines.append(f"  - date range: {dr['min']} to {dr['max']}")
            if "numeric" in col_data:
                nm = col_data["numeric"]
                md_lines.append(
                    "  - numeric stats: "
                    f"min={nm['min']:.2f}, max={nm['max']:.2f}, mean={nm['mean']:.2f}, median={nm['median']:.2f}, sum={nm['sum']:.2f}"
                )
        md_lines.append("")

    (out_dir / "summary.md").write_text("\n".join(md_lines), encoding="utf-8")


def main() -> None:
    repo_root = Path(__file__).resolve().parents[1]
    xlsx_path = repo_root / "je_samples.xlsx"
    out_dir = repo_root / "outputs"

    results = read_workbook(xlsx_path)
    write_outputs(results, out_dir)
    print(f"Analysis complete. Outputs written to: {out_dir}")


if __name__ == "__main__":
    main()
