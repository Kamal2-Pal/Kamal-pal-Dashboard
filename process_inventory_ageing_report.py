"""Aggregate Vinculum Inventory Ageing columns into today's inventory snapshot."""
from __future__ import annotations

import json
import os
import re
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from process_inventory_report import norm, number, report_rows

ROOT = Path(__file__).resolve().parent
INPUT = Path(os.environ.get("INVENTORY_AGEING_REPORT_FILE", "data/downloads/inventory-ageing-report.xlsx"))
OUTPUT = ROOT / "inventory-data.json"

# Fixed Vinculum export columns (zero-based): J=9, K=10, L=11 ... V=21.
# Dashboard mapping: 0-30=J, 30-60=K, 60-120=L+M, 120+=N:V.
FIRST_AGE_COLUMN = 9
EXPECTED_AGE_HEADERS = (
    "0-30Days", "30-60Days", "60-90Days", "90-120Days",
    "120-150Days", "150-180Days", "180-210Days", "210-240Days",
    "240-270Days", "270-300Days", "300-330Days", "330-360Days", ">360Days",
)
AGE_SOURCE_COLUMNS = {
    "aged_0_30": (9,),
    "aged_31_60": (10,),
    "aged_61_120": (11, 12),
    "aged_120_plus": tuple(range(13, 22)),
}


def header_key(value: object) -> str:
    """Ignore spaces and punctuation when checking report header labels."""
    return re.sub(r"[^a-z0-9]+", "", norm(value))


def process_sheet(rows, sheet_name: str):
    """Find the J:V header row and aggregate ageing columns on one worksheet."""
    expected = tuple(header_key(value) for value in EXPECTED_AGE_HEADERS)
    preview: list[str] = []
    header_row = None

    for row_number, row in enumerate(rows, 1):
        values = [str(value).strip() for value in row if value is not None and str(value).strip()]
        if values and len(preview) < 10:
            preview.append(f"row {row_number}: " + " | ".join(values[:40]))

        actual = tuple(
            header_key(row[FIRST_AGE_COLUMN + offset])
            if len(row) > FIRST_AGE_COLUMN + offset else ""
            for offset in range(len(EXPECTED_AGE_HEADERS))
        )
        if actual == expected:
            header_row = row_number
            break
        if row_number >= 30:
            break

    if header_row is None:
        return None, preview

    totals = {metric: 0.0 for metric in AGE_SOURCE_COLUMNS}
    source_rows = 0
    for row_number, row in enumerate(rows, header_row + 1):
        source_values = [row[index] if len(row) > index else None for index in range(9, 22)]
        if all(value is None or str(value).strip() == "" for value in source_values):
            continue

        for metric, columns in AGE_SOURCE_COLUMNS.items():
            for column in columns:
                value = row[column] if len(row) > column else None
                try:
                    totals[metric] += number(value)
                except (TypeError, ValueError) as exc:
                    excel_column = column + 1
                    raise ValueError(
                        f"Inventory Ageing sheet {sheet_name!r}, row {row_number}: "
                        f"column {excel_column} contains a non-numeric quantity ({value!r})."
                    ) from exc
        source_rows += 1

    return (totals, source_rows, sheet_name), preview


def main() -> None:
    if not INPUT.is_file():
        raise FileNotFoundError(f"Inventory Ageing report not found: {INPUT}")

    result = None
    previews: list[str] = []

    # Vinculum often downloads an Excel workbook with a .csv filename. Scan
    # every sheet because the active worksheet may only contain a title/filter.
    if zipfile.is_zipfile(INPUT):
        with INPUT.open("rb") as stream:
            workbook = load_workbook(stream, read_only=True, data_only=True)
            try:
                for worksheet in workbook.worksheets:
                    candidate, preview = process_sheet(
                        worksheet.iter_rows(values_only=True), worksheet.title
                    )
                    previews.append(
                        f"Sheet {worksheet.title!r}: "
                        + ("\n".join(preview) if preview else "<no non-empty rows>")
                    )
                    if candidate is not None:
                        result = candidate
                        break
            finally:
                workbook.close()
    else:
        candidate, preview = process_sheet(report_rows(INPUT), "CSV")
        previews.append("CSV: " + ("\n".join(preview) if preview else "<no non-empty rows>"))
        result = candidate

    if result is None:
        found = "\n".join(previews) if previews else "<no sheets found>"
        raise ValueError(
            "Could not find the expected ageing headers in columns J:V on any report sheet. "
            "Expected J:V: " + ", ".join(EXPECTED_AGE_HEADERS) +
            "\nReport preview:\n" + found
        )

    totals, source_rows, sheet_name = result
    if not source_rows:
        raise ValueError(
            f"Inventory Ageing sheet {sheet_name!r} contains no quantity rows; "
            "existing history was not changed."
        )
    if not OUTPUT.is_file():
        raise FileNotFoundError(f"Inventory snapshot not found: {OUTPUT}")

    data = json.loads(OUTPUT.read_text(encoding="utf-8"))
    snapshots = data.get("snapshots", [])
    if not snapshots:
        raise ValueError("Inventory snapshot file contains no snapshots to attach ageing totals to.")
    snapshot = max(snapshots, key=lambda item: item.get("date", ""))
    snapshot.update(totals)
    snapshot["ageing_source_rows"] = source_rows
    data["updated_at"] = datetime.now().astimezone().isoformat(timespec="seconds")
    data["source"] = "Vinculum Inventory SKU by Bin + Inventory Ageing"

    fd, temp_path = tempfile.mkstemp(prefix="inventory-data-", suffix=".json", dir=OUTPUT.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as output:
            json.dump(data, output, ensure_ascii=False, indent=2)
            output.write("\n")
        os.replace(temp_path, OUTPUT)
    finally:
        if os.path.exists(temp_path):
            os.remove(temp_path)

    print(
        f"Inventory Ageing snapshot {snapshot['date']} processed from sheet {sheet_name!r}: "
        f"rows={source_rows}; 0-30={totals['aged_0_30']}, "
        f"30-60={totals['aged_31_60']}, 60-120={totals['aged_61_120']}, "
        f"120+={totals['aged_120_plus']}",
        flush=True,
    )


if __name__ == "__main__":
    main()
