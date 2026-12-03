"""Aggregate Vinculum Inventory Ageing buckets into today's inventory snapshot."""
from __future__ import annotations

import json
import os
import tempfile
from datetime import datetime
from pathlib import Path

from process_inventory_report import norm, number, report_rows

ROOT = Path(__file__).resolve().parent
INPUT = Path(os.environ.get("INVENTORY_AGEING_REPORT_FILE", "data/downloads/inventory-ageing-report.xlsx"))
OUTPUT = ROOT / "inventory-data.json"

AGE_BUCKETS = {
    "aged_0_30": ("0-30days",),
    "aged_31_60": ("30-60days",),
    "aged_61_120": ("60-90days", "90-120days"),
    "aged_120_plus": (
        "120-150days", "150-180days", "180-210days", "210-240days",
        "240-270days", "270-300days", "300-330days", "330-360days", ">360days",
    ),
}


def main() -> None:
    if not INPUT.is_file():
        raise FileNotFoundError(f"Inventory Ageing report not found: {INPUT}")
    rows = iter(report_rows(INPUT))
    header_row = None
    headers: dict[str, int] = {}
    for row_num, row in enumerate(rows, 1):
        candidate = {norm(value): index for index, value in enumerate(row) if value is not None}
        required = {"sku", *[name for names in AGE_BUCKETS.values() for name in names]}
        if required.issubset(candidate):
            header_row, headers = row_num, candidate
            break
        if row_num >= 20:
            break
    if header_row is None:
        raise ValueError("Inventory Ageing report is missing SKU or one or more expected ageing bucket headers.")

    totals = {key: 0.0 for key in AGE_BUCKETS}
    source_rows = 0
    for row_number, row in enumerate(rows, header_row + 1):
        sku_index = headers["sku"]
        sku = str(row[sku_index] or "").strip() if len(row) > sku_index else ""
        if not sku:
            continue
        for metric, bucket_headers in AGE_BUCKETS.items():
            for bucket_header in bucket_headers:
                index = headers[bucket_header]
                value = row[index] if len(row) > index else None
                try:
                    totals[metric] += number(value)
                except (TypeError, ValueError) as exc:
                    raise ValueError(
                        f"Inventory Ageing row {row_number}: {bucket_header} value is not numeric ({value!r})."
                    ) from exc
        source_rows += 1
    if not source_rows:
        raise ValueError("Inventory Ageing report contains no SKU rows; existing history was not changed.")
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
        f"Inventory Ageing snapshot {snapshot['date']} processed: rows={source_rows}; "
        f"0-30={totals['aged_0_30']}, 31-60={totals['aged_31_60']}, "
        f"61-120={totals['aged_61_120']}, 120+={totals['aged_120_plus']}",
        flush=True,
    )


if __name__ == "__main__":
    main()
