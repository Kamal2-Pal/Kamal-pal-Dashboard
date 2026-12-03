"""Aggregate Vinculum Inventory Ageing buckets into today's inventory snapshot."""
from __future__ import annotations

import json
import os
import re
import tempfile
from datetime import datetime
from pathlib import Path

from process_inventory_report import norm, number, report_rows

ROOT = Path(__file__).resolve().parent
INPUT = Path(os.environ.get("INVENTORY_AGEING_REPORT_FILE", "data/downloads/inventory-ageing-report.xlsx"))
OUTPUT = ROOT / "inventory-data.json"


def header_key(value: object) -> str:
    """Normalize labels like '0-30 Days' and '0 to 30 days' to comparable keys."""
    return re.sub(r"[^a-z0-9]+", "", norm(value))


SKU_HEADER_ALIASES = {
    header_key(value)
    for value in ("SKU", "SKU Code", "SKU ID", "Item SKU", "Item Code")
}

# Each report bucket has a canonical key and common Vinculum label variants.
# The 61-120 and 120+ dashboard totals are made by summing their source ranges.
BUCKET_HEADER_ALIASES = {
    "0_30": {header_key(v) for v in (
        "0-30days", "0-30 days aged", "0to30days", "0to30daysaged",
    )},
    "30_60": {header_key(v) for v in (
        "30-60days", "30-60 days aged", "31-60days", "31-60 days aged", "30to60days",
    )},
    "60_90": {header_key(v) for v in (
        "60-90days", "60-90 days aged", "61-90days", "60to90days",
    )},
    "90_120": {header_key(v) for v in (
        "90-120days", "90-120 days aged", "91-120days", "90to120days",
    )},
    "120_150": {header_key(v) for v in ("120-150days", "121-150days", "120to150days")},
    "150_180": {header_key(v) for v in ("150-180days", "151-180days", "150to180days")},
    "180_210": {header_key(v) for v in ("180-210days", "181-210days", "180to210days")},
    "210_240": {header_key(v) for v in ("210-240days", "211-240days", "210to240days")},
    "240_270": {header_key(v) for v in ("240-270days", "241-270days", "240to270days")},
    "270_300": {header_key(v) for v in ("270-300days", "271-300days", "270to300days")},
    "300_330": {header_key(v) for v in ("300-330days", "301-330days", "300to330days")},
    "330_360": {header_key(v) for v in ("330-360days", "331-360days", "330to360days")},
    "360_plus": {header_key(v) for v in (
        ">360days", "360+days", "above360days", "morethan360days", "360daysandabove",
    )},
}

AGE_BUCKETS = {
    "aged_0_30": ("0_30",),
    "aged_31_60": ("30_60",),
    "aged_61_120": ("60_90", "90_120"),
    "aged_120_plus": (
        "120_150", "150_180", "180_210", "210_240", "240_270",
        "270_300", "300_330", "330_360", "360_plus",
    ),
}


def main() -> None:
    if not INPUT.is_file():
        raise FileNotFoundError(f"Inventory Ageing report not found: {INPUT}")

    rows = iter(report_rows(INPUT))
    header_row = None
    headers: dict[str, int] = {}
    header_preview: list[str] = []

    for row_num, row in enumerate(rows, 1):
        nonempty = [str(value).strip() for value in row if value is not None and str(value).strip()]
        if nonempty:
            header_preview.append(f"row {row_num}: " + " | ".join(nonempty[:40]))

        candidate: dict[str, int] = {}
        for index, value in enumerate(row):
            if value is None:
                continue
            key = header_key(value)
            if key in SKU_HEADER_ALIASES:
                candidate["sku"] = index
            for bucket, aliases in BUCKET_HEADER_ALIASES.items():
                if key in aliases:
                    candidate[bucket] = index

        required = {"sku", *BUCKET_HEADER_ALIASES.keys()}
        if required.issubset(candidate):
            header_row, headers = row_num, candidate
            break
        if row_num >= 30:
            break

    if header_row is None:
        found = "\n".join(header_preview) if header_preview else "<no non-empty rows found>"
        raise ValueError(
            "Could not identify the SKU and all ageing bucket headers in the Inventory Ageing report. "
            "The first report rows were:\n" + found
        )

    totals = {key: 0.0 for key in AGE_BUCKETS}
    source_rows = 0
    sku_index = headers["sku"]
    for row_number, row in enumerate(rows, header_row + 1):
        sku = str(row[sku_index] or "").strip() if len(row) > sku_index else ""
        if not sku:
            continue
        for metric, source_buckets in AGE_BUCKETS.items():
            for bucket in source_buckets:
                index = headers[bucket]
                value = row[index] if len(row) > index else None
                try:
                    totals[metric] += number(value)
                except (TypeError, ValueError) as exc:
                    raise ValueError(
                        f"Inventory Ageing row {row_number}: {bucket} value is not numeric ({value!r})."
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
