"""Validate a Vinculum Inventory SKU by Bin workbook and update daily totals."""
from __future__ import annotations

import csv
import json
import os
import tempfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
INPUT = Path(os.environ.get("INVENTORY_REPORT_FILE", "data/downloads/inventory-report.xlsx"))
SKU_MAP = ROOT / "books_sku_category.csv"
OUTPUT = ROOT / "inventory-data.json"


def norm(value: object) -> str:
    return " ".join(str(value or "").strip().lower().split())


def number(value: object) -> float:
    if value is None or str(value).strip() == "":
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    return float(str(value).replace(",", "").strip())


def read_headers(ws) -> tuple[int, dict[str, int]]:
    required = {"sku", "bin", "total qty"}
    for row_num, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20), values_only=True), 1):
        headers = {norm(v): i for i, v in enumerate(row) if v is not None}
        if required.issubset(headers):
            return row_num, headers
    raise ValueError("Inventory report must contain SKU, Bin, and Total Qty headers.")


def main() -> None:
    if not INPUT.is_file():
        raise FileNotFoundError(f"Inventory report not found: {INPUT}")
    if not SKU_MAP.is_file():
        raise FileNotFoundError(f"Required SKU category lookup missing: {SKU_MAP}")
    categories: dict[str, str] = {}
    with SKU_MAP.open(newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            sku = str(row.get("Sku Code", "")).strip()
            if sku:
                categories[sku] = str(row.get("Category", "")).strip().casefold()

    wb = load_workbook(INPUT, read_only=True, data_only=True)
    ws = wb.active
    header_row, headers = read_headers(ws)
    totals = defaultdict(float)
    seen_rows = 0
    unknown_skus: set[str] = set()
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        sku = str(row[headers["sku"]] or "").strip()
        if not sku:
            continue
        qty = number(row[headers["total qty"]])
        bin_name = norm(row[headers["bin"]])
        category = categories.get(sku, "")
        if category in {"book", "books"}:
            bucket = "books"
        elif bin_name.startswith("ngp") or bin_name == "pac.p9":
            bucket = "packaging"
        else:
            bucket = "auxiliary"
        totals[bucket] += qty
        seen_rows += 1
        if sku not in categories:
            unknown_skus.add(sku)
    wb.close()
    if not seen_rows:
        raise ValueError("Inventory report contains no SKU rows; existing history was not changed.")
    snapshot_date = os.environ.get("INVENTORY_SNAPSHOT_DATE") or datetime.now().astimezone().date().isoformat()
    datetime.strptime(snapshot_date, "%Y-%m-%d")
    snap = {"date": snapshot_date,
            "total": sum(totals.values()), "books": totals["books"],
            "auxiliary": totals["auxiliary"], "packaging": totals["packaging"],
            "source_rows": seen_rows, "unmatched_sku_count": len(unknown_skus)}
    if OUTPUT.exists():
        data = json.loads(OUTPUT.read_text(encoding="utf-8"))
        snapshots = data.get("snapshots", [])
    else:
        snapshots = []
    snapshots = [s for s in snapshots if s.get("date") != snap["date"]]
    snapshots.append(snap)
    snapshots.sort(key=lambda s: s["date"])
    data = {"updated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "source": "Vinculum Inventory SKU by Bin", "snapshots": snapshots[-400:]}
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix="inventory-data-", suffix=".json", dir=OUTPUT.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.write("\n")
        os.replace(tmp, OUTPUT)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    print(f"Inventory snapshot {snap['date']} processed: rows={seen_rows}, distinct_unmatched_skus={len(unknown_skus)}")
    print("Total={total}, Books={books}, Auxiliary={auxiliary}, Packaging={packaging}".format(**snap))


if __name__ == "__main__":
    main()
