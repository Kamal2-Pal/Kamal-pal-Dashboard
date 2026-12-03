"""Validate a Vinculum Inventory SKU by Bin workbook and update daily totals."""
from __future__ import annotations

import csv
import io
import json
import os
import tempfile
import zipfile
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


def report_rows(path: Path):
    """Read the report by its file signature, not by the filename extension."""
    if zipfile.is_zipfile(path):
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            yield from wb.active.iter_rows(values_only=True)
        finally:
            wb.close()
        return

    signature = path.read_bytes()[:8]
    if signature.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        try:
            import xlrd
        except ImportError as exc:
            raise RuntimeError("Vinculum downloaded legacy .xls format; xlrd is not installed.") from exc
        workbook = xlrd.open_workbook(str(path), on_demand=True)
        try:
            sheet = workbook.sheet_by_index(0)
            for row_num in range(sheet.nrows):
                yield [sheet.cell_value(row_num, col) for col in range(sheet.ncols)]
        finally:
            workbook.release_resources()
        return

    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp1252", errors="replace")
    if text.lstrip().lower().startswith(("<!doctype html", "<html", "<head", "<body")):
        preview = " ".join(text.split())[:160]
        raise ValueError(
            "Vinculum Download control returned an HTML page instead of an Excel/CSV report: " + preview
        )
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",\t;|")
    except csv.Error:
        dialect = csv.excel
    yield from csv.reader(io.StringIO(text), dialect)


def read_headers(rows) -> tuple[int, dict[str, int]]:
    required = {"sku", "bin", "total qty"}
    for row_num, row in enumerate(rows, 1):
        if row_num > 20:
            break
        headers = {norm(v): i for i, v in enumerate(row) if v is not None}
        if required.issubset(headers):
            return row_num, headers
    raise ValueError("Inventory report must contain SKU, Bin, and Total Qty headers.")


def get_qty_and_bin(row, headers: dict[str, int], header_width: int, row_number: int):
    """Read Total Qty/Bin, correcting extra CSV cells before a trailing quantity."""
    qty_index = headers["total qty"]
    bin_index = headers["bin"]
    extra_cells = max(0, len(row) - header_width)

    # Vinculum CSV sometimes leaves commas inside an unquoted text field. When
    # Total Qty is the final header, it is safest to align from the row's end.
    if extra_cells and qty_index == header_width - 1:
        qty_parts = []
        for value in reversed(row[-(extra_cells + 1):]):
            try:
                number(value)
            except (TypeError, ValueError):
                break
            qty_parts.append(str(value).replace(",", "").strip())
        if qty_parts:
            qty = number("".join(reversed(qty_parts)))
            qty_split_cells = len(qty_parts) - 1
            bin_shift = max(0, extra_cells - qty_split_cells)
            adjusted_bin_index = bin_index + bin_shift
            if adjusted_bin_index >= len(row):
                raise ValueError(f"CSV row {row_number}: could not align Bin column after extra cells")
            bin_name = norm(row[adjusted_bin_index])
            print(
                f"CSV row {row_number}: aligned {extra_cells} extra cell(s); "
                f"Bin column={adjusted_bin_index}, Total Qty={qty}",
                flush=True,
            )
            return qty, bin_name

    try:
        qty_value = row[qty_index] if len(row) > qty_index else 0
        qty = number(qty_value)
    except (TypeError, ValueError) as exc:
        value = row[qty_index] if len(row) > qty_index else "<missing>"
        raise ValueError(
            f"CSV row {row_number}: Total Qty cell is not numeric ({value!r}); "
            f"headers map Total Qty to column {qty_index} and Bin to column {bin_index}."
        ) from exc
    bin_name = norm(row[bin_index]) if len(row) > bin_index else ""
    return qty, bin_name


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

    rows = iter(report_rows(INPUT))
    header_row, headers = read_headers(rows)
    header_width = max(headers.values()) + 1
    print(
        f"Report headers found on row {header_row}: "
        f"SKU={headers['sku']}, Bin={headers['bin']}, Total Qty={headers['total qty']}; "
        f"header width={header_width}",
        flush=True,
    )
    totals = defaultdict(float)
    seen_rows = 0
    unknown_skus: set[str] = set()
    source_row_number = header_row
    for row in rows:
        source_row_number += 1
        sku = str(row[headers["sku"]] or "").strip() if len(row) > headers["sku"] else ""
        if not sku:
            continue
        qty, bin_name = get_qty_and_bin(row, headers, header_width, source_row_number)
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
