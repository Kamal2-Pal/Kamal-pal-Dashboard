"""Send the latest inventory snapshot to the authorized Apps Script web app."""
from __future__ import annotations

import json
import os
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent
DATA_FILE = ROOT / "inventory-data.json"


def main() -> None:
    webapp_url = os.environ.get("INVENTORY_GSHEET_WEBAPP_URL", "").strip()
    token = os.environ.get("INVENTORY_WEBHOOK_TOKEN", "").strip()
    if not webapp_url:
        raise RuntimeError("Missing INVENTORY_GSHEET_WEBAPP_URL GitHub secret.")
    if not token:
        raise RuntimeError("Missing INVENTORY_WEBHOOK_TOKEN GitHub secret.")
    if not DATA_FILE.is_file():
        raise FileNotFoundError(f"Inventory snapshot file not found: {DATA_FILE}")

    data = json.loads(DATA_FILE.read_text(encoding="utf-8"))
    snapshots = data.get("snapshots", [])
    if not snapshots:
        raise RuntimeError("Inventory snapshot file contains no daily snapshots.")

    # The processor writes the latest report as the newest dated snapshot.
    # Use that date so the workflow is not affected by the runner's UTC timezone.
    snapshot = max(snapshots, key=lambda item: item.get("date", ""))
    payload = {"token": token, "snapshot": snapshot}

    try:
        response = requests.post(webapp_url, json=payload, timeout=90, allow_redirects=True)
        response.raise_for_status()
        result = response.json()
    except requests.RequestException as exc:
        raise RuntimeError(f"Could not send the inventory snapshot to Apps Script: {exc}") from exc
    except ValueError as exc:
        preview = response.text[:250] if "response" in locals() else "<no response>"
        raise RuntimeError(
            f"Apps Script did not return JSON. Check that the web app is deployed for external access. "
            f"Response starts with: {preview!r}"
        ) from exc

    if result.get("ok") is not True:
        raise RuntimeError(f"Apps Script rejected the update: {result.get('error', 'unknown error')}")

    print(
        f"Google Sheet updated: {result.get('range')} for {result.get('date')}; "
        f"Total={result.get('total')}, Books={result.get('books')}, "
        f"Auxiliary={result.get('auxiliary')}, Packaging={result.get('packaging')}, "
        f"Aged 0-30={result.get('aged_0_30')}, Aged 31-60={result.get('aged_31_60')}, "
        f"Aged 61-120={result.get('aged_61_120')}, Aged 120+={result.get('aged_120_plus')}"
    )


if __name__ == "__main__":
    main()
