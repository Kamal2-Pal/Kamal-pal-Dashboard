
"""Download and process the daily Vinculum inventory and ageing reports."""
from __future__ import annotations

import glob
import os
import re
import shutil
import time
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from selenium import webdriver
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait

BASE = "https://physicswallah.vineretail.com/eRetailWeb/"
LOGIN_URL = BASE + "eRetailLogin.action?popup=true"
DOWNLOAD_DIR = Path("data/downloads").resolve()
REPORT_TIMEOUT = int(os.getenv("VINCULUM_REPORT_TIMEOUT", "300"))


def click(driver, element):
    driver.execute_script("arguments[0].click()", element)


def switch_content_with(driver, selector: str, timeout=25):
    """Switch into the page/iframe (including nested iframes) containing selector."""
    def search_current_frame(depth=0):
        if driver.find_elements(By.CSS_SELECTOR, selector):
            return True
        if depth >= 5:
            return False
        for frame in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(frame)
                if search_current_frame(depth + 1):
                    return True
                driver.switch_to.parent_frame()
            except Exception:
                try:
                    driver.switch_to.parent_frame()
                except Exception:
                    driver.switch_to.default_content()
        return False

    end = time.time() + timeout
    while time.time() < end:
        driver.switch_to.default_content()
        try:
            if search_current_frame():
                return
        except Exception:
            pass
        time.sleep(1)
    driver.switch_to.default_content()
    raise TimeoutException(f"Could not find {selector} in page/iframes")


def login(driver):
    username = os.environ.get("VINCULUM_USERNAME", "").strip()
    password = os.environ.get("VINCULUM_PASSWORD", "")
    if not username or not password:
        raise RuntimeError("VINCULUM_USERNAME and VINCULUM_PASSWORD secrets are required")
    driver.get(LOGIN_URL)
    time.sleep(3)
    try:
        alert = WebDriverWait(driver, 5).until(lambda d: d.switch_to.alert)
        alert.accept()
    except Exception:
        pass
    user_fields = driver.find_elements(By.CSS_SELECTOR,
        "#userName,#username,input[name='username'],input[type='email'],input[type='text']")
    pass_fields = driver.find_elements(By.CSS_SELECTOR,
        "#password,input[name='password'],input[type='password']")
    visible_user = next((x for x in user_fields if x.is_displayed()), None)
    visible_pass = next((x for x in pass_fields if x.is_displayed()), None)
    if visible_user and visible_pass:
        visible_user.clear(); visible_user.send_keys(username)
        visible_pass.clear(); visible_pass.send_keys(password)
        buttons = driver.find_elements(By.CSS_SELECTOR,
            "input[onclick*='doLoginJS'],#loginButton,button[type='submit'],input[type='submit']")
        if not buttons:
            raise RuntimeError("Vinculum login submit button was not found")
        click(driver, buttons[0])
    deadline = time.time() + 60
    while time.time() < deadline:
        try:
            alert = driver.switch_to.alert
            alert.accept()
        except Exception:
            pass
        if "selcompanylocationbs.action" in driver.current_url.lower():
            return
        time.sleep(1)
    raise RuntimeError("Vinculum login did not reach the company/location screen")


def open_inventory(driver):
    print("Opening WMS > Inventory View", flush=True)
    switch_content_with(driver, "a[onclick*=inventoryViewBS]", timeout=45)
    menu_link = driver.find_element(By.CSS_SELECTOR, "a[onclick*=inventoryViewBS]")
    click(driver, menu_link)
    switch_content_with(driver, "#bySkuBinLabel", timeout=45)
    click(driver, driver.find_element(By.ID, "bySkuBinLabel"))
    switch_content_with(driver, "#searchInventorySKUBINButton", timeout=30)
    WebDriverWait(driver, 20).until(lambda d: d.find_element(By.ID, "searchInventorySKUBINButton").is_displayed())
    click(driver, driver.find_element(By.ID, "searchInventorySKUBINButton"))
    print("Inventory search submitted; waiting for Export", flush=True)
    WebDriverWait(driver, 90).until(lambda d: d.find_element(By.ID, "exportInventorySKUBINButton").is_enabled())
    click(driver, driver.find_element(By.ID, "exportInventorySKUBINButton"))
    print("Inventory SKU by Bin export requested", flush=True)


def open_inventory_ageing(driver):
    """Search and export the Inventory Ageing report using its Vinculum controls."""
    print("Opening Reports > Inventory > Inventory Ageing", flush=True)
    switch_content_with(driver, "a[onclick*=displayInventoryAgeingBS]", timeout=45)
    click(driver, driver.find_element(By.CSS_SELECTOR, "a[onclick*=displayInventoryAgeingBS]"))
    switch_content_with(driver, "#SearchBtn", timeout=45)
    WebDriverWait(driver, 30).until(lambda d: d.find_element(By.ID, "SearchBtn").is_displayed())
    click(driver, driver.find_element(By.ID, "SearchBtn"))
    print("Inventory Ageing search submitted; waiting for Export", flush=True)
    WebDriverWait(driver, 90).until(
        lambda d: d.find_element(By.ID, "btnExportButtonID").is_displayed()
        and d.find_element(By.ID, "btnExportButtonID").is_enabled()
    )
    click(driver, driver.find_element(By.ID, "btnExportButtonID"))
    print("Inventory Ageing export requested", flush=True)


def find_pending_frame(driver):
    """Find Pending Report in any open window or nested frame.

    Vinculum can render the report list inside more than one iframe. Leave the
    driver switched into the matching frame so callers can inspect its grid.
    """
    def search_frame(depth=0):
        try:
            body = driver.find_element(By.TAG_NAME, "body").text.lower()
            refresh_controls = driver.find_elements(
                By.CSS_SELECTOR,
                "a[onclick*='refreshGrid'], [onclick*='refreshGrid'], img[src*='cm_refresh']",
            )
            if "pending report" in body or ("report names" in body and refresh_controls):
                return True
        except Exception:
            pass
        if depth >= 6:
            return False
        try:
            frames = driver.find_elements(By.TAG_NAME, "iframe")
        except Exception:
            frames = []
        for frame in frames:
            try:
                driver.switch_to.frame(frame)
                if search_frame(depth + 1):
                    return True
                driver.switch_to.parent_frame()
            except Exception:
                try:
                    driver.switch_to.parent_frame()
                except Exception:
                    driver.switch_to.default_content()
        return False

    for handle in driver.window_handles:
        try:
            driver.switch_to.window(handle)
            driver.switch_to.default_content()
            if search_frame():
                return True
        except Exception:
            continue
    driver.switch_to.default_content()
    return False


def open_pending_report(driver, timeout=45):
    """Open Vinculum's Pending Report screen after requesting an export.

    Some Vinculum screens open this automatically; others require the header
    download/report icon. First look for an explicit route/action, then a
    clearly labelled report/download control, and verify the report list before
    continuing.
    """
    deadline = time.time() + timeout
    clicked = False
    while time.time() < deadline:
        if find_pending_frame(driver):
            print("Pending Report page detected", flush=True)
            return
        if not clicked:
            for handle in driver.window_handles:
                try:
                    driver.switch_to.window(handle)
                    driver.switch_to.default_content()
                    candidates = driver.find_elements(
                        By.CSS_SELECTOR,
                        "a, button, [role='button'], label, img, i, span"
                    )
                    scored = []
                    for element in candidates:
                        try:
                            if not element.is_displayed():
                                continue
                            # The inventory results grid also uses jqGrid rows
                            # and a fa-download icon for Export. Never mistake
                            # that control for Pending Report navigation.
                            inside_data_grid = driver.execute_script(
                                "return !!arguments[0].closest('tr, #exportInventorySKUBINButton, #btnExportButtonID');",
                                element,
                            )
                            if inside_data_grid:
                                continue
                            meta = " ".join((element.get_attribute(name) or "") for name in (
                                "href", "onclick", "title", "aria-label", "alt", "class"
                            ))
                            meta += " " + (element.text or "")
                            meta = " ".join(meta.lower().split())
                            score = 0
                            if "pendingdisplay" in meta or "pending report" in meta or "pendingreport" in meta:
                                score = 100
                            elif "report" in meta and any(word in meta for word in ("download", "view", "status")):
                                score = 80
                            elif "download" in meta and ("fa-download" in meta or element.tag_name in {"a", "button", "img"}):
                                score = 50
                            if score:
                                scored.append((score, element))
                        except Exception:
                            continue
                    if scored:
                        scored.sort(key=lambda item: item[0], reverse=True)
                        click(driver, scored[0][1])
                        clicked = True
                        print("Clicked Vinculum report/download navigation; waiting for Pending Report", flush=True)
                        break
                except Exception:
                    continue
        time.sleep(2)
    raise TimeoutException(
        "Pending Report page was not found after export. The report navigation control may need a more specific selector."
    )


def report_request_date_matches(cells, expected_date):
    """Return whether Pending Report's request date is the expected India date."""
    if not expected_date:
        return True
    if len(cells) < 3:
        return False

    request_date = cells[3].strip()
    match = re.search(r"\b(\d{1,2}/\d{1,2}/\d{4})\b", request_date)
    if match:
        try:
            parsed = datetime.strptime(match.group(1), "%d/%m/%Y").date().isoformat()
            return parsed == expected_date
        except ValueError:
            return False

    match = re.search(r"\b(\d{4}-\d{1,2}-\d{1,2})\b", request_date)
    if match:
        try:
            parsed = datetime.strptime(match.group(1), "%Y-%m-%d").date().isoformat()
            return parsed == expected_date
        except ValueError:
            return False
    return False


def find_report_row(driver, report_terms, expected_date=None):
    """Find an exact-date report row and collect diagnostics from every frame."""
    selectors = "tr.jqgrow, tr[role='row'], table.table-bordered tbody tr, table tbody tr"
    diagnostics = []

    def search_frame(depth=0):
        try:
            for row in driver.find_elements(By.CSS_SELECTOR, selectors):
                try:
                    cells = [" ".join(c.text.split()) for c in row.find_elements(By.TAG_NAME, "td")]
                    if not cells:
                        continue
                    normalized = "".join(
                        ch for ch in " ".join(cells).lower() if ch.isalnum()
                    )
                    if not any(term in normalized for term in report_terms):
                        continue
                    status = next(
                        (cell.upper() for cell in cells
                         if cell.strip().upper() in {"SUCCESS", "PENDING", "WIP", "ERROR", "FAILED"}),
                        "",
                    )
                    request_date = cells[2] if len(cells) > 2 else "<missing>"
                    row_summary = " | ".join(cells)
                    if not report_request_date_matches(cells, expected_date):
                        diagnostics.append(
                            f"report-name match rejected by date: request_date={request_date!r}; "
                            f"status={status or '<unknown>'}; row={row_summary}"
                        )
                        continue
                    return row, status
                except Exception:
                    continue
        except Exception:
            pass
        if depth >= 6:
            return None, ""
        try:
            frames = driver.find_elements(By.TAG_NAME, "iframe")
        except Exception:
            frames = []
        for frame in frames:
            try:
                driver.switch_to.frame(frame)
                found = search_frame(depth + 1)
                if found[0]:
                    return found
                driver.switch_to.parent_frame()
            except Exception:
                try:
                    driver.switch_to.parent_frame()
                except Exception:
                    driver.switch_to.default_content()
        return None, ""

    for handle in driver.window_handles:
        try:
            driver.switch_to.window(handle)
            driver.switch_to.default_content()
            found = search_frame()
            if found[0]:
                return found[0], found[1], list(dict.fromkeys(diagnostics))
        except Exception:
            continue
    driver.switch_to.default_content()
    # Keep diagnostics concise when the same grid is reachable through more than one handle.
    return None, "", list(dict.fromkeys(diagnostics))


def refresh_pending_reports(driver):
    """Click Vinculum's visible refresh control, searching all windows/frames."""
    selectors = (
        "a[onclick*='refreshGrid']",
        "button[onclick*='refreshGrid']",
        "[role='button'][onclick*='refreshGrid']",
        "#refreshBtn",
        "img[src*='cm_refresh']",
        "a[title='Refresh']",
        "button[title='Refresh']",
    )

    def search_and_click(depth=0):
        for selector in selectors:
            try:
                for element in driver.find_elements(By.CSS_SELECTOR, selector):
                    if not element.is_displayed():
                        continue
                    target = element
                    if element.tag_name.lower() == "img":
                        try:
                            parent = element.find_element(By.XPATH, "./ancestor::a[1]")
                            if parent.is_displayed():
                                target = parent
                        except Exception:
                            pass
                    click(driver, target)
                    print(f"Clicked Pending Report Refresh control ({selector})", flush=True)
                    return True
            except Exception:
                continue
        if depth >= 6:
            return False
        try:
            frames = driver.find_elements(By.TAG_NAME, "iframe")
        except Exception:
            frames = []
        for frame in frames:
            try:
                driver.switch_to.frame(frame)
                if search_and_click(depth + 1):
                    return True
                driver.switch_to.parent_frame()
            except Exception:
                try:
                    driver.switch_to.parent_frame()
                except Exception:
                    driver.switch_to.default_content()
        return False

    for handle in driver.window_handles:
        try:
            driver.switch_to.window(handle)
            driver.switch_to.default_content()
            if search_and_click():
                return
        except Exception:
            continue
    raise RuntimeError("Pending Report opened, but its visible Refresh control was not found")


def download_report(driver, report_label, report_terms, filename, expected_date=None):
    open_pending_report(driver)
    deadline = time.time() + REPORT_TIMEOUT
    while time.time() < deadline:
        # The user flow is: press Refresh, then look for the row's Download icon.
        refresh_pending_reports(driver)
        time.sleep(3)
        if not find_pending_frame(driver):
            print("Pending Report frame not found; retrying navigation", flush=True)
            time.sleep(2); continue
        row, status, report_diagnostics = find_report_row(driver, report_terms, expected_date)
        if row:
            print(f"{report_label} report row: {' '.join(row.text.split())}", flush=True)
            download = row.find_elements(By.CSS_SELECTOR, "img[src*='DownloadData'],img[title*='Download'],img[alt*='Download']")
            if download:
                image = download[0]
                for ancestor_tag in ("a", "label", "button"):
                    try:
                        parent = image.find_element(By.XPATH, f"./ancestor::{ancestor_tag}[1]")
                        if parent.get_attribute("href") or parent.get_attribute("onclick"):
                            download = [parent]
                            break
                    except Exception:
                        continue
            if not download:
                download = row.find_elements(
                    By.CSS_SELECTOR,
                    "a[title*='Download'],button[title*='Download'],"
                    "a[onclick*='download'],button[onclick*='download'],"
                    "label[href*='javascript:loadReport'],label[href*='javascript:download']",
                )
            download = [element for element in download if element.is_displayed()]
            if status == "SUCCESS":
                print("Report status is SUCCESS; checking its Download control", flush=True)
            if status == "SUCCESS" and download:
                print(f"Download control appeared for {report_label}; clicking it", flush=True)
                before = set(glob.glob(str(DOWNLOAD_DIR / "*")))
                click(driver, download[0])
                end = time.time() + 180
                while time.time() < end:
                    new = [p for p in set(glob.glob(str(DOWNLOAD_DIR / "*"))) - before
                           if not p.endswith((".crdownload", ".tmp")) and os.path.isfile(p)]
                    active = glob.glob(str(DOWNLOAD_DIR / "*.crdownload"))
                    if new and not active:
                        path = max(new, key=os.path.getmtime)
                        suffix = Path(path).suffix.lower() or ".download"
                        target = DOWNLOAD_DIR / f"{filename}{suffix}"
                        if os.path.abspath(path) != str(target):
                            shutil.move(path, target)
                        print(f"Vinculum report downloaded as {target.name} ({target.stat().st_size} bytes)", flush=True)
                        return target
                    time.sleep(1)
                raise TimeoutException(f"Vinculum {report_label} download timed out after clicking its Download control")
            if status in {"ERROR", "FAILED"}:
                raise RuntimeError(f"Vinculum {report_label} report returned {status}")
        else:
            if report_diagnostics:
                print(
                    f"{report_label} row is listed, but none matched India date {expected_date}: "
                    + " || ".join(report_diagnostics[:5]),
                    flush=True,
                )
            else:
                print(
                    f"{report_label} report-name row is absent from the Pending Report grid "
                    f"after refresh; no matching report rows were found in the page frames.",
                    flush=True,
                )
        time.sleep(5)
    raise TimeoutException(f"Vinculum {report_label} report did not reach SUCCESS before timeout")


def main():
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
    for old in DOWNLOAD_DIR.iterdir():
        if old.is_file(): old.unlink()
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new"); options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage"); options.add_argument("--window-size=1920,1080")
    options.add_experimental_option("prefs", {"download.default_directory": str(DOWNLOAD_DIR),
        "download.prompt_for_download": False, "directory_upgrade": True, "safebrowsing.enabled": True})
    driver = webdriver.Chrome(options=options)
    try:
        driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": str(DOWNLOAD_DIR)})
        run_date = datetime.now(ZoneInfo("Asia/Kolkata")).date().isoformat()
        os.environ["INVENTORY_SNAPSHOT_DATE"] = run_date
        print(f"Using India report date {run_date}; only downloading Vinculum rows requested on this date", flush=True)
        login(driver)
        open_inventory(driver)
        report = download_report(
            driver,
            "Inventory SKU by Bin",
            ("invviewbyskubin",),
            "inventory-report",
            expected_date=run_date,
        )
        os.environ["INVENTORY_REPORT_FILE"] = str(report)
        import process_inventory_report
        process_inventory_report.INPUT = report
        process_inventory_report.main()

        open_inventory_ageing(driver)
        ageing_report = download_report(
            driver,
            "Inventory Ageing",
            ("inventoryageing", "inventoryaging", "invageing", "invaging"),
            "inventory-ageing-report",
            expected_date=run_date,
        )
        os.environ["INVENTORY_AGEING_REPORT_FILE"] = str(ageing_report)
        import process_inventory_ageing_report
        process_inventory_ageing_report.INPUT = ageing_report
        process_inventory_ageing_report.main()
    finally:
        driver.quit()


if __name__ == "__main__":
    main()

