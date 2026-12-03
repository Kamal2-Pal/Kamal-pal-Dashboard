"""Download and process the daily Vinculum Inventory SKU by Bin report."""
from __future__ import annotations

import glob
import os
import shutil
import time
from pathlib import Path

from selenium import webdriver
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait

BASE = "https://physicswallah.vineretail.com/eRetailWeb/"
LOGIN_URL = BASE + "eRetailLogin.action?popup=true"
DOWNLOAD_DIR = Path("data/downloads").resolve()
REPORT_TIMEOUT = int(os.getenv("VINCULUM_REPORT_TIMEOUT", "1200"))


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


def find_pending_frame(driver):
    """Find Pending Report in any open window or nested frame.

    Vinculum can render the report list inside more than one iframe. Leave the
    driver switched into the matching frame so callers can inspect its grid.
    """
    def search_frame(depth=0):
        try:
            body = driver.find_element(By.TAG_NAME, "body").text.lower()
            if "pending report" in body or "report names" in body or "report id" in body:
                return True
        except Exception:
            pass
        if depth >= 5:
            return False
        for frame in driver.find_elements(By.TAG_NAME, "iframe"):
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
                                "return !!arguments[0].closest('tr, #exportInventorySKUBINButton');",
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


def find_report_row(driver):
    for row in driver.find_elements(By.CSS_SELECTOR, "tr.jqgrow"):
        text = " ".join(row.text.lower().split())
        if "invviewbyskubin" in text or "inv view by sku bin" in text:
            cells = [c.text.strip().upper() for c in row.find_elements(By.TAG_NAME, "td")]
            status = next((x for x in cells if x in {"SUCCESS", "PENDING", "WIP", "ERROR", "FAILED"}), "")
            return row, status
    return None, ""


def download_report(driver):
    open_pending_report(driver)
    deadline = time.time() + REPORT_TIMEOUT
    while time.time() < deadline:
        if not find_pending_frame(driver):
            time.sleep(2); continue
        row, status = find_report_row(driver)
        if row and status == "SUCCESS":
            download = row.find_elements(By.CSS_SELECTOR, "img[src*='DownloadData'],img[title*='Download'],img[alt*='Download']")
            if not download:
                download = row.find_elements(By.CSS_SELECTOR, "a,button")
            before = set(glob.glob(str(DOWNLOAD_DIR / "*")))
            if not download:
                raise RuntimeError("SUCCESS report row has no download control")
            click(driver, download[0])
            end = time.time() + 180
            while time.time() < end:
                new = [p for p in set(glob.glob(str(DOWNLOAD_DIR / "*"))) - before
                       if not p.endswith((".crdownload", ".tmp")) and os.path.isfile(p)]
                active = glob.glob(str(DOWNLOAD_DIR / "*.crdownload"))
                if new and not active:
                    path = max(new, key=os.path.getmtime)
                    target = DOWNLOAD_DIR / "inventory-report.xlsx"
                    if os.path.abspath(path) != str(target):
                        shutil.move(path, target)
                    return target
                time.sleep(1)
            raise TimeoutException("Vinculum report download timed out")
        if status in {"ERROR", "FAILED"}:
            raise RuntimeError(f"Vinculum Inventory SKU by Bin report returned {status}")
        try:
            driver.execute_script("if (typeof refreshGrid === 'function') refreshGrid();")
        except Exception:
            pass
        print(f"Report status: {status or 'waiting'}; refreshing pending reports", flush=True)
        time.sleep(10)
    raise TimeoutException("Vinculum report did not reach SUCCESS before timeout")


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
        login(driver)
        open_inventory(driver)
        report = download_report(driver)
        os.environ["INVENTORY_REPORT_FILE"] = str(report)
        import process_inventory_report
        process_inventory_report.INPUT = report
        process_inventory_report.main()
    finally:
        driver.quit()


if __name__ == "__main__":
    main()

