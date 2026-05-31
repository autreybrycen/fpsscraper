import os
import platform
import re
import time

from openpyxl import load_workbook

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import WebDriverException, TimeoutException

import bs4


# CONFIGURATION
######################################################################################################################

CURR_SCRIPT_PATH = os.path.realpath(os.path.dirname(__file__))

# Input columns
FIRST_NAME_COL = 'A'
LAST_NAME_COL = 'B'
CITY_COL = 'G'   # Property City  (used for URL, gives better search results than county)
STATE_COL = 'H'  # Property State

# Output columns
PHONE_COLS = ['L', 'M', 'N', 'O', 'P']

# Paths (can be overridden via environment variables)
xlsx_path = os.environ.get("INPUT_XLSX_PATH", os.path.join(CURR_SCRIPT_PATH, "data.xlsx"))
profile_path = os.environ.get("CHROME_PROFILE_PATH", os.path.join(CURR_SCRIPT_PATH, "profile"))

# Delay between requests in seconds (avoid rate-limiting)
REQUEST_DELAY = float(os.environ.get("REQUEST_DELAY", "2"))

# Headless: auto (no DISPLAY on Linux → headless), or force via env var
_headless_env = os.environ.get("HEADLESS")
HEADLESS = (
    _headless_env.lower() in {"1", "true", "yes", "y"}
    if _headless_env is not None
    else (platform.system() == "Linux" and not os.environ.get("DISPLAY"))
)

######################################################################################################################


def find_chromedriver():
    """Return first usable chromedriver path, or None to let Selenium Manager decide."""
    candidates = [
        os.environ.get("CHROMEDRIVER_PATH"),
        os.path.join(CURR_SCRIPT_PATH, "bin", "chromedriver"),
        os.path.join(CURR_SCRIPT_PATH, "chromedriver"),
    ]
    for path in candidates:
        if path and os.path.isfile(path) and os.access(path, os.X_OK):
            return path
    return None


def find_chrome_binary():
    """Return first existing Chrome/Chromium binary path, or None for auto-detect."""
    candidates = [
        os.environ.get("CHROME_BINARY"),
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        os.path.expanduser("~/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
        "/opt/pw-browsers/chromium",
        "/usr/bin/google-chrome",
        "/usr/bin/chromium-browser",
        "/usr/bin/chromium",
    ]
    for candidate in candidates:
        if candidate and os.path.exists(candidate):
            return candidate
    return None


def open_driver():
    options = Options()

    chrome_binary = find_chrome_binary()
    if chrome_binary:
        options.binary_location = chrome_binary
        print(f"Using Chrome binary: {chrome_binary}")

    if HEADLESS:
        options.add_argument("--headless=new")
        print("Running in headless mode")

    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")
    options.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/141.0.0.0 Safari/537.36"
    )

    # Use a profile to preserve cookies/session (e.g. VPN extension state)
    if os.path.isdir(profile_path):
        options.add_argument("--user-data-dir=" + profile_path)

    chromedriver = find_chromedriver()
    if chromedriver:
        print(f"Using chromedriver: {chromedriver}")
        service = Service(executable_path=chromedriver)
    else:
        print("Using Selenium Manager to locate chromedriver")
        service = Service()

    driver = webdriver.Chrome(service=service, options=options)
    driver.set_page_load_timeout(30)
    return driver


def open_xlsx():
    wb = load_workbook(filename=xlsx_path)
    ws = wb.active
    return wb, ws


def write_phones(wb, ws, phones, row):
    for i, phone in enumerate(phones[: len(PHONE_COLS)]):
        ws[PHONE_COLS[i] + str(row)].value = phone
    wb.save(xlsx_path)


def extract_phones(page_source):
    phones = []
    try:
        soup = bs4.BeautifulSoup(page_source, "html.parser")

        # Primary: anchor tags linking to phone search (fastpeoplesearch standard markup)
        for a in soup.find_all("a", title=lambda x: x and "Search people with phone number" in x):
            phone = a.get_text(strip=True)
            if phone and phone not in phones:
                phones.append(phone)

        # Fallback: regex scan for (XXX) XXX-XXXX patterns
        if not phones:
            text = soup.get_text()
            seen = set()
            for match in re.finditer(r'\(\d{3}\) \d{3}-\d{4}', text):
                p = match.group()
                if p not in seen:
                    seen.add(p)
                    phones.append(p)

    except Exception as e:
        print(f"  Phone extraction error: {e}")
    return phones


def build_url(first_name, last_name, city, state):
    def slug(s):
        return str(s).strip().replace(" ", "-")

    return (
        "https://www.fastpeoplesearch.com/name/"
        + slug(first_name) + "-" + slug(last_name)
        + "_" + slug(city) + "-" + slug(state)
    )


def is_blocked(page_source):
    indicators = ["Access Denied", "Blocked by", "CAPTCHA", "cf-error"]
    return any(ind in page_source for ind in indicators)


def main():
    driver = open_driver()

    # Verify site is reachable
    driver.get("https://www.fastpeoplesearch.com/")
    time.sleep(3)
    if is_blocked(driver.page_source):
        print("Access blocked — enable a US VPN extension then press Enter to retry...")
        input()
        driver.get("https://www.fastpeoplesearch.com/")
        time.sleep(3)
        if is_blocked(driver.page_source):
            print("Still blocked. Exiting.")
            driver.quit()
            return 1

    wb, ws = open_xlsx()
    total_data_rows = ws.max_row - 1
    found_count = 0

    for row in range(2, ws.max_row + 1):
        try:
            first_name = ws[FIRST_NAME_COL + str(row)].value
            last_name = ws[LAST_NAME_COL + str(row)].value
            city = ws[CITY_COL + str(row)].value
            state = ws[STATE_COL + str(row)].value

            if not first_name and not last_name:
                continue
            if not city or not state:
                print(f"[{row}] {first_name} {last_name} — skipped (no city/state in columns G/H)")
                continue

            # Skip rows that already have phone data
            if ws[PHONE_COLS[0] + str(row)].value:
                continue

            url = build_url(first_name, last_name, city, state)
            print(f"[{row}/{total_data_rows + 1}] {first_name} {last_name}, {city} {state}")

            try:
                driver.get(url)
            except TimeoutException:
                print("  Page load timed out — trying with partial content")

            time.sleep(REQUEST_DELAY)

            if is_blocked(driver.page_source):
                print("  Blocked mid-run. Enable VPN and press Enter to continue...")
                input()
                driver.get(url)
                time.sleep(REQUEST_DELAY)

            phones = extract_phones(driver.page_source)
            if phones:
                print(f"  Found {len(phones)} phone(s): {', '.join(phones[:3])}")
                write_phones(wb, ws, phones, row)
                found_count += 1
            else:
                print("  No phones found")

        except Exception as e:
            print(f"[{row}] Error: {e}")
            continue

    wb.close()
    driver.quit()
    print(f"\nDone. {found_count} rows updated with phone numbers.")
    return 0


if __name__ == "__main__":
    main()
