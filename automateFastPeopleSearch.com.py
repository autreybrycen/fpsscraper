import os
import platform
import time

from openpyxl import load_workbook

from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from selenium.webdriver.chrome.options import Options
import undetected_chromedriver as uc

import bs4


# VARIABLES
######################################################################################################################

CURR_SCRIPT_PATH = os.path.realpath(os.path.dirname(__file__))
DEFAULT_CHROMEDRIVER_NAME = "chromedriver.exe" if os.name == "nt" else "chromedriver"
chromedriver_path = os.environ.get("CHROMEDRIVER_PATH", os.path.join(CURR_SCRIPT_PATH, DEFAULT_CHROMEDRIVER_NAME))
xlsx_path = os.environ.get("INPUT_XLSX_PATH", os.path.join(CURR_SCRIPT_PATH, "data.xlsx"))
profile_path = os.environ.get("CHROME_PROFILE_PATH", os.path.join(CURR_SCRIPT_PATH, "profile"))

FIRST_NAME_COL = 'A'  # (input)
LAST_NAME_COL = 'B'  # (input)
ADDRESS_COL = 'K'  # (input)
PHONEs_COLs = ['L', 'M', 'N', 'O', 'P']  # columns to output phone numbers  # (output)


######################################################################################################################


def resolve_chrome_binary():
    # Prefer explicit override, then common macOS install paths.
    candidates = [
        os.environ.get("CHROME_BINARY"),
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        os.path.expanduser("~/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
    ]
    for candidate in candidates:
        if candidate and os.path.exists(candidate):
            return candidate
    return None


def open_chrome_with_profile():
    # Create a new Chrome session with the Chrome profile

    options = Options()
    options.add_argument("--user-data-dir=" + profile_path)
    chrome_binary = resolve_chrome_binary()
    if chrome_binary:
        options.binary_location = chrome_binary

    # On macOS arm64, use Selenium by default (UC often downloads/uses incompatible binaries).
    use_uc_env = os.environ.get("USE_UNDETECTED_CHROMEDRIVER")
    if use_uc_env is None:
        use_uc = not (platform.system() == "Darwin" and platform.machine() == "arm64")
    else:
        use_uc = use_uc_env.lower() in {"1", "true", "yes", "y"}

    if use_uc:
        try:
            uc_kwargs = {"options": options}
            if os.path.exists(chromedriver_path):
                uc_kwargs["driver_executable_path"] = chromedriver_path
            driver = uc.Chrome(**uc_kwargs)
            return driver
        except (TypeError, OSError, WebDriverException) as exc:
            print(
                "undetected_chromedriver failed ("
                + str(exc)
                + "). Falling back to Selenium WebDriver."
            )
    else:
        print("Using Selenium WebDriver on macOS arm64. Set USE_UNDETECTED_CHROMEDRIVER=1 to force UC.")

    driver = webdriver.Chrome(options=options)
    return driver


def open_xlsx_file():
    # Open Excel file and return the workbook and worksheet

    wb = load_workbook(filename=xlsx_path)
    ws = wb.active
    return wb, ws


def write_phones_to_xlsx_file(wb, ws, phones, row):
    # Write phones to Excel file

    for i in range(len(phones)):
        ws[PHONEs_COLs[i] + str(row)].value = phones[i]

    wb.save(xlsx_path)


def extract_phones_from_page(page_source):
    # Extract phones from the page source and return them as a list of strings

    phones = []
    try:
        # find all phones
        soup = bs4.BeautifulSoup(page_source, "html.parser")
        # find all a tags with title containing "Call"
        a_tags = soup.find_all("a", title=lambda x: x and "Search people with phone number" in x)
        for a_tag in a_tags:
            phone = a_tag.text.strip()
            phones.append(phone)

        return phones

    except Exception as e:
        print(str(e))
        return phones


def main():
    driver = open_chrome_with_profile()  # Open Chrome with profile
    driver.get("https://www.fastpeoplesearch.com/")  # Navigate to FastPeopleSearch.com
    # if access denied, wait for user to enable vpn (only for the first time)
    if "Access Denied" in driver.page_source:
        print("Access Denied")
        time.sleep(60)  # Wait for the user to enable vpn extension
        driver.get("https://www.fastpeoplesearch.com/")  # Navigate to FastPeopleSearch.com
        if "Access Denied" in driver.page_source:
            return 1

    wb, ws = open_xlsx_file()  # Open the Excel file
    # for each row in the Excel file search for the person and write the phones to the Excel file
    for row in range(2, ws.max_row + 1):
        # try searching for this person
        try:
            first_name = ws[FIRST_NAME_COL + str(row)].value
            last_name = ws[LAST_NAME_COL + str(row)].value
            address = ws[ADDRESS_COL + str(row)].value

            if (first_name is None and last_name is None) or address is None:
                continue

            # search for this person
            first_name = str(first_name).replace(" ", "-")
            last_name = str(last_name).replace(" ", "-")
            address = str(address).replace(" ", "-")
            driver.get("https://www.fastpeoplesearch.com/name/" + first_name + "-" + last_name + "_" + address)

            # try to get all phones for this person as a list of strings
            phones = extract_phones_from_page(driver.page_source)
            if phones:
                # write phones to Excel file
                print("Found " + str(len(phones)) + " phones for " + first_name + " " + last_name)
                write_phones_to_xlsx_file(wb, ws, phones, row)
            else:
                print("No phones found for " + first_name + " " + last_name)

            # wait 1 second before searching for the next person
            time.sleep(1)

        except Exception as e:
            print(str(e))
            continue

    wb.close()
    driver.close()


if __name__ == "__main__":
    main()
