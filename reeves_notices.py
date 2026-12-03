import undetected_chromedriver as uc
import pandas as pd
import time
import os
import re
import json

from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import TimeoutException
from brazoria import year_not_found, not_found_reason


# PropID buttons of the search results (one per property)
RESULT_BUTTONS = "//div[@role='gridcell' and @col-id='pid']//button"

# Fills the search box and presses Enter the way the page (React) expects
SEARCH_JS = """
const input = document.getElementById('searchInput');
const setValue = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
setValue.call(input, arguments[0]);
input.dispatchEvent(new Event('input', {bubbles: true}));
for (const type of ['keydown', 'keypress', 'keyup'])
    input.dispatchEvent(new KeyboardEvent(type, {key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true}));
"""


def create_folder(directory):
    if not os.path.exists(directory):
        os.makedirs(directory)


def read_excel_file(file):
    """calamine reads Excel files exported from other platforms (openpyxl rejects some of their cell formats)
    and keeps every cell as text, so leading zeros are not lost. Without calamine installed, it uses openpyxl."""
    try:
        return pd.read_excel(file, engine="calamine", dtype=str)
    except Exception:
        return pd.read_excel(file, dtype=str)


def pdfs_in(folder):
    return {f for f in os.listdir(folder) if f.lower().endswith(".pdf")}


def js_click(driver, element):
    """Click that also works with the Chrome window minimized or covered (a normal click needs the page drawn)."""
    driver.execute_script("arguments[0].click();", element)


def notice_name(prefix, account, tax_year=None):
    """With a tax year the year goes in the name: a PDF of another year doesn't count as already downloaded."""
    year = f" ({tax_year})" if tax_year else ""
    return f"{prefix} - {account}{year}.pdf"


def open_tax_year(driver, tax_year):
    """After the PropID click: the same property page, of the tax year asked for.
    The page address ends in the year (/property-detail/<PropID>/<year>), the same as choosing it in the year list."""
    WebDriverWait(driver, 15).until(lambda d: re.search(r"/property-detail/[^/?#]+/\d{4}", d.current_url))
    # The year the site opens: its newest one, the "last statement" when the year asked for has nothing
    site_year = re.search(r"/property-detail/[^/?#]+/(\d{4})", driver.current_url).group(1)
    driver.get(re.sub(r"(/property-detail/[^/?#]+/)\d{4}", rf"\g<1>{tax_year}", driver.current_url))

    # A year with data shows the property ("Property ID: ..."); a year without it, only the district's details
    try:
        WebDriverWait(driver, 20).until(
            lambda d: "Property ID:" in d.find_element(By.TAG_NAME, "body").get_attribute("innerText"))
    except TimeoutException:
        raise LookupError(year_not_found(tax_year, site_year))


def check_card_year(folder, downloaded, tax_year):
    """The site names the report "<PropID>-<year>-Card.pdf": with a tax year, only a report of that year is kept."""
    if tax_year and f"-{tax_year}-Card" not in downloaded:
        os.remove(os.path.join(folder, downloaded))
        raise LookupError(f"{year_not_found(tax_year)}: the site gave {downloaded}")


def RV_download_files(file, output_folder, tax_year=None):


    try:
        missing_acc = read_excel_file(file)
    except Exception as e:
        print(f"Error reading the Excel file: {e}")
        return

    col_name = next(
        (col for col in missing_acc.columns if "collector account" in str(col).lower()), None)

    if col_name is None:
        print("Error: no column containing 'Collector Account' was found.")
        return

    missing_acc = missing_acc[col_name].dropna().str.strip()
    missing_acc = missing_acc[missing_acc != ""].drop_duplicates()

    create_folder(f'{output_folder}//pdfs//Texas//Reeves Notices')
    DOWNLOAD_DIR = f"{output_folder}//pdfs//Texas//Reeves Notices//"

    options = uc.ChromeOptions()

    options.add_experimental_option("prefs", {
    "download.default_directory": os.path.abspath(DOWNLOAD_DIR),
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "plugins.always_open_pdf_externally": True,})

    driver = uc.Chrome(options=options)
    # Reeves County Appraisal District website
    reeves_county_url = "https://reeves-cad.org/property-search"
    driver.implicitly_wait(4)

    not_found = []

    for account in missing_acc:

        filename = notice_name("Reeves Tax Statement", account, tax_year)
        file_path = os.path.join(DOWNLOAD_DIR, filename)
        file_path = os.path.normpath(file_path)

        if os.path.exists(file_path):
            print(f"✔ PDF already exists: {filename}")
            continue

        try:
            # Fresh search page for every account: no results left from the previous one
            driver.get(reeves_county_url)
            WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.ID, "searchInput")))

            # Search sent with JavaScript: keys are lost when the Chrome window is minimized or covered.
            # While the page is still starting it can ignore the search, so it is tried twice.
            buttons = []
            for attempt in range(2):
                time.sleep(1)
                driver.execute_script(SEARCH_JS, account)
                try:
                    buttons = WebDriverWait(driver, 10).until(
                        lambda d: d.find_elements(By.XPATH, RESULT_BUTTONS))
                    break
                except TimeoutException:
                    pass

            # The PropID button of the result. Searching by GEO ID also gives a single result
            if not buttons:
                raise LookupError("no property with that number")

            matches = [b for b in buttons if b.text.strip() == account]
            if matches:
                prop_id = matches[0]
            elif len(buttons) == 1:
                prop_id = buttons[0]
            else:
                raise LookupError(f"{len(buttons)} properties found, none with PropID {account}")
            js_click(driver, prop_id)

            # Without a tax year: the year the site opens (its newest)
            if tax_year:
                open_tax_year(driver, tax_year)

            print_button = WebDriverWait(driver, 15).until(EC.presence_of_element_located(
            (By.XPATH, "//button[normalize-space()='Print']")))
            js_click(driver, print_button)
            time.sleep(0.5)

            li_print = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.XPATH, "//li[@role='menuitem' and contains(., 'Print Summary Report to PDF')]")))

            before = pdfs_in(DOWNLOAD_DIR)
            js_click(driver, li_print)

            # Only "Downloaded" when the PDF really arrived (the site names it "<PropID>-<year>-Card.pdf")
            for _ in range(60):
                new_pdfs = pdfs_in(DOWNLOAD_DIR) - before
                if new_pdfs:
                    break
                time.sleep(1)
            else:
                raise TimeoutError("the summary report PDF did not download")

            downloaded = max(new_pdfs, key=lambda f: os.path.getmtime(os.path.join(DOWNLOAD_DIR, f)))
            check_card_year(DOWNLOAD_DIR, downloaded, tax_year)
            os.replace(os.path.join(DOWNLOAD_DIR, downloaded), file_path)

            print(f"✓ Downloaded: {account}")
            time.sleep(1)

        except Exception as e:

            reason = not_found_reason(e)
            not_found.append((str(account), reason))
            print(f"✘ Not found: {account} ({reason})")

    df = pd.DataFrame(not_found, columns=['Missing Accounts', 'Reason'])
    df.to_excel(os.path.join(DOWNLOAD_DIR, 'Reeves Notices not found.xlsx'), index = False)
    return df
