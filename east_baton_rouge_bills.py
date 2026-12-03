import undetected_chromedriver as uc


import pandas as pd
import time
import os
import base64
import json

from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from brazoria import year_not_found, not_found_reason


RESULT_ROWS = "/html/body/div[1]/div[3]/div[2]/table/tbody/tr"
POPUP_BODY = "/html/body/div[5]/div[2]"
PRINT_LINK = "/html/body/div[5]/div[2]/div/div/div[2]/a"
SEARCH_URL = "https://snstaxpayments.com/ebr?terms=yes"
PARCEL_RADIO = "/html/body/div[1]/div[3]/form/div/div/div[1]/div[2]/label/input"
SEARCH_FIELD = "/html/body/div[1]/div[3]/form/div/div/div[2]/div[1]/div/input"
SEARCH_BUTTON = "/html/body/div[1]/div[3]/form/div/div/div[2]/button"

# Fills the search and sends it. With JavaScript: typing and clicks are lost
# when the Chrome window is minimized or covered
SEARCH_JS = """
const [radio, field, button, value] = arguments;
radio.click();
field.value = value;
field.dispatchEvent(new Event('input', {bubbles: true}));
field.dispatchEvent(new Event('change', {bubbles: true}));
button.click();
"""


def create_folder(directory):
    if not os.path.exists(directory):
        os.makedirs(directory)


def normalize_account(account):
    """The site stores parcels without prefix or leading zeros: 'P3053253' -> '3053253', '0301949' -> '301949'."""
    return str(account).strip().lstrip("Pp").lstrip("0")


# The waits ask the page with JavaScript: while the element isn't there they get null/false instead of an
# exception (Selenium ignores it, but the VS Code debugger stops on each one)
FIND_JS = "const find = x => document.evaluate(x, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;"

# Click that also works with the Chrome window minimized or covered (a normal click needs the page drawn)
CLICK_JS = FIND_JS + """
const button = find(arguments[0]);
if (button) button.click();
return !!button;
"""

# Link of the bill, once the popup shows this account
BILL_URL_JS = FIND_JS + """
const popup = find(arguments[0]), link = find(arguments[1]);
return popup && link && popup.textContent.includes(arguments[2]) ? link.href : null;
"""

PAGE_HAS_JS = "return !!document.body && document.body.textContent.includes(arguments[0]);"

# Tax Year select of the search page (2026 to 1990). False if the site has no such year
SET_YEAR_JS = """
const select = document.getElementById('taxyear');
if (!select || ![...select.options].some(o => o.value === arguments[0])) return false;
select.value = arguments[0];
select.dispatchEvent(new Event('change', {bubbles: true}));
return true;
"""

# "Tax Year 2026" in the popup / bill. In the page it is "Tax Year\n      2026": spaces and line breaks as one space
SHOWS_YEAR_JS = FIND_JS + """
const box = arguments[0] ? find(arguments[0]) : document.body;
return !!box && box.textContent.replace(/\\s+/g, ' ').includes('Tax Year ' + arguments[1]);
"""


YEARS_JS = "const s = document.getElementById('taxyear'); return s ? [...s.options].map(o => o.value) : [];"
EXISTS_JS = FIND_JS + "return !!find(arguments[0]);"

# Years searched back to find the last bill of a parcel without a bill of the tax year asked for
LAST_YEAR_TRIES = 3


def search_parcel(driver, search_value, year=None):
    """Search page with the parcel searched in that year (without a year: the site's newest).
    False if the year is not in the site's list."""
    # Search page fresh for every search, all in the same tab: a new tab brings the window to the front
    driver.get(SEARCH_URL)
    WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.XPATH, SEARCH_BUTTON)))
    if year and not driver.execute_script(SET_YEAR_JS, str(year)):
        return False
    driver.execute_script(SEARCH_JS, *[driver.find_element(By.XPATH, x) for x in (PARCEL_RADIO, SEARCH_FIELD, SEARCH_BUTTON)], search_value)
    return True


def last_bill_year(driver, search_value, view_button, tax_year):
    """Newest year with a bill of the parcel, among the newest years of the site (None if none of them has one)."""
    years = [y for y in driver.execute_script(YEARS_JS) if y != str(tax_year)][:LAST_YEAR_TRIES]
    for year in years:
        search_parcel(driver, search_value, year)
        try:
            wait_js(driver, EXISTS_JS, view_button, timeout=10)
            return year
        except TimeoutException:
            pass
    return None


def statement_name(account, tax_year=None):
    """With a tax year the year goes in the name: a PDF of another year doesn't count as already downloaded."""
    year = f" ({tax_year})" if tax_year else ""
    return f"East Baton Rouge Tax Statement - {account}{year}.pdf"


def wait_js(driver, script, *args, timeout=15):
    return WebDriverWait(driver, timeout).until(lambda d: d.execute_script(script, *args))


def download_baton_rouge(driver, file_path):

    pdf_url = driver.current_url
    pdf_url = 'https://snstaxpayments.com/ebr/Home/DetailsNewPage?id=6737727&guid=e8fe81ce-8cbb-44cb-a85b-8eb7d85ee850'
    pdf_base64 = driver.execute_async_script("""
        const callback = arguments[arguments.length - 1];
        fetch(arguments[0])
            .then(r => r.arrayBuffer())
            .then(buf => {
                const bytes = new Uint8Array(buf);
                let binary = '';
                bytes.forEach(b => binary += String.fromCharCode(b));
                callback(btoa(binary));
            });
    """, pdf_url)

    with open(file_path, "wb") as f:
        f.write(base64.b64decode(pdf_base64))


def EBR_B_download_files(file, output_folder, tax_year=None):

    try:
        # dtype=str keeps the leading zeros of the accounts
        missing_acc = pd.read_excel(file, dtype=str)
    except Exception as e:
        print(f"Error reading excel file: {e}")
        return

    col_name = next(
        (col for col in missing_acc.columns if "collector account" in col.lower()), None)

    cc_name = next(
        (col for col in missing_acc.columns if "company code" in col.lower()), None)

    if col_name is None:
        print("Error: no column containing 'Collector Account' was found.")
        return
    if cc_name is None:
        print("Error: no column containing 'Company Code' was found.")
        return

    missing_acc[cc_name] = (missing_acc[cc_name].astype(str).str.strip().str.zfill(4))
    missing_acc[col_name] = missing_acc[col_name].str.strip()

    missing_acc = missing_acc.dropna(subset=[col_name])
    missing_acc = missing_acc[[cc_name, col_name]]
    missing_acc = missing_acc.drop_duplicates()

    create_folder(f'{output_folder}//pdfs//Louisiana//East Baton Rouge')
    BASE_DOWNLOAD_DIR = f"{output_folder}//pdfs//Louisiana//East Baton Rouge//"

    driver = uc.Chrome()

    try:
        # The bill calls window.print() on load, and Chrome rejects printToPDF while that
        # preview is open ("Page is already being printed")
        driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {"source": "window.print = () => {};"})

        not_found = []

        for company_code, account in missing_acc.itertuples(index=False, name=None):

            # Carpeta por company code, ej: "East Baton Rouge CC4085, Louisiana"
            cc_folder_name = f"East Baton Rouge RU{company_code}, Louisiana"
            cc_folder_path = os.path.join(BASE_DOWNLOAD_DIR, cc_folder_name)
            create_folder(cc_folder_path)

            filename = statement_name(account, tax_year)
            file_path = os.path.join(cc_folder_path, filename)
            file_path = os.path.normpath(file_path)

            if os.path.exists(file_path):
                print(f"✔ PDF already exists: {filename}")
                continue

            search_value = normalize_account(account)

            try:
                # Only the row of this account. No row (or a year the site doesn't list): no bill that year
                view_button = f"{RESULT_ROWS}[td[2][normalize-space()='{search_value}']]//button[contains(text(), 'View')]"

                # Without a tax year the site searches its newest year (the select comes on it)
                try:
                    if not search_parcel(driver, search_value, tax_year):
                        raise TimeoutException()
                    wait_js(driver, CLICK_JS, view_button)
                except TimeoutException:
                    if not tax_year:
                        raise LookupError("no bill for this parcel")
                    raise LookupError(year_not_found(tax_year, last_bill_year(driver, search_value, view_button, tax_year)))

                # The popup of this account, with the link of its bill
                bill_url = wait_js(driver, BILL_URL_JS, POPUP_BODY, PRINT_LINK, search_value)
                if tax_year and not driver.execute_script(SHOWS_YEAR_JS, POPUP_BODY, str(tax_year)):
                    raise LookupError(f"{year_not_found(tax_year)}: the site showed a bill of another year")
                driver.get(bill_url)

                # Don't save a PDF that isn't from this account
                wait_js(driver, PAGE_HAS_JS, search_value)
                time.sleep(0.8)
                if tax_year and not driver.execute_script(SHOWS_YEAR_JS, None, str(tax_year)):
                    raise LookupError(f"{year_not_found(tax_year)}: the site showed a bill of another year")

                pdf = driver.execute_cdp_cmd(
                    "Page.printToPDF",
                    {
                        "printBackground": True,
                        "landscape": False,
                        "paperWidth": 11.7,
                        "paperHeight": 16.5,})

                with open(file_path, "wb") as f:
                    f.write(base64.b64decode(pdf["data"]))

                print(f"✓ Downloaded: {account}")

            except Exception as e:
                reason = not_found_reason(e)
                not_found.append((str(account), reason))
                print(f"✘ Not found: {account} ({reason})")

                # If Chrome was closed this raises: the run stops instead of marking the rest as not found
                driver.current_window_handle

    finally:
        driver.quit()

    df = pd.DataFrame(not_found, columns=['Missing Accounts', 'Reason'])
    df.to_excel(os.path.join(BASE_DOWNLOAD_DIR, 'East Baton Rouge not found.xlsx'), index=False)
    return df
