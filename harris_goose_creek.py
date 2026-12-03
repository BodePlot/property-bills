import undetected_chromedriver as uc
import pandas as pd
import time
import os
import re

from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from urllib.parse import quote, unquote
from brazoria import (create_folder, read_excel_file, wait_cloudflare, download_statement, with_year, not_found_reason,
                      RESULT_LINKS, BY_ACCOUNT, BY_CAD)    # same site as Brazoria


GOOSE_CREEK_URL = "https://tax.gccisd.net"
ACCOUNT_PAGE_URL = GOOSE_CREEK_URL + "/Accounts/AccountDetails?taxAccountNumber="

# Fills the search form and sends it. The page only accepts it once its Security Check (Cloudflare) has passed
SEARCH_JS = """
const form = document.querySelector("form[action*='/Search/Results']");
form.querySelector('#search-by').value = arguments[1];
form.querySelector("[name='Query.SearchText']").value = arguments[0];
HTMLFormElement.prototype.requestSubmit.call(form);
"""


def search(driver, text, field):
    """Search with the form of the site. Returns {account number: link to the account}."""
    driver.get(GOOSE_CREEK_URL + "/search")
    wait_cloudflare(driver)

    # The Security Check solves itself in a few seconds, but only with the Chrome window on screen
    try:
        WebDriverWait(driver, 30).until(lambda d: d.execute_script(
            "const t = document.querySelector(\"[name='cf-turnstile-response']\"); return t && t.value"))
    except Exception:
        raise TimeoutError("the Security Check of the search did not pass (is the Chrome window minimized?)")

    driver.execute_script(SEARCH_JS, text, str(field))
    WebDriverWait(driver, 30).until(lambda d: "/Search/Results" in d.current_url
                                    and d.execute_script("return document.readyState") == "complete")
    links = {}
    for a in driver.find_elements(By.XPATH, RESULT_LINKS):
        href = a.get_attribute("href")
        links.setdefault(unquote(href.split("taxAccountNumber=")[1].split("&")[0]), href)
    return links


def find_account_page(driver, account):
    """Link to the account page and a note on how it was found."""

    # The account page opened directly: no search, so no Security Check (works with the window minimized)
    for number in dict.fromkeys([account, re.sub(r"[\s\-]", "", account)]):
        driver.get(ACCOUNT_PAGE_URL + quote(number))
        wait_cloudflare(driver)
        if "Tax Account Number not found" not in driver.find_element(By.TAG_NAME, "body").text:
            return driver.current_url, None

    # Not an account number as it is: the search also finds the Appraisal District Number
    text = re.sub(r"[\s\-]", "", account)
    results = search(driver, text, BY_ACCOUNT)
    if text in results:
        return results[text], None

    results = search(driver, text, BY_CAD)
    if len(results) == 1:
        number, href = next(iter(results.items()))
        return href, f"Appraisal District Number, account {number}"
    if len(results) > 1:
        raise LookupError(f"{len(results)} accounts found for that number, none exact")
    raise LookupError("no account with that number")


def HA_GC_download_files(file, output_folder, tax_year=None):

    try:
        missing_acc = read_excel_file(file, sheet_name="GOOSE CREEK")
    except Exception as e:
        print(f"Error reading Excel: {e}. Verify that the excel sheet is named 'GOOSE CREEK'")
        return

    col_name = next(
        (col for col in missing_acc.columns if "collector account" in str(col).lower()), None)

    if col_name is None:
        print("Error: no column containing 'Collector Account' was found.")
        return

    missing_acc = missing_acc[col_name].dropna().str.strip()
    missing_acc = missing_acc[missing_acc != ""].drop_duplicates()

    create_folder(f'{output_folder}//pdfs//Texas//Harris Goose Creek')
    DOWNLOAD_DIR = f"{output_folder}//pdfs//Texas//Harris Goose Creek//"

    driver = uc.Chrome()
    driver.set_script_timeout(90)
    driver.implicitly_wait(1)

    not_found = []

    for account in missing_acc:

        filename = with_year(f"Harris Goose Creek Tax Statement - {account}.pdf", tax_year)
        file_path = os.path.join(DOWNLOAD_DIR, filename)
        file_path = os.path.normpath(file_path)

        if os.path.exists(file_path):
            print(f"✔ PDF already exists: {filename}")
            continue

        try:
            account_page, note = find_account_page(driver, account)
            download_statement(driver, account_page, file_path, tax_year)
            print(f"✓ Downloaded: {account}" + (f" ({note})" if note else ""))

        except Exception as e:
            reason = not_found_reason(e)
            not_found.append((str(account), reason))
            print(f"✘ Not found: {account} ({reason})")

        time.sleep(1)

    df = pd.DataFrame(not_found, columns=['Missing Accounts', 'Reason'])
    df.to_excel(os.path.join(DOWNLOAD_DIR, 'Harris Goose Creek not found.xlsx'), index = False)
    return df
