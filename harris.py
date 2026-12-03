import pandas as pd
import time
import os
import re
import undetected_chromedriver as uc

from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from urllib.parse import urljoin
from brazoria import create_folder, read_excel_file, download_brazoria, with_year, not_found_reason    # download_brazoria: fetch + PDF check


# Constants
# URL = "https://hcad.org/property-search/property-search"
URL = "https://www.hctax.net/Property/ViewStatementReceipts"

# Fills the search box and sends the search. With JavaScript: typing and clicks are lost
# when the Chrome window is minimized or covered
SEARCH_JS = """
document.getElementById('selTaxSearch').value = 'account';
document.getElementById('txtSearchValue').value = arguments[0];
document.getElementById('btnSubmitTaxSearch').click();
"""

# The "Print Statement" button: its data-url is the link of the PDF
PRINT_STATEMENT_XPATH = "//li[@data-url and contains(@data-url, 't=print')]"


def HA_download_files(file, output_folder, tax_year=None):


    try:
        missing_acc = read_excel_file(file, sheet_name="HARRIS COUNTY")
    except Exception as e:
        print(f"Error reading Excel: {e}. Verify that the excel sheet is named 'HARRIS COUNTY'")
        return

    col_name = next(
        (col for col in missing_acc.columns if "collector account" in str(col).lower()), None)

    if col_name is None:
        print("Error: no column containing 'Collector Account' was found.")
        return

    missing_acc = missing_acc[col_name].dropna().str.strip()
    missing_acc = missing_acc[missing_acc != ""].drop_duplicates()

    create_folder(f'{output_folder}//pdfs//Texas//Harris')
    DOWNLOAD_DIR = f"{output_folder}//pdfs//Texas//Harris//"

    not_found = []

    driver = uc.Chrome()
    driver.set_script_timeout(90)

    for account in missing_acc:

        filename = with_year(f"Harris Tax Statement - {account}.pdf", tax_year)
        file_path = os.path.join(DOWNLOAD_DIR, filename)
        file_path = os.path.normpath(file_path)

        if os.path.exists(file_path):
            print(f"✔ PDF already exists: {filename}")
            continue

        try:
            # Search page fresh for every account
            driver.get(url=URL)
            WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.ID, "txtSearchValue")))
            number = re.sub(r"[\s\-]", "", account)
            driver.execute_script(SEARCH_JS, number)

            # The result of this exact account, not just the first row: the site also lists
            # accounts that only contain the number (another property)
            # (the table first shows "No data available!" until the results arrive)
            WebDriverWait(driver, 20).until(lambda d: d.find_elements(By.XPATH, "//table//tbody/tr/td[1]/a")
                                            or "is not available" in d.find_element(By.TAG_NAME, "table").get_attribute("textContent"))
            account_link = driver.find_elements(By.XPATH, f"//table//tbody/tr/td[1]/a[normalize-space()='{number}']")
            if not account_link:
                others = [a.get_attribute("textContent").strip() for a in driver.find_elements(By.XPATH, "//table//tbody/tr/td[1]/a")]
                raise LookupError("no account with that number"
                                  + (f"; the site suggests: {', '.join(others[:3])}" if others else ""))
            driver.execute_script("arguments[0].click();", account_link[0])

            # The PDF is fetched from its link in this same tab: no new tab to switch to and close
            print_statement = WebDriverWait(driver, 15).until(
                EC.presence_of_element_located((By.XPATH, PRINT_STATEMENT_XPATH)))
            pdf_url = urljoin(driver.current_url, print_statement.get_attribute("data-url"))
            download_brazoria(driver, pdf_url, file_path, tax_year)

            print(f"✓ Downloaded: {account}")
            time.sleep(1)

        except Exception as e:
            reason = not_found_reason(e)
            not_found.append((str(account), reason))
            print(f"✘ Not found: {account} ({reason})")


    df = pd.DataFrame(not_found, columns=['Missing Accounts', 'Reason'])
    df.to_excel(os.path.join(DOWNLOAD_DIR, 'Harris not found.xlsx'), index = False)
    return df
