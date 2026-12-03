import undetected_chromedriver as uc
import pandas as pd
import time
import os
import json

from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from urllib.parse import quote
from brazoria import check_tax_year, with_year, not_found_reason    # same statement as Brazoria


# Same page the search form opens when searching by Account Number
SEARCH_RESULTS_URL = ("https://www.reevescountytax.org/Search/Results?Query.SearchField=1&Query.PropertyType="
                      "&Query.IncludeInactiveAccounts=False&Query.PayStatus=Both&Query.SearchText=")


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


def js_click(driver, element):
    """Click that also works with the Chrome window minimized or covered (a normal click needs the page drawn)."""
    driver.execute_script("arguments[0].click();", element)


def pdfs_in(folder):
    return {f for f in os.listdir(folder) if f.lower().endswith(".pdf")}


def keep_if_tax_year(folder, before, file_path, tax_year):
    """With a tax year: the PDF Chrome just saved (a new name in the folder: with an older PDF of the account there,
    Chrome adds " (1)") is kept as file_path only if it is of that year."""
    for _ in range(30):
        new_pdfs = pdfs_in(folder) - before
        if new_pdfs:
            break
        time.sleep(1)
    else:
        raise TimeoutError("the statement PDF did not download")

    downloaded = os.path.join(folder, max(new_pdfs, key=lambda f: os.path.getmtime(os.path.join(folder, f))))
    with open(downloaded, "rb") as f:
        data = f.read()
    try:
        check_tax_year(data, tax_year)
    except Exception:
        os.remove(downloaded)
        raise
    os.replace(downloaded, file_path)


def RV_B_download_files(file, output_folder, tax_year=None):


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

    create_folder(f'{output_folder}//pdfs//Texas//Reeves Bills')
    DOWNLOAD_DIR = f"{output_folder}//pdfs//Texas//Reeves Bills//"

    options = uc.ChromeOptions()

    options.add_experimental_option("prefs", {
    "download.default_directory": os.path.abspath(DOWNLOAD_DIR),
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "plugins.always_open_pdf_externally": True,})

    driver = uc.Chrome(options=options)

    def zoom_out():
        time.sleep(1)
        try:
            driver.execute_script("document.body.style.zoom = '0.85'")
        except:
            pass

    # Reeves County tax office website
    reeves_bills_county_url = "https://www.reevescountytax.org/search"
    driver.get(reeves_bills_county_url)
    driver.implicitly_wait(4)

    not_found = []

    for account in missing_acc:

        # The site names the PDF "TaxStatement-<account>.pdf" (with a tax year: "TaxStatement-<account> (2026).pdf")
        file_path = os.path.join(DOWNLOAD_DIR, with_year(f"TaxStatement-{account}.pdf", tax_year))

        if os.path.exists(file_path):
            print(f"✔ PDF already exists: {account}")
            continue

        try:

            # Results page opened directly, without typing: keys are lost when the Chrome window is minimized or covered
            driver.get(SEARCH_RESULTS_URL + quote(account))
            zoom_out()

            # The result of this exact account, not just the first one
            prop_id = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.XPATH, f"//a[contains(@href, 'taxAccountNumber=') and substring-after(@href, 'taxAccountNumber=') = '{account}']")))
            js_click(driver, prop_id)

            # The E-STATEMENT button by its link, not by position: unpaid accounts also show PAY and ADD TO CART.
            # Its link is opened directly: a click without the window on screen does not start the download
            print_button = WebDriverWait(driver, 10).until(EC.presence_of_element_located(
            (By.XPATH, "//a[contains(@href, '/Statement/')]")))
            before = pdfs_in(DOWNLOAD_DIR)
            driver.get(print_button.get_attribute("href"))

            # Only "Downloaded" when the PDF really arrived
            if tax_year:
                keep_if_tax_year(DOWNLOAD_DIR, before, file_path, tax_year)
            else:
                for _ in range(30):
                    if os.path.exists(file_path):
                        break
                    time.sleep(1)
                else:
                    raise TimeoutError("the statement PDF did not download")

            print(f"✓ Downloaded: {account}")

            driver.get(reeves_bills_county_url)
            time.sleep(3)

        except Exception as e:

            reason = not_found_reason(e)
            not_found.append((str(account), reason))
            print(f"✘ Not found: {account} ({reason})")

            # Back to the search page so the next account starts clean
            try:
                driver.get(reeves_bills_county_url)
                time.sleep(3)
            except Exception:
                pass

    df = pd.DataFrame(not_found, columns=['Missing Accounts', 'Reason'])
    df.to_excel(os.path.join(DOWNLOAD_DIR, 'Reeves Bills not found.xlsx'), index = False)
    return df
