import os
import time
import pandas as pd
import undetected_chromedriver as uc

from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import TimeoutException
from brazoria import create_folder, not_found_reason
from reeves_notices import (SEARCH_JS, RESULT_BUTTONS, js_click, pdfs_in, read_excel_file,    # same site as Reeves Notices
                            notice_name, open_tax_year, check_card_year)


def WB_NO_download_files(file, output_folder, tax_year=None):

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

    missing_acc = missing_acc.tolist()

    create_folder(f'{output_folder}//pdfs//Texas//Webb Notices')

    DOWNLOAD_DIR = os.path.normpath(f"{output_folder}/pdfs/Texas/Webb Notices/")

    options = uc.ChromeOptions()

    options.add_experimental_option("prefs", {
    "download.default_directory": os.path.abspath(DOWNLOAD_DIR),
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "plugins.always_open_pdf_externally": True,})

    driver = uc.Chrome(options=options)
    driver.implicitly_wait(2)

    search_url = 'https://www.webbcad.org/property-search'

    not_found = []

    for account in missing_acc:

        filename = notice_name("Webb Notice", account, tax_year)
        file_path = os.path.join(DOWNLOAD_DIR, filename)
        file_path = os.path.normpath(file_path)

        if os.path.exists(file_path):
            print(f"✔ PDF already exists: {filename}")
            continue

        try:
            # Fresh search page for every account: no results left from the previous one
            driver.get(search_url)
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

            if not buttons:
                raise LookupError("no property with that GEO ID / PropID")

            # The PropID button of the result: searching by GEO ID usually gives a single result
            matches = [b for b in buttons if b.text.strip() == account]
            if not matches and len(buttons) == 1:
                matches = buttons
            if not matches:
                matches = driver.find_elements(By.XPATH,
                    f"//div[@role='row'][div[@col-id='geoID' and normalize-space()='{account}']]//div[@col-id='pid']//button")
            if not matches:
                raise LookupError(f"{len(buttons)} properties found, none with that GEO ID / PropID")
            js_click(driver, matches[0])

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

            # Only "Downloaded" when the PDF really arrived. The site names it "<PropID>-<year>-Card.pdf":
            # renamed to "Webb Notice - <account>.pdf" so the next run knows it is already downloaded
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
    df.to_excel(os.path.join(DOWNLOAD_DIR, 'Webb Notices not found.xlsx'), index = False)

    return df
