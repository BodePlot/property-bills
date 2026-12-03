import os
import time
import pandas as pd
import wget
import undetected_chromedriver as uc

from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from brazoria import create_folder, not_found_reason
from jefferson import SUBMIT_SEARCH_JS, pdf_text, read_excel_file, check_tax_year, with_year    # same ACT site as Jefferson


def WB_download_files(file, output_folder, tax_year=None):

    try:
        # dtype=str keeps the accounts as they are in the Excel (with calamine when it is installed)
        missing_acc = read_excel_file(file, dtype=str)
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

    create_folder(f'{output_folder}//pdfs//Texas//Webb')

    DOWNLOAD_DIR = f"{output_folder}//pdfs//Texas//Webb/"
    SEARCH_URL = 'https://actweb.acttax.com/act_webdev/webb/showlist.jsp'
    RADIO_BTN_ID = 'sc4'
    TEXTBOX_ID = 'criteria'

    driver = uc.Chrome()

    driver.delete_all_cookies()

    not_found = []

    for account in missing_acc:

        filename = with_year(f"Webb Tax Statement - {account}.pdf", tax_year)
        file_path = os.path.join(DOWNLOAD_DIR, filename)
        file_path = os.path.normpath(file_path)

        if os.path.exists(file_path):
            print(f"✔ PDF already exists: {filename}")
            continue

        try:
            # Search sent with JavaScript: typing is lost when the Chrome window is minimized or covered
            driver.get(SEARCH_URL)
            textbox = WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.ID, TEXTBOX_ID)))
            driver.execute_script(SUBMIT_SEARCH_JS, account, RADIO_BTN_ID)
            WebDriverWait(driver, 30).until(EC.staleness_of(textbox))

            # The result of this exact account (the site also lists accounts that start with the same digits)
            try:
                account_href = WebDriverWait(driver, 10).until(EC.presence_of_element_located(
                    (By.XPATH, f"//a[contains(@href, 'showdetail') and substring-after(@href, 'can=') = '{account}']")))
            except TimeoutException:
                raise LookupError("no account with that number")
            driver.get(account_href.get_attribute('href'))

            # The statement link by its text: its position changes between accounts (h3[7] / h3[8])
            print_statement = WebDriverWait(driver, 15).until(
                EC.presence_of_element_located((By.PARTIAL_LINK_TEXT, "Current Tax Statement")))

            # Opened in this same tab, so there are no extra windows to switch to and close
            driver.get(print_statement.get_attribute('href'))

            # "Please wait while your statement is created..." and then the page with the PDF link
            clickHereLink = WebDriverWait(driver, 60).until(
                EC.presence_of_element_located((By.XPATH, "//a[contains(@href, '.pdf')]")))
            link = clickHereLink.get_attribute('href')

            wget.download(link, out = file_path, bar = None)

            # Accounts without taxes this year get a statement with only the title: not a bill, don't keep it
            with open(file_path, 'rb') as f:
                data = f.read()
            text = pdf_text(data)
            if not data.startswith(b'%PDF') or (text and account.encode() not in text):
                os.remove(file_path)
                raise LookupError("the site returned an empty statement: no tax data for this account this year")
            try:
                check_tax_year(data, tax_year)
            except Exception:
                os.remove(file_path)
                raise

            print(f"✓ Downloaded: {account}")

        except Exception as e:

            reason = not_found_reason(e)
            not_found.append((str(account), reason))
            print(f"✘ Not found: {account} ({reason})")

    df = pd.DataFrame(not_found, columns=['Missing Accounts', 'Reason'])
    df.to_excel(os.path.join(DOWNLOAD_DIR, 'Webb not found.xlsx'), index = False)

    return df
