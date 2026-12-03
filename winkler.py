import os
import re
import glob
import time
import base64
import pandas as pd
import pyautogui
import undetected_chromedriver as uc


from selenium.webdriver.common.by import By
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from brazoria import create_folder, read_excel_file, year_not_found, not_found_reason

# Constants
SEARCH_URL = "http://tax.co.winkler.tx.us/Advanced-Search"
PROPERTY_ID = "PropertyID"
SUBMIT_BTN = 'Submit'
BILLS_TAB = "tdBillsTab"

# Rows of the search results (column 1 = Property ID, column 4 = owner name)
RESULT_ROWS = "//table[contains(@class, 'k-grid-table')]//tr[contains(@class, 'k-master-row')]"

# Fills the Property ID box and clicks Search. With JavaScript: typing and clicks are lost
# when the Chrome window is minimized or covered
SEARCH_JS = f"""
document.getElementById('{PROPERTY_ID}').value = arguments[0];
document.getElementById('{SUBMIT_BTN}').click();
"""


# True on Chrome's own warning page on the site address ("the connection is not secure")
WARNING_PAGE_JS = "return !!document.querySelector('#main-frame-error, .interstitial-wrapper, #main-message');"

SITE_ADDRESS = "http://tax.co.winkler.tx.us/"
ADVANCED_SEARCH_LINK = "//a[contains(@href, 'Advanced-Search')]"

# Bills tab: one "<year> Tax Statement" button per year, onclick="OpenPDF(propertyID, year, partyID)"
TAX_STATEMENT_BUTTONS = "input.billsTaxStatement"
OPEN_PDF_ARGS = re.compile(r"OpenPDF\((\d+),\s*(\d+),\s*(\d+)\)")

# Same two steps as the site's OpenPDF: the site creates the statement and answers its file name,
# then the PDF is at /documents/pdf/<name>/. Done here with fetch, so the PDF comes back as data
# (no new page, no download dialog: works with the window minimized)
STATEMENT_JS = """
const [propertyID, taxYear, partyID, done] = arguments;
const picker = document.getElementById('effectiveDatePicker');
const body = new URLSearchParams({PropertyID: propertyID, TaxYear: taxYear,
                                  EffectiveDate: picker ? picker.value : '', PartyID: partyID});
fetch('/Proxy-Winkler/tax/TaxStatement', {method: 'POST', body: body, headers: {'Accept': 'application/json'}})
  .then(r => r.ok ? r.json() : Promise.reject('statement request: HTTP ' + r.status))
  .then(name => fetch('/Proxy-Winkler/documents/pdf/' + name + '/'))
  .then(r => r.ok ? r.arrayBuffer() : Promise.reject('statement PDF: HTTP ' + r.status))
  .then(buf => {
      const bytes = new Uint8Array(buf);
      let s = '';
      for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
      done({data: btoa(s)});
  })
  .catch(e => done({error: String(e)}));
"""


def wait_search_page(driver, seconds):
    """Waits for the search form. Asks for the click when Chrome shows its own warning."""
    warned = False
    end = time.time() + seconds
    while time.time() < end:
        try:
            if driver.find_elements(By.ID, PROPERTY_ID):
                return
            if not warned and driver.current_url.startswith(SITE_ADDRESS) and driver.execute_script(WARNING_PAGE_JS):
                # Chrome's own warning: only the person can accept it
                print("⚠ Chrome shows a warning for the Winkler site (it has no https). "
                      "Click 'Continue to site' ('Continuar al sitio') in Chrome to go on.")
                warned = True
        except Exception:
            pass    # page changing
        time.sleep(0.5)
    raise ConnectionError("the Winkler search page did not load")


def type_address(driver):
    # Like the original version: the address typed in the address bar (Chrome window brought to the front first)
    driver.maximize_window()
    driver.switch_to.window(driver.current_window_handle)
    time.sleep(1)
    pyautogui.hotkey('ctrl', 'l')
    pyautogui.write(SEARCH_URL)
    pyautogui.press('enter')


def open_site(driver):
    # The site has no valid https: Chrome first tries https. Usually it goes back to http by itself,
    # but on the corporate network the proxy answers with its own error page ("Connection Error",
    # other address). Typing the address in the address bar, Chrome goes to http
    driver.get(SEARCH_URL)

    # The proxy page (another address) shows up at once: then the address is typed without waiting.
    # Without the form after 10 seconds, it is typed too (the original version always typed it)
    end = time.time() + 10
    while (time.time() < end and not driver.find_elements(By.ID, PROPERTY_ID)
           and driver.current_url.startswith(SITE_ADDRESS)):
        time.sleep(0.5)
    if not driver.find_elements(By.ID, PROPERTY_ID):
        type_address(driver)

    wait_search_page(driver, 180)


def go_to_search(driver):
    # From inside the site with its own "Advanced Search" link, like the original version:
    # opening the address again would go through the proxy again
    old_page = driver.find_element(By.TAG_NAME, "html")
    links = driver.find_elements(By.XPATH, ADVANCED_SEARCH_LINK)
    if links:
        driver.execute_script("arguments[0].click();", links[0])
    else:
        driver.execute_script("location.href = arguments[0];", SEARCH_URL)

    # The new page, not the form of the page that is leaving
    WebDriverWait(driver, 30).until(EC.staleness_of(old_page))
    wait_search_page(driver, 60)


def statement_name(account, year):
    """File name of a statement: the year in it, because each account has its own newest year."""
    return f"Winkler Tax Statement - {account} ({year}).pdf"


# This function will receive an account and download its statement.
# Returns the name of the saved file
def handle_account_search(driver, account, download_dir, tax_year=None):

    go_to_search(driver)
    driver.execute_script(SEARCH_JS, account)

    # The result of this exact Property ID (with a single result, that one)
    try:
        rows = WebDriverWait(driver, 20).until(lambda d: d.find_elements(By.XPATH, RESULT_ROWS))
    except Exception:
        raise LookupError("no property with that Property ID")
    matches = [r for r in rows
               if r.find_element(By.XPATH, "./td[1]").get_attribute("textContent").strip().upper() == account.upper()]
    if not matches and len(rows) == 1:
        matches = rows
    if not matches:
        raise LookupError(f"{len(rows)} properties found, none with Property ID {account}")
    driver.execute_script("arguments[0].click();", matches[0].find_element(By.XPATH, "./td[4]"))

    # Property detail page, Bills tab
    bills_tab = WebDriverWait(driver, 20).until(lambda d: d.find_elements(By.ID, BILLS_TAB))
    driver.execute_script("arguments[0].click();", bills_tab[0])
    WebDriverWait(driver, 20).until(
        lambda d: "TOTAL TAXES DUE" in d.find_element(By.TAG_NAME, "body").get_attribute("innerText"))

    # The "<year> Tax Statement" buttons: the tax year asked for, or without one the newest year the account has
    statements = {}
    for button in driver.find_elements(By.CSS_SELECTOR, TAX_STATEMENT_BUTTONS):
        args = OPEN_PDF_ARGS.search(button.get_attribute("onclick") or "")
        if args:
            statements[int(args.group(2))] = args.groups()
    if not statements:
        raise LookupError("the Bills tab has no Tax Statement button")
    if tax_year:
        if tax_year not in statements:
            raise LookupError(year_not_found(tax_year, max(statements)))
        year = tax_year
    else:
        year = max(statements)

    result = driver.execute_async_script(STATEMENT_JS, *statements[year])
    if "error" in result:
        raise ConnectionError(result["error"])
    data = base64.b64decode(result["data"])
    if not data.startswith(b"%PDF"):
        raise ValueError("the statement link did not return a PDF")

    filename = statement_name(account, year)
    with open(os.path.normpath(os.path.join(download_dir, filename)), "wb") as f:
        f.write(data)
    return filename


def WK_download_files(file, output_folder, tax_year=None):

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

    create_folder(f'{output_folder}//pdfs//Texas//Winkler')
    DOWNLOAD_DIR = f"{output_folder}//pdfs//Texas//Winkler//"
    accounts_not_found = []

    driver = uc.Chrome()
    driver.delete_all_cookies()
    driver.implicitly_wait(0)
    driver.set_script_timeout(90)    # the site creates each statement on request

    # First load: Chrome only goes back from https to http with its window on screen.
    # After that, the window can be minimized
    print("Opening the Winkler site (keep the Chrome window visible and don't type until the first account)...")
    try:
        open_site(driver)
    except ConnectionError:
        print("✘ The Winkler site did not load. Run it again with the Chrome window visible.")
        df = pd.DataFrame({'Missing Accounts': missing_acc.tolist(), 'Reason': "the Winkler site did not load"})
        df.to_excel(os.path.join(DOWNLOAD_DIR, 'Winkler not found.xlsx'), index = False)
        return df

    for account in missing_acc:

        # A statement of this account already saved: of the tax year asked for, or without one of any year
        pattern = glob.escape(statement_name(account, tax_year or "@")).replace("@", "*")
        saved = glob.glob(os.path.join(glob.escape(os.path.normpath(DOWNLOAD_DIR)), pattern))
        if saved:
            print(f"✔ PDF already exists: {os.path.basename(saved[0])}")
            continue

        try:
            filename = handle_account_search(driver, account, DOWNLOAD_DIR, tax_year)
            print(f"✓ Downloaded: {filename}")

        except Exception as e:
            reason = not_found_reason(e)
            accounts_not_found.append((str(account), reason))
            print(f"✘ Not found: {account} ({reason})")


    df = pd.DataFrame(accounts_not_found, columns=['Missing Accounts', 'Reason'])
    df.to_excel(os.path.join(DOWNLOAD_DIR, 'Winkler not found.xlsx'), index = False)
    return df
