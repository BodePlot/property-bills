import base64
import os
import re
import time
import urllib.request
import zlib
from decimal import Decimal

import pandas as pd
import undetected_chromedriver as uc

from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from brazoria import year_not_found, not_found_reason


SEARCH_URL = 'https://actweb.acttax.com/act_webdev/jefferson/index.jsp'
ACCOUNT_LENGTH = 20      # numeric account numbers have 20 digits (a few accounts have letters)
BY_ACCOUNT = 'sc4'       # radio "Account No."
BY_CAD = 'sc5'           # radio "CAD Reference No."
STATEMENT_ATTEMPTS = 3

SUBMIT_SEARCH_JS = """
const form = document.FrmSearchQuery;
form.criteria.value = arguments[0];
document.getElementById(arguments[1]).checked = true;
HTMLFormElement.prototype.submit.call(form);    // the Search button is named 'submit' and hides form.submit
"""

# One entry per result row: [link to the account, text of the CAD Reference No. cell]
RESULT_ROWS_JS = """
return Array.from(document.querySelectorAll("a[href*='showdetail']")).map(a => {
    const row = a.closest('tr');
    const cells = row ? row.querySelectorAll('td') : [];
    return [a.href, cells.length ? cells[cells.length - 1].innerText.trim() : ''];
});
"""


class AccountError(LookupError):
    """Expected failure for one account; the message is shown next to 'Not found'."""


def create_folder(directory):
    if not os.path.exists(directory):
        os.makedirs(directory)


def clean_cell(value):
    """Text of the account as it is in the Excel. Number cells come as int/float: Excel keeps 15 significant digits."""
    if isinstance(value, (int, float)):
        return format(Decimal(repr(float(value))), 'f').split('.')[0]
    return str(value).strip()


def to_account_number(text):
    """'011700-000026-530000-00' -> '01170000002653000000'. Restores the leading zeros Excel removes."""
    digits = re.sub(r'[\s\-]', '', text)
    if digits.isdigit():
        digits = digits.zfill(ACCOUNT_LENGTH)
    return digits


def read_excel_file(file, **options):
    """calamine reads Excel files exported from other platforms (openpyxl rejects some of their cell formats).
    Without calamine installed, it uses openpyxl."""
    try:
        return pd.read_excel(file, engine="calamine", **options)
    except Exception:
        return pd.read_excel(file, **options)


def read_accounts(file):
    """Returns ([(company code or None, account), ...], has number cells, has a Company Code column)."""
    header = read_excel_file(file, nrows=0)
    col_name = next(
        (col for col in header.columns if "collector account" in str(col).lower()), None)
    # The company code: its own column, or the number at the start of "BOOKING RU" / "Company Name"
    # ("0102 - EMCC-EXXONMOBIL CHEMICAL CO US" -> 0102). If a row has the first one empty, the next one is used
    cc_names = [col for key in ("company code", "booking ru", "company name")
                for col in header.columns if key in str(col).lower()]

    if col_name is None:
        return None, False, False

    # The converter keeps each cell as it is in the Excel (no leading zeros lost in text cells)
    columns = [col_name] + cc_names
    data = read_excel_file(file, converters={col: (lambda v: v) for col in columns}).dropna(subset=[col_name])

    has_number_cells = any(isinstance(v, (int, float)) for v in data[col_name])

    rows = []
    for _, row in data.iterrows():
        account = clean_cell(row[col_name])
        codes = [re.match(r"\d*", clean_cell(row[cc])).group() for cc in cc_names if pd.notna(row[cc])]
        company_code = next((code for code in codes if code), "")
        if account:
            rows.append((company_code.zfill(4) if company_code else None, account))
    rows = list(dict.fromkeys(rows))    # no duplicates, same order
    return rows, has_number_cells, bool(cc_names)


def search(driver, criteria, search_by):
    """Runs a search and returns the result rows."""
    driver.get(SEARCH_URL)
    search_box = WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.ID, 'criteria')))

    # Filled and sent with JavaScript: typing and clicks are lost when the Chrome window is covered or minimized
    driver.execute_script(SUBMIT_SEARCH_JS, criteria, search_by)

    WebDriverWait(driver, 30).until(EC.staleness_of(search_box))
    WebDriverWait(driver, 30).until(lambda d: d.execute_script("return document.readyState") == "complete")
    return driver.execute_script(RESULT_ROWS_JS)


def find_account_page(driver, account_text):
    """Returns (url of the account page, how it was matched). The site searches 'starts with', so only exact matches count."""
    account_number = to_account_number(account_text)

    rows = search(driver, account_number, BY_ACCOUNT)
    matches = [href for href, cad in rows if href.split('can=')[-1] == account_number]
    if matches:
        return matches[0], None

    # Not an account number: maybe the Excel has the CAD Reference No.
    digits = re.sub(r'[\s\-]', '', account_text)
    if len(digits) >= ACCOUNT_LENGTH or not digits.isdigit():
        raise AccountError("no account with that number")

    cad_number = digits.lstrip('0')
    rows = search(driver, digits, BY_CAD)
    matches = [href for href, cad in rows if cad.lstrip('0') == cad_number]
    if len(matches) == 1:
        return matches[0], "matched by CAD Reference No."
    if len(matches) > 1:
        raise AccountError(f"CAD Reference No. belongs to {len(matches)} accounts")
    raise AccountError("no account or CAD Reference No. with that number")


def get_statement_url(driver, account_page):
    driver.get(account_page)
    try:
        statement_link = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.PARTIAL_LINK_TEXT, "Current Tax Statement")))
    except Exception:
        raise AccountError("the account has no 'Current Tax Statement' link")

    statement_page = statement_link.get_attribute('href')

    # Same tab: "Please wait while your statement is created..." and then download.jsp with the PDF link.
    # Sometimes the site answers with download.jsp without the link: ask for the statement again.
    for attempt in range(STATEMENT_ATTEMPTS):
        driver.get(statement_page)
        try:
            WebDriverWait(driver, 45).until(
                lambda d: "download.jsp" in d.current_url
                and d.execute_script("return document.readyState") == "complete")
        except TimeoutException:
            continue

        pdf_links = driver.find_elements(By.XPATH, "//a[contains(@href, '.pdf')]")
        if pdf_links:
            return pdf_links[0].get_attribute('href')
        time.sleep(2)

    raise AccountError(f"the site did not create the statement ({STATEMENT_ATTEMPTS} attempts)")


def pdf_text(data):
    """Letters and digits of the text printed in the statement (its streams are ASCII85, some also zlib)."""
    text = b""
    for stream in re.findall(rb"stream\r?\n(.*?)endstream", data, re.S):
        try:
            stream = base64.a85decode(stream.split(b"~>")[0], ignorechars=b" \t\r\n")
        except ValueError:
            pass
        try:
            stream = zlib.decompress(stream)
        except zlib.error:
            pass
        text += b"".join(re.findall(rb"[(]([^()]*)[)]\s*Tj", stream))
    return re.sub(rb"[^0-9A-Za-z]", b"", text)


def statement_year(data):
    """Tax year of the statement title ("2026 TAX STATEMENT", the first line of the PDF). None if it can't be read."""
    title = re.search(rb"(\d{4})TAXSTATEMENT", pdf_text(data))
    return int(title.group(1)) if title else None


def check_tax_year(data, tax_year):
    """With a tax year asked for: only a statement of that year is kept. The site only gives its current statement."""
    if not tax_year:
        return
    year = statement_year(data)
    if year is None:
        raise AccountError(f"{year_not_found(tax_year)}: could not read the year of the statement")
    if year != tax_year:
        raise AccountError(year_not_found(tax_year, year))


def with_year(filename, tax_year):
    """'... - <account>.pdf' -> '... - <account> (2026).pdf' with a tax year: a PDF of another year doesn't count
    as already downloaded."""
    return f"{filename[:-4]} ({tax_year}).pdf" if tax_year else filename


def download_pdf(url, file_path, account_number, tax_year=None):
    request = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
    with urllib.request.urlopen(request, timeout=90) as response:
        data = response.read()

    if not data.startswith(b'%PDF'):
        raise AccountError("the statement link did not return a PDF")

    # Accounts without taxes this year get a statement with only the letterhead: not a bill, don't save it
    text = pdf_text(data)
    if text and account_number.encode() not in text:
        raise AccountError("the site returned an empty statement: no tax data for this account this year")
    check_tax_year(data, tax_year)

    with open(file_path, 'wb') as f:
        f.write(data)


def JF_download_files(file, output_folder, tax_year=None):

    try:
        accounts, has_number_cells, has_company_code = read_accounts(file)
    except Exception as e:
        print(f"Error reading Excel: {e}")
        return

    if accounts is None:
        print("Error: no column containing 'Collector Account' was found.")
        return

    if has_number_cells:
        print("⚠ Some accounts are stored as numbers in the Excel. Excel keeps only 15 digits of a "
              "number, so 20-digit accounts may be altered: store the column as text.")

    if not has_company_code:
        print("⚠ No 'Company Code', 'BOOKING RU' or 'Company Name' column: the PDFs are saved without company folders.")

    create_folder(f'{output_folder}//pdfs//Texas//Jefferson')
    download_dir = f"{output_folder}//pdfs//Texas//Jefferson//"

    driver = uc.Chrome()
    driver.delete_all_cookies()

    not_found = []

    #Iterate in df for each Collector
    for company_code, account in accounts:

        # Folder per company code, like East Baton Rouge: "Jefferson RU4085, Texas"
        # (accounts without company code stay in the Jefferson folder)
        cc_folder_path = download_dir
        if company_code:
            cc_folder_path = os.path.join(download_dir, f"Jefferson RU{company_code}, Texas")
            create_folder(cc_folder_path)

        filename = with_year(f"Jefferson Tax Statement - {account}.pdf", tax_year)
        file_path = os.path.join(cc_folder_path, filename)
        file_path = os.path.normpath(file_path)

        if os.path.exists(file_path):
            print(f"✔ PDF already exists: {filename}")
            continue

        try:
            account_page, note = find_account_page(driver, account)
            pdf_url = get_statement_url(driver, account_page)
            download_pdf(pdf_url, file_path, account_page.split('can=')[-1], tax_year)
            print(f"✓ Downloaded: {account}" + (f" ({note})" if note else ""))

        except Exception as e:    # AccountError: only its message (it is a LookupError)
            reason = not_found_reason(e)
            not_found.append((str(account), reason))
            print(f"✘ Not found: {account} ({reason})")

        time.sleep(1)

    df = pd.DataFrame(not_found, columns=['Missing Accounts', 'Reason'])
    df.to_excel(os.path.join(download_dir, 'Jefferson not found.xlsx'), index = False)
    return df
