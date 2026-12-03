import undetected_chromedriver as uc
import pandas as pd
import base64
import time
import os
import io
import re

from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from urllib.parse import quote, unquote


BRAZORIA_URL = "https://tax.brazoriacountytx.gov"

# Same page the search form opens. SearchField 1 = Account Number, 6 = Appraisal District Number
SEARCH_RESULTS_URL = (BRAZORIA_URL + "/Search/Results?Query.SearchField={field}&Query.PropertyType="
                      "&Query.IncludeInactiveAccounts=False&Query.PayStatus=Both&Query.SearchText={text}")
BY_ACCOUNT = 1
BY_CAD = 6
STATEMENT_ATTEMPTS = 3

RESULT_LINKS = "//a[contains(@href, 'taxAccountNumber=')]"

# Title of the statement: "2026 & Prior Tax Statement" (Brazoria), "2026  Tax Statement" (Goose Creek, Reeves Bills),
# "2026 Property Tax Statement" (Harris). The other years of the PDF (due dates, history) are not in a title
STATEMENT_TITLE = re.compile(r"\b((?:19|20)\d\d)\s+(?:&\s*Prior\s+|Property\s+)?Tax\s+Statement", re.I)


def not_found_reason(error):
    """Why an account went to the not found list, for the console and the 'Reason' column of the Excel.
    The expected cases (no such account, no statement of the tax year: LookupError) only with their message;
    the others with the error type too, which helps to see what failed."""
    message = (str(error).strip().splitlines() or [""])[0]
    # Selenium errors start with "Message:", often with nothing (or "None") after
    message = re.sub(r"^Message:\s*", "", message)
    if message == "None":
        message = ""
    if isinstance(error, LookupError) and message:
        return message
    return f"{type(error).__name__}: {message}" if message else type(error).__name__


def year_not_found(tax_year, last=None):
    """Message for an account without a statement of the tax year asked for (the same in every county)."""
    if last and str(last) != str(tax_year):
        return f"{tax_year} Tax Statement not found, last statement is {last}"
    return f"{tax_year} Tax Statement not found"


def statement_year(data):
    """Tax year of the statement title. None if it can't be read."""
    from pypdf import PdfReader    # only needed when a tax year is asked for
    try:
        text = "\n".join(page.extract_text() or "" for page in PdfReader(io.BytesIO(data)).pages)
    except Exception:
        return None
    title = STATEMENT_TITLE.search(text)
    return int(title.group(1)) if title else None


def check_tax_year(data, tax_year):
    """With a tax year asked for: only a statement of that year is kept. These sites only give their current statement."""
    if not tax_year:
        return
    year = statement_year(data)
    if year is None:
        raise LookupError(f"{year_not_found(tax_year)}: could not read the year of the statement")
    if year != tax_year:
        raise LookupError(year_not_found(tax_year, year))


def with_year(filename, tax_year):
    """'... - <account>.pdf' -> '... - <account> (2026).pdf' with a tax year: a PDF of another year doesn't count
    as already downloaded."""
    return f"{filename[:-4]} ({tax_year}).pdf" if tax_year else filename


def create_folder(directory):
    if not os.path.exists(directory):
        os.makedirs(directory)


def read_excel_file(file, **options):
    """calamine reads Excel files exported from other platforms (openpyxl rejects some of their cell formats)
    and keeps every cell as text, so leading zeros are not lost. Without calamine installed, it uses openpyxl."""
    try:
        return pd.read_excel(file, engine="calamine", dtype=str, **options)
    except Exception:
        return pd.read_excel(file, dtype=str, **options)


def wait_cloudflare(driver):
    # The title of the Cloudflare check depends on the language of Chrome
    WebDriverWait(driver, 30).until(
        lambda d: "Just a moment" not in d.title and "Un momento" not in d.title)


def search(driver, text, field):
    """Opens the results page directly (no typing: keys are lost when the Chrome window is minimized or covered).
    Returns {account number: link to the account}."""
    driver.get(SEARCH_RESULTS_URL.format(field=field, text=quote(text)))
    wait_cloudflare(driver)
    # The results come in the page itself (without results it only shows the search hints)
    WebDriverWait(driver, 20).until(lambda d: d.find_elements(By.ID, "search-by")
                                    and d.execute_script("return document.readyState") == "complete")
    links = {}
    for a in driver.find_elements(By.XPATH, RESULT_LINKS):
        href = a.get_attribute("href")
        links.setdefault(unquote(href.split("taxAccountNumber=")[1].split("&")[0]), href)
    return links


def find_account_page(driver, account):
    """Link to the account page and a note on how it was found. The Excel can have the account number
    (with or without dashes) or the Appraisal District Number."""
    text = account.replace("-", "").replace(" ", "")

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


def download_brazoria(driver, pdf_url, file_path, tax_year=None):

    # fetch() from inside the browser: it has the cookies of the page that gave the link
    content_type, pdf_base64 = driver.execute_async_script("""
        const callback = arguments[arguments.length - 1];
        fetch(arguments[0])
            .then(r => Promise.all([r.headers.get('content-type') || '', r.arrayBuffer()]))
            .then(([type, buf]) => {
                const bytes = new Uint8Array(buf);
                let binary = '';
                bytes.forEach(b => binary += String.fromCharCode(b));
                callback([type, btoa(binary)]);
            })
            .catch(e => callback(['error', String(e)]));
    """, pdf_url)

    if content_type == 'error':
        raise ConnectionError(pdf_base64)

    data = base64.b64decode(pdf_base64)

    # The site answers with a web page ("This link has expired...") instead of the PDF when the link is not valid
    if not data.startswith(b'%PDF'):
        raise ValueError(f"the statement link did not return a PDF ({content_type})")
    check_tax_year(data, tax_year)

    with open(file_path, "wb") as f:
        f.write(data)


def download_statement(driver, account_page, file_path, tax_year=None):
    """Statement of an account page. Also used by Harris Goose Creek (same site)."""

    # Sometimes the site answers the statement with a web page instead of the PDF:
    # the account page is opened again for a new link (up to STATEMENT_ATTEMPTS times)
    for attempt in range(STATEMENT_ATTEMPTS):
        driver.get(account_page)
        wait_cloudflare(driver)

        # The E-STATEMENT link of the account page: it carries a code (?t=) without which
        # the site answers "This link has expired"
        e_statement = WebDriverWait(driver, 20).until(EC.presence_of_element_located(
            (By.XPATH, "//a[contains(@href, '/Statement/') and contains(@href, 't=')]")))
        try:
            download_brazoria(driver, e_statement.get_attribute("href"), file_path, tax_year)
            return
        except ValueError:
            if attempt == STATEMENT_ATTEMPTS - 1:
                raise
            time.sleep(3)


def BR_download_files(file, output_folder, tax_year=None):


    try:
        missing_acc = read_excel_file(file)
    except Exception as e:
        print(f"Error reading excel file: {e}")
        return

    col_name = next(
        (col for col in missing_acc.columns if "collector account" in str(col).lower()), None)

    if col_name is None:
        print("Error: no column containing 'Collector Account' was found.")
        return

    missing_acc = missing_acc[col_name].dropna().str.strip()
    missing_acc = missing_acc[missing_acc != ""].drop_duplicates()

    create_folder(f'{output_folder}//pdfs//Texas//Brazoria')
    DOWNLOAD_DIR = f"{output_folder}//pdfs//Texas//Brazoria//"

    driver = uc.Chrome()
    driver.set_script_timeout(90)
    driver.implicitly_wait(1)

    not_found = []

    for account in missing_acc:

        filename = with_year(f"Brazoria Tax Statement - {account}.pdf", tax_year)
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
    df.to_excel(os.path.join(DOWNLOAD_DIR, 'Brazoria not found.xlsx'), index = False)
    return df
