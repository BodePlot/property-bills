import undetected_chromedriver as uc
import pandas as pd
import time
import os

from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys


def create_folder(directory):
    if not os.path.exists(directory):
        os.makedirs(directory)

def download_ector(driver, file_path):

    # Con selenium ya en la página del statement...
    # Navegá a la URL del PDF directamente en el mismo browser
    pdf_url = driver.current_url  # o la URL del iframe si es diferente

    # Ejecuta fetch() desde dentro del browser (tiene todas las cookies/headers automáticamente)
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

    import base64

    with open(file_path, "wb") as f:
        f.write(base64.b64decode(pdf_base64))


def EC_download_files(file, output_folder):
    
    
    try:
        missing_acc = pd.read_excel(file)
    except Exception as e:
        print(f"Error al leer el Excel: {e}")
        return 
    
    col_name = next(
        (col for col in missing_acc.columns if "collector account" in col.lower()), None)
    
    if col_name is None:
        print("Error: no se encontró ninguna columna que contenga 'Collector Account'")
        return

    missing_acc = missing_acc[col_name]
    missing_acc = missing_acc.drop_duplicates()

    create_folder(f'{output_folder}//pdfs//Texas//Ector')
    DOWNLOAD_DIR = f"{output_folder}//pdfs//Texas//Ector//"

    driver = uc.Chrome()
    # Brazoria County Website
    ector_county_url = "https://search.ectorcad.org/"
    driver.get(ector_county_url)
    driver.implicitly_wait(1)

    # Find account number field, clear it and then input number
    # search_by = driver.find_element(By.XPATH,'/html/body/div/main/div[1]/div/form/div[2]/div[2]/div/input')

    not_found = []

    for account in missing_acc:

        filename = f"Ector Tax Statement - {account}.pdf"
        file_path = os.path.join(DOWNLOAD_DIR, filename)
        file_path = os.path.normpath(file_path)

        if os.path.exists(file_path):
            print(f"✔ PDF already exists: {filename}")
            continue   

        try:
            account_number_field = driver.find_element(By.XPATH, "/html/body/div/div[2]/div/main/div/div[1]/div[1]/form/input[1]")
            account_number_field.click()
            time.sleep(0.7)
            account_number_field.clear()           
            account_number_field.send_keys(account)
            time.sleep(0.7)
            account_number_field.send_keys(Keys.ENTER)

            time.sleep(2)

            catalog_real_property = driver.find_element(By.XPATH, '/html/body/div/div[2]/div/main/div/div[1]/form/label[2]/select/option[1]')
            catalog_real_property.click()

            
            search_field = driver.find_element(By.XPATH, "/html/body/div/main/div[1]/div/form/div[2]/div[2]/div/input")
            search_field.clear()           
            search_field.send_keys(account)
            # Find search button and click it to get the report
            driver.find_element(By.XPATH, '//button[@class="btn btn-primary col"]').click()
            time.sleep(3)
            # Get Account Number of Tax Statement
            account_number = driver.find_element( By.XPATH, "/html/body/div/main/div[4]/div/div/div/div[1]/div/div/div[1]/div[1]/strong" ).text

            if account_number:
                e_statement_link = "https://tax.brazoriacountytx.gov/Statement/" + account_number
                driver.get(e_statement_link)
                # wget.download("https://tax.brazoriacountytx.gov/Statement/" + account_number,out=download_dir+ 'Tax Statement' + ' - ' + f'{i}' + '.pdf')
                captcha_handler = WebDriverWait(driver, 20).until(lambda d: "Just a moment" not in d.title)
                time.sleep(3)
                download_ector(driver, file_path)
                driver.get("https://tax.brazoriacountytx.gov/Search/")
                WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.XPATH, '/html/body/div/main/div[1]/div/form/div[2]/div[2]/div/input')))
                print(f"✓ Downloaded: {account}")

        except Exception as e:
            # print(f"✘ Error en {i}: {e}")
            not_found.append(str(account))
            print(f"✘ Not found: {account}")
    
    df = pd.DataFrame(not_found)
    df.columns = ['Missing Accounts']
    df.to_excel(os.path.join(DOWNLOAD_DIR, 'Brazoria not found.xlsx'), index = False)
    return df
