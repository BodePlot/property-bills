import time
import wget
import pandas as pd
import os
import undetected_chromedriver as uc

# from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from brazoria import create_folder, not_found_reason
from jefferson import check_tax_year, with_year    # same ACT site as Jefferson


def SP_download_files(file, output_folder, tax_year=None):

    try:
        missing_acc = pd.read_excel(file)
    except Exception as e:
        print(f"Error reading Excel: {e}")
        return 

    col_name = next(
        (col for col in missing_acc.columns if "collector account" in col.lower()), None)
    
    if col_name is None:
        print("Error: no column containing 'Collector Account' was found.")
        return

    missing_acc = missing_acc[col_name]
    missing_acc = missing_acc.drop_duplicates()

    create_folder(f'{output_folder}//pdfs//Texas//San Patricio')
    download_dir = f"{output_folder}//pdfs//Texas//San Patricio//"

    options = Options()
    options.add_argument('--start-maximize')
    options.add_argument("--disable-infobars")
    options.add_argument("--disable-extensions")
    options.add_experimental_option("useAutomationExtension", False)
    options.add_experimental_option("excludeSwitches", ['enable-automation'])


    # driver = webdriver.Chrome(options=options)
    # driver = get_driver()
    driver = uc.Chrome()
    driver.delete_all_cookies()

    search_url = 'https://actweb.acttax.com/act_webdev/sanpatricio/index.jsp'
    driver.get(search_url)
    main_window = driver.current_window_handle

    not_found = []

    #Iterate in df for each Collector
    for account in missing_acc:

        filename = with_year(f"San Patricio Tax Statement - {account}.pdf", tax_year)
        file_path = os.path.join(download_dir, filename)
        file_path = os.path.normpath(file_path)
        
        if os.path.exists(file_path):
            print(f"✔ PDF already exists: {filename}")
            continue  

        try:      

            #Step 1
            searchTextBox = driver.find_element(by=By.ID, value='criteria') #Just search element by id in page
            searchTextBox.clear() #Clear just in case
            searchTextBox.send_keys(account) #Agrego al input texto

            #Step 2
            choiceAccountNr = driver.find_element(by=By.ID, value='sc4')
            choiceAccountNr.click()

            #Step 3
            searchButton = driver.find_element(by=By.XPATH, value='/html/body/div[2]/div[2]/div/div/table/tbody/tr[1]/td/div/table[2]/tbody/tr/td/center/form/table/tbody/tr[5]/td[2]/h3[2]/input') #Didnt have ID
            searchButton.click()
            time.sleep(1)

            #Step 4
            accountNumberLink = driver.find_element(by=By.XPATH, value='/html/body/div[2]/div[2]/div/div/table/tbody/tr[1]/td/form/div/table/tbody/tr/td/table/tbody/tr/td[1]/h3/a') #Didnt have ID
            accountNumberLink.click()

            #Step 5
            currentTaxStatementLink = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.PARTIAL_LINK_TEXT, "Current Tax Statement")))
            currentTaxStatementLink.click()

            #Switch window
            ventanas = driver.window_handles

            driver.switch_to.window(ventanas[-1])

            #Step 6
            clickHereLink = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.PARTIAL_LINK_TEXT, "here")))

            # clickHereLink = driver.find_element(by=By.CSS_SELECTOR, value='#middle > div > table > tbody > tr:nth-child(3) > td > div > h3 > a') #Didnt have ID
            # clickHereLink = driver.find_element(By.PARTIAL_LINK_TEXT, "here")
            # link = clickHereLink.get_attribute("href")
            link = driver.execute_script("return arguments[0].getAttribute('href');", clickHereLink)

            #Download PDF
            wget.download(link, out = file_path, bar = None)

            # With a tax year: the statement of another year is not kept
            if tax_year:
                with open(file_path, 'rb') as f:
                    data = f.read()
                try:
                    check_tax_year(data, tax_year)
                except Exception:
                    os.remove(file_path)
                    raise

            driver.close()
            driver.switch_to.window(ventanas[0])

            newSearch = driver.find_element(by=By.XPATH, value='/html/body/div[2]/div[2]/div/div/table/tbody/tr[1]/td/h3[1]/a[1]')
            newSearch.click()
            print(f"✓ Downloaded: {account}")

        except Exception as e:
            
            reason = not_found_reason(e)
            not_found.append((str(account), reason))
            print(f"✘ Not found: {account} ({reason})")

            # Back to a clean search page so one failure doesn't fail the next accounts
            for handle in driver.window_handles:
                if handle != main_window:
                    driver.switch_to.window(handle)
                    driver.close()
            driver.switch_to.window(main_window)
            driver.get(search_url)

    df = pd.DataFrame(not_found, columns=['Missing Accounts', 'Reason'])
    df.to_excel(os.path.join(download_dir, 'San Patricio not found.xlsx'), index = False)
    # df.to_excel('San Patricio not found.xlsx')
    return df
