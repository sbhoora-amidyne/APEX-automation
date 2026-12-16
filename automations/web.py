import time
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from login import PASSWORD
from selenium.webdriver.common.keys import Keys
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))   # APEX-automation\

from processExcel import load_rows

def get_pdfs(barcodes=r"C:\Users\ShubhiBhoora\repositories\APEX-automation\CVP 2.xlsx"):
    rows = load_rows(Path(barcodes))
    # print(rows)

    driver = webdriver.Chrome()
    driver.get("https://apex.mobileform.net/Home")

    # Click a button
    driver.find_element(By.ID, "LoginId").send_keys("sbhoora@amidyne.com")
    driver.find_element(By.CLASS_NAME, "btn-success").click()

    wait = WebDriverWait(driver, 30)
    pw = wait.until(EC.visibility_of_element_located((By.ID, "Password")))
    pw.send_keys(PASSWORD)

    driver.find_element(By.CLASS_NAME, "btn-success").click()
    time.sleep(3)

    sb = wait.until(EC.visibility_of_element_located((By.CLASS_NAME, "sidebar-toggle")))
    sb.click()

    item = wait.until(EC.element_to_be_clickable(
        (By.CSS_SELECTOR, "body > div.wrapper > aside > div.sidebar > nav > ul > li:nth-child(5) > a")
    ))
    item.click()

    item = wait.until(EC.element_to_be_clickable(
        (By.CSS_SELECTOR, "body > div.wrapper > aside > div.sidebar > nav > ul > li.nav-item.menu-is-opening.menu-open > ul > li:nth-child(1) > a")
    ))
    item.click()

    time.sleep(3)

    wait.until(EC.element_to_be_clickable((By.ID, "select2-FormFilterId-container"))).click()

    formTXT = wait.until(EC.visibility_of_element_located((By.CLASS_NAME, "select2-search__field")))
    formTXT.send_keys("CVP final")
    formTXT.send_keys(Keys.ENTER)

    dateRange = wait.until(EC.visibility_of_element_located((By.ID, "select2-appnDateFilterMini-container")))
    dateRange.click()
    wait.until(EC.element_to_be_clickable(
        (By.XPATH, "//li[contains(@class,'select2-results__option') and normalize-space()='All']")
    )).click()


    for row in rows:
        pole = wait.until(EC.visibility_of_element_located((By.ID, "SearchId")))
        pole.click()
        pole.send_keys(Keys.CONTROL, "a")
        pole.send_keys(Keys.DELETE)
        pole.send_keys(row["Equipment Number \n/Barcode"])
        pole.send_keys(Keys.ENTER)
        pole.send_keys(Keys.ENTER)

        exp = wait.until(EC.element_to_be_clickable(
            (By.CSS_SELECTOR, "#content > div > div.col-md-10 > div.timeLineScroller > div > div:nth-child(1) > div > div.timeline-footer.pt-1 > div > a.btn.btn-link.btn-sm.py-0.singleEntryExportLink")
        ))
        exp.click()

        wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#SelectedTemplate-select2 > span.selection > span"))).click()
        wait.until(EC.element_to_be_clickable(
            (By.XPATH, "//li[contains(@class,'select2-results__option') and normalize-space()='CVP Final Certificate - CODEDv2.docx']")
        )).click()
        wait.until(EC.element_to_be_clickable((By.ID, "btn-download-image"))).click()
        time.sleep(5)
        wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "#toast-container > div.toast.toast-success > div > a"))).click()

    input("Press Enter to close the browser...")
    driver.quit()
