import time
import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ===== CONFIG =====
FILE_PATH = "C:\\code\\value.xlsx"
URL = "https://www.buyfair.com.au/booking/index.html"

# ===== DRIVER SETUP =====
def setup_driver():
    options = Options()
    options.add_argument("--start-maximized")

    driver = webdriver.Chrome(options=options)
    return driver

# ===== LOAD EXCEL =====
def load_file():
    df = pd.read_excel(FILE_PATH)

    # Ensure columns exist
    if "SKU" not in df.columns:
        raise Exception("Excel must have column named 'SKU'")

    if "Title" not in df.columns:
        df["Title"] = ""

    # Fix datatype issues
    df["SKU"] = df["SKU"].astype(str)
    df["Title"] = df["Title"].astype(str)

    return df

# ===== SAFE SAVE =====
def safe_save(df):
    while True:
        try:
            df.to_excel(FILE_PATH, index=False)
            print("Saved ✅")
            break
        except PermissionError:
            print("⚠️ Close Excel file! Retrying...")
            time.sleep(3)

# ===== CLOSE POPUP (IF ANY) =====
def close_popup(driver):
    try:
        driver.switch_to.default_content()

        iframe = driver.find_elements(By.ID, "bf_lightboxIframe")

        if iframe:
            driver.switch_to.frame(iframe[0])

            # Try pressing ESC (more reliable)
            driver.switch_to.default_content()
            webdriver.ActionChains(driver).send_keys("\uE00C").perform()  # ESC

            time.sleep(1)

    except:
        driver.switch_to.default_content()

# ===== SEARCH SKU =====
def search_sku(driver, sku):
    wait = WebDriverWait(driver, 10)

    # Close popup if blocking
    close_popup(driver)

    # Find input box
    search_box = wait.until(EC.element_to_be_clickable((By.ID, "sku")))

    # Click first (VERY IMPORTANT)
    search_box.click()
    time.sleep(0.5)

    # Clear properly
    search_box.clear()
    time.sleep(0.5)

    # Type SKU
    search_box.send_keys(sku)
    time.sleep(0.5)

    # Click search button
    search_btn = wait.until(EC.element_to_be_clickable((By.ID, "bt_search")))
    search_btn.click()

    time.sleep(2)

# ===== GET TITLE =====
def get_title(driver):
    try:
        wait = WebDriverWait(driver, 10)

        title_element = wait.until(
            EC.presence_of_element_located((By.CLASS_NAME, "product-title"))
        )

        title = title_element.text.strip()

        return title if title else "NOT FOUND"

    except:
        return "NOT FOUND"

# ===== MAIN =====
def main():
    driver = setup_driver()

    print("Opening:", URL)
    driver.get(URL)

    input("Login manually, then press ENTER...")

    df = load_file()

    for i in range(len(df)):
        sku = df.loc[i, "SKU"].strip()

        if not sku or sku == "nan":
            continue

        print(f"\nProcessing SKU: {sku}")

        try:
            close_popup(driver)

            search_sku(driver, sku)

            title = get_title(driver)

            print("Title:", title)

            df.loc[i, "Title"] = title

            safe_save(df)   # 🔥 saves after EACH row

        except Exception as e:
            print(f"Error SKU {sku}: {e}")
            continue

    print("\nDONE ✅")

# ===== RUN =====
if __name__ == "__main__":
    main()