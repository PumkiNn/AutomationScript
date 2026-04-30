import os
import time
import requests
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import WebDriverException

# ===== CONFIG =====
EXCEL_FILE = r"C:\code\python\data.xlsx"
BASE_FOLDER = "Pictures"

def get_driver():
    options = Options()
    options.add_argument("--start-maximized")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option('useAutomationExtension', False)
    
    driver = webdriver.Chrome(options=options)
    driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
    return driver

def ensure_dir(path):
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)

def download_images_from_page(driver, save_folder, is_ebay=False):
    ensure_dir(save_folder)

    # ===== SCROLL (important for all sites) =====
    driver.execute_script("window.scrollBy(0, 500);")
    time.sleep(1)
    driver.execute_script("window.scrollBy(0, 1000);")
    time.sleep(2)

    # Extra behavior for eBay (helps bypass detection)
    if is_ebay:
        time.sleep(3)
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(2)

    imgs = driver.find_elements(By.TAG_NAME, "img")
    image_urls = set()

    for img in imgs:
        try:
            attrs = ["src", "data-src", "srcset", "data-lazy-src"]

            # eBay uses this for high-quality images
            if is_ebay:
                attrs.append("data-zoom-src")

            for attr in attrs:
                val = img.get_attribute(attr)
                if val and "http" in val:
                    url = val.split(",")[0].strip().split(" ")[0]
                    image_urls.add(url)
        except:
            continue

    headers = {
        'User-Agent': 'Mozilla/5.0',
        'Referer': 'https://www.aliexpress.com/'
    }

    # Use eBay referer if needed
    if is_ebay:
        headers['Referer'] = 'https://www.ebay.com/'

    count = 0
    for url in image_urls:
        if "icon" in url.lower() or "logo" in url.lower() or ".gif" in url.lower():
            continue

        try:
            clean_url = url.split("_.webp")[0].split("_Q90")[0]
            if not clean_url.startswith("http"):
                clean_url = "https:" + clean_url

            resp = requests.get(clean_url, headers=headers, timeout=10)

            if resp.status_code == 200 and len(resp.content) > 5000:
                path = os.path.join(save_folder, f"image_{count}.jpg")
                with open(path, "wb") as f:
                    f.write(resp.content)

                count += 1
                if count >= 12:
                    break
        except:
            continue

    return count

# ===== START =====
try:
    df = pd.read_excel(EXCEL_FILE, header=None)
except Exception as e:
    print(f"Excel Error: {e}")
    exit()

driver = get_driver()
sku_index = 0

for index, row in df.iterrows():
    if len(row) < 3:
        continue

    link = str(row[2])
    if "http" not in link:
        continue

    print(f"\n[{sku_index+1}] Target: {link}")

    is_ebay = "ebay" in link.lower()

    attempts = 0
    while attempts < 2:
        try:
            driver.get(link)

            # More wait for eBay
            if is_ebay:
                time.sleep(8)
            else:
                time.sleep(6)

            main_f = (sku_index // 6) + 1
            sub_f = (sku_index % 6) + 1
            save_path = os.path.join(BASE_FOLDER, str(main_f), str(sub_f))

            saved = download_images_from_page(driver, save_path, is_ebay)
            print(f"Done. Saved {saved} images to {save_path}")
            break

        except WebDriverException:
            print(f"Browser connection lost. Refreshing session... (Attempt {attempts + 1})")
            try:
                driver.quit()
            except:
                pass

            driver = get_driver()
            attempts += 1

        except Exception as e:
            print(f"Error: {e}")
            break

    sku_index += 1

driver.quit()
print("\nALL DONE ✅")