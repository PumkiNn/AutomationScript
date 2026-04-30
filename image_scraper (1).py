import os
import sys
import time
import hashlib
import requests
import pandas as pd
from urllib.parse import urlparse
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import WebDriverException

# Force UTF-8 output so any Unicode prints correctly on Windows terminals
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

# ===== CONFIG =====
EXCEL_FILE = r"C:\code\python\data.xlsx"
BASE_FOLDER = "Pictures"
MAX_IMAGES = 12
MIN_IMAGE_BYTES = 15000    # Skip files smaller than 15 KB (icons, spacers)
MIN_IMAGE_DIMENSION = 200  # Skip images narrower/shorter than 200px

# ===== JUNK URL PATTERNS =====
# Any image URL containing one of these substrings is skipped
JUNK_URL_PATTERNS = [
    "icon", "logo", "banner", "sprite", "avatar", "badge",
    "flag", "rating", "star", "arrow", "button", "nav",
    "header", "footer", "social", "payment", "trust",
    "captcha", "spinner", "loading", "placeholder",
    ".gif", ".svg", "tracking", "pixel", "beacon",
    "1x1", "blank", "spacer", "ad_", "_ad", "promo",
]

# ===== SITE CONFIGS =====
# Keys are matched against the page domain (longest key wins).
# container_selectors: CSS selectors for the product gallery container.
# Images are only collected from INSIDE these containers (Strategy 1).
# If none match, a full-page scored fallback runs (Strategy 2).
SITE_CONFIGS = {
    "aliexpress.com": {
        "container_selectors": [
            ".product-image-gallery",
            ".image-gallery",
            "[class*='gallery']",
            "[class*='product-image']",
            "[class*='pdp-image']",
            ".slider-wrapper",
            "[class*='main-image']",
            "[class*='mainImage']",
        ],
        "referer": "https://www.aliexpress.com/",
        "scroll_pause": 2,
        "load_wait": 6,
    },
    "ebay.com": {
        "container_selectors": [
            "#vi-magnify-preload",
            ".ux-image-carousel-container",
            ".ux-image-carousel",
            "[class*='img-carousel']",
            "[id*='img-preview']",
            ".d-image-container",
        ],
        "extra_attrs": ["data-zoom-src", "data-src-zoom"],
        "referer": "https://www.ebay.com/",
        "scroll_pause": 3,
        "load_wait": 8,
    },
    # All Amazon regional stores share the same HTML structure.
    # Longer keys (amazon.co.uk, amazon.com.au) are matched first.
    "amazon.com.au": {
        "container_selectors": [
            "#imgTagWrapperId", "#altImages", "#imageBlock", "[class*='image-block']",
        ],
        "referer": "https://www.amazon.com.au/",
        "scroll_pause": 2,
        "load_wait": 5,
    },
    "amazon.co.uk": {
        "container_selectors": [
            "#imgTagWrapperId", "#altImages", "#imageBlock", "[class*='image-block']",
        ],
        "referer": "https://www.amazon.co.uk/",
        "scroll_pause": 2,
        "load_wait": 5,
    },
    "amazon.co.jp": {
        "container_selectors": [
            "#imgTagWrapperId", "#altImages", "#imageBlock", "[class*='image-block']",
        ],
        "referer": "https://www.amazon.co.jp/",
        "scroll_pause": 2,
        "load_wait": 5,
    },
    "amazon.com": {
        "container_selectors": [
            "#imgTagWrapperId", "#altImages", "#imageBlock", "[class*='image-block']",
        ],
        "referer": "https://www.amazon.com/",
        "scroll_pause": 2,
        "load_wait": 5,
    },
    "amazon.ca": {
        "container_selectors": [
            "#imgTagWrapperId", "#altImages", "#imageBlock", "[class*='image-block']",
        ],
        "referer": "https://www.amazon.ca/",
        "scroll_pause": 2,
        "load_wait": 5,
    },
    "amazon.de": {
        "container_selectors": [
            "#imgTagWrapperId", "#altImages", "#imageBlock", "[class*='image-block']",
        ],
        "referer": "https://www.amazon.de/",
        "scroll_pause": 2,
        "load_wait": 5,
    },
    "amazon.fr": {
        "container_selectors": [
            "#imgTagWrapperId", "#altImages", "#imageBlock", "[class*='image-block']",
        ],
        "referer": "https://www.amazon.fr/",
        "scroll_pause": 2,
        "load_wait": 5,
    },
    # Generic fallback — used when no domain above matches
    "_default": {
        "container_selectors": [
            "[class*='product-image']",
            "[class*='gallery']",
            "[class*='main-image']",
            "[class*='pdp']",
            "[id*='product-image']",
            "[id*='gallery']",
        ],
        "referer": "",
        "scroll_pause": 2,
        "load_wait": 6,
    },
}


# ===== DRIVER =====
def get_driver():
    options = Options()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)
    driver = webdriver.Chrome(options=options)
    driver.execute_script(
        "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
    )
    return driver


# ===== HELPERS =====
def ensure_dir(path):
    os.makedirs(path, exist_ok=True)


def get_site_config(url):
    """Match the URL domain to a site config. Longest key wins (amazon.ca > amazon.com)."""
    domain = urlparse(url).netloc.lower()
    candidates = sorted(
        [k for k in SITE_CONFIGS if k != "_default"],
        key=len,
        reverse=True,   # longest first so specific domains win
    )
    for key in candidates:
        if key in domain:
            return SITE_CONFIGS[key]
    return SITE_CONFIGS["_default"]


def is_junk_url(url):
    low = url.lower()
    return any(pat in low for pat in JUNK_URL_PATTERNS)


def extract_best_from_srcset(srcset_val):
    """
    Parse 'url1 300w, url2 600w, url3 1200w' -> return url3 (highest res).
    """
    urls = []
    for part in srcset_val.split(","):
        tokens = part.strip().split()
        if tokens:
            urls.append(tokens[0])
    return urls[-1] if urls else None


def normalise_url(url, page_url):
    url = url.strip()
    if url.startswith("//"):
        return "https:" + url
    if url.startswith("/"):
        p = urlparse(page_url)
        return f"{p.scheme}://{p.netloc}{url}"
    return url


def url_fingerprint(url):
    """Strip quality/format suffixes so near-duplicate URLs hash the same."""
    for suffix in ["_.webp", "_Q90.jpg", "_Q75.jpg", "_Q60.jpg", ".avif"]:
        if suffix in url:
            url = url.split(suffix)[0]
    return hashlib.md5(url.encode()).hexdigest()


def collect_img_urls(elements, page_url, extra_attrs=None):
    """
    Extract the best URL from each <img> element.
    Priority: data-zoom-src > extra_attrs > srcset (highest res) > data-src > src
    """
    attr_order = ["data-zoom-src"] + (extra_attrs or []) + [
        "srcset", "data-src", "data-lazy-src", "src"
    ]
    seen = set()
    urls = []

    for img in elements:
        try:
            best = None
            for attr in attr_order:
                val = img.get_attribute(attr)
                if not val:
                    continue
                if attr == "srcset":
                    val = extract_best_from_srcset(val)
                else:
                    val = val.strip().split(" ")[0]   # handle "url descriptor" in src
                if val and ("http" in val or val.startswith("//") or val.startswith("/")):
                    best = normalise_url(val, page_url)
                    break

            if best and not is_junk_url(best):
                fp = url_fingerprint(best)
                if fp not in seen:
                    seen.add(fp)
                    urls.append(best)
        except Exception:
            continue

    return urls


def find_images_in_page(driver, page_url, cfg):
    """
    Strategy 1 - Container scoped: find the product gallery by CSS selector
                 and collect images only from inside it.
    Strategy 2 - Scored fallback: score all page images by pixel area,
                 skipping tiny/banner-shaped ones.
    """
    extra_attrs = cfg.get("extra_attrs", [])

    # Strategy 1
    for selector in cfg["container_selectors"]:
        try:
            containers = driver.find_elements(By.CSS_SELECTOR, selector)
            if not containers:
                continue
            imgs = []
            for c in containers:
                imgs.extend(c.find_elements(By.TAG_NAME, "img"))
            if imgs:
                urls = collect_img_urls(imgs, page_url, extra_attrs)
                if urls:
                    print(f"  [OK] {len(urls)} candidate URLs via '{selector}'")
                    return urls
        except Exception:
            continue

    # Strategy 2 - fallback
    print("  [WARN] No container matched - running full-page scored scan")
    all_imgs = driver.find_elements(By.TAG_NAME, "img")
    scored = []
    for img in all_imgs:
        try:
            w = int(img.get_attribute("naturalWidth") or img.size.get("width", 0))
            h = int(img.get_attribute("naturalHeight") or img.size.get("height", 0))
            if w < MIN_IMAGE_DIMENSION or h < MIN_IMAGE_DIMENSION:
                continue
            ratio = max(w, h) / max(min(w, h), 1)
            if ratio > 4:   # skip wide banners
                continue
            scored.append((w * h, img))
        except Exception:
            continue

    scored.sort(key=lambda x: x[0], reverse=True)
    top_imgs = [img for _, img in scored[:20]]
    urls = collect_img_urls(top_imgs, page_url, extra_attrs)
    print(f"  [OK] Fallback found {len(urls)} candidate URLs")
    return urls


def smart_scroll(driver, cfg):
    """
    Scroll only ~35-55% of page height - enough to trigger lazy-load on
    the product gallery, but NOT enough to hit the 'Related Products' zone.
    """
    pause = cfg.get("scroll_pause", 2)
    driver.execute_script(
        "window.scrollTo(0, Math.floor(document.body.scrollHeight * 0.35));"
    )
    time.sleep(pause)
    driver.execute_script(
        "window.scrollTo(0, Math.floor(document.body.scrollHeight * 0.55));"
    )
    time.sleep(pause)


def download_images(urls, save_folder, referer, max_count=MAX_IMAGES):
    ensure_dir(save_folder)
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
        ),
        "Referer": referer or "",
        "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
    }

    count = 0
    seen_hashes = set()

    for url in urls:
        if count >= max_count:
            break
        try:
            resp = requests.get(url, headers=headers, timeout=12)
            if resp.status_code != 200:
                continue
            content = resp.content
            if len(content) < MIN_IMAGE_BYTES:
                continue   # too small - skip icons/spacers

            # Skip byte-identical duplicates
            content_hash = hashlib.md5(content).hexdigest()
            if content_hash in seen_hashes:
                continue
            seen_hashes.add(content_hash)

            ct = resp.headers.get("Content-Type", "")
            ext = ".webp" if "webp" in ct else ".png" if "png" in ct else ".jpg"

            path = os.path.join(save_folder, f"image_{count:02d}{ext}")
            with open(path, "wb") as f:
                f.write(content)
            count += 1
            print(f"    -> Saved image_{count:02d}{ext}  ({len(content)//1024} KB)")

        except Exception as e:
            print(f"    [FAIL] Download error: {e}")
            continue

    return count


# ===== MAIN =====
def main():
    try:
        df = pd.read_excel(EXCEL_FILE, header=None)
    except Exception as e:
        print(f"Excel Error: {e}")
        return

    driver = get_driver()
    sku_index = 0

    for index, row in df.iterrows():
        if len(row) < 3:
            continue
        link = str(row[2]).strip()
        if "http" not in link:
            continue

        cfg = get_site_config(link)
        print(f"\n[{sku_index + 1}] {link}")
        print(f"  Domain config: {urlparse(link).netloc}")

        attempts = 0
        while attempts < 2:
            try:
                driver.get(link)
                time.sleep(cfg.get("load_wait", 6))
                smart_scroll(driver, cfg)

                try:
                    WebDriverWait(driver, 8).until(
                        EC.presence_of_element_located((By.TAG_NAME, "img"))
                    )
                except Exception:
                    pass

                urls = find_images_in_page(driver, link, cfg)
                main_f = (sku_index // 6) + 1
                sub_f  = (sku_index % 6) + 1
                save_path = os.path.join(BASE_FOLDER, str(main_f), str(sub_f))

                saved = download_images(urls, save_path, cfg.get("referer", ""))
                print(f"  [DONE] Saved {saved} images -> {save_path}")
                break

            except WebDriverException:
                print(f"  [WARN] Browser lost. Restarting... (attempt {attempts + 1})")
                try:
                    driver.quit()
                except Exception:
                    pass
                driver = get_driver()
                attempts += 1

            except Exception as e:
                print(f"  [ERROR] {e}")
                break

        sku_index += 1

    driver.quit()
    print("\nALL DONE")


if __name__ == "__main__":
    main()
