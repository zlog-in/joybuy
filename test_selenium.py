import openpyxl
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
import time
import random


def setup_driver():
    """Set up Chrome driver"""
    chrome_options = Options()
    chrome_options.add_argument('--disable-blink-features=AutomationControlled')
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--window-size=1920,1080')
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option('useAutomationExtension', False)

    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=chrome_options)

    driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
    return driver


def clean_amazon_url(url):
    """Clean Amazon URL to extract just the essential part"""
    try:
        if '/dp/' in url:
            parts = url.split('/dp/')
            if len(parts) > 1:
                product_id = parts[1].split('/')[0].split('?')[0]
                return f"https://www.amazon.de/dp/{product_id}"
        elif '/gp/product/' in url:
            parts = url.split('/gp/product/')
            if len(parts) > 1:
                product_id = parts[1].split('/')[0].split('?')[0]
                return f"https://www.amazon.de/dp/{product_id}"
        return url
    except:
        return url


def search_amazon(driver, ean_code):
    """Search Amazon for EAN code - skip sponsored results"""
    try:
        search_url = f"https://www.amazon.de/s?k={ean_code}"
        print(f"  Navigating to: {search_url}")

        driver.get(search_url)
        time.sleep(random.uniform(2, 4))

        wait = WebDriverWait(driver, 10)
        wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, 'div[data-component-type="s-search-result"]')))

        products = driver.find_elements(By.CSS_SELECTOR, 'div[data-component-type="s-search-result"]')
        print(f"  Found {len(products)} product results")

        if products:
            # Loop through products to find first non-sponsored one
            for product in products:
                try:
                    link_element = product.find_element(By.CSS_SELECTOR, 'a.a-link-normal.s-no-outline')
                except:
                    try:
                        link_element = product.find_element(By.CSS_SELECTOR, 'a.a-link-normal')
                    except:
                        continue

                if link_element:
                    product_url = link_element.get_attribute('href')

                    # Skip sponsored links
                    if product_url and ('/sspa/' in product_url or '/gp/slredirect/' in product_url):
                        print(f"  Skipping sponsored result")
                        continue

                    # Return first valid non-sponsored product
                    if product_url and ('/dp/' in product_url or '/gp/product/' in product_url):
                        clean_url = clean_amazon_url(product_url)
                        return clean_url

        return None

    except Exception as e:
        print(f"  Error: {str(e)}")
        return None


# Test with first 2 EAN codes
print("Testing Selenium-based Amazon search...\n")

wb = openpyxl.load_workbook('input.xlsx')
ws = wb['PE']

test_eans = [
    ws.cell(row=5, column=4).value,
    ws.cell(row=6, column=4).value,
]

print("Setting up Chrome driver...")
driver = setup_driver()
print("Driver ready!\n")

try:
    for i, ean_code in enumerate(test_eans, 1):
        print(f"Test {i}: Searching for EAN {ean_code}")
        product_url = search_amazon(driver, ean_code)

        if product_url:
            print(f"  ✓ Success! Found: {product_url}\n")
        else:
            print(f"  ✗ Not found\n")

        time.sleep(3)

finally:
    print("Closing browser...")
    driver.quit()

print("Test complete!")
