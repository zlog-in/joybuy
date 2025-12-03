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
    """Set up Chrome driver with options to avoid detection"""
    chrome_options = Options()

    # Headless mode (run without opening browser window)
    # Comment out the next line if you want to see the browser
    # chrome_options.add_argument('--headless')

    # Options to avoid detection
    chrome_options.add_argument('--disable-blink-features=AutomationControlled')
    chrome_options.add_argument('--no-sandbox')
    chrome_options.add_argument('--disable-dev-shm-usage')
    chrome_options.add_argument('--disable-gpu')
    chrome_options.add_argument('--window-size=1920,1080')
    chrome_options.add_argument('--user-agent=Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')

    # Disable automation flags
    chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
    chrome_options.add_experimental_option('useAutomationExtension', False)

    # Initialize driver
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=chrome_options)

    # Execute CDP commands to avoid detection
    driver.execute_cdp_cmd('Network.setUserAgentOverride', {
        "userAgent": 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
    })
    driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

    return driver


def clean_amazon_url(url):
    """
    Clean Amazon URL to extract just the essential part.

    Args:
        url: Full Amazon product URL

    Returns:
        Cleaned URL in format: https://www.amazon.de/dp/{PRODUCT_ID}
    """
    try:
        # Extract product ID from /dp/ URL
        if '/dp/' in url:
            parts = url.split('/dp/')
            if len(parts) > 1:
                product_id = parts[1].split('/')[0].split('?')[0]
                return f"https://www.amazon.de/dp/{product_id}"

        # Extract product ID from /gp/product/ URL
        elif '/gp/product/' in url:
            parts = url.split('/gp/product/')
            if len(parts) > 1:
                product_id = parts[1].split('/')[0].split('?')[0]
                return f"https://www.amazon.de/dp/{product_id}"

        # If we can't parse it, return original
        return url
    except:
        return url


def search_amazon_de_for_ean(driver, ean_code):
    """
    Search Amazon.de for a product by EAN code and return the product URL.

    Args:
        driver: Selenium WebDriver instance
        ean_code: The EAN code to search for

    Returns:
        Product URL if found, None otherwise
    """
    if not ean_code or str(ean_code).strip() == '':
        return None

    try:
        # Build search URL
        search_url = f"https://www.amazon.de/s?k={ean_code}"

        # Navigate to search page
        driver.get(search_url)

        # Random delay to mimic human behavior
        time.sleep(random.uniform(2, 4))

        # Wait for search results to load
        wait = WebDriverWait(driver, 10)

        # Try to find product results
        try:
            # Wait for search results container
            wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, 'div[data-component-type="s-search-result"]')))

            # Find all product results
            products = driver.find_elements(By.CSS_SELECTOR, 'div[data-component-type="s-search-result"]')

            if products:
                # Loop through products to find the first non-sponsored one
                for product in products:
                    # Check if this is a sponsored product
                    try:
                        # Sponsored products often have specific data attributes
                        is_sponsored = product.get_attribute('data-asin') and \
                                     ('AdHolder' in product.get_attribute('class') or \
                                      'puis-sponsored-label-text' in product.get_attribute('outerHTML'))
                    except:
                        is_sponsored = False

                    # Find the product link
                    try:
                        link_element = product.find_element(By.CSS_SELECTOR, 'a.a-link-normal.s-no-outline')
                    except:
                        try:
                            link_element = product.find_element(By.CSS_SELECTOR, 'a.a-link-normal')
                        except:
                            link_element = None

                    if link_element:
                        product_url = link_element.get_attribute('href')

                        # Skip sponsored links (they contain /sspa/ or /gp/slredirect/)
                        if product_url and ('/sspa/' in product_url or '/gp/slredirect/' in product_url):
                            continue

                        # Return first valid non-sponsored product URL
                        if product_url and ('/dp/' in product_url or '/gp/product/' in product_url):
                            # Clean URL - extract just the essential part
                            clean_url = clean_amazon_url(product_url)
                            return clean_url

        except Exception as e:
            print(f"    Error finding product: {str(e)}")

        return None

    except Exception as e:
        print(f"    Error during search: {str(e)}")
        return None


def main():
    input_file = 'input.xlsx'
    output_file = 'output.xlsx'

    print("Loading input.xlsx...")
    wb = openpyxl.load_workbook(input_file)
    ws = wb['PE']

    # Find header row and columns
    header_row = 4  # Headers are in row 4
    ean_col = 4     # Column D (EAN_code)
    link_col = 19   # Column S (LINK)

    print(f"Total rows in sheet: {ws.max_row}")
    print(f"\nSetting up Chrome driver...")

    # Initialize Chrome driver
    driver = setup_driver()

    print(f"Chrome driver ready!")
    print(f"\nProcessing EAN codes and searching Amazon.de...\n")

    processed = 0
    found = 0
    not_found = 0

    try:
        # Start from row 5 (first data row after header)
        for row_num in range(5, ws.max_row + 1):
            ean_cell = ws.cell(row=row_num, column=ean_col)
            link_cell = ws.cell(row=row_num, column=link_col)

            ean_code = ean_cell.value

            # Skip if no EAN code
            if not ean_code or str(ean_code).strip() == '':
                continue

            # Skip if link already exists
            existing_link = link_cell.value
            if existing_link and str(existing_link).strip() and 'amazon.de' in str(existing_link):
                print(f"[{processed + 1}/{ws.max_row - 4}] Skipping (already has link): {ean_code}", flush=True)
                processed += 1
                found += 1
                continue

            print(f"[{processed + 1}/{ws.max_row - 4}] Searching for EAN: {ean_code}", flush=True)

            # Search Amazon
            product_url = search_amazon_de_for_ean(driver, ean_code)

            if product_url:
                link_cell.value = product_url
                found += 1
                print(f"    ✓ Found: {product_url}", flush=True)
            else:
                not_found += 1
                print(f"    ✗ Not found", flush=True)

            processed += 1

            # Save progress every 10 items
            if processed % 10 == 0:
                wb.save(output_file)
                print(f"    📝 Progress saved ({processed}/{ws.max_row - 4})", flush=True)

            # Random delay between requests (3-6 seconds)
            delay = random.uniform(3, 6)
            print(f"    Waiting {delay:.1f}s before next request...", flush=True)
            time.sleep(delay)

    finally:
        # Close the browser
        print("\n\nClosing browser...")
        driver.quit()

    # Save to output file
    print(f"Saving results to {output_file}...")
    wb.save(output_file)

    print(f"\n{'='*60}")
    print(f"Done!")
    print(f"Processed: {processed} EAN codes")
    print(f"Found: {found} products")
    print(f"Not found: {not_found}")
    print(f"Output saved to: {output_file}")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
