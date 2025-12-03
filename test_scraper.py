import openpyxl
import requests
from bs4 import BeautifulSoup
import time

def search_amazon_de_for_ean(ean_code):
    """Test the Amazon search functionality with a single EAN code"""
    if not ean_code or str(ean_code).strip() == '':
        return None

    search_url = f"https://www.amazon.de/s?k={ean_code}"

    headers = {
        'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
        'Accept-Language': 'de-DE,de;q=0.9,en-US;q=0.8,en;q=0.7',
    }

    try:
        print(f"  Searching: {search_url}")
        response = requests.get(search_url, headers=headers, timeout=10)
        print(f"  Status code: {response.status_code}")

        if response.status_code == 200:
            soup = BeautifulSoup(response.content, 'html.parser')

            # Find product results
            product_divs = soup.find_all('div', {'data-component-type': 's-search-result'})
            print(f"  Found {len(product_divs)} product results")

            if product_divs:
                first_product = product_divs[0]
                link_tag = first_product.find('a', {'class': 'a-link-normal s-no-outline'})
                if not link_tag:
                    link_tag = first_product.find('a', {'class': 'a-link-normal'})

                if link_tag and link_tag.get('href'):
                    href = link_tag.get('href')
                    if href.startswith('http'):
                        product_url = href
                    else:
                        product_url = f"https://www.amazon.de{href}"
                    return product_url

        return None

    except Exception as e:
        print(f"  Error: {str(e)}")
        return None


# Test with first few EAN codes from the file
print("Testing Amazon.de search with sample EAN codes...\n")

wb = openpyxl.load_workbook('input.xlsx')
ws = wb['PE']

# Test with first 3 EAN codes
test_rows = [5, 6, 7]  # Rows 5, 6, 7

for row_num in test_rows:
    ean_code = ws.cell(row=row_num, column=4).value
    print(f"\nTesting EAN: {ean_code}")

    product_url = search_amazon_de_for_ean(ean_code)

    if product_url:
        print(f"  ✓ Success! Found: {product_url}")
    else:
        print(f"  ✗ Not found")

    time.sleep(2)

print("\n\nTest complete!")
