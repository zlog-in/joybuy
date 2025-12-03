import openpyxl
import requests
from bs4 import BeautifulSoup
import time
import urllib.parse

def search_amazon_de_for_ean(ean_code):
    """
    Search Amazon.de for a product by EAN code and return the product URL.

    Args:
        ean_code: The EAN code to search for

    Returns:
        Product URL if found, None otherwise
    """
    if not ean_code or str(ean_code).strip() == '':
        return None

    # Build search URL
    search_url = f"https://www.amazon.de/s?k={ean_code}"

    # Set headers to mimic a browser
    headers = {
        'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
        'Accept-Language': 'de-DE,de;q=0.9,en-US;q=0.8,en;q=0.7',
        'Accept-Encoding': 'gzip, deflate, br',
        'Connection': 'keep-alive',
        'Upgrade-Insecure-Requests': '1'
    }

    try:
        # Make request with timeout
        response = requests.get(search_url, headers=headers, timeout=10)

        if response.status_code == 200:
            soup = BeautifulSoup(response.content, 'html.parser')

            # Find the first product link in search results
            # Amazon uses div with data-component-type="s-search-result"
            product_divs = soup.find_all('div', {'data-component-type': 's-search-result'})

            if product_divs:
                # Get the first product
                first_product = product_divs[0]

                # Find the product link
                link_tag = first_product.find('a', {'class': 'a-link-normal s-no-outline'})
                if not link_tag:
                    link_tag = first_product.find('a', {'class': 'a-link-normal'})

                if link_tag and link_tag.get('href'):
                    href = link_tag.get('href')

                    # Build full URL
                    if href.startswith('http'):
                        product_url = href
                    else:
                        product_url = f"https://www.amazon.de{href}"

                    # Clean up the URL (remove extra parameters)
                    if '/dp/' in product_url or '/gp/product/' in product_url:
                        return product_url

            print(f"  No product found for EAN: {ean_code}")
            return None
        else:
            print(f"  Error: Status code {response.status_code} for EAN: {ean_code}")
            return None

    except Exception as e:
        print(f"  Error searching for EAN {ean_code}: {str(e)}")
        return None


def main():
    input_file = 'input.xlsx'
    output_file = 'output.xlsx'

    print("Loading input.xlsx...")
    wb = openpyxl.load_workbook(input_file)
    ws = wb['PE']

    # Find header row and columns
    header_row = 4  # Based on examination, headers are in row 4
    ean_col = 4     # Column D (EAN_code)
    link_col = 19   # Column S (LINK)

    print(f"Total rows in sheet: {ws.max_row}")
    print(f"\nProcessing EAN codes and searching Amazon.de...\n")

    processed = 0
    found = 0

    # Start from row 5 (first data row after header)
    for row_num in range(5, ws.max_row + 1):
        ean_cell = ws.cell(row=row_num, column=ean_col)
        link_cell = ws.cell(row=row_num, column=link_col)

        ean_code = ean_cell.value

        # Skip if no EAN code
        if not ean_code or str(ean_code).strip() == '':
            continue

        print(f"[{row_num - 4}/{ws.max_row - 4}] Searching for EAN: {ean_code}")

        # Search Amazon
        product_url = search_amazon_de_for_ean(ean_code)

        if product_url:
            link_cell.value = product_url
            found += 1
            print(f"  ✓ Found: {product_url}")
        else:
            print(f"  ✗ Not found")

        processed += 1

        # Add delay to avoid rate limiting (2-3 seconds between requests)
        time.sleep(2.5)

    # Save to output file
    print(f"\n\nSaving results to {output_file}...")
    wb.save(output_file)

    print(f"\n{'='*60}")
    print(f"Done!")
    print(f"Processed: {processed} EAN codes")
    print(f"Found: {found} products")
    print(f"Not found: {processed - found}")
    print(f"Output saved to: {output_file}")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
