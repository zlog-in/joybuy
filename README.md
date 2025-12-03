# Amazon EAN Code Scraper

This tool extracts EAN codes from an Excel file and searches Amazon.de to find and add product URLs.

## Features

- Reads EAN codes from the PE sheet in `input.xlsx`
- Searches Amazon.de for each EAN code
- Extracts product URLs from search results
- Writes results to `output.xlsx` with populated LINK column
- Uses Selenium WebDriver to avoid bot detection

## Requirements

- Python 3.x
- Chrome browser installed
- Virtual environment with required packages

## Installation

The virtual environment is already set up with all required packages:
- pandas
- openpyxl
- requests
- beautifulsoup4
- selenium
- webdriver-manager

## Usage

### Option 1: Run the main scraper (all EAN codes)

This will process all EAN codes in the PE sheet:

```bash
source venv/bin/activate
python3 amazon_selenium_scraper.py
```

**Note:** Processing ~130 EAN codes will take approximately 6-10 minutes due to delays between requests to avoid being blocked by Amazon.

### Option 2: Test with a few EAN codes first

```bash
source venv/bin/activate
python3 test_selenium.py
```

This tests the first 2 EAN codes to verify everything works correctly.

## How It Works

1. Loads `input.xlsx` and reads the PE sheet
2. Extracts EAN codes from column D (EAN_code)
3. For each EAN code:
   - Searches Amazon.de using the format: `https://www.amazon.de/s?k={EAN_CODE}`
   - Finds the first product in search results
   - Extracts the product URL
   - Writes the URL to column S (LINK)
4. Saves all results to `output.xlsx`

## Output

The script will create `output.xlsx` with:
- All original data from `input.xlsx`
- Updated LINK column with Amazon.de product URLs
- Progress information showing found/not found counts

## Browser Behavior

- The script uses Chrome in headless mode (no visible window)
- To see the browser in action, edit `amazon_selenium_scraper.py` and comment out the headless option
- Random delays (3-6 seconds) between requests prevent rate limiting

## Files

- `amazon_selenium_scraper.py` - Main script for processing all EAN codes
- `test_selenium.py` - Test script for verifying functionality
- `amazon_ean_scraper.py` - Alternative requests-based scraper (may get blocked)
- `input.xlsx` - Source file with EAN codes
- `output.xlsx` - Generated file with product URLs

## Troubleshooting

If you encounter errors:

1. **Chrome driver issues**: The script auto-downloads ChromeDriver via webdriver-manager
2. **Amazon blocking**: Increase delays in the script (currently 3-6 seconds)
3. **No results found**: Some EAN codes may not exist on Amazon.de
