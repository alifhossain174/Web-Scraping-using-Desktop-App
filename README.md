# ServerSupply Scraper

A Python-based web scraper for ServerSupply.com that extracts product information, details, and images using Playwright with Chrome DevTools Protocol (CDP) integration.

## Features

- **Product Information Scraper** (`main.py`): Manually capture product details including name, price, URL, and images
- **Detail URL Scraper** (`details_scraper.py`): Extract detailed product information from product pages including:
  - General Information
  - Technical Information
  - Physical Characteristics
  - Condition
  - Availability
  - Warranty Information
- **Image Download**: Automatically download and process product images
- **Excel Export**: Save scraped data to Excel files for easy analysis
- **Chrome Remote Debugging**: Connect to Chrome via Chrome DevTools Protocol (CDP)
- **GUI Interface**: User-friendly tkinter-based interface for configuration and control

## Requirements

- Python 3.8+
- Google Chrome or Chromium browser
- Playwright library
- openpyxl library
- Pillow library
- tkinter (usually included with Python)

## Installation

1. Clone the repository:
```bash
git clone <repository-url>
cd serversupply_scraper
```

2. Create a virtual environment:
```bash
python -m venv .venv
# On Windows
.venv\Scripts\activate
# On macOS/Linux
source .venv/bin/activate
```

3. Install dependencies:
```bash
pip install -r requirements.txt
```

4. Install Playwright browsers:
```bash
playwright install
```

## Usage

### Chrome Remote Debugging Setup

Before running the scrapers, start Chrome in debug mode:

```bash
# Windows
chrome.exe --remote-debugging-port=9222

# macOS
/Applications/Google\ Chrome.app/Contents/MacOS/Google\ Chrome --remote-debugging-port=9222

# Linux
google-chrome --remote-debugging-port=9222
```

See `commandsToRunChrome.txt` for quick reference commands.

### Running the Product Scraper

```bash
python main.py
```

This launches a GUI where you can:
- Configure the Chrome DevTools Protocol URL (default: http://127.0.0.1:9222)
- Set the Excel output file and sheet name
- Manually scrape product information
- Download product images

### Running the Detail URL Scraper

```bash
python details_scraper.py
```

This GUI allows you to:
- Specify which rows to process (start/end row)
- Extract detailed information from product detail pages
- Export data to Excel

## Configuration Files

### `scraper_settings.json`
Main scraper configuration:
```json
{
  "cdp_url": "http://127.0.0.1:9222",
  "output_file": "serversupply_memory.xlsx",
  "sheet_name": "data"
}
```

### `detail_scraper_settings.json`
Detail scraper configuration:
```json
{
  "cdp_url": "http://127.0.0.1:9222",
  "output_file": "serversupply_memory.xlsx",
  "sheet_name": "data",
  "start_row": "2",
  "end_row": "3"
}
```

## Output

- **Excel Files**: `serversupply_memory.xlsx` (configurable)
  - Contains scraped product information in specified sheet
- **Images**: Downloaded to `downloaded_product_images/` folder
  - Images are automatically processed and optimized

## Project Structure

```
serversupply_scraper/
├── main.py                          # Main product scraper with GUI
├── details_scraper.py               # Detail information scraper
├── details_scraper_page_ctrl.py     # Detail page control module
├── details_scraper_old.py           # Legacy detail scraper (deprecated)
├── scraper_settings.json            # Main scraper configuration
├── detail_scraper_settings.json     # Detail scraper configuration
├── downloaded_product_images/       # Downloaded product images
├── commandsToRunChrome.txt          # Chrome launch commands
└── README.md                        # This file
```

## Notes

- Settings are automatically loaded from JSON configuration files on startup
- Changes made in the GUI are saved back to the configuration files
- Image download and processing requires Pillow library
- Playwright handles browser automation with Chrome DevTools Protocol

## Troubleshooting

### Chrome Connection Issues
- Ensure Chrome is running in debug mode on the correct port
- Verify the `cdp_url` in settings matches your Chrome debugging port
- Check firewall settings to allow local connections

### Missing Images
- Verify network connectivity to ServerSupply.com
- Check that the `downloaded_product_images` directory exists and is writable
- Review browser console for image loading errors

## License

[Add your license information here]

## Author

[Add author information here]
