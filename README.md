# Property Data Scraper

A Python-based web scraper for extracting property information from Patriot Properties websites. This tool automates the collection of property data including ownership details, valuations, sales history, and property characteristics.

## Features

- **Multi-threaded scraping** with configurable worker processes
- **Comprehensive data extraction** from multiple property data tables
- **Image downloading** for property photos
- **Excel output** with structured data organization
- **Error handling** and logging for robust operation
- **Human-like browsing** with random delays and user-agent rotation
- **Pagination support** for handling multiple result pages
- **Not found street tracking** for data quality monitoring

## Data Extracted

The scraper collects the following property information:

### Basic Property Information
- Location/Address
- Property Account Number
- Parcel ID
- Owner information
- City, State, ZIP
- Zoning information

### Property Valuation
- Building Value
- Land Value
- Total Value
- Land Area
- Extra Features Value

### Sales History
- Sale Date
- Sale Price
- Legal Reference
- Grantor (Seller) information

### Property Details
- Building Style
- Year Built
- Foundation Type
- Roof Structure/Cover
- Heating Type/Fuel
- Number of rooms, bedrooms, bathrooms
- Finished area (square feet)
- Building condition and grade

## Installation

1. Clone this repository:
```bash
git clone https://github.com/yourusername/property-scraper.git
cd property-scraper
```

2. Install required dependencies:
```bash
pip install -r requirements.txt
```

3. Install ChromeDriver:
   - Download ChromeDriver from [https://chromedriver.chromium.org/](https://chromedriver.chromium.org/)
   - Ensure ChromeDriver is in your system PATH or place it in the project directory

## Configuration

Edit the configuration section at the top of `property_scraper.py`:

```python
# --- File Paths ---
LOG_FILE_PATH = 'property_scraper.log'
IMAGE_DOWNLOAD_PATH = './images'
EXCEL_PATH = './data/property_data.xlsx'
NOT_FOUND_EXCEL_PATH = './data/not_found_streets.xlsx'

# --- Website & Scraping Targets ---
BASE_URL = "https://your-target-site.com/"
START_URL = "https://your-target-site.com/"

# --- Data to Scrape ---
STREETS_TO_SCRAPE = [
    "Main Street", "Oak Avenue", "Pine Road"
]
```

## Usage

1. **Basic usage:**
```bash
python property_scraper.py
```

2. **Customize street list:**
   - Edit the `STREETS_TO_SCRAPE` list in the configuration section
   - Add or remove street names as needed

3. **Adjust performance settings:**
   - Modify `NUM_WORKERS` for parallel processing
   - Adjust delay ranges for different scraping speeds
   - Configure timeouts based on website responsiveness

## Output

The scraper generates several output files:

- **`./data/property_data.xlsx`** - Main Excel file with all scraped property data
- **`./data/not_found_streets.xlsx`** - List of streets that returned no results
- **`./images/`** - Directory containing downloaded property images
- **`property_scraper.log`** - Detailed logging information

## Project Structure

```
property-scraper/
├── property_scraper.py      # Main scraper script
├── requirements.txt         # Python dependencies
├── README.md               # This file
├── data/                   # Output directory for Excel files
└── images/                 # Output directory for property images
```

## Configuration Options

### Performance Settings
- `NUM_WORKERS`: Number of parallel browser processes (default: 2)
- `RANDOM_DELAY_MIN/MAX`: Delay range between actions (default: 0.3-1.2 seconds)
- `DATA_EXTRACTION_DELAY_MIN/MAX`: Delay after page navigation (default: 1.0-2.0 seconds)

### Timeout Settings
- `SHORT_TIMEOUT`: Quick element waits (default: 5 seconds)
- `MEDIUM_TIMEOUT`: Standard waits (default: 10 seconds)
- `LONG_TIMEOUT`: Extended waits for slow operations (default: 15 seconds)

### Logging
- `LOG_LEVEL`: Logging verbosity (DEBUG, INFO, WARNING, ERROR)
- `LOG_FORMAT`: Log message format
- `LOG_FILE_MODE`: 'w' to overwrite, 'a' to append

## Error Handling

The scraper includes comprehensive error handling:

- **Network timeouts** - Automatic retry with exponential backoff
- **Element not found** - Graceful degradation with partial data collection
- **WebDriver crashes** - Process restart and continuation
- **File I/O errors** - Backup file creation and recovery

## Legal and Ethical Considerations

⚠️ **Important Notice:**

- Always review and comply with the target website's `robots.txt` file
- Respect rate limiting and don't overload servers
- Ensure you have permission to scrape the target website
- Consider the website's Terms of Service
- Use scraped data responsibly and in compliance with applicable laws

## Troubleshooting

### Common Issues

1. **ChromeDriver not found:**
   - Ensure ChromeDriver is installed and in PATH
   - Check Chrome browser version compatibility

2. **Timeout errors:**
   - Increase timeout values in configuration
   - Check internet connection stability
   - Verify target website accessibility

3. **Memory issues:**
   - Reduce `NUM_WORKERS` value
   - Process smaller batches of streets

4. **Excel file corruption:**
   - The scraper automatically handles corrupted files
   - Check available disk space

### Debug Mode

Enable debug logging by setting:
```python
LOG_LEVEL = logging.DEBUG
```

This provides detailed information about:
- Element location attempts
- Page navigation steps
- Data extraction progress
- Error stack traces

## Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add some amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## Disclaimer

This tool is provided for educational and research purposes. Users are responsible for ensuring their use complies with applicable laws and website terms of service. The authors are not responsible for any misuse of this software.