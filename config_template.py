# Configuration Template
# Copy this file to config.py and customize for your needs

# --- File Paths ---
LOG_FILE_PATH = 'property_scraper.log'
IMAGE_DOWNLOAD_PATH = './images'
EXCEL_PATH = './data/property_data.xlsx'
NOT_FOUND_EXCEL_PATH = './data/not_found_streets.xlsx'

# --- Website & Scraping Targets ---
# Replace with your target website URLs
BASE_URL = "https://your-target-site.com/"
START_URL = "https://your-target-site.com/"
IMAGE_ELEMENT_ID = "Img3"  # HTML ID of the image element

# --- Performance & Delays ---
RANDOM_DELAY_MIN = 0.3  # seconds
RANDOM_DELAY_MAX = 1.2  # seconds
DATA_EXTRACTION_DELAY_MIN = 1.0  # seconds
DATA_EXTRACTION_DELAY_MAX = 2.0  # seconds

# --- Timeouts ---
SHORT_TIMEOUT = 5   # seconds
MEDIUM_TIMEOUT = 10 # seconds
LONG_TIMEOUT = 15   # seconds

# --- Concurrency ---
NUM_WORKERS = 2  # Number of parallel browser processes

# --- Data to Scrape ---
STREETS_TO_SCRAPE = [
    "Main Street",
    "Oak Avenue", 
    "Pine Road",
    "Elm Street",
    "Maple Drive"
]

# --- Browser Settings ---
HEADLESS_MODE = False  # Set to True to run browsers in background
WINDOW_SIZE = "1920,1080"  # Browser window size

# --- Advanced Settings ---
PAGE_LOAD_STRATEGY = 'none'  # 'normal', 'eager', or 'none'
ENABLE_IMAGES = True  # Set to False to disable image loading for faster scraping