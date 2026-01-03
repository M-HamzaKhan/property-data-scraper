import time
import os
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import NoSuchElementException, TimeoutException, WebDriverException, StaleElementReferenceException
import re
import pandas as pd
import uuid
import multiprocessing
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
import logging
import random
import zipfile

# -----------------------------------------------------------------------------
# --- CONFIGURATIONS ---
# -----------------------------------------------------------------------------
# You can edit all script settings here

# --- File Paths ---
LOG_FILE_PATH = 'property_scraper.log'
IMAGE_DOWNLOAD_PATH = './images'  # Local images directory
EXCEL_PATH = './data/property_data.xlsx'
NOT_FOUND_EXCEL_PATH = './data/not_found_streets.xlsx'

# --- Website & Scraping Targets ---
BASE_URL = "https://example.patriotproperties.com/"  # Replace with actual URL
START_URL = "https://example.patriotproperties.com/"  # Replace with actual URL
IMAGE_ELEMENT_ID = "Img3"  # The ID of the property image element to download

# --- Performance & Delays ---
# General random delay range for human-like browsing
RANDOM_DELAY_MIN = 0.3  # (seconds)
RANDOM_DELAY_MAX = 1.2  # (seconds)

# Specific delay after navigating to a property page to let data load
DATA_EXTRACTION_DELAY_MIN = 1.0  # (seconds)
DATA_EXTRACTION_DELAY_MAX = 2.0  # (seconds)

# --- Timeouts ---
# How long (in seconds) Selenium should wait for an element to appear
SHORT_TIMEOUT = 5
MEDIUM_TIMEOUT = 10
LONG_TIMEOUT = 15

# --- Concurrency ---
NUM_WORKERS = 2  # Number of parallel browser processes to run

# --- Logging ---
LOG_LEVEL = logging.DEBUG
LOG_FORMAT = '%(asctime)s - %(levelname)s - %(message)s'
LOG_FILE_MODE = 'w'  # 'w' = overwrite log each run, 'a' = append to log

# --- Data to Scrape ---
# List of street names to search for
STREETS_TO_SCRAPE = [
    "Main Street", "Oak Avenue", "Pine Road", "Elm Street", "Maple Drive"
]

# -----------------------------------------------------------------------------
# --- END OF CONFIGURATIONS ---
# -----------------------------------------------------------------------------

# Configure logging
logging.basicConfig(level=LOG_LEVEL, format=LOG_FORMAT, filename=LOG_FILE_PATH, filemode=LOG_FILE_MODE)

# ANSI escape codes for colors
GREEN_TICK = u'\u2705'
RED_CROSS = u'\u274C'

# --- Extended User-Agent List ---
USER_AGENT_LIST = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:121.0) Gecko/20100101 Firefox/121.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_2) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.2 Safari/605.1.15",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Edge/120.0.2210.144",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Mozilla/5.0 (X11; Ubuntu; Linux x86_64; rv:121.0) Gecko/20100101 Firefox/121.0",
]

def get_random_user_agent():
    """Returns a random user agent string."""
    return random.choice(USER_AGENT_LIST)

def random_delay(min_sec=RANDOM_DELAY_MIN, max_sec=RANDOM_DELAY_MAX):
    """Adds a random delay to simulate human behavior."""
    time.sleep(random.uniform(min_sec, max_sec))

def extract_property_data(driver):
    """Extracts property data and handles image downloads."""
    try:
        random_delay()
        WebDriverWait(driver, MEDIUM_TIMEOUT).until(EC.frame_to_be_available_and_switch_to_it((By.NAME, "bottom")))
        data = {}
        current_url = driver.current_url

        # --- Extract data from table[1] ---
        try:
            random_delay()
            table1_element = WebDriverWait(driver, SHORT_TIMEOUT).until(
                EC.presence_of_element_located((By.XPATH, "/html/body/form/div/table[1]"))
            )
            table1_text = table1_element.text

            lines = table1_text.split('\n')
            for line in lines:
                if "Location" in line:
                    try:
                        location_end = line.find("Location") + len("Location")
                        account_start = line.find("Property Account Number")
                        data["Location"] = line[location_end:account_start].strip() if account_start != -1 else line[location_end:].strip()
                    except:
                        data["Location"] = ""

                if "Property Account Number" in line:
                    try:
                        account_end = line.find("Property Account Number") + len("Property Account Number")
                        parcel_start = line.find("Parcel ID")
                        data["Property Account Number"] = line[account_end:parcel_start].strip() if parcel_start != -1 else line[account_end:].strip()
                    except:
                        data["Property Account Number"] = ""
                        
                if "Parcel ID" in line:
                    try:
                        parcel_end = line.find("Parcel ID") + len("Parcel ID")
                        data["Parcel ID"] = line[parcel_end:].strip()
                    except:
                        data["Parcel ID"] = ""

        except (TimeoutException, NoSuchElementException):
            pass

        # --- Extract and Parse data from table[2] ---
        try:
            random_delay()
            table2_element = WebDriverWait(driver, SHORT_TIMEOUT).until(
                EC.presence_of_element_located((By.XPATH, "/html/body/form/div/table[2]/tbody/tr[3]/td/div/table"))
            )
            table2_text = table2_element.text

            lines = table2_text.split('\n')
            keywords = ["Owner", "City", "State", "Address", "Zip", "Zoning"]

            for line in lines:
                line = line.strip()
                if not line:
                    continue

                for keyword in keywords:
                    while keyword in line:
                        keyword_start = line.find(keyword)
                        value_start = keyword_start + len(keyword)
                        value_end = len(line)

                        next_keyword_start = -1
                        for other_keyword in keywords:
                            if other_keyword != keyword:
                                temp_start = line.find(other_keyword, value_start)
                                if temp_start != -1:
                                    if next_keyword_start == -1 or temp_start < next_keyword_start:
                                        next_keyword_start = temp_start

                        if next_keyword_start != -1:
                            value_end = next_keyword_start

                        value = line[value_start:value_end].strip()
                        if keyword in data:
                            data[keyword] += " " + value
                        else:
                            data[keyword] = value

                        line = line[:keyword_start] + line[value_end:]
                        line = line.strip()

        except (TimeoutException, NoSuchElementException):
            pass

        # --- Extract and Parse data from table[3] ---
        try:
            random_delay()
            table3_element = WebDriverWait(driver, SHORT_TIMEOUT).until(
                EC.presence_of_element_located((By.XPATH,
                                                "/html/body/form/div/table[2]/tbody/tr[4]/td/div/center/table/tbody/tr[2]/td/div/table/tbody/tr/td/table"))
            )
            table3_text = table3_element.text

            lines = table3_text.split('\n')
            table3_data = {}
            for line in lines:
                line = line.strip()
                if not line:
                    continue

                if "Sale Date" in line:
                    try:
                        sale_date_end = line.find("Sale Date") + len("Sale Date")
                        legal_ref_start = line.find("Legal Reference")
                        table3_data["Sale Date"] = line[sale_date_end:legal_ref_start].strip() if legal_ref_start != -1 else line[sale_date_end:].strip()
                    except:
                        table3_data["Sale Date"] = ""

                if "Legal Reference" in line:
                    try:
                        legal_ref_end = line.find("Legal Reference") + len("Legal Reference")
                        table3_data["Legal Reference"] = line[legal_ref_end:].strip()
                    except:
                        table3_data["Legal Reference"] = ""

                if "Sale Price" in line:
                    try:
                        sale_price_end = line.find("Sale Price") + len("Sale Price")
                        grantor_start = line.find("Grantor(Seller)")
                        table3_data["Sale Price"] = line[sale_price_end:grantor_start].strip() if grantor_start != -1 else line[sale_price_end:].strip()
                    except:
                        table3_data["Sale Price"] = ""

                if "Grantor(Seller)" in line:
                    try:
                        grantor_end = line.find("Grantor(Seller)") + len("Grantor(Seller)")
                        table3_data["Grantor(Seller)"] = line[grantor_end:].strip()
                    except:
                        table3_data["Grantor(Seller)"] = ""

            data["Table 3 Data"] = table3_data
        except (TimeoutException, NoSuchElementException):
            pass

        # --- Extract and Parse data from table[4] ---
        try:
            random_delay()
            table4_element = WebDriverWait(driver, SHORT_TIMEOUT).until(
                EC.presence_of_element_located((By.XPATH,
                                                "/html/body/form/div/table[2]/tbody/tr[5]/td/div[1]/center/table/tbody/tr[2]/td/div/table"))
            )
            table4_text = table4_element.text

            lines = table4_text.split('\n')
            table4_data = {}
            for line in lines:
                line = line.strip()
                if not line:
                    continue

                if "Year" in line:
                    try:
                        year_end_index = line.find("Year") + len("Year")
                        building_value_start_index = line.find("Building Value")
                        table4_data["Year"] = line[year_end_index:building_value_start_index].strip() if building_value_start_index != -1 else line[year_end_index:].strip()
                    except:
                        table4_data["Year"] = ""

                if "Building Value" in line:
                    try:
                        building_value_end_index = line.find("Building Value") + len("Building Value")
                        table4_data["Building Value"] = line[building_value_end_index:].strip()
                    except:
                        table4_data["Building Value"] = ""

                if "Xtra Features Value" in line:
                    try:
                        extra_feature_end_index = line.find("Xtra Features Value") + len("Xtra Features Value")
                        table4_data["Xtra Features Value"] = line[extra_feature_end_index:].strip()
                    except:
                        table4_data["Xtra Features Value"] = ""

                if "Land Area" in line:
                    try:
                        land_area_end_index = line.find("Land Area") + len("Land Area")
                        land_value_start_index = line.find("Land Value")
                        table4_data["Land Area"] = line[land_area_end_index:land_value_start_index].strip() if land_value_start_index != -1 else line[land_area_end_index:].strip()
                    except:
                        table4_data["Land Area"] = ""

                if "Land Value" in line:
                    try:
                        land_value_end_index = line.find("Land Value") + len("Land Value")
                        table4_data["Land Value"] = line[land_value_end_index:].strip()
                    except:
                        table4_data["Land Value"] = ""

                if "Total Value" in line:
                    try:
                        total_value_end_index = line.find("Total Value") + len("Total Value")
                        table4_data["Total Value"] = line[total_value_end_index:].strip()
                    except:
                        table4_data["Total Value"] = ""

            data["Table 4 Data"] = table4_data

        except (TimeoutException, NoSuchElementException):
            pass

        # --- Extract Narrative Description ---
        try:
            random_delay()
            narrative_element = WebDriverWait(driver, SHORT_TIMEOUT).until(
                EC.presence_of_element_located((By.XPATH,
                                                "/html/body/form/div/table[2]/tbody/tr[5]/td/div[2]/center/table[1]/tbody/tr[2]/td/div/table"))
            )
            narrative_text = narrative_element.text
            data["Narrative Description"] = narrative_text

        except (TimeoutException, NoSuchElementException):
            data["Narrative Description"] = ""

        # --- Download Image ---
        try:
            logging.debug(f"Attempting to locate image element for URL: {current_url}")
            random_delay()
            image_element = WebDriverWait(driver, LONG_TIMEOUT).until(
                EC.presence_of_element_located((By.ID, IMAGE_ELEMENT_ID))
            )
            logging.debug("Image element found.")

            image_url = image_element.get_attribute("src")
            logging.debug(f"Initial image URL: {image_url}")

            if image_url.startswith("/"):
                image_url = BASE_URL + image_url[1:]
            elif not image_url.startswith("http"):
                image_url = BASE_URL + image_url
            logging.debug(f"Full image URL: {image_url}")

            # --- Trigger Browser Download via JavaScript ---
            script = """
                var link = document.createElement('a');
                link.href = arguments[0];
                link.download = arguments[1];
                document.body.appendChild(link);
                link.click();
                document.body.removeChild(link);
            """
            if 'Parcel ID' in data:
                image_name = f"{data['Parcel ID'].replace(' ', '').replace('/', '')}_image.jpg"
            else:
                location = data.get('Location', 'unknown_location').replace(' ', '').replace('/', '')
                unique_id = uuid.uuid4().hex
                image_name = f"{location}_{unique_id}.jpg"

            driver.execute_script(script, image_url, image_name)

            data['Image Download Triggered'] = True
            logging.info(f"Browser download triggered for image: {image_url}")

        except (TimeoutException, NoSuchElementException) as e:
            data['Image Download Triggered'] = False
            logging.warning(f"Image not found or timeout at {current_url}: {e}")
        except Exception as e:
            data['Image Download Triggered'] = False
            logging.exception(f"Image download failed (General Exception) at {current_url}: {e}")

        # --- Click "Printable Record Card" and Extract Data ---
        try:
            driver.switch_to.default_content()
            random_delay()

            WebDriverWait(driver, SHORT_TIMEOUT).until(
                EC.frame_to_be_available_and_switch_to_it((By.NAME, "middle"))
            )
            random_delay()

            record_card_link = WebDriverWait(driver, SHORT_TIMEOUT).until(
                EC.element_to_be_clickable((By.XPATH, "//a[contains(@href, 'RecordCard.asp')]"))
            )
            random_delay()

            initial_handles = driver.window_handles
            driver.execute_script("arguments[0].click();", record_card_link)
            random_delay()

            WebDriverWait(driver, LONG_TIMEOUT).until(EC.number_of_windows_to_be(len(initial_handles) + 1))
            random_delay()

            new_window_handle = None
            for handle in driver.window_handles:
                if handle not in initial_handles:
                    new_window_handle = handle
                    break

            if new_window_handle:
                driver.switch_to.window(new_window_handle)
                random_delay()

                WebDriverWait(driver, LONG_TIMEOUT).until(
                    EC.presence_of_element_located((By.XPATH,
                                                    "/html/body/div[1]/table/tbody/tr[2]/td/div/table/tbody/tr[4]/td/div"))
                )
                random_delay()

                record_card_data_element = driver.find_element(By.XPATH,
                                                            "/html/body/div[1]/table/tbody/tr[2]/td/div/table/tbody/tr[4]/td/div")
                record_card_data_text = record_card_data_element.text

                # --- Parse Record Card Data using Regular Expressions ---
                regex_patterns = {
                    'Building Style': r"Building Style\s*([^\n:]+):?",
                    'Foundation Type': r"Foundation Type\s*:?\s*([^\n,]+)",
                    'Flooring Type': r"Flooring Type\s*:?\s*([^\n,]+)",
                    'Living Units': r"# of Living Units\s*:?\s*(\d+)",
                    'Frame Type': r"Frame Type\s*:?\s*([^\n,]+)",
                    'Basement Floor': r"Basement Floor\s*:?\s*([^\n,]+)",
                    'Year Built': r"Year Built\s*:?\s*(\d+)",
                    'Roof Structure': r"Roof Structure\s*:?\s*([^\n,]+)",
                    'Heating Type': r"Heating Type\s*:?\s*([^\n,]+)",
                    'Building Grade': r"Building Grade\s*:?\s*([^\n,]+)",
                    'Roof Cover': r"Roof Cover\s*:?\s*([^\n,]+)",
                    'Heating Fuel': r"Heating Fuel\s*:?\s*([^\n,]+)",
                    'Building Condition': r"Building Condition\s*:?\s*([^\n,]+)",
                    'Siding': r"Siding\s*:?\s*([^\n,]+)",
                    'Air Conditioning': r"Air Conditioning\s*:?\s*([^\n,]+)",
                    'Finished Area (SF)': r"Finished Area \(SF\)\s*:?\s*(\d+)",
                    'Interior Walls': r"Interior Walls\s*:?\s*([^\n,]+)",
                    'Bsmt Garages': r"# of Bsmt Garages\s*:?\s*(\d+)",
                    'Number Rooms': r"Number Rooms\s*:?\s*(\d+)",
                    'Bedrooms': r"# of Bedrooms\s*:?\s*(\d+)",
                    'Full Baths': r"# of Full Baths\s*:?\s*(\d+)",
                    '3/4 Baths': r"# of 3/4 Baths\s*:?\s*(\d+)",
                    '1/2 Baths': r"# of 1/2 Baths\s*:?\s*(\d+)",
                    'Other Fixtures': r"# of Other Fixtures\s*:?\s*(\d+)"
                }
                record_card_data = {}
                for key, pattern in regex_patterns.items():
                    match = re.search(pattern, record_card_data_text)
                    if match:
                        record_card_data[key] = match.group(1).strip()
                    else:
                        record_card_data[key] = ""

                data["Record Card Data"] = record_card_data

                driver.close()
                random_delay()

            driver.switch_to.window(driver.window_handles[0])
            random_delay()

        except (TimeoutException, NoSuchElementException) as e:
            pass
        except Exception as e:
            pass

        data['URL'] = current_url
        return data
    except TimeoutException:
        return None
    finally:
        driver.switch_to.default_content()

def collect_property_urls(driver, street_name):
    """Collects property URLs for a given street and identifies not found streets."""
    all_property_urls = []
    current_page = 1
    not_found_street = False

    try:
        driver.get(START_URL)
        random_delay()

        # --- Search for street ---
        WebDriverWait(driver, MEDIUM_TIMEOUT).until(
            EC.frame_to_be_available_and_switch_to_it((By.NAME, "middle"))
        )
        random_delay()

        search_input = WebDriverWait(driver, MEDIUM_TIMEOUT).until(
            EC.presence_of_element_located((By.ID, "SearchStreetName"))
        )
        search_input.clear()
        random_delay()
        driver.execute_script("arguments[0].click();", search_input)
        logging.info(f"Searching for street: {street_name}, Page: {current_page}")
        search_input.send_keys(street_name)
        random_delay()
        go_button = WebDriverWait(driver, SHORT_TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, "cmdGo"))
        )
        random_delay()
        driver.execute_script("arguments[0].click();", go_button)
        random_delay(max_sec=2)

        # Check for "No records found" message immediately after search
        driver.switch_to.default_content()
        WebDriverWait(driver, MEDIUM_TIMEOUT).until(
            EC.frame_to_be_available_and_switch_to_it((By.NAME, "bottom"))
        )
        try:
            no_records_element = WebDriverWait(driver, SHORT_TIMEOUT).until(
                EC.presence_of_element_located((By.XPATH, "//body[contains(text(), 'No records found')]"))
            )
            if no_records_element:
                logging.warning(f"No records found for street: {street_name}")
                not_found_street = True
                return [], not_found_street

        except (TimeoutException, NoSuchElementException):
            pass

        while True:  # Loop through pages
            try:
                driver.switch_to.default_content()
                random_delay()
                WebDriverWait(driver, MEDIUM_TIMEOUT).until(
                    EC.frame_to_be_available_and_switch_to_it((By.NAME, "bottom"))
                )
                random_delay()

                urls = []
                try:
                    random_delay()
                    WebDriverWait(driver, LONG_TIMEOUT).until(
                        EC.presence_of_element_located((By.XPATH, "//table[@id='T1']//tr[td/a[@target='_top']]"))
                    )
                    random_delay()
                    property_links = WebDriverWait(driver, SHORT_TIMEOUT).until(
                        EC.presence_of_all_elements_located(
                            (By.XPATH, "//table[@id='T1']//tr[td/a[@target='_top']]//a[@target='_top']"))
                    )
                    urls = [link.get_attribute("href") for link in property_links]
                    if urls:
                        all_property_urls.extend(urls)

                except (TimeoutException, NoSuchElementException):
                    logging.warning(
                        f"No property URLs found on page {current_page} for street: {street_name} (Timeout/Element not found).")

                # --- Pagination ---
                next_page_link = None
                try:
                    driver.switch_to.default_content()
                    random_delay()
                    WebDriverWait(driver, MEDIUM_TIMEOUT).until(
                        EC.frame_to_be_available_and_switch_to_it((By.NAME, "bottom"))
                    )
                    random_delay()
                    next_page_link = WebDriverWait(driver, SHORT_TIMEOUT).until(
                        EC.element_to_be_clickable((By.XPATH, "/html/body/table[1]/tbody/tr/td[4]/a"))
                    )

                except (NoSuchElementException, TimeoutException):
                    logging.info(
                        f"No 'Next Page' link found or no more pages on page {current_page} for street: {street_name}. Pagination finished for this street.")
                    break

                if next_page_link:
                    current_page += 1
                    logging.info(f"Moving to next page: {current_page} for street: {street_name}")
                    random_delay()
                    driver.execute_script("arguments[0].click();", next_page_link)
                    random_delay(max_sec=2)
                else:
                    logging.info(
                        f"No 'Next Page' link clickable on page {current_page} for street: {street_name}. Pagination finished for this street.")
                    break

            except Exception as e:
                logging.error(f"Error during pagination for street {street_name}, Page {current_page}: {e}")
                break

    except Exception as e:
        logging.error(f"Error in collect_property_urls for street {street_name}: {e}")

    return all_property_urls, not_found_street

def scrape_data_from_urls(driver, urls, results_queue):
    """Scrapes data and puts results in the queue."""
    for url in urls:
        try:
            driver.get(url)
            random_delay(min_sec=DATA_EXTRACTION_DELAY_MIN, max_sec=DATA_EXTRACTION_DELAY_MAX)
            property_data = extract_property_data(driver)
            if property_data:
                results_queue.put(property_data)
        except Exception as e:
            logging.error(f"Error processing URL {url}: {e}")

def extract_and_navigate_worker(task_queue, results_queue, not_found_streets_queue):
    """Worker process function."""
    options = webdriver.ChromeOptions()
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-extensions")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument(f"user-agent={get_random_user_agent()}")
    options.page_load_strategy = 'none'
    options.add_argument("--window-size=1920,1080")

    prefs = {"download.default_directory": IMAGE_DOWNLOAD_PATH}
    options.add_experimental_option("prefs", prefs)

    driver = None
    try:
        logging.debug(f"Worker process {multiprocessing.current_process().name}: Initializing WebDriver...")
        driver = webdriver.Chrome(options=options)
        logging.debug(f"Worker process {multiprocessing.current_process().name}: WebDriver initialized successfully.")

        while True:
            street_name = task_queue.get()
            if street_name is None:
                task_queue.task_done()
                logging.debug(f"Worker process {multiprocessing.current_process().name}: Received None task, exiting worker loop.")
                break

            driver.execute_cdp_cmd('Network.setUserAgentOverride', {"userAgent": get_random_user_agent()})
            logging.info(f"Worker collecting URLs for street: {street_name}")
            property_urls, not_found = collect_property_urls(driver, street_name)
            if not_found:
                not_found_streets_queue.put(street_name)
                logging.info(f"Street '{street_name}' not found and added to not_found list.")
            else:
                logging.info(f"Worker collected {len(property_urls)} URLs for street: {street_name}.  Starting data scraping.")
                scrape_data_from_urls(driver, property_urls, results_queue)
            task_queue.task_done()

    except WebDriverException as e:
        logging.exception(f"WebDriver initialization error in worker {multiprocessing.current_process().name}: {e}")
    except Exception as e:
        logging.exception(f"Error in worker {multiprocessing.current_process().name}: {e}")
    finally:
        if driver:
            logging.debug(f"Worker process {multiprocessing.current_process().name}: Quitting WebDriver...")
            driver.quit()
            logging.debug(f"Worker process {multiprocessing.current_process().name}: WebDriver quit successfully.")
        else:
            logging.debug(f"Worker process {multiprocessing.current_process().name}: Driver was None, no quit needed.")

def main():
    """Main function."""
    # Create necessary directories
    os.makedirs(os.path.dirname(EXCEL_PATH), exist_ok=True)
    os.makedirs(IMAGE_DOWNLOAD_PATH, exist_ok=True)
    
    streets = STREETS_TO_SCRAPE

    task_queue = multiprocessing.JoinableQueue()
    results_queue = multiprocessing.Queue()
    not_found_streets_queue = multiprocessing.Queue()

    for street in streets:
        task_queue.put(street)

    num_workers = NUM_WORKERS
    workers = []
    for _ in range(num_workers):
        worker = multiprocessing.Process(target=extract_and_navigate_worker, args=(task_queue, results_queue, not_found_streets_queue))
        workers.append(worker)
        worker.start()
        logging.info(f"Worker process {worker.name} started.")

    excel_path = EXCEL_PATH
    not_found_excel_path = NOT_FOUND_EXCEL_PATH
    first_write = True

    while True:
        if not results_queue.empty():
            property_data = results_queue.get()
            if property_data:
                parcel_id = property_data.get('Parcel ID', 'N/A')
                url = property_data.get('URL', 'N/A')
                try:
                    df = pd.DataFrame([property_data])
                    df = pd.json_normalize([property_data], sep='_')

                    if first_write:
                        df.to_excel(excel_path, index=False, engine='openpyxl')
                        first_write = False
                    else:
                        try:
                            book = openpyxl.load_workbook(excel_path)
                        except FileNotFoundError:
                            logging.error(f"Excel file not found: {excel_path}. Creating new file.")
                            df.to_excel(excel_path, index=False, engine='openpyxl')
                            first_write = False
                            continue
                        except zipfile.BadZipFile:
                            logging.error(f"Corrupted Excel file: {excel_path}.  Overwriting.")
                            df.to_excel(excel_path, index=False, engine='openpyxl')
                            first_write = False
                            continue
                        except Exception as load_e:
                            logging.error(f"Error loading Excel file: {load_e}. Overwriting.")
                            df.to_excel(excel_path, index=False, engine='openpyxl')
                            first_write = False
                            continue

                        sheet = book.active
                        for row in dataframe_to_rows(df, header=False, index=False):
                            sheet.append(row)
                        book.save(excel_path)

                    logging.info(f"Parcel-ID: {parcel_id} {GREEN_TICK}")

                except Exception as e:
                    logging.error(f"Parcel-ID: {parcel_id} {RED_CROSS} (Error saving to Excel: {e})")

        if task_queue.empty() and not any(worker.is_alive() for worker in workers):
            logging.info("Task queue is empty and all workers are finished.")
            break
        time.sleep(1)

    not_found_streets = []
    while not not_found_streets_queue.empty():
        not_found_streets.append(not_found_streets_queue.get())

    if not_found_streets:
        not_found_df = pd.DataFrame({'Not Found Streets': not_found_streets})
        not_found_df.to_excel(not_found_excel_path, index=False, engine='openpyxl')
        logging.info(f"Not found streets saved to {not_found_excel_path}")
    else:
        logging.info("No streets were not found.")

    for _ in range(num_workers):
        task_queue.put(None)
    task_queue.join()
    logging.info("Task queue joined, all tasks submitted.")
    logging.info("Runtime data saving completed.")

if __name__ == "__main__":
    main()