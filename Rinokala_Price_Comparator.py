import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import jdatetime
import os
import re
import logging
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows

# --- Configuration ---
today = jdatetime.date.today()
today_str_file = today.strftime("%Y-%m-%d")
today_str_ss = today.strftime("%Y%m%d")
OUTPUT_FILE = f"Rinokala_Price_Comparison_{today_str_file}.xlsx"
SCREENSHOT_BASE_DIR = os.path.join(os.getcwd(), "RINOKALA_SCREENSHOTS")

# --- Logging Configuration ---
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(f'rinokala_comparator_{today_str_file}.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# --- CSS Selectors ---
PRODUCT_ARTICLE_SELECTOR = "article.store-full-product"
PRODUCT_NAME_SELECTOR = "h3.store-full-product-title a"
PRODUCT_PRICE_SELECTOR = "span.store-full-product-price span"
PRODUCT_LINK_SELECTOR = "h3.store-full-product-title a"

# Single product page selectors
SINGLE_PRODUCT_NAME_SELECTOR = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.product-title-container.bg-lighter.py-25.mb-4 > h1"
SINGLE_PRODUCT_PRICE_SELECTOR = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.information-row.d-flex.flex-column.flex-md-row.justify-content-between > form > div.product-controls > div.product-price-wrap > h5.product-price"

# --- Driver Setup ---
def setup_driver():
    """Setup Chrome driver with ULTRA SPEED optimizations"""
    options = webdriver.ChromeOptions()
    options.add_argument("--headless")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-extensions")
    options.add_argument("--disable-plugins")
    options.add_argument("--disable-images")
    options.add_argument("--disable-javascript")
    options.add_argument("--disable-css")
    options.add_argument("--disable-web-security")
    options.add_argument("--disable-features=VizDisplayCompositor")
    options.add_argument("--disable-background-timer-throttling")
    options.add_argument("--disable-backgrounding-occluded-windows")
    options.add_argument("--disable-renderer-backgrounding")
    options.add_argument("--disable-field-trial-config")
    options.add_argument("--disable-ipc-flooding-protection")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-client-side-phishing-detection")
    options.add_argument("--disable-sync")
    options.add_argument("--disable-translate")
    options.add_argument("--hide-scrollbars")
    options.add_argument("--mute-audio")
    options.add_argument("--no-first-run")
    options.add_argument("--disable-default-apps")
    options.add_argument("--disable-popup-blocking")
    options.add_argument("--log-level=3")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-background-networking")
    options.add_argument("--disable-default-apps")
    options.add_argument("--disable-sync")
    options.add_argument("--disable-translate")
    options.add_argument("--hide-scrollbars")
    options.add_argument("--metrics-recording-only")
    options.add_argument("--mute-audio")
    options.add_argument("--no-first-run")
    options.add_argument("--safebrowsing-disable-auto-update")
    options.add_argument("--disable-ipc-flooding-protection")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
    
    options.add_experimental_option("useAutomationExtension", False)
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("prefs", {
        "profile.default_content_setting_values": {
            "images": 2,
            "javascript": 2,
            "css": 2,
            "plugins": 2,
            "popups": 2,
            "geolocation": 2,
            "notifications": 2,
            "media_stream": 2,
        }
    })
    
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        # ULTRA SPEED timeouts
        driver.set_page_load_timeout(8)  # Reduced from 15 to 8
        driver.implicitly_wait(1)  # Reduced from 3 to 1
        driver.set_script_timeout(5)
        return driver
    except Exception as e:
        logger.error(f"Failed to start driver: {e}")
        return None

# --- Utility Functions ---
def sanitize_filename(name):
    """Clean filename for safe saving"""
    name = name.replace("/", "_").replace("\\", "_")
    return re.sub(r'[<>:"|?*]', "", name).strip()

def format_price(price_text):
    """Format price text and extract numeric value"""
    if not price_text or price_text == "N/A":
        return "N/A", 0
    
    # Extract numbers from price
    price_digits = re.sub(r'[^\d]', '', price_text)
    if price_digits:
        try:
            numeric_price = int(price_digits)
            formatted_price = f"{numeric_price:,}"
            return formatted_price, numeric_price
        except ValueError:
            return "N/A", 0
    return "N/A", 0

def calculate_price_difference(softmenu_price, rinokala_price):
    """Calculate price difference and percentage"""
    if softmenu_price == 0 or rinokala_price == 0:
        return "N/A", "N/A"
    
    difference = rinokala_price - softmenu_price
    percentage = (difference / softmenu_price) * 100
    
    return difference, percentage

def take_product_screenshot(driver, product_element, product_name, category=""):
    """Take screenshot of product element"""
    try:
        # Create category-based directory structure
        if category:
            category_dir = os.path.join(SCREENSHOT_BASE_DIR, sanitize_filename(category))
            os.makedirs(category_dir, exist_ok=True)
        else:
            os.makedirs(SCREENSHOT_BASE_DIR, exist_ok=True)
        
        # Create safe filename with Rinokala suffix
        safe_name = sanitize_filename(product_name)
        filename = f"{safe_name}_Rinokala_{today_str_ss}.png"
        
        if category:
            screenshot_path = os.path.join(category_dir, filename)
        else:
            screenshot_path = os.path.join(SCREENSHOT_BASE_DIR, filename)
        
        # Take screenshot
        product_element.screenshot(screenshot_path)
        logger.info(f"Screenshot saved: {filename}")
        return screenshot_path
        
    except Exception as e:
        logger.warning(f"Failed to take screenshot for {product_name}: {e}")
        return "Screenshot Failed"

def search_product_on_rinokala(driver, product_name):
    """Smart search for a product on Rinokala with fallback strategies"""
    try:
        logger.info(f"Searching for: {product_name}")
        
        # Strategy 1: Try full product name
        result = try_search_term(driver, product_name, "Full name")
        if result:
            return [result]
        
        # Strategy 2: Try with key words (remove common words)
        key_words = extract_key_words(product_name)
        if key_words != product_name:
            logger.info(f"Trying key words: {key_words}")
            result = try_search_term(driver, key_words, "Key words")
            if result:
                return [result]
        
        # Strategy 3: Try individual important words
        important_words = extract_important_words(product_name)
        for word in important_words:
            if len(word) > 2:  # Skip very short words
                logger.info(f"Trying important word: {word}")
                result = try_search_term(driver, word, f"Word: {word}")
                if result:
                    return [result]
        
        logger.warning(f"No results found for '{product_name}' with any strategy")
        return []
        
    except Exception as e:
        logger.error(f"Error searching for '{product_name}': {e}")
        return []

def extract_key_words(product_name):
    """Extract key words from product name"""
    # Remove common words that might not be in search
    common_words = ['مدل', 'Model', 'سری', 'Series', 'نسخه', 'Version', 'ورژن']
    
    words = product_name.split()
    key_words = []
    
    for word in words:
        if word not in common_words and len(word) > 2:
            key_words.append(word)
    
    return ' '.join(key_words)

def extract_important_words(product_name):
    """Extract important individual words for search"""
    # Split by common separators
    words = re.split(r'[\s\-_]+', product_name)
    
    # Filter out very short words and common words
    important_words = []
    skip_words = ['مدل', 'Model', 'سری', 'Series', 'نسخه', 'Version', 'ورژن', 'و', 'of', 'the', 'a', 'an']
    
    for word in words:
        if len(word) > 2 and word not in skip_words:
            important_words.append(word)
    
    return important_words

def try_search_term(driver, search_term, strategy_name):
    """Try searching with a specific term - ULTRA SPEED optimized"""
    try:
        logger.info(f"[{strategy_name}] Searching: {search_term}")
        
        # Go to search results page
        search_url = f"https://rinokala.com/site/store/products?query={search_term}&type=product"
        driver.get(search_url)
        
        # SMART WAIT: Wait for products to appear (max 5 seconds)
        products = []
        for attempt in range(10):  # 10 attempts * 0.5s = 5s max
            products = driver.find_elements(By.CSS_SELECTOR, PRODUCT_ARTICLE_SELECTOR)
            if products:
                break
            time.sleep(0.5)
        
        logger.info(f"[{strategy_name}] Found {len(products)} products")
        
        if not products:
            return None
        
        # Take the first (most relevant) result
        first_product = products[0]
        
        # Get product link
        link_elem = first_product.find_element(By.CSS_SELECTOR, PRODUCT_LINK_SELECTOR)
        product_url = link_elem.get_attribute('href')
        if not product_url.startswith('http'):
            product_url = "https://rinokala.com" + product_url
        
        logger.info(f"[{strategy_name}] Clicking on product: {product_url}")
        
        # Click on the product to go to its page
        link_elem.click()
        
        # SMART WAIT: Wait for product page to load (max 3 seconds)
        for attempt in range(6):  # 6 attempts * 0.5s = 3s max
            try:
                # Check if we're on product page by looking for the product header
                driver.find_element(By.CSS_SELECTOR, "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope")
                break
            except:
                time.sleep(0.5)
        
        # Now get detailed info from the product page
        detailed_info = get_detailed_product_info_fast(driver, product_url)
        
        # Take screenshot of the product header (specific element)
        screenshot_path = take_product_screenshot_fast(driver, search_term)
        
        result = {
            "Product Name": detailed_info["Detailed Name"],
            "Price": detailed_info["Detailed Price"],
            "Formatted Price": detailed_info["Formatted Detailed Price"],
            "Numeric Price": detailed_info["Numeric Detailed Price"],
            "Product URL": product_url,
            "Screenshot Path": screenshot_path,
            "Search Strategy": strategy_name,
            "Search Term Used": search_term
        }
        
        logger.info(f"[{strategy_name}] Successfully got product info: {detailed_info['Detailed Name']} - {detailed_info['Formatted Detailed Price']}")
        return result
        
    except Exception as e:
        logger.warning(f"[{strategy_name}] Error: {e}")
        return None

def get_detailed_product_info_fast(driver, product_url):
    """Get detailed product information from product page - ULTRA SPEED"""
    try:
        # Get detailed name - SMART WAIT (max 2 seconds)
        detailed_name = "N/A"
        for attempt in range(4):  # 4 attempts * 0.5s = 2s max
            try:
                name_elem = driver.find_element(By.CSS_SELECTOR, SINGLE_PRODUCT_NAME_SELECTOR)
                detailed_name = name_elem.text.strip()
                break
            except:
                time.sleep(0.5)
        
        # Get detailed price - SMART WAIT (max 2 seconds)
        detailed_price = "N/A"
        for attempt in range(4):  # 4 attempts * 0.5s = 2s max
            try:
                price_elem = driver.find_element(By.CSS_SELECTOR, SINGLE_PRODUCT_PRICE_SELECTOR)
                detailed_price = price_elem.text.strip()
                break
            except:
                time.sleep(0.5)
        
        return {
            "Detailed Name": detailed_name,
            "Detailed Price": detailed_price,
            "Formatted Detailed Price": format_price(detailed_price)[0],
            "Numeric Detailed Price": format_price(detailed_price)[1]
        }
        
    except Exception as e:
        logger.warning(f"Error getting detailed info: {e}")
        return {
            "Detailed Name": "N/A",
            "Detailed Price": "N/A",
            "Formatted Detailed Price": "N/A",
            "Numeric Detailed Price": 0
        }

def take_product_screenshot_fast(driver, product_name):
    """Take screenshot of product header - ULTRA SPEED"""
    try:
        # Create screenshot directory
        os.makedirs(SCREENSHOT_BASE_DIR, exist_ok=True)
        
        # Create safe filename
        safe_name = sanitize_filename(product_name)
        filename = f"{safe_name}_Rinokala_{today_str_ss}.png"
        screenshot_path = os.path.join(SCREENSHOT_BASE_DIR, filename)
        
        # Take screenshot of the specific product header element
        screenshot_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope"
        
        # SMART WAIT: Wait for element to be available (max 2 seconds)
        for attempt in range(4):  # 4 attempts * 0.5s = 2s max
            try:
                product_header = driver.find_element(By.CSS_SELECTOR, screenshot_selector)
                product_header.screenshot(screenshot_path)
                logger.info(f"Screenshot saved: {filename}")
                return screenshot_path
            except:
                time.sleep(0.5)
        
        # Fallback to full page screenshot
        driver.save_screenshot(screenshot_path)
        logger.info(f"Fallback screenshot saved: {filename}")
        return screenshot_path
        
    except Exception as e:
        logger.warning(f"Failed to take screenshot for {product_name}: {e}")
        return "Screenshot Failed"

def format_excel_sheet(worksheet, df):
    """Format Excel sheet with center alignment and styling"""
    # Define styles
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # Format header row
    for col_num, column_title in enumerate(df.columns, 1):
        cell = worksheet.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_alignment
    
    # Format data rows
    for row_num in range(2, len(df) + 2):
        for col_num in range(1, len(df.columns) + 1):
            cell = worksheet.cell(row=row_num, column=col_num)
            cell.alignment = center_alignment
    
    # Auto fit columns
    for column in worksheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
        
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        
        adjusted_width = min(max(max_length + 2, 10), 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width

# --- Main Scraper Function ---
def scrape_rinokala_products(softmenu_products):
    """Main function to scrape Rinokala for products from Softmenu"""
    print("=== Rinokala Price Comparator Started ===")
    print(f"Output file: {OUTPUT_FILE}")
    print(f"Screenshots will be saved to: {SCREENSHOT_BASE_DIR}")
    
    # Create screenshot directory
    os.makedirs(SCREENSHOT_BASE_DIR, exist_ok=True)
    
    driver = setup_driver()
    if not driver:
        print("Failed to setup driver!")
        return
    
    all_results = []
    total_products = len(softmenu_products)
    
    print(f"Searching for {total_products} products on Rinokala...")
    start_time = time.time()
    
    for i, product in enumerate(softmenu_products):
        product_name = product.get("Product Name", "")
        softmenu_price_text = product.get("Live Price (Formatted)", "N/A")
        softmenu_url = product.get("Page URL", "")
        category = product.get("Category Path", "")
        
        if not product_name:
            continue
            
        print(f"[{i+1}/{total_products}] Searching: {product_name[:50]}...")
        
        # Format Softmenu price
        softmenu_formatted, softmenu_numeric = format_price(softmenu_price_text)
        
        # Search for product on Rinokala
        search_results = search_product_on_rinokala(driver, product_name)
        
        if search_results:
            # Take the first (most relevant) result
            best_match = search_results[0]
            
            # Get detailed info from product page
            detailed_info = get_detailed_product_info(driver, best_match["Product URL"])
            
            # Calculate price differences
            rinokala_numeric = best_match["Numeric Price"]
            price_diff, price_percentage = calculate_price_difference(softmenu_numeric, rinokala_numeric)
            
            # Combine all information
            final_result = {
                "Product ID": f"P{i+1:04d}",
                "Product Name": product_name,
                "Softmenu URL": softmenu_url,
                "Rinokala URL": best_match["Product URL"],
                "Softmenu Price (Toman)": softmenu_formatted,
                "Rinokala Price (Toman)": best_match["Formatted Price"],
                "Price Difference (Toman)": f"{price_diff:,}" if price_diff != "N/A" else "N/A",
                "Price Difference (%)": f"{price_percentage:.2f}%" if price_percentage != "N/A" else "N/A",
                "Last Check Date": today_str_file,
                "Notes": "Found on Rinokala",
                "Rinokala Product Name": best_match["Product Name"],
                "Screenshot Path": best_match["Screenshot Path"],
                "Category": category,
                **detailed_info
            }
            
            all_results.append(final_result)
            print(f"  -> Found: {best_match['Product Name'][:40]} - {best_match['Formatted Price']}")
        else:
            # No results found
            final_result = {
                "Product ID": f"P{i+1:04d}",
                "Product Name": product_name,
                "Softmenu URL": softmenu_url,
                "Rinokala URL": "Not Found",
                "Softmenu Price (Toman)": softmenu_formatted,
                "Rinokala Price (Toman)": "N/A",
                "Price Difference (Toman)": "N/A",
                "Price Difference (%)": "N/A",
                "Last Check Date": today_str_file,
                "Notes": "Not found on Rinokala",
                "Rinokala Product Name": "N/A",
                "Screenshot Path": "N/A",
                "Category": category,
                "Detailed Name": "N/A",
                "Detailed Price": "N/A",
                "Formatted Detailed Price": "N/A",
                "Numeric Detailed Price": 0
            }
            
            all_results.append(final_result)
            print(f"  -> No results found")
        
        # Minimal delay between searches for speed
        time.sleep(0.3)
    
    driver.quit()
    
    end_time = time.time()
    total_time = end_time - start_time
    
    print(f"\n=== Scraping Complete ===")
    print(f"Total time: {total_time:.2f} seconds")
    print(f"Found {len([r for r in all_results if r['Rinokala URL'] != 'Not Found'])} matching products")
    
    # Save to Excel with formatting
    if all_results:
        df = pd.DataFrame(all_results)
        
        # Reorder columns for better presentation
        column_order = [
            "Product ID", "Product Name", "Softmenu URL", "Rinokala URL",
            "Softmenu Price (Toman)", "Rinokala Price (Toman)", 
            "Price Difference (Toman)", "Price Difference (%)",
            "Last Check Date", "Notes", "Category", "Screenshot Path"
        ]
        
        # Add any additional columns that might exist
        for col in df.columns:
            if col not in column_order:
                column_order.append(col)
        
        df = df[column_order]
        
        # Save to Excel with formatting
        with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Price Comparison', index=False)
            
            # Format the sheet
            worksheet = writer.sheets['Price Comparison']
            format_excel_sheet(worksheet, df)
        
        print(f"Results saved to: {OUTPUT_FILE}")
        
        # Generate summary
        found_count = len([r for r in all_results if r['Rinokala URL'] != 'Not Found'])
        not_found_count = len(all_results) - found_count
        
        print(f"\n=== Summary ===")
        print(f"Total products searched: {len(all_results)}")
        print(f"Found on Rinokala: {found_count}")
        print(f"Not found: {not_found_count}")
        print(f"Success rate: {(found_count/len(all_results)*100):.1f}%")
        
    else:
        print("No results to save")

# --- Test Function ---
def test_rinokala_scraper():
    """Test the scraper with sample products"""
    print("Testing Rinokala scraper...")
    
    # Sample products for testing
    test_products = [
        {
            "Product Name": "لپتاپ MSI Modern",
            "Live Price (Formatted)": "15,000,000",
            "Page URL": "https://softmenu.ir/test",
            "Category Path": "Gaming Notebooks/Modern"
        },
        {
            "Product Name": "مانیتور G244PF",
            "Live Price (Formatted)": "8,500,000",
            "Page URL": "https://softmenu.ir/test2",
            "Category Path": "Monitors/G"
        }
    ]
    
    scrape_rinokala_products(test_products)

# --- Load Softmenu Products Function ---
def load_softmenu_products():
    """Load products from Softmenu Excel file"""
    excel_files = [f for f in os.listdir('.') if f.endswith('.xlsx') and 'Softmenu' in f]
    
    if not excel_files:
        print("No Softmenu Excel file found!")
        print("Please run Softmenu.py first to generate the Excel file.")
        return []
    
    try:
        # Read the most recent Excel file
        latest_file = max(excel_files, key=os.path.getctime)
        print(f"Loading products from: {latest_file}")
        
        # Read all sheets
        all_products = []
        excel_file = pd.ExcelFile(latest_file)
        
        for sheet_name in excel_file.sheet_names:
            df = pd.read_excel(latest_file, sheet_name=sheet_name)
            if not df.empty:
                # Convert to list of dictionaries
                sheet_products = df.to_dict('records')
                all_products.extend(sheet_products)
                print(f"Loaded {len(sheet_products)} products from sheet: {sheet_name}")
        
        print(f"Total products loaded: {len(all_products)}")
        return all_products
        
    except Exception as e:
        print(f"Error loading Excel file: {e}")
        return []

# --- Main Execution ---
if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1 and sys.argv[1] == "test":
        test_rinokala_scraper()
    else:
        print("Rinokala Price Comparator - Loading Softmenu products...")
        
        # Load products from Excel
        softmenu_products = load_softmenu_products()
        
        if softmenu_products:
            print(f"Found {len(softmenu_products)} products to compare")
            scrape_rinokala_products(softmenu_products)
        else:
            print("No products found. Please run Softmenu.py first.")
            print("Usage: python Rinokala_Price_Comparator.py")
