import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
import time
import jdatetime
import os
import re
import logging
from concurrent.futures import ThreadPoolExecutor, as_completed

# --- Configuration ---
today = jdatetime.date.today()
today_str_file = today.strftime("%Y-%m-%d")
today_str_ss = today.strftime("%Y%m%d")
OUTPUT_FILE = f"Rinokala_Products_{today_str_file}.xlsx"
SCREENSHOT_BASE_DIR = os.path.join(os.getcwd(), "RINOKALA_SCREENSHOTS")

# --- Logging Configuration ---
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(f'rinokala_scraper_{today_str_file}.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# --- CSS Selectors ---
SEARCH_INPUT_SELECTOR = "body > header > div.classic-header-mid.py-1.py-lg-2 > div > div > div.col-6.col-md-9 > div > div.classic-header-search.w-100.ml-lg-3.d-none.d-md-block > form > input.form-control.classic-header-search-input.ng-pristine.ng-valid.ng-empty.ng-valid-maxlength.ng-touched"
PRODUCT_ARTICLE_SELECTOR = "article.store-full-product"
PRODUCT_NAME_SELECTOR = "h3.store-full-product-title a"
PRODUCT_PRICE_SELECTOR = "span.store-full-product-price span"
PRODUCT_LINK_SELECTOR = "h3.store-full-product-title a"

# Single product page selectors
SINGLE_PRODUCT_NAME_SELECTOR = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.product-title-container.bg-lighter.py-25.mb-4 > h1"
SINGLE_PRODUCT_PRICE_SELECTOR = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.information-row.d-flex.flex-column.flex-md-row.justify-content-between > form > div.product-controls > div.product-price-wrap > h5.product-price"

# --- Driver Setup ---
def setup_driver():
    """Setup Chrome driver with optimizations"""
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
        driver.set_page_load_timeout(10)
        driver.implicitly_wait(2)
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
    """Format price text"""
    if not price_text:
        return "N/A"
    
    # Extract numbers from price
    price_digits = re.sub(r'[^\d]', '', price_text)
    if price_digits:
        try:
            return f"{int(price_digits):,}"
        except ValueError:
            return "N/A"
    return "N/A"

def search_product_on_rinokala(driver, product_name):
    """Search for a product on Rinokala and return results"""
    try:
        logger.info(f"Searching for: {product_name}")
        
        # Direct URL search - much faster!
        search_url = f"https://rinokala.com/site/store/products?query={product_name}&type=product"
        driver.get(search_url)
        time.sleep(3)
        
        # Find all product articles
        products = driver.find_elements(By.CSS_SELECTOR, PRODUCT_ARTICLE_SELECTOR)
        logger.info(f"Found {len(products)} products for '{product_name}'")
        
        results = []
        for i, product in enumerate(products[:5]):  # Limit to first 5 results
            try:
                # Get product name
                name_elem = product.find_element(By.CSS_SELECTOR, PRODUCT_NAME_SELECTOR)
                name = name_elem.text.strip()
                
                # Get product price
                try:
                    price_elem = product.find_element(By.CSS_SELECTOR, PRODUCT_PRICE_SELECTOR)
                    price = price_elem.text.strip()
                except:
                    price = "N/A"
                
                # Get product link
                link_elem = product.find_element(By.CSS_SELECTOR, PRODUCT_LINK_SELECTOR)
                product_url = link_elem.get_attribute('href')
                if not product_url.startswith('http'):
                    product_url = "https://rinokala.com" + product_url
                
                # Take screenshot
                screenshot_path = take_product_screenshot(driver, product, name, "search_results")
                
                result = {
                    "Search Term": product_name,
                    "Product Name": name,
                    "Price": price,
                    "Formatted Price": format_price(price),
                    "Product URL": product_url,
                    "Screenshot Path": screenshot_path,
                    "Search Date": today_str_file
                }
                
                results.append(result)
                logger.info(f"Found product: {name} - {price}")
                
            except Exception as e:
                logger.warning(f"Error processing product {i+1}: {e}")
                continue
        
        return results
        
    except Exception as e:
        logger.error(f"Error searching for '{product_name}': {e}")
        return []

def take_product_screenshot(driver, product_element, product_name, context=""):
    """Take screenshot of product element"""
    try:
        # Create screenshot directory
        os.makedirs(SCREENSHOT_BASE_DIR, exist_ok=True)
        
        # Create safe filename
        safe_name = sanitize_filename(product_name)
        filename = f"{safe_name}_Rinokala_{today_str_ss}.png"
        screenshot_path = os.path.join(SCREENSHOT_BASE_DIR, filename)
        
        # Take screenshot
        product_element.screenshot(screenshot_path)
        logger.info(f"Screenshot saved: {filename}")
        return screenshot_path
        
    except Exception as e:
        logger.warning(f"Failed to take screenshot for {product_name}: {e}")
        return "Screenshot Failed"

def get_detailed_product_info(driver, product_url):
    """Get detailed product information from product page"""
    try:
        driver.get(product_url)
        time.sleep(2)
        
        # Get detailed name
        try:
            name_elem = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, SINGLE_PRODUCT_NAME_SELECTOR))
            )
            detailed_name = name_elem.text.strip()
        except:
            detailed_name = "N/A"
        
        # Get detailed price
        try:
            price_elem = driver.find_element(By.CSS_SELECTOR, SINGLE_PRODUCT_PRICE_SELECTOR)
            detailed_price = price_elem.text.strip()
        except:
            detailed_price = "N/A"
        
        return {
            "Detailed Name": detailed_name,
            "Detailed Price": detailed_price,
            "Formatted Detailed Price": format_price(detailed_price)
        }
        
    except Exception as e:
        logger.warning(f"Error getting detailed info from {product_url}: {e}")
        return {
            "Detailed Name": "N/A",
            "Detailed Price": "N/A",
            "Formatted Detailed Price": "N/A"
        }

# --- Main Scraper Function ---
def scrape_rinokala_products(softmenu_products):
    """Main function to scrape Rinokala for products from Softmenu"""
    print("=== Rinokala Scraper Started ===")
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
        if not product_name:
            continue
            
        print(f"[{i+1}/{total_products}] Searching: {product_name[:50]}...")
        
        # Search for product
        search_results = search_product_on_rinokala(driver, product_name)
        
        if search_results:
            # Take the first (most relevant) result
            best_match = search_results[0]
            
            # Get detailed info from product page
            detailed_info = get_detailed_product_info(driver, best_match["Product URL"])
            
            # Combine all information
            final_result = {
                "Softmenu Product": product_name,
                "Softmenu Price": product.get("Live Price (Formatted)", "N/A"),
                "Rinokala Product": best_match["Product Name"],
                "Rinokala Price": best_match["Formatted Price"],
                "Rinokala URL": best_match["Product URL"],
                "Screenshot Path": best_match["Screenshot Path"],
                "Search Date": today_str_file,
                **detailed_info
            }
            
            all_results.append(final_result)
            print(f"  -> Found: {best_match['Product Name'][:40]} - {best_match['Formatted Price']}")
        else:
            print(f"  -> No results found")
        
        # Small delay between searches
        time.sleep(1)
    
    driver.quit()
    
    end_time = time.time()
    total_time = end_time - start_time
    
    print(f"\n=== Scraping Complete ===")
    print(f"Total time: {total_time:.2f} seconds")
    print(f"Found {len(all_results)} matching products")
    
    # Save to Excel
    if all_results:
        df = pd.DataFrame(all_results)
        df.to_excel(OUTPUT_FILE, index=False, engine='openpyxl')
        print(f"Results saved to: {OUTPUT_FILE}")
    else:
        print("No results to save")

# --- Test Function ---
def test_rinokala_scraper():
    """Test the scraper with a sample product"""
    print("Testing Rinokala scraper...")
    
    # Sample product for testing
    test_products = [
        {"Product Name": "لپتاپ", "Live Price (Formatted)": "15,000,000"}
    ]
    
    scrape_rinokala_products(test_products)

# --- Main Execution ---
if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1 and sys.argv[1] == "test":
        test_rinokala_scraper()
    else:
        print("Rinokala Scraper - Ready to use with Softmenu products")
        print("Usage: python Rinokala_Scraper.py test")
