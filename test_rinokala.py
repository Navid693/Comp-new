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

# --- Test Configuration ---
today = jdatetime.date.today()
today_str_ss = today.strftime("%Y%m%d")
SCREENSHOT_BASE_DIR = os.path.join(os.getcwd(), "TEST_RINOKALA_SCREENSHOTS")

# --- CSS Selectors ---
PRODUCT_ARTICLE_SELECTOR = "article.store-full-product"
PRODUCT_LINK_SELECTOR = "h3.store-full-product-title a"
SINGLE_PRODUCT_NAME_SELECTOR = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.product-title-container.bg-lighter.py-25.mb-4 > h1"
SINGLE_PRODUCT_PRICE_SELECTOR = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.information-row.d-flex.flex-column.flex-md-row.justify-content-between > form > div.product-controls > div.product-price-wrap > h5.product-price"

def setup_test_driver():
    """Setup Chrome driver for testing (NOT headless so we can see what's happening)"""
    options = webdriver.ChromeOptions()
    # Remove headless mode for testing
    # options.add_argument("--headless")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
    
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(15)
        driver.implicitly_wait(3)
        return driver
    except Exception as e:
        print(f"Failed to start driver: {e}")
        return None

def sanitize_filename(name):
    """Clean filename for safe saving"""
    name = name.replace("/", "_").replace("\\", "_")
    return re.sub(r'[<>:"|?*]', "", name).strip()

def take_screenshot(driver, product_name):
    """Take screenshot of current page"""
    try:
        os.makedirs(SCREENSHOT_BASE_DIR, exist_ok=True)
        safe_name = sanitize_filename(product_name)
        filename = f"{safe_name}_Rinokala_Test_{today_str_ss}.png"
        screenshot_path = os.path.join(SCREENSHOT_BASE_DIR, filename)
        driver.save_screenshot(screenshot_path)
        print(f"Screenshot saved: {filename}")
        return screenshot_path
    except Exception as e:
        print(f"Failed to take screenshot: {e}")
        return "Screenshot Failed"

def test_rinokala_search():
    """Test Rinokala search functionality with real product"""
    print("=== Testing Rinokala Search ===")
    
    # First, try to read from Excel file if it exists
    excel_files = [f for f in os.listdir('.') if f.endswith('.xlsx') and 'Softmenu' in f]
    
    if excel_files:
        print(f"Found Excel file: {excel_files[0]}")
        try:
            df = pd.read_excel(excel_files[0])
            if not df.empty:
                # Get first product name
                search_term = df.iloc[0]['Product Name']
                print(f"Using product from Excel: {search_term}")
            else:
                search_term = "Mp 275"
                print("Excel file is empty, using default: Mp 275")
        except Exception as e:
            search_term = "Mp 275"
            print(f"Error reading Excel: {e}, using default: Mp 275")
    else:
        search_term = "Mp 275"
        print("No Excel file found, using default: Mp 275")
    
    driver = setup_test_driver()
    if not driver:
        return
    
    try:
        print(f"Testing search for: {search_term}")
        
        # Go to search results
        search_url = f"https://rinokala.com/site/store/products?query={search_term}&type=product"
        print(f"Going to: {search_url}")
        driver.get(search_url)
        time.sleep(5)
        
        # Check if we can find products
        products = driver.find_elements(By.CSS_SELECTOR, PRODUCT_ARTICLE_SELECTOR)
        print(f"Found {len(products)} products")
        
        if products:
            # Take screenshot of search results
            take_screenshot(driver, f"search_results_{search_term}")
            
            # Get first product
            first_product = products[0]
            
            # Get product link
            link_elem = first_product.find_element(By.CSS_SELECTOR, PRODUCT_LINK_SELECTOR)
            product_url = link_elem.get_attribute('href')
            if not product_url.startswith('http'):
                product_url = "https://rinokala.com" + product_url
            
            print(f"First product URL: {product_url}")
            
            # Click on the product
            print("Clicking on first product...")
            link_elem.click()
            time.sleep(5)
            
            # Take screenshot of product page
            take_screenshot(driver, f"product_page_{search_term}")
            
            # Try to get product name
            try:
                name_elem = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, SINGLE_PRODUCT_NAME_SELECTOR))
                )
                product_name = name_elem.text.strip()
                print(f"Product Name: {product_name}")
            except Exception as e:
                print(f"Could not get product name: {e}")
                product_name = "Unknown"
            
            # Try to get product price
            try:
                price_elem = driver.find_element(By.CSS_SELECTOR, SINGLE_PRODUCT_PRICE_SELECTOR)
                product_price = price_elem.text.strip()
                print(f"Product Price: {product_price}")
            except Exception as e:
                print(f"Could not get product price: {e}")
                product_price = "Unknown"
            
            print("=== Test Results ===")
            print(f"Search Term: {search_term}")
            print(f"Products Found: {len(products)}")
            print(f"Product Name: {product_name}")
            print(f"Product Price: {product_price}")
            print(f"Product URL: {product_url}")
            print(f"Screenshots saved in: {SCREENSHOT_BASE_DIR}")
            
        else:
            print("No products found!")
            
    except Exception as e:
        print(f"Test failed: {e}")
    
    finally:
        input("Press Enter to close browser...")
        driver.quit()

if __name__ == "__main__":
    test_rinokala_search()
