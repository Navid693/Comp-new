import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
import time
import os

def final_test():
    """Final test with exact selectors"""
    print("=== Final Rinokala Test with Exact Selectors ===")
    
    # Setup driver (NOT headless so we can see)
    options = webdriver.ChromeOptions()
    # options.add_argument("--headless")  # Commented out so we can see
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
    
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(30)
        driver.implicitly_wait(5)
        
        # Test with "Mp 275"
        search_term = "Mp 275"
        print(f"Testing search for: {search_term}")
        
        # Method 1: Try direct URL search
        print("\n--- Method 1: Direct URL Search ---")
        search_url = f"https://rinokala.com/site/store/products?query={search_term}&type=product"
        print(f"URL: {search_url}")
        
        driver.get(search_url)
        time.sleep(8)
        
        # Check what we found
        products = driver.find_elements(By.CSS_SELECTOR, "article.store-full-product")
        print(f"Found {len(products)} products with direct URL")
        
        if products:
            print("SUCCESS: Found products with direct URL!")
            test_product_click(driver, products[0], "Direct URL")
        else:
            print("No products found with direct URL")
            
            # Method 2: Try homepage search
            print("\n--- Method 2: Homepage Search ---")
            try:
                driver.get("https://rinokala.com")
                time.sleep(5)
                
                # Find search input with exact selector
                search_selector = "body > header > div.classic-header-mid.py-1.py-lg-2 > div > div > div.col-6.col-md-9 > div > div.classic-header-search.w-100.ml-lg-3.d-none.d-md-block > form > input.form-control.classic-header-search-input.ng-pristine.ng-valid.ng-empty.ng-valid-maxlength.ng-touched"
                
                search_input = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, search_selector))
                )
                
                print("Found search input!")
                search_input.clear()
                search_input.send_keys(search_term)
                search_input.send_keys(Keys.RETURN)
                
                time.sleep(5)
                
                # Check results
                products = driver.find_elements(By.CSS_SELECTOR, "article.store-full-product")
                print(f"Found {len(products)} products with homepage search")
                
                if products:
                    print("SUCCESS: Found products with homepage search!")
                    test_product_click(driver, products[0], "Homepage Search")
                else:
                    print("No products found with homepage search either")
                    
            except Exception as e:
                print(f"Homepage search failed: {e}")
        
        # Wait for user to see
        input("\nPress Enter to close browser...")
        
    except Exception as e:
        print(f"Error: {e}")
    
    finally:
        try:
            driver.quit()
        except:
            pass

def test_product_click(driver, product, method_name):
    """Test clicking on a product and getting info"""
    try:
        print(f"\n--- Testing Product Click ({method_name}) ---")
        
        # Get product info from search results
        try:
            name_elem = product.find_element(By.CSS_SELECTOR, "h3.store-full-product-title a")
            search_name = name_elem.text.strip()
            print(f"Search result name: {search_name}")
        except Exception as e:
            print(f"Could not get search name: {e}")
            search_name = "Unknown"
        
        try:
            price_elem = product.find_element(By.CSS_SELECTOR, "span.store-full-product-price span")
            search_price = price_elem.text.strip()
            print(f"Search result price: {search_price}")
        except Exception as e:
            print(f"Could not get search price: {e}")
            search_price = "Unknown"
        
        # Get product link
        try:
            link_elem = product.find_element(By.CSS_SELECTOR, "h3.store-full-product-title a")
            product_url = link_elem.get_attribute('href')
            if not product_url.startswith('http'):
                product_url = "https://rinokala.com" + product_url
            print(f"Product URL: {product_url}")
        except Exception as e:
            print(f"Could not get product URL: {e}")
            return
        
        # CLICK ON THE PRODUCT!
        print("Clicking on the product...")
        link_elem.click()
        time.sleep(5)
        
        # Now we should be on the product page
        print("We should be on the product page now!")
        print(f"Current URL: {driver.current_url}")
        
        # Try to get product name from single product page
        try:
            name_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.product-title-container.bg-lighter.py-25.mb-4 > h1"
            name_elem = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, name_selector))
            )
            single_page_name = name_elem.text.strip()
            print(f"Single page product name: {single_page_name}")
        except Exception as e:
            print(f"Could not get single page name: {e}")
            single_page_name = "Unknown"
        
        # Try to get product price from single product page
        try:
            price_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.information-row.d-flex.flex-column.flex-md-row.justify-content-between > form > div.product-controls > div.product-price-wrap > h5.product-price"
            price_elem = driver.find_element(By.CSS_SELECTOR, price_selector)
            single_page_price = price_elem.text.strip()
            print(f"Single page product price: {single_page_price}")
        except Exception as e:
            print(f"Could not get single page price: {e}")
            single_page_price = "Unknown"
        
        # Take screenshot of specific element
        try:
            os.makedirs("TEST_SCREENSHOTS", exist_ok=True)
            
            # Screenshot of the specific product header element
            screenshot_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope"
            try:
                product_header = driver.find_element(By.CSS_SELECTOR, screenshot_selector)
                screenshot_path = f"TEST_SCREENSHOTS/product_header_{method_name.replace(' ', '_')}.png"
                product_header.screenshot(screenshot_path)
                print(f"Product header screenshot saved: {screenshot_path}")
            except Exception as e:
                print(f"Could not take product header screenshot: {e}")
                # Fallback to full page screenshot
                screenshot_path = f"TEST_SCREENSHOTS/full_page_{method_name.replace(' ', '_')}.png"
                driver.save_screenshot(screenshot_path)
                print(f"Full page screenshot saved: {screenshot_path}")
                
        except Exception as e:
            print(f"Could not take screenshot: {e}")
        
        print(f"\n--- Results Summary ({method_name}) ---")
        print(f"Search Name: {search_name}")
        print(f"Search Price: {search_price}")
        print(f"Single Page Name: {single_page_name}")
        print(f"Single Page Price: {single_page_price}")
        print(f"Product URL: {product_url}")
        
    except Exception as e:
        print(f"Error in product click test: {e}")

if __name__ == "__main__":
    final_test()
