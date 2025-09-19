import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import os

def quick_test():
    """Quick test without timeout issues"""
    print("=== Quick Rinokala Test ===")
    
    # Setup driver with minimal options
    options = webdriver.ChromeOptions()
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-web-security")
    options.add_argument("--disable-features=VizDisplayCompositor")
    
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(60)  # Very long timeout
        driver.implicitly_wait(10)
        
        # Test with "Mp 275"
        search_term = "Mp 275"
        print(f"Testing search for: {search_term}")
        
        # Try direct URL search
        search_url = f"https://rinokala.com/site/store/products?query={search_term}&type=product"
        print(f"URL: {search_url}")
        
        print("Loading page... (this might take a while)")
        driver.get(search_url)
        
        print("Page loaded! Looking for products...")
        time.sleep(10)  # Wait longer
        
        # Check what we found
        products = driver.find_elements(By.CSS_SELECTOR, "article.store-full-product")
        print(f"Found {len(products)} products")
        
        if products:
            print("SUCCESS: Found products!")
            
            # Get first product
            first_product = products[0]
            
            # Get product info
            try:
                name_elem = first_product.find_element(By.CSS_SELECTOR, "h3.store-full-product-title a")
                name = name_elem.text.strip()
                print(f"Product name: {name}")
            except Exception as e:
                print(f"Could not get name: {e}")
                name = "Unknown"
            
            try:
                price_elem = first_product.find_element(By.CSS_SELECTOR, "span.store-full-product-price span")
                price = price_elem.text.strip()
                print(f"Product price: {price}")
            except Exception as e:
                print(f"Could not get price: {e}")
                price = "Unknown"
            
            # Get link and click
            try:
                link_elem = first_product.find_element(By.CSS_SELECTOR, "h3.store-full-product-title a")
                product_url = link_elem.get_attribute('href')
                if not product_url.startswith('http'):
                    product_url = "https://rinokala.com" + product_url
                print(f"Product URL: {product_url}")
                
                print("Clicking on product...")
                link_elem.click()
                time.sleep(8)
                
                print("On product page! Getting detailed info...")
                
                # Get detailed name
                try:
                    name_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.product-title-container.bg-lighter.py-25.mb-4 > h1"
                    name_elem = WebDriverWait(driver, 15).until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, name_selector))
                    )
                    detailed_name = name_elem.text.strip()
                    print(f"Detailed name: {detailed_name}")
                except Exception as e:
                    print(f"Could not get detailed name: {e}")
                    detailed_name = "Unknown"
                
                # Get detailed price
                try:
                    price_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.information-row.d-flex.flex-column.flex-md-row.justify-content-between > form > div.product-controls > div.product-price-wrap > h5.product-price"
                    price_elem = driver.find_element(By.CSS_SELECTOR, price_selector)
                    detailed_price = price_elem.text.strip()
                    print(f"Detailed price: {detailed_price}")
                except Exception as e:
                    print(f"Could not get detailed price: {e}")
                    detailed_price = "Unknown"
                
                # Take screenshot of product header
                try:
                    os.makedirs("TEST_SCREENSHOTS", exist_ok=True)
                    screenshot_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope"
                    product_header = driver.find_element(By.CSS_SELECTOR, screenshot_selector)
                    screenshot_path = "TEST_SCREENSHOTS/product_header_test.png"
                    product_header.screenshot(screenshot_path)
                    print(f"Screenshot saved: {screenshot_path}")
                except Exception as e:
                    print(f"Could not take screenshot: {e}")
                
                print("\n=== FINAL RESULTS ===")
                print(f"Search Name: {name}")
                print(f"Search Price: {price}")
                print(f"Detailed Name: {detailed_name}")
                print(f"Detailed Price: {detailed_price}")
                print(f"Product URL: {product_url}")
                print("SUCCESS: All steps completed!")
                
            except Exception as e:
                print(f"Error clicking on product: {e}")
        else:
            print("NO PRODUCTS FOUND!")
            print("Let's see what's on the page...")
            page_title = driver.title
            print(f"Page title: {page_title}")
            current_url = driver.current_url
            print(f"Current URL: {current_url}")
        
        # Wait for user to see
        input("\nPress Enter to close browser...")
        
    except Exception as e:
        print(f"Error: {e}")
    
    finally:
        try:
            driver.quit()
        except:
            pass

if __name__ == "__main__":
    quick_test()
