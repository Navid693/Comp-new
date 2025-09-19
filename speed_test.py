import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
import time
import os
import re

def speed_test():
    """Test the optimized Rinokala scraper speed"""
    print("=== Speed Test for Rinokala Scraper ===")
    
    # Setup driver with ULTRA SPEED optimizations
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
    
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(8)
        driver.implicitly_wait(1)
        
        # Test products
        test_products = ["Mp 275", "لپتاپ MSI", "مانیتور G244PF"]
        
        total_start_time = time.time()
        
        for i, search_term in enumerate(test_products):
            print(f"\n[{i+1}/{len(test_products)}] Testing: {search_term}")
            start_time = time.time()
            
            # Go to search results
            search_url = f"https://rinokala.com/site/store/products?query={search_term}&type=product"
            driver.get(search_url)
            
            # SMART WAIT: Wait for products to appear (max 5 seconds)
            products = []
            for attempt in range(10):  # 10 attempts * 0.5s = 5s max
                products = driver.find_elements(By.CSS_SELECTOR, "article.store-full-product")
                if products:
                    break
                time.sleep(0.5)
            
            if products:
                print(f"  Found {len(products)} products")
                
                # Get first product
                first_product = products[0]
                
                # Get product link and click
                link_elem = first_product.find_element(By.CSS_SELECTOR, "h3.store-full-product-title a")
                product_url = link_elem.get_attribute('href')
                if not product_url.startswith('http'):
                    product_url = "https://rinokala.com" + product_url
                
                print(f"  Clicking on: {product_url}")
                link_elem.click()
                
                # SMART WAIT: Wait for product page to load (max 3 seconds)
                for attempt in range(6):  # 6 attempts * 0.5s = 3s max
                    try:
                        driver.find_element(By.CSS_SELECTOR, "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope")
                        break
                    except:
                        time.sleep(0.5)
                
                # Get product info
                try:
                    name_elem = driver.find_element(By.CSS_SELECTOR, "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.product-title-container.bg-lighter.py-25.mb-4 > h1")
                    name = name_elem.text.strip()
                    print(f"  Product name: {name[:50]}...")
                except:
                    print("  Could not get product name")
                
                try:
                    price_elem = driver.find_element(By.CSS_SELECTOR, "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.information-row.d-flex.flex-column.flex-md-row.justify-content-between > form > div.product-controls > div.product-price-wrap > h5.product-price")
                    price = price_elem.text.strip()
                    print(f"  Product price: {price}")
                except:
                    print("  Could not get product price")
                
                # Take screenshot
                try:
                    os.makedirs("SPEED_TEST_SCREENSHOTS", exist_ok=True)
                    screenshot_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope"
                    product_header = driver.find_element(By.CSS_SELECTOR, screenshot_selector)
                    screenshot_path = f"SPEED_TEST_SCREENSHOTS/{search_term.replace(' ', '_')}_test.png"
                    product_header.screenshot(screenshot_path)
                    print(f"  Screenshot saved: {screenshot_path}")
                except Exception as e:
                    print(f"  Could not take screenshot: {e}")
                
            else:
                print("  No products found")
            
            end_time = time.time()
            product_time = end_time - start_time
            print(f"  Time taken: {product_time:.2f} seconds")
        
        total_end_time = time.time()
        total_time = total_end_time - total_start_time
        
        print(f"\n=== SPEED TEST RESULTS ===")
        print(f"Total time for {len(test_products)} products: {total_time:.2f} seconds")
        print(f"Average time per product: {total_time/len(test_products):.2f} seconds")
        print(f"Products per minute: {60/(total_time/len(test_products)):.1f}")
        
        if total_time/len(test_products) < 10:
            print("✅ EXCELLENT SPEED!")
        elif total_time/len(test_products) < 15:
            print("✅ GOOD SPEED!")
        else:
            print("⚠️ NEEDS OPTIMIZATION")
        
    except Exception as e:
        print(f"Error: {e}")
    
    finally:
        try:
            driver.quit()
        except:
            pass

if __name__ == "__main__":
    speed_test()
