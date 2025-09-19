import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
import time
import os

def simple_test():
    """Simple test to see what happens"""
    print("=== Simple Rinokala Test ===")
    
    # Setup driver (NOT headless so we can see)
    options = webdriver.ChromeOptions()
    # options.add_argument("--headless")  # Commented out so we can see
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(30)  # Increased timeout
        
        # Test with "Mp 275"
        search_term = "Mp 275"
        print(f"Testing search for: {search_term}")
        
        # Go to search results
        search_url = f"https://rinokala.com/site/store/products?query={search_term}&type=product"
        print(f"URL: {search_url}")
        
        driver.get(search_url)
        time.sleep(8)  # Increased wait time
        
        # Check what we found
        products = driver.find_elements(By.CSS_SELECTOR, "article.store-full-product")
        print(f"Found {len(products)} products")
        
        if products:
            print("SUCCESS: Found products!")
            # Get first product info
            first_product = products[0]
            
            # Try to get name
            try:
                name_elem = first_product.find_element(By.CSS_SELECTOR, "h3.store-full-product-title a")
                name = name_elem.text.strip()
                print(f"First product name: {name}")
            except Exception as e:
                print(f"Could not get name: {e}")
            
            # Try to get price
            try:
                price_elem = first_product.find_element(By.CSS_SELECTOR, "span.store-full-product-price span")
                price = price_elem.text.strip()
                print(f"First product price: {price}")
            except Exception as e:
                print(f"Could not get price: {e}")
            
            # Try to get link and CLICK on it
            try:
                link_elem = first_product.find_element(By.CSS_SELECTOR, "h3.store-full-product-title a")
                link = link_elem.get_attribute('href')
                print(f"First product link: {link}")
                
                # NOW CLICK ON THE PRODUCT!
                print("Clicking on the product...")
                link_elem.click()
                time.sleep(5)
                
                # Now we should be on the product page
                print("We should be on the product page now!")
                
                # Try to get product name from single product page
                try:
                    from selenium.webdriver.support.ui import WebDriverWait
                    from selenium.webdriver.support import expected_conditions as EC
                    
                    name_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.product-title-container.bg-lighter.py-25.mb-4 > h1"
                    name_elem = WebDriverWait(driver, 10).until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, name_selector))
                    )
                    single_page_name = name_elem.text.strip()
                    print(f"Single page product name: {single_page_name}")
                except Exception as e:
                    print(f"Could not get single page name: {e}")
                
                # Try to get product price from single product page
                try:
                    price_selector = "body > main > div > div > div.product-header.bg-white.rounded.px-25.py-35.ng-scope > div > div.col-lg-7 > div.information-row.d-flex.flex-column.flex-md-row.justify-content-between > form > div.product-controls > div.product-price-wrap > h5.product-price"
                    price_elem = driver.find_element(By.CSS_SELECTOR, price_selector)
                    single_page_price = price_elem.text.strip()
                    print(f"Single page product price: {single_page_price}")
                except Exception as e:
                    print(f"Could not get single page price: {e}")
                
            except Exception as e:
                print(f"Could not get link or click: {e}")
                
        else:
            print("NO PRODUCTS FOUND!")
            print("Let's see what's on the page...")
            page_source = driver.page_source
            if "no results" in page_source.lower() or "نتیجه" in page_source:
                print("Page shows 'no results'")
            else:
                print("Page loaded but no products found")
        
        # Wait for user to see
        input("Press Enter to close browser...")
        
    except Exception as e:
        print(f"Error: {e}")
    
    finally:
        try:
            driver.quit()
        except:
            pass

if __name__ == "__main__":
    simple_test()
