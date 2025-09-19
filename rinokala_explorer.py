import requests
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import json

def explore_rinokala():
    """بررسی ساختار سایت رینوکالا"""
    print("🔍 در حال بررسی سایت رینوکالا...")
    
    # تنظیم درایور
    options = webdriver.ChromeOptions()
    options.add_argument("--headless")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
    
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(30)
        
        # بررسی صفحه اصلی
        print("📄 بررسی صفحه اصلی...")
        try:
            driver.get("https://rinokala.com")
            time.sleep(5)
            print("✅ صفحه لود شد")
        except Exception as e:
            print(f"❌ خطا در لود صفحه: {e}")
            print("🔄 تلاش با روش جایگزین...")
            # تلاش با requests
            try:
                import requests
                response = requests.get("https://rinokala.com", timeout=10)
                print(f"✅ درخواست موفق: {response.status_code}")
                with open("rinokala_homepage.html", "w", encoding="utf-8") as f:
                    f.write(response.text)
                print("✅ HTML با requests ذخیره شد")
                return
            except Exception as req_e:
                print(f"❌ خطا در requests: {req_e}")
                return
        
        # بررسی منوها و دسته‌بندی‌ها
        print("📋 بررسی منوها...")
        try:
            # جستجو برای منوها
            menus = driver.find_elements(By.CSS_SELECTOR, "nav, .menu, .category, .nav-menu, ul, .navbar")
            print(f"✅ پیدا شد {len(menus)} منو")
            
            for i, menu in enumerate(menus[:5]):  # فقط 5 منوی اول
                try:
                    menu_text = menu.text[:100] if menu.text else "خالی"
                    print(f"   منو {i+1}: {menu_text}")
                except:
                    pass
        except Exception as e:
            print(f"❌ خطا در بررسی منوها: {e}")
        
        # بررسی جستجو
        print("🔍 بررسی جستجو...")
        try:
            search_elements = driver.find_elements(By.CSS_SELECTOR, "input[type='search'], input[placeholder*='جستجو'], .search, #search")
            print(f"✅ پیدا شد {len(search_elements)} عنصر جستجو")
            
            for i, search in enumerate(search_elements):
                try:
                    placeholder = search.get_attribute('placeholder') or "بدون placeholder"
                    print(f"   جستجو {i+1}: {placeholder}")
                except:
                    pass
        except Exception as e:
            print(f"❌ خطا در بررسی جستجو: {e}")
        
        # تست جستجو با یک محصول نمونه
        print("🧪 تست جستجو با محصول نمونه...")
        try:
            # جستجو برای "لپتاپ"
            search_input = driver.find_element(By.CSS_SELECTOR, "input[type='search'], input[placeholder*='جستجو'], .search input, #search")
            search_input.clear()
            search_input.send_keys("لپتاپ")
            
            # کلیک روی دکمه جستجو
            search_buttons = driver.find_elements(By.CSS_SELECTOR, "button[type='submit'], .search-btn, .btn-search, input[type='submit']")
            if search_buttons:
                search_buttons[0].click()
                time.sleep(3)
                
                # بررسی نتایج
                results = driver.find_elements(By.CSS_SELECTOR, ".product, .item, .card, .result, .product-item")
                print(f"✅ پیدا شد {len(results)} نتیجه برای 'لپتاپ'")
                
                # بررسی ساختار محصولات
                if results:
                    first_product = results[0]
                    print("📦 ساختار محصول اول:")
                    
                    # نام محصول
                    name_selectors = [".title", ".name", ".product-name", "h1", "h2", "h3", ".product-title"]
                    for selector in name_selectors:
                        try:
                            name_elem = first_product.find_element(By.CSS_SELECTOR, selector)
                            print(f"   نام: {name_elem.text[:50]}")
                            break
                        except:
                            continue
                    
                    # قیمت محصول
                    price_selectors = [".price", ".cost", ".amount", ".product-price", "[class*='price']"]
                    for selector in price_selectors:
                        try:
                            price_elem = first_product.find_element(By.CSS_SELECTOR, selector)
                            print(f"   قیمت: {price_elem.text[:30]}")
                            break
                        except:
                            continue
                    
                    # لینک محصول
                    try:
                        link_elem = first_product.find_element(By.CSS_SELECTOR, "a")
                        product_url = link_elem.get_attribute('href')
                        print(f"   لینک: {product_url}")
                    except:
                        print("   لینک: پیدا نشد")
                        
        except Exception as e:
            print(f"❌ خطا در تست جستجو: {e}")
        
        # ذخیره HTML صفحه برای بررسی بیشتر
        print("💾 ذخیره HTML صفحه...")
        with open("rinokala_homepage.html", "w", encoding="utf-8") as f:
            f.write(driver.page_source)
        print("✅ HTML ذخیره شد در: rinokala_homepage.html")
        
        driver.quit()
        print("✅ بررسی کامل شد!")
        
    except Exception as e:
        print(f"❌ خطای کلی: {e}")

if __name__ == "__main__":
    explore_rinokala()
