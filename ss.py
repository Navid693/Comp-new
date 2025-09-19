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

# --- Main Configuration ---
MONITORING_ENABLED = True
ALERT_ON_NEW_PRODUCTS = True
BACKUP_PREVIOUS_DATA = True
PRICE_CHANGE_THRESHOLD = 10  # 10% price change threshold

SITEMAP = {
    # This dictionary maps the "Category Path" (used for folders) to the URL
    "Gaming Desktops/MAG": "https://softmenu.ir/menu/childmenu/childmenu2/3737",
    "Gaming Desktops/MPG": "https://softmenu.ir/menu/childmenu/childmenu2/3805",
    "Mini PC/Asus Nuc": "https://softmenu.ir/menu/childmenu/childmenu2/4404",
    "Mini PC/Cubi": "https://softmenu.ir/menu/childmenu/childmenu2/4300",
    "Mini PC/Maya MD A 12": "https://softmenu.ir/menu/childmenu/childmenu2/3760",
    "Mini PC/MSI PRO DP": "https://softmenu.ir/menu/childmenu/childmenu2/3759",
    "Gaming Notebooks/Thin": "https://softmenu.ir/menu/childmenu/childmenu2/6080",
    "Gaming Notebooks/Stealth": "https://softmenu.ir/menu/childmenu/childmenu2/6077",
    "Gaming Notebooks/Bravo": "https://softmenu.ir/menu/childmenu/childmenu2/6075",
    "Gaming Notebooks/Katana": "https://softmenu.ir/menu/childmenu/childmenu2/6074",
    "Gaming Notebooks/Raider": "https://softmenu.ir/menu/childmenu/childmenu2/6079",
    "Gaming Notebooks/Sword": "https://softmenu.ir/menu/childmenu/childmenu2/6081",
    "Gaming Notebooks/Cyborg": "https://softmenu.ir/menu/childmenu/childmenu2/6073",
    "Work-Productivity Notebooks/Creator": "https://softmenu.ir/menu/childmenu/childmenu2/6078",
    "Work-Productivity Notebooks/Summit": "https://softmenu.ir/menu/childmenu/childmenu2/6076",
    "Work-Productivity Notebooks/Prestige": "https://softmenu.ir/menu/childmenu/childmenu2/3873",
    "Work-Productivity Notebooks/Modern": "https://softmenu.ir/menu/childmenu/childmenu2/6072",
    "Monitors/G": "https://softmenu.ir/menu/childmenu/childmenu2/3738",
    "Monitors/MAG": "https://softmenu.ir/menu/childmenu/childmenu2/3900",
    "Monitors/MPG": "https://softmenu.ir/menu/childmenu/childmenu2/3740",
    "Monitors/PRO": "https://softmenu.ir/menu/childmenu/childmenu2/3739",
    "Monitors/Modern": "https://softmenu.ir/menu/childmenu/childmenu2/5997",
    "Monitors/Maya": "https://softmenu.ir/menu/childmenu/childmenu2/6099",
    "AIO/MSI": "https://softmenu.ir/menu/childmenu/childmenu2/3741",
    "AIO/Maya": "https://softmenu.ir/menu/childmenu/childmenu2/3758",
    "Handhelds": "https://softmenu.ir/menu/childmenu/16078",
    "Storage Devices/SD Cards": "https://softmenu.ir/menu/childmenu/childmenu2/3766",
    "Storage Devices/MicroSD cards": "https://softmenu.ir/menu/childmenu/childmenu2/3767",
    "Storage Devices/Flash": "https://softmenu.ir/menu/childmenu/childmenu2/3761",
    "Storage Devices/External HDDS": "https://softmenu.ir/menu/childmenu/childmenu2/3765",
    "Storage Devices/Portable SSD": "https://softmenu.ir/menu/childmenu/childmenu2/3757",
    "Storage Devices/Internal HDD": "https://softmenu.ir/menu/childmenu/childmenu2/3777",
    "Storage Devices/Internal NVMe": "https://softmenu.ir/menu/childmenu/childmenu2/3769",
    "Storage Devices/SSD SATA 2.5": "https://softmenu.ir/menu/childmenu/childmenu2/3768",
    "PC internals/MB and CPU bundles": "https://softmenu.ir/menu/childmenu/childmenu2/3776"
}

# --- Shamsi Date and Folder Config ---
today = jdatetime.date.today()
today_str_file = today.strftime("%Y-%m-%d")
today_str_ss = today.strftime("%Y%m%d")
OUTPUT_FILE = f"Softmenu_Database_{today_str_file}.xlsx"
SCREENSHOT_BASE_DIR = os.path.join(os.getcwd(), "SOFTMENU_SCREENSHOTS")

# --- Logging Configuration ---
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(f'softmenu_scraper_{today_str_file}.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# --- CSS SELECTORS (Based on YOUR HTML) ---
PRODUCT_CONTAINER_SELECTOR = "div.itemsMenu"
PRODUCT_BOX_SELECTOR = "div.forclick"
PRODUCT_NAME_SELECTOR = "p.nameitem"
PRODUCT_PRICE_SELECTOR = "p.priceitem"
PRODUCT_SPECS_SELECTOR = "b[id='detailsitem']"

# --- Driver Setup Function (CORRECTED VERSION) ---
def setup_driver():
    """Configures a Headless Chrome driver instance FOR SCREENSHOTS."""
    options = webdriver.ChromeOptions()
    options.add_argument("--headless")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-extensions")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--log-level=3")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
    
    # IMPORTANT: The following section is MODIFIED.
    # We MUST allow images, CSS, and JavaScript for screenshots to render correctly.
    # Blocking them will result in blank/unstyled images and non-functional scripts.
    options.add_experimental_option("prefs", {
        "profile.default_content_setting_values": {
            # "images": 2,      # DO NOT BLOCK IMAGES for screenshots
            # "javascript": 2,  # DO NOT BLOCK JAVASCRIPT as we need it to hide elements
            # "css": 2,         # DO NOT BLOCK CSS as we need it for styling
            "popups": 2,
            "geolocation": 2,
            "notifications": 2,
        }
    })
    
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(10) # Increased slightly for rendering
        driver.implicitly_wait(3)      # Increased slightly for rendering
        driver.set_script_timeout(5)
        return driver
    except Exception as e:
        logger.error(f"Failed to start driver: {e}")
        return None

# --- Formatting Function ---
def format_price(price_clean):
    if not isinstance(price_clean, str):
        price_clean = str(price_clean)
    price_digits = price_clean.replace("تومان", "").replace(",", "").strip()
    if not price_digits.isdigit():
        return "N/A"
    try:
        return f"{int(price_digits):,}"
    except ValueError:
        return "N/A"

# --- Enhanced Function: Clean Specs HTML with Better Parsing ---
def parse_specs_html(specs_html):
    if not specs_html:
        return "N/A"
    text = re.sub(r'<br\s*/?>', '\n', specs_html, flags=re.IGNORECASE)
    text = re.sub(r'<[^>]+>', '', text)
    lines = []
    for line in text.split('\n'):
        line = line.strip()
        if line and line != "برای مشاهده اطلاعات کلیک کنید":
            line = line.replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')
            lines.append(line)
    formatted_specs = '\n'.join(lines)
    return formatted_specs if formatted_specs else "N/A"

# --- NEW Function: Parse Specs into Structured Dictionary ---
def parse_specs_structured(specs_html, category_path):
    if not specs_html:
        return {}
    
    clean_specs = parse_specs_html(specs_html)
    if clean_specs == "N/A":
        return {}
    
    specs_dict = {}
    lines = clean_specs.split('\n')
    
    for line in lines:
        line = line.strip()
        if ':' in line:
            key, value = line.split(':', 1)
            key = key.strip()
            value = value.strip()
            specs_dict[key] = value # Simplified for now, can add mapping later
            
    return specs_dict

# --- NEW Function: Format Excel Sheet ---
def format_excel_sheet(worksheet, df):
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    for col_num, column_title in enumerate(df.columns, 1):
        cell = worksheet.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_alignment
    
    for row_num in range(2, len(df) + 2):
        for col_num in range(1, len(df.columns) + 1):
            worksheet.cell(row=row_num, column=col_num).alignment = center_alignment
    
    for column in worksheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max(max_length + 2, 15), 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width

# --- NEW Function: Clean Filename ---
def sanitize_filename(name):
    name = name.replace("/", "_").replace("\\", "_")
    return re.sub(r'[<>:"|?*]', "", name).strip()

# --- NEW Function: Validate Product Data ---
def validate_product_data(product_data):
    required_fields = ["Category Path", "Product Name"]
    for field in required_fields:
        if field not in product_data or not product_data[field]:
            logger.warning(f"Validation failed: Missing or empty field '{field}' for product '{product_data.get('Product Name', 'Unknown')}'.")
            return False
    return True

# --- Main Scraper Function (FINAL & CORRECT VERSION) ---
def scrape_page(driver, current_path, current_url):
    """
    Scrapes one page. Hides unwanted elements, takes the screenshot, then gets data.
    """
    products_list = []
    try:
        driver.get(current_url)
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, PRODUCT_CONTAINER_SELECTOR))
        )
        
        product_containers = driver.find_elements(By.CSS_SELECTOR, PRODUCT_CONTAINER_SELECTOR)
        logger.info(f"Found {len(product_containers)} product containers on page: {current_path}")

        for i, container in enumerate(product_containers):
            try:
                # --- STEP 1: HIDE UNWANTED ELEMENTS (THE FIX!) ---
                # This JS command hides the "click for details" text and the "add" button.
                try:
                    js_command = (
                        "Array.from(arguments[0].querySelectorAll('.detailsitem, .btnAddTobasket'))"
                        ".forEach(e => e.style.display='none');"
                    )
                    driver.execute_script(js_command, container)
                except Exception as e:
                    logger.warning(f"Could not hide elements via JS: {e}")

                # --- STEP 2: TAKE THE CLEAN SCREENSHOT ---
                temp_ss_path = os.path.join(SCREENSHOT_BASE_DIR, f"temp_screenshot_{current_path.replace('/', '_')}_{i}.png")
                os.makedirs(os.path.dirname(temp_ss_path), exist_ok=True)
                container.screenshot(temp_ss_path)
                
                # --- STEP 3: GET THE DATA ---
                name_element = container.find_element(By.CSS_SELECTOR, PRODUCT_NAME_SELECTOR)
                name = name_element.text.strip()

                if not name:
                    os.remove(temp_ss_path)
                    continue

                try:
                    price_raw = container.find_element(By.CSS_SELECTOR, PRODUCT_PRICE_SELECTOR).text.strip()
                except Exception:
                    price_raw = "N/A"

                try:
                    specs_element = container.find_element(By.CSS_SELECTOR, PRODUCT_SPECS_SELECTOR)
                    specs_html = specs_element.get_attribute('innerHTML')
                    specs_clean = parse_specs_html(specs_html)
                    specs_structured = parse_specs_structured(specs_html, current_path)
                except Exception:
                    specs_clean = "N/A"
                    specs_structured = {}
                
                # --- STEP 4: RENAME & SAVE SCREENSHOT ---
                safe_path = os.path.join(SCREENSHOT_BASE_DIR, *current_path.split('/'))
                os.makedirs(safe_path, exist_ok=True)
                final_safe_name = f"{sanitize_filename(name)}_Softmenu_{today_str_ss}.png"
                final_ss_path = os.path.join(safe_path, final_safe_name)
                
                os.rename(temp_ss_path, final_ss_path)
                
                # --- STEP 5: ASSEMBLE DATA ---
                product_data = {
                    "Category Path": current_path, 
                    "Product Name": name,
                    "Live Price (Raw)": price_raw,
                    "Specifications": specs_clean,
                    "Screenshot Path": final_ss_path,
                    "Page URL": current_url
                }
                product_data.update(specs_structured)
                
                if validate_product_data(product_data):
                    products_list.append(product_data)
                    logger.info(f"Successfully processed: {name}")
                else:
                    logger.warning(f"Invalid data for product, skipping: {name}")

            except Exception as e:
                logger.error(f"Failed to process one product container on {current_path}. Error: {e}", exc_info=True)
                if 'temp_ss_path' in locals() and os.path.exists(temp_ss_path):
                    os.remove(temp_ss_path)
        
    except Exception as e:
        logger.error(f"Could not scrape page {current_url}. Error: {e}", exc_info=True)
        
    return products_list

# --- NEW Function: Parallel Page Scraper ---
def scrape_page_parallel(args):
    """Wrapper to run scrape_page in a separate thread with its own driver."""
    current_path, current_url = args
    driver = setup_driver()
    if not driver:
        return []
    
    try:
        return scrape_page(driver, current_path, current_url)
    finally:
        driver.quit()

# --- Main Starter Function (PARALLEL SPEED OPTIMIZED) ---
def start_parallel_speed_mapper():
    print(f"--- Softmenu Mapper Bot [PARALLEL SPEED SCRAPE] ---")
    start_time = time.time()
    
    all_found_products = []
    sitemap_items = list(SITEMAP.items())
    
    with ThreadPoolExecutor(max_workers=8) as executor:
        future_to_path = {executor.submit(scrape_page_parallel, item): item[0] for item in sitemap_items}
        
        completed_tasks = 0
        total_tasks = len(sitemap_items)
        for future in as_completed(future_to_path):
            path = future_to_path[future]
            completed_tasks += 1
            try:
                products_on_page = future.result()
                all_found_products.extend(products_on_page)
                print(f"✅ [{completed_tasks}/{total_tasks}] Completed: {path} - Found {len(products_on_page)} products")
            except Exception as exc:
                print(f"❌ [{completed_tasks}/{total_tasks}] ERROR in {path}: {exc}")

    end_time = time.time()
    logger.info(f"Parallel scraping finished in {end_time - start_time:.2f} seconds.")

    if all_found_products:
        logger.info(f"Total products found: {len(all_found_products)}")
        df = pd.DataFrame(all_found_products)
        df['Live Price (Formatted)'] = df['Live Price (Raw)'].apply(format_price)
        
        try:
            with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
                df['Base Category'] = df['Category Path'].apply(lambda x: x.split('/')[0])
                
                for category, group_df in df.groupby('Base Category'):
                    base_cols = ['Category Path', 'Product Name', 'Live Price (Formatted)', 'Specifications', 'Screenshot Path', 'Page URL']
                    spec_cols = sorted([col for col in group_df.columns if col not in base_cols + ['Base Category', 'Live Price (Raw)']])
                    final_cols = base_cols + spec_cols
                    
                    sheet_df = group_df.reindex(columns=final_cols).fillna('')
                    
                    sheet_name = sanitize_filename(category)[:31]
                    sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    worksheet = writer.sheets[sheet_name]
                    format_excel_sheet(worksheet, sheet_df)
                    logger.info(f"Saved sheet: {sheet_name} with {len(sheet_df)} products.")
            logger.info(f"SUCCESS! Data saved to {OUTPUT_FILE}")
        except Exception as e:
            logger.error(f"FATAL ERROR saving Excel file: {e}")
            logger.info("Saving as CSV fallback: Softmenu_Database_FALLBACK.csv")
            df.to_csv("Softmenu_Database_FALLBACK.csv", index=False, encoding='utf-8-sig')
    else:
        logger.warning("Mapper finished, but no products were found.")


# --- Start the program ---
if __name__ == "__main__":
    start_parallel_speed_mapper()
