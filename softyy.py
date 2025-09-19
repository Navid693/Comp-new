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

# --- Main Configuration ---
MAX_WORKERS = 4  # کاهش تعداد برای پایداری بیشتر و جلوگیری از خطای Timeout

# --- CORRECTED SITEMAP (Based on your final list) ---
SITEMAP = {
    # Gaming Desktops
    "Gaming Desktops/MAG": "https://softmenu.ir/menu/childmenu/childmenu2/3737",
    "Gaming Desktops/MPG": "https://softmenu.ir/menu/childmenu/childmenu2/3805",

    # Mini PC
    "Mini PC/Asus Nuc": "https://softmenu.ir/menu/childmenu/childmenu2/4404",
    "Mini PC/Cubi": "https://softmenu.ir/menu/childmenu/childmenu2/4300",
    "Mini PC/Maya MD A 12": "https://softmenu.ir/menu/childmenu/childmenu2/3760",
    "Mini PC/MSI PRO DP": "https://softmenu.ir/menu/childmenu/childmenu2/3759",

    # Gaming Notebooks
    "Gaming Notebooks/Thin": "https://softmenu.ir/menu/childmenu/childmenu2/6080",
    "Gaming Notebooks/Stealth": "https://softmenu.ir/menu/childmenu/childmenu2/6077",
    "Gaming Notebooks/Bravo": "https://softmenu.ir/menu/childmenu/childmenu2/6075",
    "Gaming Notebooks/Katana": "https://softmenu.ir/menu/childmenu/childmenu2/6074",
    "Gaming Notebooks/Raider": "https://softmenu.ir/menu/childmenu/childmenu2/6079",
    "Gaming Notebooks/Sword": "https://softmenu.ir/menu/childmenu/childmenu2/6081",
    "Gaming Notebooks/Cyborg": "https://softmenu.ir/menu/childmenu/childmenu2/6073",

    # Work/Productivity Notebooks
    "Work-Productivity Notebooks/Creator": "https://softmenu.ir/menu/childmenu/childmenu2/6078",
    "Work-Productivity Notebooks/Summit": "https://softmenu.ir/menu/childmenu/childmenu2/6076",
    "Work-Productivity Notebooks/Prestige": "https://softmenu.ir/menu/childmenu/childmenu2/3873",
    "Work-Productivity Notebooks/Modern": "https://softmenu.ir/menu/childmenu/childmenu2/6072",

    # Monitors
    "Monitors/G": "https://softmenu.ir/menu/childmenu/childmenu2/3738",
    "Monitors/MAG": "https://softmenu.ir/menu/childmenu/childmenu2/3900",
    "Monitors/MPG": "https://softmenu.ir/menu/childmenu/childmenu2/3740",
    "Monitors/PRO": "https://softmenu.ir/menu/childmenu/childmenu2/3739",
    "Monitors/Modern": "https://softmenu.ir/menu/childmenu/childmenu2/5997",
    "Monitors/Maya": "https://softmenu.ir/menu/childmenu/childmenu2/6099",

    # AIO (All-in-One)
    "AIO/MSI": "https://softmenu.ir/menu/childmenu/childmenu2/3741",
    "AIO/Maya": "https://softmenu.ir/menu/childmenu/childmenu2/3758",

    # Handhelds
    "Handhelds": "https://softmenu.ir/menu/childmenu/16078",

    # Storage Devices
    "Storage Devices/SD Cards": "https://softmenu.ir/menu/childmenu/childmenu2/3766",
    "Storage Devices/MicroSD cards": "https://softmenu.ir/menu/childmenu/childmenu2/3767",
    "Storage Devices/Flash": "https://softmenu.ir/menu/childmenu/childmenu2/3761",
    "Storage Devices/External HDDS": "https://softmenu.ir/menu/childmenu/childmenu2/3765",
    "Storage Devices/Portable SSD": "https://softmenu.ir/menu/childmenu/childmenu2/3757",
    "Storage Devices/Internal HDD": "https://softmenu.ir/menu/childmenu/childmenu2/3777",
    "Storage Devices/Internal NVMe": "https://softmenu.ir/menu/childmenu/childmenu2/3769",
    "Storage Devices/SSD SATA 2.5": "https://softmenu.ir/menu/childmenu/childmenu2/3768",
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
    format='%(asctime)s - %(levelname)s - %(threadName)s - %(message)s',
    handlers=[
        logging.FileHandler(f'softmenu_scraper_{today_str_file}.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)
logging.getLogger('WDM').setLevel(logging.WARNING)

# --- CSS SELECTORS ---
PRODUCT_CONTAINER_SELECTOR = "div.itemsMenu"
PRODUCT_BOX_SELECTOR = "div.forclick"
PRODUCT_NAME_SELECTOR = "p.nameitem"
PRODUCT_PRICE_SELECTOR = "p.priceitem"
PRODUCT_SPECS_SELECTOR = "b[id='detailsitem']"

# --- Driver Setup Function (Optimized for Stability) ---
def setup_driver():
    """Configures a Headless Chrome driver instance."""
    options = webdriver.ChromeOptions()
    options.add_argument("--headless")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--log-level=3")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(30)
        return driver
    except Exception as e:
        logger.error(f"Failed to start driver: {e}")
        return None

# --- Utility & Formatting Functions ---
def sanitize_filename(name):
    """Removes illegal characters from a string so it can be a valid filename."""
    name = name.replace("/", "_").replace("\\", "_")
    return re.sub(r'[<>:"|?*]', "", name).strip()

def format_price(price_clean):
    """Cleans raw price text and formats it with commas, or returns 'N/A'."""
    if not isinstance(price_clean, str):
        return "N/A"
    price_digits = re.sub(r'\D', '', price_clean)
    if not price_digits:
        return "N/A"
    try:
        return f"{int(price_digits):,}"
    except (ValueError, TypeError):
        return "N/A"

def parse_specs_html(specs_html):
    """Converts the <br>-separated HTML into a clean, structured string."""
    if not specs_html:
        return "N/A"
    text = re.sub(r'<br\s*/?>', '\n', specs_html, flags=re.IGNORECASE)
    text = re.sub(r'<[^>]+>', '', text)
    lines = [
        line.strip().replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')
        for line in text.split('\n')
        if line.strip() and "برای مشاهده اطلاعات کلیک کنید" not in line
    ]
    return '\n'.join(lines) if lines else "N/A"

def parse_specs_structured(specs_html, category_path):
    """(YOUR ORIGINAL FULL FUNCTION) Parses specs HTML into a structured dictionary based on product category."""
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
            
            key_mapping = {}
            if 'Monitors' in category_path:
                key_mapping = {
                    'Size': 'Screen Size', 'Aspect Ratio': 'Aspect Ratio', 'Curvature': 'Curved',
                    'Panel Type': 'Panel Type', 'Resolution': 'Resolution', 'Refresh Rate': 'Refresh Rate',
                    'Response time': 'Response Time', 'HDR': 'HDR', 'Stand': 'Stand', 'Brightness': 'Brightness',
                    'Contrast': 'Contrast Ratio', 'Viewing Angle': 'Viewing Angle', 'Color Gamut': 'Color Gamut',
                    'Connectivity': 'Connectivity', 'Ports': 'Ports',
                }
            elif 'Gaming Notebooks' in category_path or 'Work-Productivity Notebooks' in category_path:
                key_mapping = {
                    'RAM': 'RAM', 'CPU': 'CPU', 'GPU': 'GPU', 'Storage': 'Storage', 'Display': 'Screen Size',
                    'Processor': 'CPU', 'Graphics': 'GPU', 'Memory': 'RAM', 'Hard Drive': 'Storage',
                    'SSD': 'Storage', 'HDD': 'Storage', 'Battery': 'Battery', 'Weight': 'Weight',
                    'Dimensions': 'Dimensions', 'Operating System': 'Operating System', 'OS': 'Operating System',
                    'Resolution': 'Resolution', 'Screen': 'Screen Size', 'Size': 'Screen Size',
                }
            elif 'Storage' in category_path:
                key_mapping = {
                    'Capacity': 'Capacity', 'Type': 'Type', 'Interface': 'Interface', 'Speed': 'Speed',
                    'Form Factor': 'Form Factor', 'Size': 'Capacity', 'Storage': 'Capacity', 'SSD': 'Type',
                    'HDD': 'Type', 'USB': 'Interface', 'SATA': 'Interface', 'NVMe': 'Interface', 'PCIe': 'Interface',
                }
            
            standardized_key = key_mapping.get(key, key)
            specs_dict[standardized_key] = value
    
    return specs_dict

def format_excel_sheet(worksheet, df):
    """Formats Excel sheet with center alignment, auto fit, and proper styling."""
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    for col_num, column_title in enumerate(df.columns, 1):
        cell = worksheet.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_alignment
    
    for row in worksheet.iter_rows(min_row=2, max_row=len(df)+1):
        for cell in row:
            cell.alignment = center_alignment
    
    for column in worksheet.columns:
        try:
            max_length = max(len(str(cell.value)) for cell in column if cell.value)
            adjusted_width = min(max(max_length + 2, 12), 50)
            worksheet.column_dimensions[column[0].column_letter].width = adjusted_width
        except (ValueError, TypeError):
            pass

# --- Reporting Functions ---
def print_summary_table(category_path, found_products, error_products):
    """Prints and logs a detailed summary table for the scrape results of a single page."""
    summary_lines = ["\n" + "="*80]
    summary_lines.append(f"| {'SCRAPE SUMMARY FOR PAGE: ' + category_path:<76} |")
    summary_lines.append("="*80)
    summary_lines.append(f"| {'Product Name':<45} | {'Status':<8} | {'Details':<20} |")
    summary_lines.append("|" + "-"*47 + "|" + "-"*10 + "|" + "-"*22 + "|")

    for prod in found_products:
        p_name = prod['Product Name'][:42] + '...' if len(prod['Product Name']) > 45 else prod['Product Name']
        details = "OK"
        if prod.get('Live Price (Raw)') == 'Not Found': details = "Price Missing"
        if prod.get('Specifications') == 'Not Found': details = "Specs Missing"
        if prod.get('Screenshot Path') == 'Screenshot Failed': details = "Screenshot Failed"
        summary_lines.append(f"| {p_name:<45} | {'SAVED':<8} | {details:<20} |")

    for err in error_products:
        p_name = err.get('Product Name', 'Page Level Error')
        p_name_short = p_name[:42] + '...' if len(p_name) > 45 else p_name
        error_detail = str(err.get('Error', 'Unknown Error'))
        summary_lines.append(f"| {p_name_short:<45} | {'FAILED':<8} | {error_detail:<20} |")

    summary_lines.append("="*80 + "\n")
    summary_text = "\n".join(summary_lines)
    print(summary_text)
    logger.info(summary_text)

def generate_qa_report(all_products):
    """Generates a comprehensive Quality Assurance (QA) report."""
    if not all_products:
        logger.warning("QA REPORT: No products found to generate report.")
        return

    df = pd.DataFrame(all_products)
    total_products = len(df)
    price_found_count = df[df['Live Price (Raw)'].ne('Not Found')].shape[0]
    specs_found_count = df[df['Specifications'].ne('Not Found')].shape[0]
    screenshot_success_count = df[df['Screenshot Path'] != 'Screenshot Failed'].shape[0]

    logger.info("="*80)
    logger.info(f"| {'QUALITY ASSURANCE (QA) DASHBOARD':^76} |")
    logger.info("="*80)
    logger.info(f"  Total Products Found: {total_products}")
    logger.info(f"  - Price Completeness: {price_found_count}/{total_products} ({ (price_found_count/total_products)*100:.2f}%)")
    logger.info(f"  - Specs Completeness: {specs_found_count}/{total_products} ({ (specs_found_count/total_products)*100:.2f}%)")
    logger.info(f"  - Screenshot Success: {screenshot_success_count}/{total_products} ({ (screenshot_success_count/total_products)*100:.2f}%)")
    logger.info("="*80)

# --- Core Scraping Logic (FINAL ROBUST VERSION) ---
def scrape_page(driver, current_path, current_url):
    """Scrapes a page robustly, ensuring all products with a name are captured."""
    products_list, found_products, error_products = [], [], []
    try:
        driver.get(current_url)
        WebDriverWait(driver, 20).until(
            EC.presence_of_all_elements_located((By.CSS_SELECTOR, f"{PRODUCT_CONTAINER_SELECTOR} {PRODUCT_BOX_SELECTOR}"))
        )
        product_containers = driver.find_elements(By.CSS_SELECTOR, PRODUCT_CONTAINER_SELECTOR)
        
        for i, container in enumerate(product_containers, 1):
            name = "N/A"
            try:
                box = container.find_element(By.CSS_SELECTOR, PRODUCT_BOX_SELECTOR)
                name = box.find_element(By.CSS_SELECTOR, PRODUCT_NAME_SELECTOR).text.strip()
                if not name:
                    logger.warning(f"  [WARN] Skipping item at position {i} on {current_path} (empty name).")
                    continue

                price_raw = "Not Found"
                try:
                    price_raw = box.find_element(By.CSS_SELECTOR, PRODUCT_PRICE_SELECTOR).text.strip()
                except Exception:
                    logger.warning(f"  [WARN] Price not found for: '{name}'")

                specs_clean, specs_structured = "Not Found", {}
                try:
                    specs_html = box.find_element(By.CSS_SELECTOR, PRODUCT_SPECS_SELECTOR).get_attribute('innerHTML')
                    specs_clean = parse_specs_html(specs_html)
                    specs_structured = parse_specs_structured(specs_html, current_path)
                except Exception:
                    logger.warning(f"  [WARN] Specs not found for: '{name}'")
                
                ss_path = "Screenshot Failed"
                try:
                    path = os.path.join(SCREENSHOT_BASE_DIR, *current_path.split('/'))
                    os.makedirs(path, exist_ok=True)
                    filename = os.path.join(path, f"{sanitize_filename(name)}_{today_str_ss}.png")
                    for attempt in range(3):
                        try:
                            container.screenshot(filename)
                            ss_path = filename
                            break
                        except Exception:
                            time.sleep(1)
                except Exception as e:
                     logger.error(f"  [ERROR] Path creation failed for '{name}': {e}")
                
                product_data = {
                    "Category Path": current_path, "Product Name": name, "Live Price (Raw)": price_raw,
                    "Specifications": specs_clean, "Screenshot Path": ss_path, "Page URL": current_url,
                    **specs_structured
                }
                products_list.append(product_data)
                found_products.append(product_data)

            except Exception as e:
                error_products.append({"Product Name": name, "Error": str(e)})
                logger.error(f"  [ERROR] Processing failed for item #{i} on {current_path}: {e}")

    except Exception as e:
        logger.critical(f"[FATAL] Page failed to load or process: {current_url}. Error: {e}")
        error_products.append({"Product Name": "Page Level Error", "Error": str(e)})

    print_summary_table(current_path, found_products, error_products)
    return products_list

def scrape_page_parallel(args):
    """Wrapper to run scrape_page in a separate thread with its own driver."""
    current_path, current_url = args
    driver = setup_driver()
    if not driver: return []
    try:
        return scrape_page(driver, current_path, current_url)
    finally:
        driver.quit()

# --- Main Execution Function ---
def main():
    """Main function to run the scraper."""
    logger.info(f"--- Softmenu Mapper Bot [v14.1 - STABLE PARALLEL] ---")
    os.makedirs(SCREENSHOT_BASE_DIR, exist_ok=True)
    all_found_products = []
    start_time = time.time()
    total_tasks = len(SITEMAP)

    logger.info(f"🚀 Starting parallel mapper with {MAX_WORKERS} workers. Total pages: {total_tasks}")
    
    with ThreadPoolExecutor(max_workers=MAX_WORKERS, thread_name_prefix='Softmenu') as executor:
        sitemap_items = list(SITEMAP.items())
        future_to_path = {executor.submit(scrape_page_parallel, item): item[0] for item in sitemap_items}
        
        for i, future in enumerate(as_completed(future_to_path), 1):
            path = future_to_path[future]
            try:
                products_on_page = future.result()
                all_found_products.extend(products_on_page)
                logger.info(f"✅ [{i}/{total_tasks}] COMPLETED: {path} - Found {len(products_on_page)} products.")
            except Exception as e:
                logger.error(f"❌ [{i}/{total_tasks}] FAILED: {path} generated an exception: {e}")

    total_time = time.time() - start_time
    logger.info(f"--- MAPPING COMPLETE IN {total_time:.2f} SECONDS ---")
    
    generate_qa_report(all_found_products)

    # --- Save to Multi-Sheet Excel File ---
    if all_found_products:
        logger.info(f"Saving {len(all_found_products)} products to {OUTPUT_FILE}...")
        df = pd.DataFrame(all_found_products)
        df['Live Price (Formatted)'] = df['Live Price (Raw)'].apply(format_price)
        
        try:
            with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
                df['Base Category'] = df['Category Path'].apply(lambda x: x.split('/')[0])
                
                for category, group_df in df.groupby('Base Category'):
                    base_cols = ['Category Path', 'Product Name', 'Live Price (Formatted)', 'Specifications', 'Screenshot Path', 'Page URL']
                    spec_cols = sorted([col for col in group_df.columns if col not in base_cols + ['Base Category', 'Live Price (Raw)']])
                    final_cols = base_cols + spec_cols
                    
                    sheet_df = group_df[final_cols].copy()
                    sheet_name = sanitize_filename(category)[:31]
                    
                    sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)
                    worksheet = writer.sheets[sheet_name]
                    format_excel_sheet(worksheet, sheet_df)
                    
            logger.info(f"SUCCESS! Multi-sheet data saved to {OUTPUT_FILE}")
        except Exception as e:
            logger.critical(f"FATAL ERROR saving Excel file: {e}")
            fallback_csv = f"Softmenu_Database_FALLBACK_{today_str_file}.csv"
            logger.info(f"Saving as single-sheet CSV fallback: {fallback_csv}")
            df.to_csv(fallback_csv, index=False, encoding='utf-8-sig')
    else:
        logger.warning("Scraping finished, but no products were found.")

# --- Start the program ---
if __name__ == "__main__":
    main()