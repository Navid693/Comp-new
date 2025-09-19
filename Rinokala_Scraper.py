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
import glob
from concurrent.futures import ThreadPoolExecutor
from openpyxl.styles import Alignment, Font, PatternFill

# --- Configuration ---
today = jdatetime.date.today()
today_str_file = today.strftime("%Y-%m-%d")
today_str_ss = today.strftime("%Y%m%d")
OUTPUT_FILE = f"Rinokala_Database_{today_str_file}.xlsx"
SCREENSHOT_BASE_DIR = os.path.join(os.getcwd(), "RINOKALA_SCREENSHOTS")

# --- Logging Configuration ---
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(threadName)s - %(message)s',
    handlers=[
        logging.FileHandler(f'rinokala_scraper_{today_str_file}.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)
logging.getLogger('WDM').setLevel(logging.WARNING) # Quieter webdriver-manager logs

# --- Rinokala Category URLs ---
RINOKALA_CATEGORIES = {
    "Gaming Notebooks": "https://rinokala.com/laptops-and-notebooks/msi-laptops-and-notebooks",
    "Work-Productivity Notebooks": "https://rinokala.com/laptops-and-notebooks/msi-laptops-and-notebooks",
    "AIO": "https://rinokala.com/all-in-one-assembled-and-desktop-computer/all-in-one-computers?available=true&filter=153564820,150542403",
    "Mini PC": "https://rinokala.com/all-in-one-assembled-and-desktop-computer/mini-pc?available=true&filter=153564820,150542403",
    "Monitors": "https://rinokala.com/accessories-and-components/components-2/monitors?available=true&filter=153564820,150542403",
    "Storage Devices": "https://rinokala.com/accessories-and-components/accessories/computers-and-laptops-accessories/internal-ssd-and-hdd?filter=164056294,153564820,150542403", # Internal and External merged for simplicity
    "Gaming Desktops": "https://rinokala.com/all-in-one-assembled-and-desktop-computer/assembled-desktop-computer?available=true&filter=150542403"
}

# --- CSS Selectors for Rinokala ---
PRODUCT_CONTAINER_SELECTOR = "article.store-list-product"
PRODUCT_NAME_SELECTOR = "h2.store-list-product-title a"
PRODUCT_PRICE_SELECTOR = "span.price-style"
PRODUCT_LINK_SELECTOR = "h2.store-list-product-title a"
NEXT_PAGE_BUTTON_SELECTOR = "a[rel='next']"

# --- Driver Setup ---
def setup_driver():
    options = webdriver.ChromeOptions()
    # options.add_argument("--headless")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(30)
        driver.implicitly_wait(5)
        return driver
    except Exception as e:
        logger.error(f"Failed to set up Chrome driver: {e}")
        return None

# --- Utility Functions ---
def sanitize_filename(name):
    return re.sub(r'[<>:"/\\|?*]', '', name).strip()

def format_price_to_int(price_text):
    if not isinstance(price_text, str) or 'تماس' in price_text or 'ناموجود' in price_text:
        return 0
    price_digits = re.sub(r'\D', '', price_text)
    return int(price_digits) if price_digits else 0
    
def simple_text_match(softmenu_name, rinokala_name):
    """Extracts alphanumeric parts from softmenu_name and checks if they all exist in rinokala_name."""
    softmenu_name_lower = softmenu_name.lower()
    rinokala_name_lower = rinokala_name.lower()
    
    # Extract model numbers, series names etc. (e.g., 'b12vfk', 'rtx-4060', 'gf63')
    key_terms = re.findall(r'[a-zA-Z0-9]{2,}[a-zA-Z0-9-]*[a-zA-Z0-9]', softmenu_name_lower)
    key_terms = [t for t in key_terms if t not in ['msi', 'laptop', 'gb', 'tb']] # remove generic terms
    
    if not key_terms:
        return False

    return all(term in rinokala_name_lower for term in key_terms)

# --- NEW: Enhanced Reporting Functions ---
def print_rinokala_summary_table(category, results):
    """Prints a detailed summary table for a single category scrape."""
    summary_lines = ["\n" + "="*85]
    summary_lines.append(f"| {'RINOKALA MATCHING SUMMARY FOR CATEGORY: ' + category:<81} |")
    summary_lines.append("="*85)
    summary_lines.append(f"| {'Softmenu Product Name':<40} | {'Status':<10} | {'Details / Rinokala Match':<30} |")
    summary_lines.append("|" + "-"*42 + "|" + "-"*12 + "|" + "-"*32 + "|")

    for res in results['matched']:
        sm_name = res['softmenu_name'][:37] + '...' if len(res['softmenu_name']) > 40 else res['softmenu_name']
        rk_name = res['rinokala_name'][:27] + '...' if len(res['rinokala_name']) > 30 else res['rinokala_name']
        summary_lines.append(f"| {sm_name:<40} | {'MATCHED':<10} | {rk_name:<30} |")
        
    for res in results['unmatched']:
        sm_name = res['softmenu_name'][:37] + '...' if len(res['softmenu_name']) > 40 else res['softmenu_name']
        summary_lines.append(f"| {sm_name:<40} | {'NO MATCH':<10} | {'Not found on Rinokala':<30} |")
        
    for res in results['errors']:
        sm_name = res['softmenu_name'][:37] + '...' if len(res['softmenu_name']) > 40 else res['softmenu_name']
        error = res['error'][:27] + '...' if len(res['error']) > 30 else res['error']
        summary_lines.append(f"| {sm_name:<40} | {'ERROR':<10} | {error:<30} |")
        
    summary_lines.append("="*85 + "\n")
    summary_text = "\n".join(summary_lines)
    print(summary_text)
    logger.info(summary_text)

# --- Core Scraping Logic (Refactored for Robustness) ---
def process_rinokala_category(args):
    """
    Scrapes a single Rinokala category, matches products against the Softmenu list,
    and returns a structured result with detailed stats.
    """
    category, softmenu_products = args
    category_url = RINOKALA_CATEGORIES.get(category)
    if not category_url:
        logger.warning(f"No URL defined for category '{category}'. Skipping.")
        return {'matched': [], 'unmatched': [], 'errors': []}

    logger.info(f"Starting process for category: '{category}' with {len(softmenu_products)} products to find.")
    driver = setup_driver()
    if not driver:
        return {'matched': [], 'unmatched': [], 'errors': []}

    all_rinokala_products = []
    try:
        # Step 1: Scrape all products from all pages in the category
        current_url = category_url
        page_num = 1
        while current_url:
            for attempt in range(3): # Retry mechanism
                try:
                    logger.info(f"Scraping page {page_num} for '{category}'...")
                    driver.get(current_url)
                    WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.CSS_SELECTOR, PRODUCT_CONTAINER_SELECTOR)))
                    product_elements = driver.find_elements(By.CSS_SELECTOR, PRODUCT_CONTAINER_SELECTOR)
                    for element in product_elements:
                        all_rinokala_products.append({
                            "element": element,
                            "name": element.find_element(By.CSS_SELECTOR, PRODUCT_NAME_SELECTOR).text.strip(),
                            "price": element.find_element(By.CSS_SELECTOR, PRODUCT_PRICE_SELECTOR).text.strip(),
                            "url": element.find_element(By.CSS_SELECTOR, PRODUCT_LINK_SELECTOR).get_attribute('href')
                        })
                    break # Success, exit retry loop
                except Exception as e:
                    logger.warning(f"Attempt {attempt + 1}/3 failed for page {page_num} of '{category}': {e}")
                    time.sleep(3)
            else:
                logger.error(f"All 3 attempts failed for page {page_num} of '{category}'. Moving on.")

            try:
                current_url = driver.find_element(By.CSS_SELECTOR, NEXT_PAGE_BUTTON_SELECTOR).get_attribute('href')
                page_num += 1
                time.sleep(1) # Be gentle
            except Exception:
                current_url = None
    finally:
        driver.quit()

    logger.info(f"Scraped {len(all_rinokala_products)} total products from Rinokala for '{category}'. Now matching...")

    # Step 2: Match Softmenu products against the scraped list
    results = {'matched': [], 'unmatched': [], 'errors': []}
    sm_products_to_match = list(softmenu_products)

    for rk_product in all_rinokala_products:
        for sm_product in sm_products_to_match:
            if simple_text_match(sm_product["Product Name"], rk_product["name"]):
                try:
                    # Simplified screenshot path
                    safe_path = os.path.join(SCREENSHOT_BASE_DIR, sanitize_filename(category))
                    os.makedirs(safe_path, exist_ok=True)
                    ss_filename = f"{sanitize_filename(rk_product['name'])}_{today_str_ss}.png"
                    ss_path = os.path.join(safe_path, ss_filename)
                    rk_product["element"].screenshot(ss_path)

                    results['matched'].append({
                        "softmenu_name": sm_product["Product Name"],
                        "rinokala_name": rk_product["name"],
                        "Category": category,
                        "Rinokala Price (Raw)": rk_product["price"],
                        "Rinokala URL": rk_product["url"],
                        "Screenshot Path": ss_path
                    })
                    sm_products_to_match.remove(sm_product) # Remove from list to avoid re-matching
                    logger.info(f"MATCH FOUND: '{sm_product['Product Name']}' -> '{rk_product['name']}'")
                    break # Move to next Rinokala product
                except Exception as e:
                    results['errors'].append({"softmenu_name": sm_product["Product Name"], "error": f"Screenshot failed: {e}"})
                    sm_products_to_match.remove(sm_product)
                    break
    
    # Any remaining products in sm_products_to_match are unmatched
    for sm_product in sm_products_to_match:
        results['unmatched'].append({"softmenu_name": sm_product["Product Name"]})

    print_rinokala_summary_table(category, results)
    return results

# --- NEW: QA Report and Excel Functions ---
def generate_qa_report(all_results):
    """Generates a comprehensive QA report for the entire Rinokala scrape."""
    matched_count = len(all_results)
    unmatched_count = sum(len(res.get('unmatched', [])) for res in all_results.values())
    error_count = sum(len(res.get('errors', [])) for res in all_results.values())
    total_searched = matched_count + unmatched_count + error_count
    
    if total_searched == 0:
        logger.warning("QA REPORT: No products were searched. Cannot generate report.")
        return
        
    match_rate = (matched_count / total_searched) * 100

    logger.info("="*80)
    logger.info(f"| {'RINOKALA SCRAPER QUALITY ASSURANCE (QA) DASHBOARD':^76} |")
    logger.info("="*80)
    logger.info(f"  Total Products Searched For: {total_searched}")
    logger.info(f"  - Products Matched: {matched_count}")
    logger.info(f"  - Products Not Found: {unmatched_count}")
    logger.info(f"  - Errors During Processing: {error_count}")
    logger.info(f"  - Overall Match Rate: {match_rate:.2f}%")
    logger.info("-" * 80)
    logger.info("  [UNMATCHED PRODUCTS SUMMARY (Top 10)]")
    
    unmatched_list = [item['softmenu_name'] for res in all_results.values() for item in res.get('unmatched', [])]
    if unmatched_list:
        for i, name in enumerate(unmatched_list[:10]):
            logger.warning(f"    - {name}")
        if len(unmatched_list) > 10:
            logger.warning("    - ... and more.")
    else:
        logger.info("    ✅ All products were successfully matched or processed!")
    logger.info("="*80)

def save_to_excel(matched_products, output_filename):
    """Saves the final matched products to a beautifully formatted Excel file."""
    if not matched_products:
        logger.warning("No matched products to save. Excel file will not be created.")
        return

    df = pd.DataFrame(matched_products)
    df = df.rename(columns={
        "rinokala_name": "Product Name",
        "Rinokala Price (Raw)": "Live Price (Raw)",
        "Rinokala URL": "Page URL",
    })
    
    # Add Specifications column for consistency
    df["Specifications"] = "N/A"
    
    # Process price
    df["Live Price (Formatted)"] = df["Live Price (Raw)"].apply(lambda x: f"{format_price_to_int(x):,}")

    # Reorder columns
    column_order = ["Category", "Product Name", "Live Price (Formatted)", "Specifications", "Screenshot Path", "Page URL"]
    df = df[column_order]

    try:
        with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name="Rinokala Products", index=False)
            worksheet = writer.sheets["Rinokala Products"]

            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="D9534F", end_color="D9534F", fill_type="solid") # Rinokala Red
            center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for col_num, value in enumerate(df.columns.values, 1):
                cell = worksheet.cell(row=1, column=col_num)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = center_alignment

            for row in worksheet.iter_rows(min_row=2, max_row=len(df)+1):
                for cell in row:
                    cell.alignment = center_alignment
            
            for column in worksheet.columns:
                max_length = max(len(str(cell.value)) for cell in column)
                adjusted_width = min(max(max_length + 2, 15), 50)
                worksheet.column_dimensions[column[0].column_letter].width = adjusted_width
        
        logger.info(f"SUCCESS! Results saved to formatted Excel file: {output_filename}")
    except Exception as e:
        logger.error(f"Failed to save Excel file: {e}")


# --- Main Execution ---
def main():
    logger.info("=== Rinokala Scraper (Enhanced Version) Started ===")
    os.makedirs(SCREENSHOT_BASE_DIR, exist_ok=True)
    
    # 1. Find and read the latest Softmenu Excel file
    try:
        softmenu_file = max(glob.glob("Softmenu_Database_*.xlsx"), key=os.path.getctime)
        logger.info(f"Using Softmenu data from: {softmenu_file}")
        xls = pd.ExcelFile(softmenu_file)
    except (ValueError, FileNotFoundError):
        logger.error("FATAL: No 'Softmenu_Database_*.xlsx' file found. Run the Softmenu scraper first.")
        return

    # 2. Group available products by a simplified category key
    products_to_find = {}
    for sheet_name in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet_name)
        # Map sheet names to our RINOKALA_CATEGORIES keys
        category_key = next((cat for cat in RINOKALA_CATEGORIES if cat.startswith(sheet_name.split('/')[0])), None)
        if not category_key:
            continue
        
        if category_key not in products_to_find:
            products_to_find[category_key] = []
        
        available_products = df[df['Live Price (Formatted)'].notna() & ~df['Live Price (Formatted)'].isin(['N/A', ''])]
        products_to_find[category_key].extend(available_products.to_dict('records'))
    
    total_products_to_find = sum(len(prods) for prods in products_to_find.values())
    logger.info(f"Found {total_products_to_find} available products from Softmenu to search for on Rinokala.")

    # 3. Scrape concurrently
    all_category_results = {}
    start_time = time.time()
    
    with ThreadPoolExecutor(max_workers=len(products_to_find), thread_name_prefix='Rinokala') as executor:
        future_to_category = {
            executor.submit(process_rinokala_category, (cat, prods)): cat
            for cat, prods in products_to_find.items()
        }
        for future in future_to_category:
            category = future_to_category[future]
            try:
                all_category_results[category] = future.result()
            except Exception as e:
                logger.error(f"Thread for category '{category}' raised an exception: {e}")

    # 4. Final Reporting and Saving
    logger.info(f"--- All Categories Processed in {time.time() - start_time:.2f} seconds ---")
    generate_qa_report(all_category_results)
    
    final_matched_products = [match for res in all_category_results.values() for match in res.get('matched', [])]
    save_to_excel(final_matched_products, OUTPUT_FILE)
    
if __name__ == "__main__":
    main()