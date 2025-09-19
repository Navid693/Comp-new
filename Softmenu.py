import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import jdatetime
import os # <-- Added for creating folders
import re # <-- Added for cleaning filenames and parsing specs
import logging # <-- Added for better logging
from concurrent.futures import ThreadPoolExecutor, as_completed # <-- Added for parallel processing
from openpyxl.styles import Alignment, Font, PatternFill # <-- Added for Excel formatting
from openpyxl.utils.dataframe import dataframe_to_rows # <-- Added for Excel formatting

# --- Main Configuration ---
# Configuration for monitoring and alerts
MONITORING_ENABLED = True
ALERT_ON_NEW_PRODUCTS = True
BACKUP_PREVIOUS_DATA = True
PRICE_CHANGE_THRESHOLD = 10  # 10% price change threshold

SITEMAP = {
    # This dictionary maps the "Category Path" (used for folders) to the URL
    # Using "/" in paths for OS-agnostic folder creation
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
today_str_file = today.strftime("%Y-%m-%d") # For filenames (e.g., 1404-06-25)
today_str_ss = today.strftime("%Y%m%d") # For screenshots (e.g., 14040625)
OUTPUT_FILE = f"Softmenu_Database_{today_str_file}.xlsx"
SCREENSHOT_BASE_DIR = os.path.join(os.getcwd(), "SOFTMENU_SCREENSHOTS") # Saves in a folder next to the script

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
PRODUCT_CONTAINER_SELECTOR = "div.itemsMenu"   # The main container to find all products
PRODUCT_BOX_SELECTOR = "div.forclick"         # Individual product box for screenshot
PRODUCT_NAME_SELECTOR = "p.nameitem"          # Product name selector
PRODUCT_PRICE_SELECTOR = "p.priceitem"         # Product price selector
PRODUCT_SPECS_SELECTOR = "b[id='detailsitem']" # The hidden specs (from your HTML)

# --- Driver Setup Function ---
def setup_driver():
    """Configures a Headless Chrome driver instance (NO resource blocking)."""
    options = webdriver.ChromeOptions()
    options.add_argument("--headless")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
    options.add_experimental_option("useAutomationExtension", False)
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    try:
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        driver.set_page_load_timeout(10)
        driver.implicitly_wait(2)
        driver.set_script_timeout(10)
        return driver
    except Exception as e:
        logger.error(f"Failed to start driver: {e}")
        return None

# --- Formatting Function ---
def format_price(price_clean):
    """Cleans raw price text and formats it with commas, or returns 'N/A'."""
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
    """Converts the <br>-separated HTML into a clean, structured string with proper formatting."""
    if not specs_html:
        return "N/A"
    
    # Replace <br> tags (and their variations) with newline character
    text = re.sub(r'<br\s*/?>', '\n', specs_html, flags=re.IGNORECASE)
    
    # Remove any other HTML tags
    text = re.sub(r'<[^>]+>', '', text)
    
    # Clean up and format the text
    lines = []
    for line in text.split('\n'):
        line = line.strip()
        if line and line != "برای مشاهده اطلاعات کلیک کنید":
            # Clean up HTML entities
            line = line.replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')
            lines.append(line)
    
    # Join with proper formatting
    formatted_specs = '\n'.join(lines)
    return formatted_specs if formatted_specs else "N/A"

# --- NEW Function: Parse Specs into Structured Dictionary ---
def parse_specs_structured(specs_html, category_path):
    """Parses specs HTML into a structured dictionary based on product category."""
    if not specs_html:
        return {}
    
    # First get the clean text
    clean_specs = parse_specs_html(specs_html)
    if clean_specs == "N/A":
        return {}
    
    # Parse into structured format
    specs_dict = {}
    lines = clean_specs.split('\n')
    
    for line in lines:
        line = line.strip()
        if ':' in line:
            key, value = line.split(':', 1)
            key = key.strip()
            value = value.strip()
            
            # Map common spec names to standardized keys based on category
            if 'Monitors' in category_path:
                key_mapping = {
                    'Size': 'Screen Size',
                    'Aspect Ratio': 'Aspect Ratio',
                    'Curvature': 'Curved',
                    'Panel Type': 'Panel Type',
                    'Resolution': 'Resolution',
                    'Refresh Rate': 'Refresh Rate',
                    'Response time': 'Response Time',
                    'HDR': 'HDR',
                    'Stand': 'Stand',
                    'Brightness': 'Brightness',
                    'Contrast': 'Contrast Ratio',
                    'Viewing Angle': 'Viewing Angle',
                    'Color Gamut': 'Color Gamut',
                    'Connectivity': 'Connectivity',
                    'Ports': 'Ports',
                }
            elif 'Gaming Notebooks' in category_path or 'Work-Productivity Notebooks' in category_path:
                key_mapping = {
                    'RAM': 'RAM',
                    'CPU': 'CPU',
                    'GPU': 'GPU',
                    'Storage': 'Storage',
                    'Display': 'Screen Size',
                    'Processor': 'CPU',
                    'Graphics': 'GPU',
                    'Memory': 'RAM',
                    'Hard Drive': 'Storage',
                    'SSD': 'Storage',
                    'HDD': 'Storage',
                    'Battery': 'Battery',
                    'Weight': 'Weight',
                    'Dimensions': 'Dimensions',
                    'Operating System': 'Operating System',
                    'OS': 'Operating System',
                    'Resolution': 'Resolution',
                    'Screen': 'Screen Size',
                    'Size': 'Screen Size',
                }
            elif 'Storage' in category_path:
                key_mapping = {
                    'Capacity': 'Capacity',
                    'Type': 'Type',
                    'Interface': 'Interface',
                    'Speed': 'Speed',
                    'Form Factor': 'Form Factor',
                    'Size': 'Capacity',
                    'Storage': 'Capacity',
                    'SSD': 'Type',
                    'HDD': 'Type',
                    'USB': 'Interface',
                    'SATA': 'Interface',
                    'NVMe': 'Interface',
                    'PCIe': 'Interface',
                }
            else:
                # Default mapping for other categories
                key_mapping = {
                    'RAM': 'RAM',
                    'CPU': 'CPU',
                    'GPU': 'GPU',
                    'Storage': 'Storage',
                    'Display': 'Display',
                    'Processor': 'Processor',
                    'Graphics': 'Graphics',
                    'Memory': 'Memory',
                    'Hard Drive': 'Hard Drive',
                    'SSD': 'SSD',
                    'HDD': 'HDD',
                    'Battery': 'Battery',
                    'Weight': 'Weight',
                    'Dimensions': 'Dimensions',
                    'Operating System': 'Operating System',
                    'OS': 'Operating System',
                    'Connectivity': 'Connectivity',
                    'Ports': 'Ports',
                    'Wireless': 'Wireless',
                    'Bluetooth': 'Bluetooth',
                    'Wi-Fi': 'Wi-Fi',
                    'Camera': 'Camera',
                    'Audio': 'Audio',
                    'Speakers': 'Speakers',
                    'Keyboard': 'Keyboard',
                    'Touchpad': 'Touchpad',
                    'Color': 'Color',
                    'Material': 'Material',
                    'Warranty': 'Warranty'
                }
            
            # Use mapped key if available, otherwise use original key
            standardized_key = key_mapping.get(key, key)
            specs_dict[standardized_key] = value
    
    return specs_dict

# --- NEW Function: Format Excel Sheet ---
def format_excel_sheet(worksheet, df):
    """Formats Excel sheet with center alignment, auto fit, and proper styling."""
    # Define styles
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # Format header row
    for col_num, column_title in enumerate(df.columns, 1):
        cell = worksheet.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_alignment
    
    # Format data rows
    for row_num in range(2, len(df) + 2):
        for col_num in range(1, len(df.columns) + 1):
            cell = worksheet.cell(row=row_num, column=col_num)
            cell.alignment = center_alignment
    
    # Auto fit columns
    for column in worksheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
        
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        
        # Set minimum width and maximum width
        adjusted_width = min(max(max_length + 2, 10), 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width
    
    # Auto fit rows
    for row in worksheet.iter_rows():
        max_height = 0
        for cell in row:
            if cell.value:
                # Calculate height based on content length
                content_length = len(str(cell.value))
                estimated_height = max(15, (content_length // 30) * 15 + 15)
                max_height = max(max_height, estimated_height)
        
        if max_height > 0:
            worksheet.row_dimensions[row[0].row].height = min(max_height, 200)

# --- NEW Function: Clean Filename ---
def sanitize_filename(name):
    """Removes illegal characters from a string so it can be a valid filename."""
    # Replace / with _ to preserve some structure
    name = name.replace("/", "_").replace("\\", "_")
    return re.sub(r'[<>:"|?*]', "", name).strip()

# --- NEW Function: Validate Product Data ---
def validate_product_data(product_data):
    """Validates that all required product data is present and complete."""
    required_fields = ["Category Path", "Product Name", "Live Price (Raw)", "Specifications", "Screenshot Path", "Page URL"]
    
    for field in required_fields:
        if field not in product_data or not product_data[field] or product_data[field] == "N/A":
            logger.warning(f"Missing or invalid data for field: {field}")
            return False
    
    # Additional validation for specific fields
    if len(product_data["Product Name"].strip()) < 2:
        logger.warning(f"Product name too short: {product_data['Product Name']}")
        return False
    
    if product_data["Screenshot Path"] == "Screenshot Failed":
        logger.warning(f"Screenshot failed for product: {product_data['Product Name']}")
        return False
    
    return True

# --- NEW Function: Test Selectors ---
def test_selectors_on_page(driver, url):
    """Test function to verify selectors work correctly on a page."""
    try:
        driver.get(url)
        WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, PRODUCT_CONTAINER_SELECTOR))
        )
        
        containers = driver.find_elements(By.CSS_SELECTOR, PRODUCT_CONTAINER_SELECTOR)
        logger.info(f"[TEST] Found {len(containers)} containers with selector: {PRODUCT_CONTAINER_SELECTOR}")
        
        for i, container in enumerate(containers):
            try:
                box = container.find_element(By.CSS_SELECTOR, PRODUCT_BOX_SELECTOR)
                name_elem = box.find_element(By.CSS_SELECTOR, PRODUCT_NAME_SELECTOR)
                name = name_elem.text.strip()
                logger.info(f"[OK] Container {i+1}: Found product '{name}'")
            except Exception as e:
                logger.warning(f"[ERROR] Container {i+1}: Error - {e}")
        
        return len(containers)
    except Exception as e:
        logger.error(f"Test failed: {e}")
        return 0

# --- NEW Function: Generate Summary Report ---
def generate_summary_report(all_products):
    """Generates a detailed summary report of scraped products."""
    if not all_products:
        logger.warning("No products found to generate report")
        return
    
    # Count products by category
    category_counts = {}
    total_products = len(all_products)
    successful_screenshots = 0
    
    for product in all_products:
        category = product["Category Path"]
        category_counts[category] = category_counts.get(category, 0) + 1
        
        if product["Screenshot Path"] != "Screenshot Failed":
            successful_screenshots += 1
    
    # Generate report
    logger.info("="*70)
    logger.info("[REPORT] SCRAPING SUMMARY REPORT")
    logger.info("="*70)
    logger.info(f"[TOTAL] Total Products Found: {total_products}")
    logger.info(f"[SCREENSHOTS] Successful Screenshots: {successful_screenshots}")
    logger.info(f"[FAILED] Failed Screenshots: {total_products - successful_screenshots}")
    logger.info("="*70)
    logger.info("[CATEGORIES] Products by Category:")
    
    for category, count in sorted(category_counts.items()):
        logger.info(f"   • {category}: {count} products")
    
    logger.info("="*70)
    
    # Check for any missing data
    missing_data_count = 0
    for product in all_products:
        if not validate_product_data(product):
            missing_data_count += 1
    
    if missing_data_count > 0:
        logger.warning(f"[WARNING] {missing_data_count} products have incomplete data")
    else:
        logger.info("[SUCCESS] All products have complete data!")

# --- NEW Function: Parallel Page Scraper ---
def scrape_page_parallel(args):
    """Scrapes a single page in parallel - optimized for speed."""
    current_path, current_url = args
    
    # Create a new driver instance for this thread
    driver = setup_driver()
    if not driver:
        return []
    
    try:
        products = scrape_page(driver, current_path, current_url)
        return products
    finally:
        driver.quit()

# --- Main Scraper Function (Sequential) ---
def scrape_page(driver, current_path, current_url):
    """
    Scrapes one page for Name, Price, Specs, and takes clean Screenshots.
    Returns a list of product dictionaries.
    """
    products_list = []
    try:
        driver.get(current_url)
        # Wait 3s for the PRODUCT CONTAINER (div.itemsMenu) to load - ULTRA SPEED OPTIMIZED
        WebDriverWait(driver, 3).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, PRODUCT_CONTAINER_SELECTOR))
        )
        
        # Find all product containers (div.itemsMenu)
        product_containers = driver.find_elements(By.CSS_SELECTOR, PRODUCT_CONTAINER_SELECTOR)
        logger.info(f"Found {len(product_containers)} product containers. Scraping...")

        for i, container in enumerate(product_containers):
            logger.info(f"Processing container {i+1}/{len(product_containers)}")
            
            # Find the individual product box (div.forclick) inside each container
            try:
                box = container.find_element(By.CSS_SELECTOR, PRODUCT_BOX_SELECTOR)
                logger.info(f"[OK] Found product box in container {i+1}")
            except Exception as e:
                logger.warning(f"[ERROR] Could not find product box in container {i+1}: {e}")
                continue
            name = ""
            price_raw = "N/A"
            specs_clean = "N/A"
            ss_path = "N/A"
            
            try:
                # 1. Get Name (Required)
                name = box.find_element(By.CSS_SELECTOR, PRODUCT_NAME_SELECTOR).text.strip()
                if not name:
                    continue # Skip if box has no name

                # 2. Try to get Price (Optional)
                try:
                    price_raw = box.find_element(By.CSS_SELECTOR, PRODUCT_PRICE_SELECTOR).text.strip()
                except Exception as price_e:
                    price_raw = "N/A" # BUG FIX: Price is optional

                # 3. Get Specs (Optional, from hidden element) (Request 1)
                try:
                    specs_element = box.find_element(By.CSS_SELECTOR, PRODUCT_SPECS_SELECTOR)
                    specs_html = specs_element.get_attribute('innerHTML')
                    specs_clean = parse_specs_html(specs_html)
                    specs_structured = parse_specs_structured(specs_html, current_path)
                except Exception as specs_e:
                    specs_clean = "N/A" # No specs found
                    specs_structured = {}
                    
                # 4. Create Folder and Take Screenshot (Request 2)
                try:
                    # Create safe folder path (e.g., .../SCREENSHOTS/Gaming Notebooks/Katana)
                    # os.path.join handles the / or \ correctly
                    safe_path = os.path.join(SCREENSHOT_BASE_DIR, *current_path.split('/'))
                    os.makedirs(safe_path, exist_ok=True)
                    
                    # Create safe filename with new format: ProductName_Website name_date
                    safe_name = f"{sanitize_filename(name)}_Softmenu_{today_str_ss}.png"
                    ss_path = os.path.join(safe_path, safe_name)
                    
                    # Take screenshot of the ENTIRE container (div.itemsMenu) for better display
                    # This includes the image, name, price, and all details
                    container.screenshot(ss_path)
                    logger.info(f"[SCREENSHOT] Screenshot saved: {safe_name}")
                except Exception as ss_e:
                    logger.warning(f"Failed to take screenshot for {name}. Error: {ss_e}")
                    ss_path = "Screenshot Failed"
                    
                # 5. Create product data dictionary
                product_data = {
                    "Category Path": current_path, 
                    "Product Name": name,
                    "Live Price (Raw)": price_raw,
                    "Specifications": specs_clean,
                    "Screenshot Path": ss_path,
                    "Page URL": current_url
                }
                
                # 6. Add structured specs to product data
                for spec_key, spec_value in specs_structured.items():
                    product_data[spec_key] = spec_value
                
                # 6. Validate product data before adding to list
                if validate_product_data(product_data):
                    products_list.append(product_data)
                    logger.info(f"[OK] Valid product added: {name}")
                else:
                    logger.warning(f"[ERROR] Invalid product data, skipping: {name}")
                
                # Stylish Terminal Print (Back to Sequential)
                name_padded = name[:55].ljust(55)
                formatted_price = format_price(price_raw)
                print(f"      -> [FOUND] {name_padded} | PRICE: {formatted_price}")
                
            except Exception as e:
                logger.warning(f"Failed to parse one product box on page {current_path}. Error: {e}")
        
    except Exception as e:
        logger.warning(f"No products found on {current_path} (Timeout waiting for {PRODUCT_CONTAINER_SELECTOR}). Error: {e}")
        
    return products_list

# --- Main Starter Function (v13.0 - PARALLEL SPEED OPTIMIZED) ---
def start_parallel_speed_mapper():
    """Main function (v13.0). Uses parallel processing for MAXIMUM SPEED!"""
    print(f"--- Softmenu Mapper Bot [Program 1 v13.0 - PARALLEL SPEED SCRAPE] ---")
    print(f"Output file: {OUTPUT_FILE}")
    print(f"Screenshots will be saved to: {SCREENSHOT_BASE_DIR}")
    
    # Create base screenshot directory
    os.makedirs(SCREENSHOT_BASE_DIR, exist_ok=True)

    all_found_products = []
    total_tasks = len(SITEMAP)

    print(f"🚀 Starting ULTRA PARALLEL mapper. Total pages to visit: {total_tasks}")
    print("⚡ Using 8 parallel threads for MAXIMUM SPEED!")
    start_time = time.time() # Start main timer

    # Prepare arguments for parallel processing
    sitemap_items = list(SITEMAP.items())
    
    # Use ThreadPoolExecutor for ULTRA parallel processing
    with ThreadPoolExecutor(max_workers=8) as executor:
        # Submit all tasks
        future_to_path = {
            executor.submit(scrape_page_parallel, (path, url)): path 
            for path, url in sitemap_items
        }
        
        # Process completed tasks
        completed_tasks = 0
        for future in as_completed(future_to_path):
            path = future_to_path[future]
            completed_tasks += 1
            
            try:
                products_on_this_page = future.result()
                all_found_products.extend(products_on_this_page)
                print(f"✅ [{completed_tasks}/{total_tasks}] Completed: {path} - Found {len(products_on_this_page)} products")
                
            except Exception as e:
                print(f"❌ [{completed_tasks}/{total_tasks}] ERROR in {path}: {e}")

    end_time = time.time()
    total_time = end_time - start_time
    
    print("\n" + "="*70)
    print("--- SEQUENTIAL MAPPING COMPLETE ---")
    print(f"Total time taken: {total_time:.2f} seconds.") # This should be fast (~25s)
    
    # Generate detailed summary report
    generate_summary_report(all_found_products)

    # --- NEW: Multi-Sheet Excel Save Logic ---
    if all_found_products:
        print(f"\n[Logger]: Saving {len(all_found_products)} products to {OUTPUT_FILE}...")
        df = pd.DataFrame(all_found_products)
        
        # Add the formatted price column
        df['Live Price (Formatted)'] = df['Live Price (Raw)'].apply(format_price)
        
        # Create the main Excel writer
        try:
            with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
                # Group data by the "Base Category" (e.g., "Gaming Notebooks")
                # We get the base category by splitting the path: "Gaming Notebooks/Thin" -> "Gaming Notebooks"
                df['Base Category'] = df['Category Path'].apply(lambda x: x.split('/')[0])
                
                for category, group_df in df.groupby('Base Category'):
                    # Prepare final columns with structured specs
                    base_cols = ['Category Path', 'Product Name', 'Live Price (Formatted)', 'Specifications', 'Screenshot Path', 'Page URL']
                    
                    # Get all spec columns (excluding base columns)
                    spec_cols = [col for col in group_df.columns if col not in base_cols and col not in ['Base Category', 'Live Price (Raw)']]
                    
                    # Category-specific column ordering for better organization
                    if 'Monitors' in category:
                        # Monitor-specific columns ONLY
                        monitor_cols = ['Screen Size', 'Resolution', 'Refresh Rate', 'Panel Type', 'Curved', 'Response Time', 'Brightness', 'Contrast Ratio', 'Viewing Angle', 'Color Gamut', 'HDR', 'Stand', 'Connectivity', 'Ports']
                        spec_cols = [col for col in monitor_cols if col in spec_cols]
                    elif 'Gaming Notebooks' in category or 'Work-Productivity Notebooks' in category:
                        # Laptop-specific columns ONLY
                        laptop_cols = ['CPU', 'RAM', 'Storage', 'GPU', 'Screen Size', 'Resolution', 'Operating System', 'Weight', 'Battery', 'Dimensions', 'Processor', 'Graphics', 'Memory', 'Hard Drive', 'SSD', 'HDD']
                        spec_cols = [col for col in laptop_cols if col in spec_cols]
                    elif 'Storage' in category:
                        # Storage-specific columns ONLY
                        storage_cols = ['Capacity', 'Type', 'Interface', 'Speed', 'Form Factor', 'Size', 'Storage', 'SSD', 'HDD', 'USB', 'SATA', 'NVMe', 'PCIe']
                        spec_cols = [col for col in storage_cols if col in spec_cols]
                    elif 'Gaming Desktops' in category or 'Mini PC' in category:
                        # Desktop-specific columns ONLY
                        desktop_cols = ['CPU', 'RAM', 'Storage', 'GPU', 'Operating System', 'Weight', 'Dimensions', 'Processor', 'Graphics', 'Memory', 'Hard Drive', 'SSD', 'HDD', 'Power Supply', 'Motherboard', 'Case']
                        spec_cols = [col for col in desktop_cols if col in spec_cols]
                    elif 'AIO' in category:
                        # AIO-specific columns ONLY
                        aio_cols = ['CPU', 'RAM', 'Storage', 'GPU', 'Screen Size', 'Resolution', 'Operating System', 'Weight', 'Dimensions', 'Processor', 'Graphics', 'Memory', 'Hard Drive', 'SSD', 'HDD']
                        spec_cols = [col for col in aio_cols if col in spec_cols]
                    elif 'Handhelds' in category:
                        # Handheld-specific columns ONLY
                        handheld_cols = ['CPU', 'RAM', 'Storage', 'GPU', 'Screen Size', 'Resolution', 'Operating System', 'Weight', 'Battery', 'Dimensions', 'Processor', 'Graphics', 'Memory', 'Storage', 'Controller']
                        spec_cols = [col for col in handheld_cols if col in spec_cols]
                    else:
                        # Default: sort alphabetically
                        spec_cols.sort()
                    
                    # Combine base columns with spec columns
                    final_cols = base_cols + spec_cols
                    
                    # Ensure columns exist even if empty
                    sheet_df = pd.DataFrame(columns=final_cols)
                    for col in final_cols:
                        if col in group_df.columns:
                            sheet_df[col] = group_df[col]
                    
                    # Sanitize sheet name (max 31 chars, no illegal chars)
                    sheet_name = sanitize_filename(category)[:31]
                    
                    # Save this group to its own sheet
                    sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    # Format the sheet
                    worksheet = writer.sheets[sheet_name]
                    format_excel_sheet(worksheet, sheet_df)
                    
                    print(f"       -> Saved sheet: {sheet_name} with {len(spec_cols)} spec columns (formatted)")

            print(f"[Logger]: SUCCESS! Multi-sheet data saved to {OUTPUT_FILE}")
        except Exception as e:
            print(f"!!! FATAL ERROR saving Excel file: {e}")
            print("Saving as single-sheet CSV fallback: Softmenu_Database_FALLBACK.csv")
            df.to_csv("Softmenu_Database_FALLBACK.csv", index=False, encoding='utf-8-sig')

    else:
        print("[Logger]: WARNING: Mapper finished, but no products were found.")
        print("ACTION: Your selectors (div.forclick, p.nameitem, p.priceitem) are likely incorrect.")


# --- Fallback Function (Sequential) ---
def start_sequential_deep_mapper():
    """Fallback function (v12.0). Iterates sequentially if parallel fails."""
    print(f"--- Softmenu Mapper Bot [Program 1 v12.0 - Sequential Fallback] ---")
    print(f"Output file: {OUTPUT_FILE}")
    print(f"Screenshots will be saved to: {SCREENSHOT_BASE_DIR}")
    
    # Create base screenshot directory
    os.makedirs(SCREENSHOT_BASE_DIR, exist_ok=True)

    driver = setup_driver()
    if not driver:
        return

    all_found_products = []
    total_tasks = len(SITEMAP)
    task_counter = 0

    print(f"Starting sequential mapper. Total pages to visit: {total_tasks}")
    start_time = time.time() # Start main timer

    for current_path, current_url in SITEMAP.items():
        task_counter += 1
        print("\n" + "="*70)
        print(f"[Task {task_counter}/{total_tasks} | Path: '{current_path}']")
        print(f"[Visiting]: {current_url}")
        
        try:
            products_on_this_page = scrape_page(driver, current_path, current_url)
            all_found_products.extend(products_on_this_page)

        except Exception as e:
            print(f"!!! CRITICAL ERROR visiting {current_url}: {e}")
            print("    Continuing to next task...")

    driver.quit()
    end_time = time.time()
    total_time = end_time - start_time
    
    print("\n" + "="*70)
    print("--- SEQUENTIAL MAPPING COMPLETE ---")
    print(f"Total time taken: {total_time:.2f} seconds.")
    
    # Generate detailed summary report
    generate_summary_report(all_found_products)

    # --- Excel Save Logic ---
    if all_found_products:
        print(f"\n[Logger]: Saving {len(all_found_products)} products to {OUTPUT_FILE}...")
        df = pd.DataFrame(all_found_products)
        
        # Add the formatted price column
        df['Live Price (Formatted)'] = df['Live Price (Raw)'].apply(format_price)
        
        # Create the main Excel writer
        try:
            with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
                # Group data by the "Base Category"
                df['Base Category'] = df['Category Path'].apply(lambda x: x.split('/')[0])
                
                for category, group_df in df.groupby('Base Category'):
                    # Prepare final columns
                    final_cols = ['Category Path', 'Product Name', 'Live Price (Formatted)', 'Specifications', 'Screenshot Path', 'Page URL']
                    # Ensure columns exist even if empty
                    sheet_df = pd.DataFrame(columns=final_cols)
                    for col in final_cols:
                        if col in group_df.columns:
                            sheet_df[col] = group_df[col]
                    
                    # Sanitize sheet name (max 31 chars, no illegal chars)
                    sheet_name = sanitize_filename(category)[:31]
                    
                    # Save this group to its own sheet
                    sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)
                    
                    # Format the sheet
                    worksheet = writer.sheets[sheet_name]
                    format_excel_sheet(worksheet, sheet_df)
                    
                    print(f"       -> Saved sheet: {sheet_name} with {len(spec_cols)} spec columns (formatted)")

            print(f"[Logger]: SUCCESS! Multi-sheet data saved to {OUTPUT_FILE}")
        except Exception as e:
            print(f"!!! FATAL ERROR saving Excel file: {e}")
            print("Saving as single-sheet CSV fallback: Softmenu_Database_FALLBACK.csv")
            df.to_csv("Softmenu_Database_FALLBACK.csv", index=False, encoding='utf-8-sig')

    else:
        print("[Logger]: WARNING: Mapper finished, but no products were found.")
        print("ACTION: Your selectors (div.forclick, p.nameitem, p.priceitem) are likely incorrect.")

# --- Test Function ---
def test_single_page():
    """Test function to verify selectors work on a single page."""
    print("🧪 Testing selectors on a single page...")
    
    # Test on Modern notebooks page
    test_url = "https://softmenu.ir/menu/childmenu/childmenu2/6072"
    
    driver = setup_driver()
    if not driver:
        return
    
    try:
        count = test_selectors_on_page(driver, test_url)
        print(f"✅ Test completed. Found {count} products.")
    finally:
        driver.quit()

# --- NEW Test Function for Specs Parsing ---
def test_specs_parsing():
    """Test function to verify specs parsing works correctly."""
    print("Testing specs parsing...")
    
    # Sample HTML with specs (like from your example)
    sample_html = """برای مشاهده اطلاعات کلیک کنید <BR> <BR> Size: 23.8 Inch <BR> Aspect Ratio: 16:9 <BR> Curvature: Flat <BR> Panel Type: RAPID IPS <BR> Resolution: FHD (1920X1080) <BR> Refresh Rate: 180HZ <BR> Response time: 1MS <BR> HDR: N/A <BR> Stand: Fix Stand <BR>"""
    
    # Test parsing
    clean_specs = parse_specs_html(sample_html)
    structured_specs = parse_specs_structured(sample_html, "Monitors/G")
    
    print("Clean specs:")
    print(clean_specs)
    print("\nStructured specs:")
    for key, value in structured_specs.items():
        print(f"  {key}: {value}")
    
    return structured_specs

# --- Start the program ---
if __name__ == "__main__":
    import sys
    
    # Check if user wants to run test
    if len(sys.argv) > 1 and sys.argv[1] == "test":
        test_single_page()
    elif len(sys.argv) > 1 and sys.argv[1] == "test-specs":
        test_specs_parsing()
    else:
        try:
            start_parallel_speed_mapper()
        except Exception as e:
            print(f"⚠️  Parallel processing failed: {e}")
            print("🔄 Falling back to sequential processing...")
            start_sequential_deep_mapper()