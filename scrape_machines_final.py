"""
Final Scraper Script (v4 - PARALLEL)
Features:
- PARALLEL scraping with multiple browser instances (4x faster)
- Caches URLs to avoid rescanning pages
- Scrapes individual machines to separate DOCX files
- HANDLES PAGINATION (scrapes all pages in a category)
- Preserves table formatting with merged cells (colspan/rowspan)

Usage:
    python scrape_machines_final.py
"""

import re
import time
import os
import sys
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed

# Force unbuffered output
sys.stdout.reconfigure(line_buffering=True)

# --- PARALLEL CONFIG ---
NUM_WORKERS = 4  # Fast parallel scraping
MAX_RETRIES = 3  # Retry attempts for failed operations

# Thread-safe locks
print_lock = threading.Lock()
log_lock = threading.Lock()
counter_lock = threading.Lock()
processed_lock = threading.Lock()  # Lock for processed URLs set

# Shared counters
total_saved = 0
total_skipped = 0

# Thread-safe set for URLs currently being processed or completed
processed_urls_memory = set()

import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from bs4 import BeautifulSoup, NavigableString
from docx import Document

# --- CONFIGURATION ---
OUTPUT_BASE_FOLDER = "Batch_GeneralWoodSawMachine"
MAX_PRODUCTS_PER_CATEGORY = 10000  # No practical limit

# Placeholder for URLs - User will provide these
CATEGORY_URLS = [
    "https://www.zillionparts.com/all-categories/equipments/engineering-construction-machinery-67a5b4c494/excavator-67a8e97c1d/wheeled-excavator-67c8f067f2.html"
]

# ---------------------

def clean_text(text):
    if not text:
        return ""
    return re.sub(r'\s+', ' ', text).strip()

def sanitize_filename(name):
    invalid_chars = r'<>:"/\\|?*'
    for char in invalid_chars:
        name = name.replace(char, '_')
    name = name.strip('. ')
    if len(name) > 50:
        name = name[:50]
    return name if name else "Unknown_Machine"

def get_category_name(url):
    """Extract full category tree as a single folder name (separated by underscores)"""
    try:
        # Extract path after 'all-categories/'
        # Example: equipments/manufacturing/building-material-making-machinery/board-making-machine/eps-board-making-machine
        path = url.split('/all-categories/')[-1]
        # Remove .html extension from last part
        path = re.sub(r'\.html$', '', path)
        # Split into parts
        parts = path.split('/')
        # Clean each part: remove ID suffixes like -67707ae21e
        clean_parts = []
        for part in parts:
            clean = re.sub(r'-[0-9a-f]{8,}(-[0-9a-f]+)?$', '', part)
            clean = sanitize_filename(clean)
            if clean:
                clean_parts.append(clean)
        # Join with underscore for single folder name (KEEP FULL TREE - don't truncate)
        folder_name = '_'.join(clean_parts) if clean_parts else "Unknown_Category"
        return folder_name
    except:
        return "Unknown_Category"

def get_text_align(element):
    """Extract text-align from element's style or its inner elements."""
    # Check element's own style
    style = element.get('style', '')
    if 'text-align' in style:
        if 'center' in style:
            return 'center'
        elif 'right' in style:
            return 'right'
        elif 'left' in style:
            return 'left'

    # Check align attribute (older HTML)
    align = element.get('align', '')
    if align:
        return align.lower()

    # Check inner elements (like <p> inside <td>)
    for inner in element.find_all(['p', 'div', 'span']):
        inner_style = inner.get('style', '')
        if 'text-align' in inner_style:
            if 'center' in inner_style:
                return 'center'
            elif 'right' in inner_style:
                return 'right'
            elif 'left' in inner_style:
                return 'left'

    return None  # Default (left)

def extract_table_with_spans(table_element):
    """
    Extract table data handling colspan, rowspan, and alignment.
    Returns: (grid, num_rows, num_cols) where grid[row][col] = (text, rowspan, colspan, align)
    """
    rows = table_element.find_all('tr')
    if not rows:
        return None, 0, 0

    # First pass: determine actual grid size
    max_cols = 0
    for row in rows:
        col_count = 0
        for cell in row.find_all(['td', 'th']):
            colspan = int(cell.get('colspan', 1))
            col_count += colspan
        max_cols = max(max_cols, col_count)

    num_rows = len(rows)
    num_cols = max_cols

    if num_rows == 0 or num_cols == 0:
        return None, 0, 0

    # Create grid: each cell is (text, rowspan, colspan, align)
    grid = [[None for _ in range(num_cols)] for _ in range(num_rows)]

    for row_idx, row in enumerate(rows):
        col_idx = 0
        for cell in row.find_all(['td', 'th']):
            # Skip columns already occupied by rowspan from above
            while col_idx < num_cols and grid[row_idx][col_idx] is not None:
                col_idx += 1

            if col_idx >= num_cols:
                break

            text = clean_text(cell.get_text())
            rowspan = int(cell.get('rowspan', 1))
            colspan = int(cell.get('colspan', 1))
            align = get_text_align(cell)

            # Fill the grid
            for r in range(rowspan):
                for c in range(colspan):
                    if row_idx + r < num_rows and col_idx + c < num_cols:
                        if r == 0 and c == 0:
                            grid[row_idx + r][col_idx + c] = (text, rowspan, colspan, align)
                        else:
                            grid[row_idx + r][col_idx + c] = ("", 0, 0, None)

            col_idx += colspan

    return grid, num_rows, num_cols

def add_table_to_doc(document, table_element):
    """Add a table to document, handling merged cells and alignment."""
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    grid, num_rows, num_cols = extract_table_with_spans(table_element)

    if grid is None or num_rows == 0 or num_cols == 0:
        return

    table = document.add_table(rows=num_rows, cols=num_cols)
    table.style = 'Table Grid'

    for row_idx in range(num_rows):
        for col_idx in range(num_cols):
            cell_data = grid[row_idx][col_idx]
            if cell_data is None:
                continue

            text, rowspan, colspan, align = cell_data
            cell = table.rows[row_idx].cells[col_idx]

            if rowspan > 0 and colspan > 0:
                para = cell.paragraphs[0]
                para.text = text
                if align == 'center':
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif align == 'right':
                    para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

                if rowspan > 1 or colspan > 1:
                    end_row = row_idx + rowspan - 1
                    end_col = col_idx + colspan - 1
                    if end_row < num_rows and end_col < num_cols:
                        cell.merge(table.rows[end_row].cells[end_col])

def extract_element_with_breaks(element):
    """
    Extract text from an element, preserving line breaks from <br> tags.
    Returns list of lines (including empty lines for consecutive <br> or empty content).
    """
    lines = []
    current_line = []

    for child in element.descendants:
        if child.name == 'br':
            # <br> means end of line - save current line
            line_text = clean_text(''.join(current_line))
            lines.append(line_text)  # Even empty lines are preserved
            current_line = []
        elif isinstance(child, NavigableString):
            text = str(child)
            if text.strip() or text == '\xa0':
                current_line.append(text)

    # Don't forget the last line
    if current_line:
        line_text = clean_text(''.join(current_line))
        lines.append(line_text)

    return lines

def extract_content_from_div(value_div):
    """
    Extract all content from the value div, preserving exact formatting.
    Handles: <p>, <table>, <br>, <ul>/<li>, <div>, and empty elements for spacing.
    """
    content_items = []

    # Process all relevant elements in order
    for element in value_div.find_all(['p', 'table', 'ul', 'ol', 'div', 'li'], recursive=True):
        # Skip if inside a table (table content handled separately)
        if element.name != 'table' and element.find_parent('table'):
            continue
        # Skip li if parent ul/ol will be processed
        if element.name == 'li' and element.find_parent(['ul', 'ol']):
            continue
        # Skip nested divs that are inside other block elements we're processing
        if element.name == 'div' and element.find_parent(['p', 'ul', 'ol']):
            continue

        if element.name == 'p':
            text = element.get_text()
            is_empty = not text.strip() or text.strip() == '\xa0'

            if element.find('br'):
                # Paragraph contains <br> tags - extract each line separately
                lines = extract_element_with_breaks(element)
                for line in lines:
                    content_items.append(('paragraph', line))
            elif is_empty:
                # Empty paragraph = line break/spacing
                content_items.append(('paragraph', ''))
            else:
                content_items.append(('paragraph', clean_text(text)))

        elif element.name == 'table':
            content_items.append(('table', element))

        elif element.name in ['ul', 'ol']:
            # Process list items
            for li in element.find_all('li', recursive=False):
                if li.find('br'):
                    lines = extract_element_with_breaks(li)
                    for line in lines:
                        content_items.append(('paragraph', line))
                else:
                    text = clean_text(li.get_text())
                    if text:
                        content_items.append(('paragraph', text))

        elif element.name == 'div':
            # Only process divs that have direct text content (not just nested elements)
            direct_text = ''.join(str(c) for c in element.children if isinstance(c, NavigableString)).strip()
            if direct_text and direct_text != '\xa0':
                if element.find('br'):
                    lines = extract_element_with_breaks(element)
                    for line in lines:
                        content_items.append(('paragraph', line))
                else:
                    text = element.get_text()
                    is_empty = not text.strip() or text.strip() == '\xa0'
                    if is_empty:
                        content_items.append(('paragraph', ''))
                    else:
                        content_items.append(('paragraph', clean_text(text)))

    return content_items

def scrape_product_details(driver, product_url):
    print(f"  Scraping: {product_url}")
    try:
        try:
            driver.get(product_url)
        except TimeoutException:
            driver.execute_script("window.stop();")

        try:
            WebDriverWait(driver, 3).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, ".product.attribute.description .value"))
            )
        except:
            time.sleep(0.5)

        full_soup = BeautifulSoup(driver.page_source, 'lxml')

        # Name for filename ONLY
        h1 = full_soup.select_one('h1.page-title')
        machine_name = clean_text(h1.get_text()) if h1 else "Unknown_Machine"

        # Content - strictly from .value div
        value_div = full_soup.select_one('.product.attribute.description .value')
        if not value_div:
            print("    Warning: Could not find content div (.value)")
            return None

        # Extract ALL content preserving exact formatting
        content_items = extract_content_from_div(value_div)

        return {
            "name": machine_name,
            "url": product_url,
            "content": content_items
        }

    except Exception as e:
        print(f"    Error scraping product: {e}")
        return None

def save_machine_to_docx(data, output_folder, processed_urls):
    """Save machine to docx. Returns filename if saved, None if URL already processed."""
    # Skip if this URL was already processed
    if data['url'] in processed_urls:
        return None
    
    safe_name = sanitize_filename(data['name'])
    filename = os.path.join(output_folder, f"{safe_name}.docx")
    
    # Handle name collisions (different products with same truncated name)
    base_filename = filename
    counter = 1
    while os.path.exists(filename):
        filename = base_filename.replace('.docx', f'_{counter}.docx')
        counter += 1
    
    document = Document()
    
    # NO Heading, NO Source URL per request - just the content
    
    for item_type, item_content in data['content']:
        if item_type == 'paragraph':
            document.add_paragraph(item_content)
        elif item_type == 'table':
            add_table_to_doc(document, item_content)
            document.add_paragraph()  # Spacer
        
    document.save(filename)
    # processed_urls.add(data['url']) # handled in main now
    return filename

def load_processed_log(output_folder):
    """Load processed URLs from log file."""
    log_path = os.path.join(output_folder, "processed_urls.txt")
    if not os.path.exists(log_path):
        return set()
    with open(log_path, 'r', encoding='utf-8') as f:
        return set(line.strip() for line in f if line.strip())

def append_to_processed_log(output_folder, url):
    """Append URL to log file."""
    log_path = os.path.join(output_folder, "processed_urls.txt")
    try:
        with open(log_path, 'a', encoding='utf-8') as f:
            f.write(f"{url}\n")
    except Exception as e:
        print(f"Error writing to log: {e}")

def get_pool_urls_recursive(driver, category_url):
    """
    Get ALL product URLs from a category, handling pagination.
    """
    print(f"\nScanning Category: {category_url}")
    try:
        driver.get(category_url)
    except TimeoutException:
        print("    Timeout loading category page (proceeding)")
        driver.execute_script("window.stop();")
    time.sleep(2)  # Reduced from 5
    
    all_product_urls = []
    page_num = 1
    
    while True:
        print(f"  Scanning Page {page_num}...")
        
        # Scroll to load
        try:
            driver.execute_script("if(document.body) { window.scrollTo(0, document.body.scrollHeight); }")
        except Exception as e:
            print(f"    Warning: Scroll failed ({e})")
            
        time.sleep(1)  # Reduced from 2
        
        # Extract products
        links = driver.find_elements(By.CSS_SELECTOR, 'a.product-item-link')
        for link in links:
            href = link.get_attribute('href')
            if href and href not in all_product_urls:
                all_product_urls.append(href)
                # Check limit
                if len(all_product_urls) >= MAX_PRODUCTS_PER_CATEGORY:
                    print(f"    Reached limit of {MAX_PRODUCTS_PER_CATEGORY} products.")
                    break
        
        print(f"    Found {len(links)} products on this page. Total: {len(all_product_urls)}")
        
        # Stop if we hit the limit
        if len(all_product_urls) >= MAX_PRODUCTS_PER_CATEGORY:
            break
        
        # Check for NEXT button with retry logic
        try:
            next_button = driver.find_element(By.CSS_SELECTOR, 'a.action.next')
            if next_button:
                next_url = next_button.get_attribute('href')
                print(f"    Moving to next page: {next_url}")

                # Retry page load up to 3 times
                for attempt in range(MAX_RETRIES):
                    try:
                        driver.get(next_url)
                        time.sleep(2)  # Reduced from 5
                        break
                    except Exception as nav_err:
                        print(f"    Retry {attempt+1}/{MAX_RETRIES} for page {page_num+1}: {nav_err}")
                        time.sleep(10)
                        if attempt == MAX_RETRIES - 1:
                            # Last attempt: restart browser
                            print("    Restarting browser...")
                            try:
                                driver.quit()
                            except:
                                pass
                            driver = create_worker_driver()
                            driver.get(next_url)
                            time.sleep(5)

                page_num += 1
            else:
                break
        except NoSuchElementException:
            print("    No more pages.")
            break
        except Exception as e:
            print(f"    Error checking pagination: {e}")
            print("    Retrying current page...")
            time.sleep(10)
            try:
                driver.refresh()
                time.sleep(5)
            except:
                pass
            
    # Deduplicate
    unique_urls = []
    seen = set()
    for u in all_product_urls:
         if u not in seen:
             seen.add(u)
             unique_urls.append(u)
             
    print(f"  Total unique products in category: {len(unique_urls)}")
    return unique_urls

def load_url_cache(cache_file):
    """Load cached product URLs."""
    if os.path.exists(cache_file):
        with open(cache_file, 'r', encoding='utf-8') as f:
            return [line.strip() for line in f if line.strip()]
    return None

def save_url_cache(cache_file, urls):
    """Save product URLs to cache."""
    with open(cache_file, 'w', encoding='utf-8') as f:
        for url in urls:
            f.write(url + '\n')

def create_worker_driver():
    """Create a new browser instance for a worker with retry logic."""
    options = uc.ChromeOptions()
    options.add_argument('--blink-settings=imagesEnabled=false')
    options.add_argument('--disable-gpu')
    options.add_argument('--no-sandbox')
    options.add_argument('--disable-dev-shm-usage')
    options.page_load_strategy = 'eager'

    max_attempts = 10
    for attempt in range(max_attempts):
        try:
            driver = uc.Chrome(options=options)
            driver.set_page_load_timeout(30)
            return driver
        except FileExistsError:
            wait_time = (attempt + 1) * 3 + random.uniform(0, 2)
            with print_lock:
                print(f"  [System] Driver creation race condition (FileExistsError), retrying in {wait_time:.1f}s...")
            time.sleep(wait_time)
        except Exception as e:
            wait_time = (attempt + 1) * 5
            with print_lock:
                print(f"  [System] Error creating driver: {e}, retrying in {wait_time}s...")
            time.sleep(wait_time)

    return None

def is_browser_alive(driver):
    """Check if browser connection is still alive."""
    try:
        _ = driver.current_url
        return True
    except:
        return False

def worker_batch_scrape(worker_id, url_queue, cat_folder, processed_set):
    """Worker that processes URLs from queue with auto-restart on failure."""
    global total_saved, total_skipped, processed_urls_memory

    driver = None

    def restart_browser():
        nonlocal driver
        with print_lock:
            print(f"  [W{worker_id}] Restarting browser...")
        if driver:
            try:
                driver.quit()
            except:
                pass
        time.sleep(3)
        driver = create_worker_driver()
        time.sleep(2)  # Give browser time to stabilize
        return driver

    try:
        # Stagger start to reduce race conditions
        time.sleep(worker_id * 5)
        
        driver = create_worker_driver()
        if not driver:
            with print_lock:
                print(f"  [W{worker_id}] Critical failure: Could not create driver.")
            return

        time.sleep(2)  # Initial stabilization

        while True:
            try:
                prod_url = url_queue.get_nowait()
            except:
                break  # Queue empty

            # Check if URL already processed (in memory or from disk)
            with processed_lock:
                if prod_url in processed_urls_memory or prod_url in processed_set:
                    with counter_lock:
                        total_skipped += 1
                    continue
                # Mark as being processed to prevent other workers from taking it
                processed_urls_memory.add(prod_url)

            # Check browser health before attempting scrape
            if not is_browser_alive(driver):
                driver = restart_browser()

            success = False
            for attempt in range(MAX_RETRIES):
                try:
                    # Check browser health on each retry
                    if not is_browser_alive(driver):
                        driver = restart_browser()

                    data = scrape_product_details(driver, prod_url)

                    if data:
                        safe_name = sanitize_filename(data['name'])
                        filename = os.path.join(cat_folder, f"{safe_name}.docx")

                        # Keep lock while saving to prevent race condition
                        with counter_lock:
                            # Add counter suffix if file already exists (don't skip - different URL = different product)
                            base_filename = filename
                            counter = 1
                            while os.path.exists(filename):
                                filename = base_filename.replace('.docx', f'_{counter}.docx')
                                counter += 1

                            # Save inside the lock to prevent race condition
                            document = Document()
                            for item_type, item_content in data['content']:
                                if item_type == 'paragraph':
                                    document.add_paragraph(item_content)
                                elif item_type == 'table':
                                    add_table_to_doc(document, item_content)
                                    document.add_paragraph()
                            document.save(filename)

                            total_saved += 1
                            current = total_saved

                        with log_lock:
                            append_to_processed_log(OUTPUT_BASE_FOLDER, prod_url)

                        with print_lock:
                            print(f"  [W{worker_id}] #{current}: {os.path.basename(filename)}")

                    success = True
                    break

                except Exception as e:
                    error_str = str(e).lower()
                    is_connection_error = 'connection' in error_str or 'refused' in error_str or 'aborted' in error_str
                    
                    if is_connection_error:
                        with print_lock:
                            print(f"  [W{worker_id}] Browser disconnected, restarting...")
                        driver = restart_browser()
                    
                    if attempt < MAX_RETRIES - 1:
                        with print_lock:
                            print(f"  [W{worker_id}] Retry {attempt+1} for {prod_url[-30:]}")
                        time.sleep(3)
                    else:
                        with print_lock:
                            print(f"  [W{worker_id}] Failed after {MAX_RETRIES} attempts: {prod_url[-40:]}")

    finally:
        if driver:
            try:
                driver.quit()
            except:
                pass

def main():
    global total_saved
    import queue
    import random

    # Load category URLs
    urls_to_process = CATEGORY_URLS
    if os.path.exists("category_urls.txt"):
        with open("category_urls.txt", 'r') as f:
            urls_to_process = [l.strip() for l in f if l.strip()]

    if not urls_to_process:
        print("No URLs found.")
        return

    os.makedirs(OUTPUT_BASE_FOLDER, exist_ok=True)
    print(f"Output: {OUTPUT_BASE_FOLDER}")
    print(f"Workers: {NUM_WORKERS} parallel browsers (persistent)")

    processed_urls = load_processed_log(OUTPUT_BASE_FOLDER)
    print(f"Already processed: {len(processed_urls)} URLs")

    for cat_url in urls_to_process:
        category_start_time = time.time()
        cat_name = get_category_name(cat_url)
        cat_folder = os.path.join(OUTPUT_BASE_FOLDER, cat_name)
        os.makedirs(cat_folder, exist_ok=True)

        cache_file = os.path.join(OUTPUT_BASE_FOLDER, f"{cat_name}_urls.txt")
        product_urls = load_url_cache(cache_file)

        if product_urls:
            print(f"\nLoaded {len(product_urls)} URLs from cache")
        else:
            print(f"\nScanning category pages...")
            driver = create_worker_driver()
            try:
                product_urls = get_pool_urls_recursive(driver, cat_url)
                save_url_cache(cache_file, product_urls)
                print(f"Cached {len(product_urls)} URLs")
            finally:
                driver.quit()

        urls_to_scrape = [u for u in product_urls if u not in processed_urls]
        print(f"Remaining: {len(urls_to_scrape)} products")

        if not urls_to_scrape:
            print("All done!")
            continue

        # Create queue
        url_queue = queue.Queue()
        for url in urls_to_scrape:
            url_queue.put(url)

        print(f"\nStarting {NUM_WORKERS} persistent workers...")

        threads = []
        for i in range(NUM_WORKERS):
            t = threading.Thread(target=worker_batch_scrape, args=(i, url_queue, cat_folder, processed_urls))
            t.start()
            threads.append(t)
            time.sleep(8)  # Longer stagger to avoid chromedriver conflicts

        for t in threads:
            t.join()

        # Calculate and display timing
        category_end_time = time.time()
        elapsed_seconds = category_end_time - category_start_time
        hours = int(elapsed_seconds // 3600)
        minutes = int((elapsed_seconds % 3600) // 60)
        seconds = int(elapsed_seconds % 60)
        print(f"\n--- Category '{cat_name}' completed ---")
        print(f"Time taken: {hours}h {minutes}m {seconds}s")
        print(f"Products scraped: {total_saved}")

    print(f"\n\nDone! Total saved: {total_saved}")

if __name__ == "__main__":
    main()
