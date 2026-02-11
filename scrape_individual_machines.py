import re
import time
import os
import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Pt

# List of categories to scrape (Board Making Machine categories)
CATEGORY_URLS = [
    "https://www.zillionparts.com/all-categories/equipments/manufacturing/building-material-making-machinery-67707ae21e/board-making-machine-67ffa0c908/eps-board-making-machine-6800032a7f.html",
    "https://www.zillionparts.com/all-categories/equipments/manufacturing/building-material-making-machinery-67707ae21e/board-making-machine-67ffa0c908/general-board-making-machine-67ffa0c908-68b330a6c1411.html",
    "https://www.zillionparts.com/all-categories/equipments/manufacturing/building-material-making-machinery-67707ae21e/board-making-machine-67ffa0c908/mdf-board-making-machine-6845fc0902.html",
    "https://www.zillionparts.com/all-categories/equipments/manufacturing/building-material-making-machinery-67707ae21e/board-making-machine-67ffa0c908/mgo-board-making-machine-680002e5bb.html",
    "https://www.zillionparts.com/all-categories/equipments/manufacturing/building-material-making-machinery-67707ae21e/board-making-machine-67ffa0c908/osb-board-making-machine-6845fc9ed9.html",
    "https://www.zillionparts.com/all-categories/equipments/manufacturing/building-material-making-machinery-67707ae21e/board-making-machine-67ffa0c908/paper-board-making-machine-6800064793.html",
    "https://www.zillionparts.com/all-categories/equipments/manufacturing/building-material-making-machinery-67707ae21e/board-making-machine-67ffa0c908/particle-board-making-machine-6800060180.html",
    "https://www.zillionparts.com/all-categories/equipments/manufacturing/building-material-making-machinery-67707ae21e/board-making-machine-67ffa0c908/pvc-foam-board-making-machine-68460de58f.html",
    "https://www.zillionparts.com/all-categories/equipments/manufacturing/building-material-making-machinery-67707ae21e/board-making-machine-67ffa0c908/wpc-board-board-making-machine-680002b2a2.html"
]

# Output folder for individual machine docx files
OUTPUT_FOLDER = "BoardMakingMachines_v2"

def clean_text(text):
    if not text:
        return ""
    return re.sub(r'\s+', ' ', text).strip()

def sanitize_filename(name):
    """Remove invalid characters for Windows filenames"""
    invalid_chars = r'<>:"/\\|?*'
    for char in invalid_chars:
        name = name.replace(char, '_')
    name = name.strip('. ')
    if len(name) > 200:
        name = name[:200]
    return name if name else "Unknown_Machine"

def scrape_product_details(driver, product_url):
    """Scrape product details preserving order, only from target div"""
    print(f"Scraping product: {product_url}")
    try:
        driver.get(product_url)
        try:
            WebDriverWait(driver, 15).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, ".product.info.detailed"))
            )
        except:
            time.sleep(5)

        # Get machine name from page title first
        full_soup = BeautifulSoup(driver.page_source, 'html.parser')
        h1 = full_soup.select_one('h1.page-title')
        machine_name = clean_text(h1.get_text()) if h1 else driver.title

        # Get the target div content only
        detailed_div = full_soup.select_one('.product.info.detailed')
        if not detailed_div:
            return None

        # Extract content IN ORDER as it appears on the page
        # Store as a list of (type, content) tuples
        content_items = []
        
        # Find the description value div
        value_div = detailed_div.select_one('.product.attribute.description .value')
        if not value_div:
            value_div = detailed_div
        
        # Process children in order
        for element in value_div.children:
            if hasattr(element, 'name'):
                if element.name == 'p':
                    text = clean_text(element.get_text())
                    if text and text != '\xa0':  # Skip empty paragraphs
                        content_items.append(('paragraph', text))
                elif element.name == 'table':
                    # Extract table data preserving structure
                    table_data = []
                    rows = element.find_all('tr')
                    max_cols = 0
                    for row in rows:
                        cols = row.find_all(['td', 'th'])
                        cols_text = [clean_text(col.get_text()) for col in cols]
                        if cols_text and any(c for c in cols_text):  # Skip empty rows
                            table_data.append(cols_text)
                            max_cols = max(max_cols, len(cols_text))
                    if table_data:
                        content_items.append(('table', (table_data, max_cols)))
                elif element.name == 'div':
                    # Check for nested content in divs
                    for child in element.find_all(['p', 'table'], recursive=True):
                        if child.name == 'p':
                            text = clean_text(child.get_text())
                            if text and text != '\xa0':
                                content_items.append(('paragraph', text))
                        elif child.name == 'table':
                            table_data = []
                            rows = child.find_all('tr')
                            max_cols = 0
                            for row in rows:
                                cols = row.find_all(['td', 'th'])
                                cols_text = [clean_text(col.get_text()) for col in cols]
                                if cols_text and any(c for c in cols_text):
                                    table_data.append(cols_text)
                                    max_cols = max(max_cols, len(cols_text))
                            if table_data:
                                content_items.append(('table', (table_data, max_cols)))

        return {
            "name": machine_name,
            "url": product_url,
            "content": content_items
        }

    except Exception as e:
        print(f"Error scraping product {product_url}: {e}")
        return None

def save_machine_to_docx(data, output_folder):
    """Save a single machine's data to its own docx file - clean, in order"""
    document = Document()
    
    # Add machine name as title
    document.add_heading(data['name'], 0)
    
    # Add source URL
    document.add_paragraph(f"Source: {data['url']}")
    
    # Add content IN ORDER as scraped
    for item_type, item_content in data['content']:
        if item_type == 'paragraph':
            document.add_paragraph(item_content)
        elif item_type == 'table':
            table_data, max_cols = item_content
            if max_cols == 0:
                continue
            
            # Create table with correct number of columns
            table = document.add_table(rows=0, cols=max_cols)
            table.style = 'Table Grid'
            
            for row_data in table_data:
                row_cells = table.add_row().cells
                for i, cell_text in enumerate(row_data):
                    if i < max_cols:
                        row_cells[i].text = cell_text
            
            document.add_paragraph()  # Small spacer after table
    
    # Generate safe filename
    safe_name = sanitize_filename(data['name'])
    filename = os.path.join(output_folder, f"{safe_name}.docx")
    
    # Handle duplicate names
    base_filename = filename
    counter = 1
    while os.path.exists(filename):
        filename = base_filename.replace('.docx', f'_{counter}.docx')
        counter += 1
    
    document.save(filename)
    print(f"  Saved: {filename}")
    return filename

def main():
    if not os.path.exists(OUTPUT_FOLDER):
        os.makedirs(OUTPUT_FOLDER)
        print(f"Created output folder: {OUTPUT_FOLDER}")
    
    processed_urls = set()
    processed_file = os.path.join(OUTPUT_FOLDER, "_processed_urls.txt")
    
    if os.path.exists(processed_file):
        with open(processed_file, 'r', encoding='utf-8') as f:
            processed_urls = set(line.strip() for line in f if line.strip())
        print(f"Resuming with {len(processed_urls)} already scraped products.")

    options = uc.ChromeOptions()
    driver = uc.Chrome(options=options)

    total_saved = 0
    
    try:
        for cat_url in CATEGORY_URLS:
            print(f"\nProcessing Category: {cat_url}")
            try:
                driver.get(cat_url)
                
                time.sleep(5)
                if "Just a moment" in driver.title:
                    print("  Waiting for Cloudflare...")
                    time.sleep(10)

                driver.execute_script("window.scrollTo(0, document.body.scrollHeight)")
                time.sleep(3)
                
                links = driver.find_elements(By.CSS_SELECTOR, 'a.product-item-link')
                product_urls = []
                for link in links:
                    href = link.get_attribute('href')
                    if href:
                        product_urls.append(href)
                
                # Deduplicate but preserve first occurrence order
                seen = set()
                unique_urls = []
                for url in product_urls:
                    if url not in seen:
                        seen.add(url)
                        unique_urls.append(url)
                product_urls = unique_urls
                
                print(f"Found {len(product_urls)} products.")

                for prod_url in product_urls:
                    if prod_url in processed_urls:
                        print(f"Skipping already processed: {prod_url}")
                        continue
                    
                    data = scrape_product_details(driver, prod_url)
                    if data:
                        save_machine_to_docx(data, OUTPUT_FOLDER)
                        total_saved += 1
                        
                        processed_urls.add(prod_url)
                        with open(processed_file, 'a', encoding='utf-8') as f:
                            f.write(prod_url + '\n')
                    
                    time.sleep(1)

            except Exception as e:
                print(f"Error extracting category {cat_url}: {e}")

    finally:
        driver.quit()

    print(f"\n=== COMPLETE ===")
    print(f"Total machines saved: {total_saved}")
    print(f"Output folder: {OUTPUT_FOLDER}")

if __name__ == "__main__":
    main()
