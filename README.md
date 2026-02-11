# ZillionParts Category Scraper

A robust, multi-threaded scraper for zillionparts.com that extracts product details from a category and saves them into individual Word documents.

## Prerequisites

- **Python 3.7+**
- **Google Chrome** installed on your system.

## Setup

1. **Clone the repository:**
   ```bash
   git clone https://github.com/Maryam-Khaled/LeafNode_Scraping.git
   cd LeafNode_Scraping
   ```

2. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

## Usage

1. **Add Category URLs:**
   Create a file named `category_urls.txt` in the root folder. Paste the URLs of the categories you want to scrape, one per line.
   Example `category_urls.txt`:
   ```text
   https://www.zillionparts.com/all-categories/equipments/.../cnc-milling-machine-67aaaf6372.html
   ```

2. **Run the Scraper:**
   ```bash
   python scrape_machines_final.py
   ```

## Features

- **Parallel Processing:** Uses 4 browser instances simultaneously for speed.
- **Auto-Resume:** Automatically skips products already saved to `processed_urls.txt`.
- **URL Caching:** Saves the list of product URLs found in a category to avoid re-scanning pages.
- **Resilient:** Automatically restarts browsers and retries if connection issues occur.
- **Preserves Formatting:** Maintains tables and basic formatting in the output Word files.

## Output

Files are saved into category-specific subfolders within a `Batch_` directory.
