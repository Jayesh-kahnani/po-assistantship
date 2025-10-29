import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin, urlparse
import os
import json
import time
import re

# --- CONFIG ---
BASE_URL = "https://sites.google.com/apu.edu.in/regoffice/"
OUTPUT_FILE = "ro_scrap.txt"
FOLDER = "gdrive_links"
MAX_DEPTH = 3
DELAY = 0.3
os.makedirs(FOLDER, exist_ok=True)

# --- Load cookies from Chrome ---
with open("cookies.json", "r") as f:
    raw_cookies = json.load(f)
cookies = {c['name']: c['value'] for c in raw_cookies}

visited = set()
gdrive_links = set()
other_files = set()

# --- Google file types mapping for export ---
GOOGLE_EXPORTS = {
    'document': 'pdf',
    'spreadsheets': 'xlsx',
    'presentation': 'pptx',
}

def get_export_link(href):
    """Convert Google links to export/download links if possible"""
    if "docs.google.com/document/d/" in href:
        file_id = href.split("/d/")[1].split("/")[0]
        return f"https://docs.google.com/document/d/{file_id}/export?format=pdf"
    elif "docs.google.com/spreadsheets/d/" in href:
        file_id = href.split("/d/")[1].split("/")[0]
        return f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx"
    elif "docs.google.com/presentation/d/" in href:
        file_id = href.split("/d/")[1].split("/")[0]
        return f"https://docs.google.com/presentation/d/{file_id}/export/pptx"
    elif "drive.google.com/file/d/" in href:
        file_id = href.split("/d/")[1].split("/")[0]
        return f"https://drive.google.com/uc?export=download&id={file_id}"
    else:
        return href

# --- List of normal file extensions to detect ---
NORMAL_EXTENSIONS = r'\.(pdf|docx?|xlsx?|pptx?|zip|rar|txt|csv|py|ipynb)$'

def crawl(url, depth=0):
    if url in visited or depth > MAX_DEPTH:
        return
    visited.add(url)
    print(f"Crawling (depth {depth}): {url}")

    try:
        r = requests.get(url, cookies=cookies, timeout=10)
        r.raise_for_status()
        soup = BeautifulSoup(r.text, "html.parser")
    except Exception as e:
        print(f"❌ Failed to fetch {url}: {e}")
        return

    # --- Extract Google and normal file links ---
    new_gdrive = 0
    new_other = 0
    for a in soup.find_all("a", href=True):
        href = a["href"]

        # Skip empty or JS links
        if href.startswith("javascript:") or href.startswith("#"):
            continue

        # Google Docs / Sheets / Slides / Drive files
        if "docs.google.com" in href or "drive.google.com/file/d/" in href:
            link = get_export_link(href)
            if link not in gdrive_links:
                gdrive_links.add(link)
                new_gdrive += 1
        # Normal files
        elif re.search(NORMAL_EXTENSIONS, href, re.IGNORECASE):
            full_url = urljoin(url, href)
            if full_url not in other_files:
                other_files.add(full_url)
                new_other += 1

    print(f"➡ Found {new_gdrive} new Google files and {new_other} normal files on this page.\n")

    # --- Find internal links to crawl ---
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if href.startswith("javascript:") or href.startswith("#"):
            continue
        full_url = urljoin(url, href)
        if urlparse(BASE_URL).netloc in urlparse(full_url).netloc:
            crawl(full_url, depth + 1)
            time.sleep(DELAY)

# --- Start crawling ---
crawl(BASE_URL)

# --- Save all links ---
with open(os.path.join(FOLDER, OUTPUT_FILE), "w") as f:
    f.write("=== Google Files ===\n")
    for link in sorted(gdrive_links):
        f.write(link + "\n")
    f.write("\n=== Normal Files ===\n")
    for link in sorted(other_files):
        f.write(link + "\n")

print(f"\n✅ Total {len(gdrive_links)} Google files and {len(other_files)} normal files found. Saved in {FOLDER}/{OUTPUT_FILE}")
