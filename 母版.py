import requests
from bs4 import BeautifulSoup
import os
from urllib.parse import urljoin, urlparse
import time

# --- CONFIGURATION ---
LOGIN_URL = None  # No login required for this website (based on previous example)

# Base URL for paginated index content
PAGINATED_INDEX_BASE_URL = 'https://ybj.beijing.gov.cn/zczxs/2020_hcgga/index'
START_INDEX_PAGE = 0  # index.html is 0, index_1.html is 1, etc.
MAX_INDEX_PAGES_TO_CHECK = 5 # Set a reasonable limit for how many index pages to scan
                             # You might need to adjust this or dynamically find the last page.

ATTACHMENT_DIRECTORY = 'beijing_attachments_nested'
FILE_EXTENSIONS_TO_DOWNLOAD = ('.pdf', '.doc', '.docx', '.xls', '.xlsx', '.zip', '.rar', '.txt', '.csv', '.jpg', '.png', '.gif') # Extended list

# --- END CONFIGURATION ---


def download_attachment(session, file_url, save_path):
    """Downloads a single attachment using the authenticated session."""
    print(f"    -> Downloading attachment: {file_url} to {save_path}")
    try:
        with session.get(file_url, stream=True, timeout=10) as r: # Added timeout
            r.raise_for_status() # Raise an exception for HTTP errors (4xx or 5xx)
            with open(save_path, 'wb') as f:
                for chunk in r.iter_content(chunk_size=8192):
                    f.write(chunk)
            print(f"    -> Successfully downloaded: {os.path.basename(save_path)}")
            return True
    except requests.exceptions.RequestException as e:
        print(f"    -> Error downloading {file_url}: {e}")
        return False
    except IOError as e:
        print(f"    -> Error saving file {save_path}: {e}")
        return False


def get_child_page_urls(session, index_page_url):
    """Fetches an index page and extracts URLs of child HTML pages."""
    child_urls = set() # Use a set to avoid duplicate URLs
    print(f"  Fetching index page: {index_page_url}")
    try:
        response = session.get(index_page_url, timeout=10) # Added timeout
        response.raise_for_status()
        soup = BeautifulSoup(response.text, 'html.parser')

        # Find links that point to internal HTML pages.
        # You'll likely need to refine this selector based on the actual HTML structure.
        # Common patterns:
        # 1. Links within a specific content div/table:
        #    e.g., for link in soup.select('div.list_content a[href$=".html"]'):
        # 2. Links that don't start with http/https and end with .html
        # 3. Links that are clearly part of a list of articles/items.

        print(f"  Parsing index page: {index_page_url}")
        # For the given Beijing example, links appear to be in `<li><a>` within a `ul.text_list`
        for link in soup.select('ul.text_list li a'):
            href = link.get('href')
            if href and href.lower().endswith('.html') and not href.startswith(('http://', 'https://')):
                # It's a relative link to an HTML page
                full_child_url = urljoin(index_page_url, href)
                child_urls.add(full_child_url)
                print(f"    Found child HTML link: {full_child_url}") # Uncomment for debugging
    except requests.exceptions.RequestException as e:
        print(f"  Error accessing index page {index_page_url}: {e}")
    except Exception as e:
        print(f"  An error occurred while parsing {index_page_url}: {e}")
    
    return list(child_urls) # Convert to list for iteration


def main():
    if not os.path.exists(ATTACHMENT_DIRECTORY):
        os.makedirs(ATTACHMENT_DIRECTORY)
        print(f"Created directory: {ATTACHMENT_DIRECTORY}")

    all_child_page_urls = set() # To store all unique child page URLs from all index pages

    with requests.Session() as s:
        # Optional: Add user-agent headers to mimic a browser
        s.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7',
            'Accept-Language': 'en-US,en;q=0.9',
        })

        # --- Tier 1: Collect all child HTML page URLs ---
        print("\n--- Phase 1: Collecting Child HTML Page URLs ---")
        for current_page_num in range(START_INDEX_PAGE, MAX_INDEX_PAGES_TO_CHECK + 1):
            if current_page_num == 0:
                index_page_url = f"{PAGINATED_INDEX_BASE_URL}.html"
            else:
                index_page_url = f"{PAGINATED_INDEX_BASE_URL}_{current_page_num}.html"

            # Check if this index page actually exists (for dynamically determining last page)
            try:
                head_response = s.head(index_page_url, timeout=5) # Use HEAD request to check existence
                if head_response.status_code == 404:
                    print(f"  Index page {index_page_url} returned 404. Assuming end of index pagination.")
                    break # Stop if an index page is not found
                head_response.raise_for_status() # Raise for other errors
            except requests.exceptions.RequestException as e:
                print(f"  Warning: Could not access index page {index_page_url} (or it doesn't exist): {e}")
                continue # Skip to next index page if this one has issues

            # Get child URLs from this index page
            urls_from_this_index = get_child_page_urls(s, index_page_url)
            all_child_page_urls.update(urls_from_this_index)
            
            time.sleep(1) # Be polite between index pages

        print(f"\n--- Phase 1 Complete: Found {len(all_child_page_urls)} unique child HTML pages. ---")

        # --- Tier 2: Visit each child HTML page and download attachments ---
        print("\n--- Phase 2: Visiting Child Pages and Downloading Attachments ---")
        downloaded_count = 0
        total_child_pages = len(all_child_page_urls)
        
        # Sort for consistent processing order (optional)
        sorted_child_urls = sorted(list(all_child_page_urls)) 

        for i, child_page_url in enumerate(sorted_child_urls):
            print(f"\nProcessing child page {i+1}/{total_child_pages}: {child_page_url}")
            try:
                child_response = s.get(child_page_url, timeout=15) # Added timeout
                child_response.raise_for_status()
                child_soup = BeautifulSoup(child_response.text, 'html.parser')

                # Find attachment links on the child page.
                # This selector needs to be very specific to the actual attachment links.
                # Common patterns:
                # 1. Links within a specific download section:
                #    e.g., for attachment_link in child_soup.select('div.download-section a[href]'):
                # 2. Links that have certain text or file extensions in the href:
                #    e.g., for attachment_link in child_soup.find_all('a', href=lambda h: h and any(h.lower().endswith(ext) for ext in FILE_EXTENSIONS_TO_DOWNLOAD)):

                # For the Beijing example, attachments seem to be directly linked or in elements like `p` containing `<a>` with file extensions
                # Let's try a broad 'a' tag search and rely on the extension filter.
                for attachment_link in child_soup.find_all('a', href=True):
                    href = attachment_link['href']
                    full_attachment_url = urljoin(child_page_url, href)

                    parsed_url = urlparse(full_attachment_url)
                    file_name = os.path.basename(parsed_url.path)

                    # Filter by extension
                    if any(file_name.lower().endswith(ext) for ext in FILE_EXTENSIONS_TO_DOWNLOAD):
                        save_path = os.path.join(ATTACHMENT_DIRECTORY, file_name)

                        # Prevent re-downloading if already exists
                        if os.path.exists(save_path):
                            print(f"    -> Skipping (already exists): {file_name}")
                            continue

                        if download_attachment(s, full_attachment_url, save_path):
                            downloaded_count += 1
            except requests.exceptions.RequestException as e:
                print(f"  Error accessing child page {child_page_url}: {e}")
            except Exception as e:
                print(f"  An unexpected error occurred while processing child page {child_page_url}: {e}")

            time.sleep(1) # Be polite between child pages

        print(f"\n--- Phase 2 Complete: Total {downloaded_count} attachments downloaded. ---")

if __name__ == "__main__":
    main()