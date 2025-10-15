import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin, parse_qs, urlparse, quote
import os
import re
import time
from urllib.parse import unquote
import json

# 基础配置
# BASE_URL is no longer strictly needed for direct detail page access,
# but keeping it for urljoin consistency if relative paths are found.
BASE_URL = "https://ylbz.tj.gov.cn/xxgk/zcfg/ybjwj/"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
    "Referer": "https://ylbz.tj.gov.cn/",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1"
}

DOWNLOAD_DIR = "downloads_updated"
os.makedirs(DOWNLOAD_DIR, exist_ok=True)

# 扩展关键词 (still relevant for filtering attachments on the detail page)
KEYWORDS = ["中选结果", "带量采购", "产品目录", "耗材", "采购", "清单", "结果", "通知", "文件", "附件"]
# TOTAL_PAGES is no longer relevant as we are targeting a single URL
# TOTAL_PAGES = 2

def clean_filename(filename):
    """清理文件名中的非法字符"""
    return re.sub(r'[\\/:*?"<>|]', '', filename)

def extract_attachment_from_onclick(onclick_str):
    """从onclick JavaScript中提取附件文件名"""
    try:
        # 匹配 openAttachment('filename') 模式
        match = re.search(r"openAttachment\(['\"]([^'\"]+)['\"]\)", onclick_str)
        if match:
            return match.group(1)

        # 匹配其他可能的模式
        match = re.search(r"download\(['\"]([^'\"]+)['\"]\)", onclick_str)
        if match:
            return match.group(1)

        # 匹配 downloadFile('filename') 模式
        match = re.search(r"downloadFile\(['\"]([^'\"]+)['\"]\)", onclick_str)
        if match:
            return match.group(1)

    except Exception as e:
        print(f"    [警告] 解析onclick失败: {e}")
    return None

def construct_download_url(base_url, filename):
    """构造下载URL的多种尝试"""
    possible_urls = []

    # 方法1: 直接使用 downfile.jsp?filename=xxx
    encoded_filename = quote(filename.encode('utf-8'))
    possible_urls.append(f"{base_url.rsplit('/', 1)[0]}/downfile.jsp?filename={encoded_filename}")

    # Method 2: Use the website's root download interface
    parsed_base = urlparse(base_url)
    root_url = f"{parsed_base.scheme}://{parsed_base.netloc}"
    possible_urls.append(f"{root_url}/downfile.jsp?filename={encoded_filename}")

    # Method 3: Use a relative path from a common base
    # This might need adjustment if the base_url isn't consistent for all downloads
    common_path_base = "https://ylbz.tj.gov.cn/xxgk/zcfg/ybjwj/"
    possible_urls.append(f"{common_path_base}downfile.jsp?filename={encoded_filename}")

    # Method 4: Try other common download paths
    possible_urls.append(f"https://ylbz.tj.gov.cn/common/downfile.jsp?filename={encoded_filename}")


    return possible_urls

def is_excel_file(filename, text):
    """判断是否为Excel文件"""
    excel_extensions = ['.xls', '.xlsx', '.xlsm', '.xlsb']

    # 检查文件名
    for ext in excel_extensions:
        if filename and ext.lower() in filename.lower():
            return True, ext

    # 检查链接文本
    for ext in excel_extensions:
        if ext.lower() in text.lower():
            return True, ext

    # 检查常见的Excel相关关键词
    excel_keywords = ['excel', '表格', '工作簿', 'spreadsheet']
    for keyword in excel_keywords:
        if keyword.lower() in text.lower():
            return True, '.xlsx'  # 默认扩展名

    return False, None

def find_all_attachment_links(soup, base_url):
    """查找页面中所有可能的附件链接"""
    attachment_links = []

    # 方法1: 查找qt-attachments结构（针对这个网站的特殊结构）
    qt_attachments = soup.select("div.qt-attachments-list a")
    for link in qt_attachments:
        onclick = link.get('onclick', '')
        text = link.get_text(strip=True)

        if onclick:
            filename = extract_attachment_from_onclick(onclick)
            if filename:
                # 构造可能的下载URL列表
                possible_urls = construct_download_url(base_url, filename)
                for url in possible_urls:
                    attachment_links.append((text, url, filename, "方法-qt-attachments"))

    # 方法2: 查找所有带onclick的链接
    onclick_links = soup.find_all('a', onclick=True)
    for link in onclick_links:
        onclick = link.get('onclick', '')
        text = link.get_text(strip=True)

        # 跳过已经处理过的qt-attachments链接
        if 'qt-attachments-list' in str(link.parent):
            continue

        if any(keyword in onclick.lower() for keyword in ['openattachment', 'download', 'file']):
            filename = extract_attachment_from_onclick(onclick)
            if filename:
                possible_urls = construct_download_url(base_url, filename)
                for url in possible_urls:
                    attachment_links.append((text, url, filename, "方法-onclick"))

    # 方法3: 传统的href链接查找（保留原有逻辑）
    selectors = [
        "div.attachment-list a",
        "div.attachment a",
        "div.attachments a",
        "div.fujian a",
        "div.annex a",
        "ul.attachment-list a",
        "div.download a",
        "div.file-list a",
        ".attachment a",
        ".fujian a",
    ]

    for selector in selectors:
        links = soup.select(selector)
        for link in links:
            href = link.get('href', '').strip()
            text = link.get_text(strip=True)
            if href and href != 'javascript:void(0);':
                full_url = urljoin(base_url, href)
                attachment_links.append((text, full_url, None, f"方法-{selector}"))

    # 方法4: 查找包含下载关键词的普通链接
    download_keywords = ['下载', 'download', 'downfile', 'attach', '附件', 'file']
    all_links = soup.find_all('a', href=True)

    for link in all_links:
        href = link.get('href', '').strip()
        text = link.get_text(strip=True)

        if href == 'javascript:void(0);':
            continue

        href_lower = href.lower()
        text_lower = text.lower()

        if any(keyword in href_lower or keyword in text_lower for keyword in download_keywords):
            full_url = urljoin(base_url, href)
            attachment_links.append((text, full_url, None, "方法-关键词匹配"))

    # 去重
    seen = set()
    unique_links = []
    for text, url, filename, method in attachment_links:
        key = (url, filename) if filename else url
        if key not in seen:
            seen.add(key)
            unique_links.append((text, url, filename, method))

    return unique_links

def try_download_file(url_list, filename, max_retries=2):
    """尝试从多个URL下载文件"""
    for i, url in enumerate(url_list):
        print(f"    >>> 尝试URL {i+1}/{len(url_list)}: {url}")

        for attempt in range(max_retries):
            try:
                response = requests.get(url, headers=HEADERS, timeout=20, allow_redirects=True)

                # 检查状态码
                if response.status_code != 200:
                    print(f"    X HTTP {response.status_code}")
                    break

                # 检查响应头
                content_type = response.headers.get('content-type', '').lower()
                content_length = response.headers.get('content-length', '0')

                print(f"    >>> 响应类型: {content_type}, 大小: {content_length} bytes")

                # 如果返回HTML，可能是错误页面
                if 'text/html' in content_type:
                    # 检查内容是否包含错误信息
                    if len(response.content) < 10000 and ('错误' in response.text or 'error' in response.text.lower()):
                        print(f"    X 返回错误页面")
                        break
                    # If HTML is large, it might be a normal download page, continue trying.
                    # This could also be a misidentified file type or a very small file.
                    # If the content is too small to be a legitimate file, it's likely an error.
                    if len(response.content) < 100:
                        print(f"    X File too small, likely an error response")
                        break


                # 检查是否有实际内容
                if len(response.content) < 100:
                    print(f"    X 文件太小，可能是错误响应")
                    break

                # 保存文件
                file_path = os.path.join(DOWNLOAD_DIR, filename)

                # 防止文件名重复
                base, ext = os.path.splitext(file_path)
                counter = 1
                while os.path.exists(file_path):
                    file_path = f"{base}_{counter}{ext}"
                    counter += 1

                with open(file_path, "wb") as f:
                    f.write(response.content)

                print(f"    ✓ 下载成功: {file_path} ({len(response.content)} bytes)")
                return True

            except requests.exceptions.RequestException as e:
                print(f"    X 请求失败 (第{attempt+1}次): {e}")
                if attempt < max_retries - 1:
                    time.sleep(1)
            except Exception as e:
                print(f"    X 保存失败: {e}")
                break

    return False

# Define the specific URL to scrape
SPECIFIC_URL = "https://ylbz.tj.gov.cn/xxgk/zcfg/ybjwj/202411/t20241128_6791580.html"

print(f"\n{'='*60}")
print(f"正在处理指定公告页面: {SPECIFIC_URL}")
print(f"{'='*60}")

page_excel_count = 0
page_download_success_count = 0

try:
    detail_resp = requests.get(SPECIFIC_URL, headers=HEADERS, timeout=15)
    detail_resp.raise_for_status()
    detail_resp.encoding = detail_resp.apparent_encoding
    detail_soup = BeautifulSoup(detail_resp.text, "html.parser")

    # Extract title from the specific page (e.g., from the h1 tag)
    title_tag = detail_soup.find('h1')
    title = title_tag.get_text(strip=True) if title_tag else "未知公告标题"
    print(f"公告标题: {title}")

    # Use the improved attachment finding method
    attachment_links = find_all_attachment_links(detail_soup, SPECIFIC_URL)

    print(f"找到 {len(attachment_links)} 个潜在附件链接:")

    if not attachment_links:
        print("    - 未找到任何附件链接")
        # Check for qt-attachments structure if not found
        qt_div = detail_soup.find('div', {'id': 'attachments_qt-has'})
        if qt_div:
            print("    [调试] 发现qt-attachments结构但未能解析:")
            print(f"    {str(qt_div)[:200]}...")
    else:
        # Process found attachments
        processed_files = set()  # Avoid processing the same file multiple times

        for att_text, att_url, filename, method in attachment_links:
            print(f"    - [{method}] {att_text}")
            if filename:
                print(f"      文件名: {filename}")
            print(f"      URL: {att_url}")

            # Determine the final filename
            final_filename = filename if filename else os.path.basename(att_url).split('?')[0]

            # Avoid duplicate processing
            if final_filename in processed_files:
                print(f"      - 跳过重复文件: {final_filename}")
                continue
            processed_files.add(final_filename)

            # Check if it's an Excel file
            is_excel, ext = is_excel_file(final_filename, att_text)

            if is_excel:
                # Check keyword match
                keyword_match = any(keyword in att_text for keyword in KEYWORDS) or \
                              any(keyword in title for keyword in KEYWORDS) or \
                              (filename and any(keyword in filename for keyword in KEYWORDS))

                if keyword_match:
                    print(f"      ✓ 符合条件的Excel文件 (关键词匹配)")
                    page_excel_count += 1

                    # Generate final save filename
                    clean_title = clean_filename(title[:30])
                    clean_filename_final = clean_filename(final_filename)

                    if not clean_filename_final.lower().endswith(('.xls', '.xlsx', '.xlsm', '.xlsb')):
                        clean_filename_final += (ext if ext else '.xlsx') # Ensure an extension, default to .xlsx if none inferred

                    save_filename = f"{clean_title}_{clean_filename_final}"

                    # Ensure filename is not too long
                    if len(save_filename) > 200:
                        save_filename = save_filename[:190] + (ext if ext else '.xlsx')

                    # Attempt to download
                    if filename:  # JavaScript onclick type, needs to try multiple URLs
                        urls_to_try = construct_download_url(SPECIFIC_URL, filename)
                        success = try_download_file(urls_to_try, save_filename)
                    else:  # Direct href link
                        success = try_download_file([att_url], save_filename)

                    if success:
                        page_download_success_count += 1
                        print(f"      ✓ 下载成功")
                    else:
                        print(f"      X 下载失败")
                else:
                    print(f"      - 跳过Excel文件 (不匹配关键词): {att_text}")
            else:
                print(f"      - 跳过非Excel文件: {att_text}")

    time.sleep(1)  # Friendly interval

except requests.exceptions.RequestException as e:
    print(f"!!! 访问指定公告页面失败: {SPECIFIC_URL}, {e}")
except Exception as e:
    print(f"!!! 处理指定公告页面时发生未知错误: {SPECIFIC_URL}: {e}")

print(f"\n--- 指定公告页面处理完成 ---")
print(f"    发现Excel文件: {page_excel_count} 个")
print(f"    下载成功: {page_download_success_count} 个")
print(f"\n{'='*60}")
print("爬取完成！")
print(f"{'='*60}")