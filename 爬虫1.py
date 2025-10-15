import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin, parse_qs, urlparse, quote
import os
import re
import time
from urllib.parse import unquote
import json

# --- 导入 Selenium 库 ---
from selenium import webdriver
from selenium.webdriver.edge.service import Service # 注意这里变成了 edge.service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException
# --- 导入 Selenium 库结束 ---


# 基础配置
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

# 扩展关键词
KEYWORDS = ["中选结果", "带量采购", "产品目录", "耗材", "采购", "清单", "结果", "通知", "文件", "附件"]
TOTAL_PAGES = 2 # 调试阶段可以先保持较少页数，确认链接提取正常后再增加

# --- Selenium 配置 - 改为 Edge ---
# 请确保 msedgedriver.exe 放在脚本同目录下，或者提供其完整路径
EDGE_DRIVER_PATH = "msedgedriver.exe" # 根据实际路径修改为你 msedgedriver.exe 的路径
options = webdriver.EdgeOptions() # 注意这里变成了 EdgeOptions
# options.add_argument("--headless") # 调试时可以注释掉，看浏览器界面，如果需要无头模式，取消注释
options.add_argument("--disable-gpu")
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")
options.add_argument(f"user-agent={HEADERS['User-Agent']}") # 设置User-Agent
# --- Selenium 配置结束 ---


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
    
    # 方法1: 使用详情页目录下的 downfile.jsp?filename=xxx
    parsed_base = urlparse(base_url)
    path_segments = parsed_base.path.split('/')
    base_path_for_file = "/".join(path_segments[:-1]) + "/"
    possible_urls.append(f"{parsed_base.scheme}://{parsed_base.netloc}{base_path_for_file}downfile.jsp?filename={quote(filename)}")
    
    # 方法2: 使用网站根目录的下载接口
    parsed_root = urlparse(BASE_URL) # 使用BASE_URL的根路径
    possible_urls.append(f"{parsed_root.scheme}://{parsed_root.netloc}/downfile.jsp?filename={quote(filename)}")
    
    # 方法3: 使用相对路径 (根据网站结构调整)
    possible_urls.append(f"{BASE_URL}downfile.jsp?filename={quote(filename)}")
    
    # 方法4: 尝试其他常见的下载路径
    possible_urls.append(f"{parsed_root.scheme}://{parsed_root.netloc}/common/downfile.jsp?filename={quote(filename)}")
    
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
                possible_urls = construct_download_url(base_url, filename)
                for url in possible_urls:
                    attachment_links.append((text, url, filename, "方法-qt-attachments"))
    
    # 方法2: 查找所有带onclick的链接
    onclick_links = soup.find_all('a', onclick=True)
    for link in onclick_links:
        onclick = link.get('onclick', '')
        text = link.get_text(strip=True)
        
        if 'qt-attachments-list' in str(link.parent):
            continue
            
        if any(keyword in onclick.lower() for keyword in ['openattachment', 'download', 'file']):
            filename = extract_attachment_from_onclick(onclick)
            if filename:
                possible_urls = construct_download_url(base_url, filename)
                for url in possible_urls:
                    attachment_links.append((text, url, filename, "方法-onclick"))
    
    # 方法3: 传统的href链接查找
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
        "a[href$='.xls']", # 直接匹配Excel文件扩展名
        "a[href$='.xlsx']",
        "a[href$='.xlsm']",
        "a[href$='.xlsb']",
    ]
    
    for selector in selectors:
        links = soup.select(selector)
        for link in links:
            href = link.get('href', '').strip()
            text = link.get_text(strip=True)
            if href and href != 'javascript:void(0);':
                full_url = urljoin(base_url, href)
                extracted_filename = os.path.basename(urlparse(full_url).path)
                attachment_links.append((text, full_url, extracted_filename, f"方法-{selector}"))
    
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
            extracted_filename = os.path.basename(urlparse(full_url).path)
            attachment_links.append((text, full_url, extracted_filename, "方法-关键词匹配"))
    
    # 去重
    seen = set()
    unique_links = []
    for text, url, filename, method in attachment_links:
        key = (url, filename) if filename else url
        if key not in seen:
            seen.add(key)
            unique_links.append((text, url, filename, method))
    
    return unique_links

def try_download_file(url_list, filename, max_retries=3):
    """尝试从多个URL下载文件"""
    for i, url in enumerate(url_list):
        print(f"    >>> 尝试下载URL {i+1}/{len(url_list)}: {url}")
        
        for attempt in range(max_retries):
            try:
                response = requests.get(url, headers=HEADERS, timeout=20, allow_redirects=True)
                
                if response.status_code != 200:
                    print(f"    X HTTP {response.status_code} 错误，尝试下次重试或下一个URL。")
                    if attempt < max_retries - 1:
                        time.sleep(1)
                    continue
                
                content_type = response.headers.get('content-type', '').lower()
                content_length = response.headers.get('content-length', '0')
                
                print(f"    >>> 响应类型: {content_type}, 大小: {content_length} bytes")
                
                if 'text/html' in content_type:
                    if len(response.content) < 10000 and ('错误' in response.text or 'error' in response.text.lower() or 'not found' in response.text.lower()):
                        print(f"    X 返回HTML错误页面，可能文件不存在或访问受限。")
                        break
                    print(f"    X 返回HTML内容而非文件，可能不是直接下载链接。")
                    break

                if len(response.content) < 100:
                    print(f"    X 文件内容太小 ({len(response.content)} bytes)，可能不是有效文件。")
                    break
                
                file_path = os.path.join(DOWNLOAD_DIR, filename)
                
                base, ext = os.path.splitext(file_path)
                counter = 1
                original_file_path = file_path
                while os.path.exists(file_path):
                    file_path = f"{base}_{counter}{ext}"
                    counter += 1
                    if counter > 100:
                        print(f"    [警告] 文件名重复次数过多，可能存在问题，跳过此文件: {original_file_path}")
                        return False
                
                with open(file_path, "wb") as f:
                    f.write(response.content)
                
                print(f"    ✓ 下载成功: {file_path} ({len(response.content)} bytes)")
                return True
                
            except requests.exceptions.RequestException as e:
                print(f"    X 请求失败 (第{attempt+1}次): {e}")
                if attempt < max_retries - 1:
                    time.sleep(2)
            except Exception as e:
                print(f"    X 保存文件时发生异常: {e}")
                break
    
    return False

# --- 主爬虫逻辑 - 使用 Selenium (针对 Edge) ---
print("初始化 Selenium WebDriver (Edge)...")
service = Service(executable_path=EDGE_DRIVER_PATH) # 注意这里
driver = None # 初始化为 None
try:
    driver = webdriver.Edge(service=service, options=options) # 注意这里
    print("WebDriver 启动成功。")

    # 遍历分页
    for page in range(TOTAL_PAGES):
        page_excel_count = 0
        page_download_success_count = 0

        if page == 0:
            url = BASE_URL + "index.html"
        else:
            url = BASE_URL + f"index_{page}.html"

        print(f"\n{'='*60}")
        print(f"正在处理第 {page+1} 页列表: {url}")
        print(f"{'='*60}")

        try:
            driver.get(url) # 使用 Selenium 访问 URL

            # 等待页面加载完成，这里我们等待 ul#list 元素出现
            WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.ID, "list"))
            )
            print("页面加载完成，找到列表元素。")

            # 获取页面完全加载后的HTML内容
            page_source = driver.page_source
            soup = BeautifulSoup(page_source, "html.parser")

            # --- 调试：打印解析后的HTML片段 ---
            print("\n--- 解析后的HTML片段（列表页前5000字符）---")
            print(soup.prettify()[:5000]) # 打印前5000字符
            print("-------------------------------------------\n")
            # --- 调试结束 ---

            # 提取公告链接
            links = soup.select("ul#list li a") # 确认这个选择器
            print(f"找到 {len(links)} 个公告链接")

            if not links:
                print(f"!!! 在列表页 {url} 未找到任何公告链接，即使使用了 Selenium。请检查 ul#list 是否是正确的 ID 或页面结构再次改变。")
                time.sleep(2)
                continue

            for i, link in enumerate(links, 1):
                title = link.get_text(strip=True)
                detail_url = urljoin(BASE_URL, link["href"])
                print(f"\n[{i}/{len(links)}] 处理公告: {title}")
                print(f"    详情页 URL: {detail_url}")

                try:
                    # 对于详情页，如果附件不是动态加载的，requests.get 仍然更高效
                    detail_resp = requests.get(detail_url, headers=HEADERS, timeout=15)
                    
                    if detail_resp.status_code != 200:
                        print(f"    !!! 详情页请求失败，状态码: {detail_resp.status_code}，URL: {detail_url}")
                        time.sleep(2)
                        continue

                    detail_resp.encoding = detail_resp.apparent_encoding
                    detail_soup = BeautifulSoup(detail_resp.text, "html.parser")

                    attachment_links = find_all_attachment_links(detail_soup, detail_url)
                    
                    print(f"    找到 {len(attachment_links)} 个潜在附件链接:")
                    
                    if not attachment_links:
                        print("    - 未找到任何附件链接，请检查详情页结构或是否动态加载")
                        # --- 调试：如果未找到附件，打印详情页片段 ---
                        print("\n    --- 详情页HTML片段（未找到附件时前2000字符）---")
                        print(detail_soup.prettify()[:2000])
                        print("    -------------------------------------------\n")
                        # --- 调试结束 ---
                    else:
                        processed_files = set()
                        for att_text, att_url, filename, method in attachment_links:
                            print(f"    - [{method}] {att_text}")
                            if filename:
                                print(f"      提取文件名: {filename}")
                            print(f"      附件 URL: {att_url}")
                            
                            final_filename = filename if filename else os.path.basename(urlparse(att_url).path).split('?')[0]
                            final_filename = unquote(final_filename)

                            if final_filename in processed_files:
                                print(f"      - 跳过重复文件: {final_filename}")
                                continue
                            processed_files.add(final_filename)
                            
                            is_excel, ext = is_excel_file(final_filename, att_text)
                            
                            if is_excel:
                                keyword_match = any(keyword in att_text for keyword in KEYWORDS) or \
                                              any(keyword in title for keyword in KEYWORDS) or \
                                              (filename and any(keyword in filename for keyword in KEYWORDS))
                                
                                if keyword_match:
                                    print(f"      ✓ 符合条件的Excel文件 (关键词匹配)")
                                    page_excel_count += 1
                                    
                                    clean_title = clean_filename(title[:40])
                                    clean_filename_final = clean_filename(final_filename)
                                    
                                    if not clean_filename_final.lower().endswith(('.xls', '.xlsx', '.xlsm', '.xlsb')):
                                        clean_filename_final += (ext if ext else '.xlsx')
                                    
                                    save_filename = f"{clean_title}_{clean_filename_final}"
                                    if len(save_filename) > 200:
                                        base_part, ext_part = os.path.splitext(save_filename)
                                        save_filename = base_part[:190 - len(ext_part)] + ext_part
                                    
                                    if filename and method in ["方法-qt-attachments", "方法-onclick"]:
                                        urls_to_try = construct_download_url(detail_url, filename)
                                        success = try_download_file(urls_to_try, save_filename)
                                    else:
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

                    time.sleep(1.5)

                except requests.exceptions.RequestException as e:
                    print(f"    !!! 访问详情页失败: {e}，URL: {detail_url}")
                except Exception as e:
                    print(f"    !!! 处理详情页出错: {e}，URL: {detail_url}")

            print(f"\n--- 第 {page+1} 页处理完成 ---")
            print(f"    发现Excel文件: {page_excel_count} 个")
            print(f"    下载成功: {page_download_success_count} 个")
            time.sleep(3)

        except TimeoutException:
            print(f"!!! 页面加载超时: {url}。可能网络问题或页面加载过慢。")
            time.sleep(5)
        except WebDriverException as e:
            print(f"!!! WebDriver 发生错误: {e}。请检查 MSEdgeDriver 版本是否匹配 Edge 浏览器，或路径是否正确。")
            break # 退出循环
        except Exception as e:
            print(f"!!! 处理列表页面时发生未知错误: {url}: {e}")

except WebDriverException as e:
    print(f"\n[严重错误] 启动 WebDriver 失败: {e}")
    print("请确保 'msedgedriver.exe' 已下载并放置在脚本同一目录下，并且其版本与您的 Edge 浏览器版本兼容。")
    print("查看 Edge 版本: Edge浏览器 -> 右上角三个点 -> 帮助和反馈 -> 关于 Microsoft Edge")
    print("下载 MSEdgeDriver: https://developer.microsoft.com/en-us/microsoft-edge/tools/webdriver/")
finally:
    if driver:
        print("关闭 WebDriver。")
        driver.quit() # 确保关闭浏览器

print(f"\n{'='*60}")
print("爬取完成！")
print(f"{'='*60}")