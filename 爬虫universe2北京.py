#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
修复版Excel专用下载爬虫程序
修复了从中间页开始爬取时的URL构造问题
新增功能：检测文件大小，超过2MB的压缩文件不下载
"""

import requests
import os
import time
import random
import re
import tkinter as tk
from tkinter import filedialog, messagebox
from bs4 import BeautifulSoup
from urllib.parse import urljoin, urlparse
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import zipfile
import tempfile
import shutil

# 尝试导入rarfile库（可选）
try:
    import rarfile
    RARFILE_AVAILABLE = True
except ImportError:
    RARFILE_AVAILABLE = False
    print("⚠️  rarfile库未安装，将跳过RAR文件内容检测")

class FixedExcelSpider:
    def __init__(self, base_url, download_dir="./downloads"):
        # 解析并修复base_url
        self.original_url = base_url.rstrip('/')
        self.base_url, self.start_page = self.parse_base_url(base_url)
        
        self.download_dir = download_dir
        self.session = self.create_robust_session()
        self.domain = urlparse(base_url).netloc
        
        # 支持的文件类型
        self.target_extensions = ['.xlsx', '.xls', '.zip', '.rar', '.7z']
        self.excel_extensions = ['.xlsx', '.xls']
        
        # 文件大小限制（2MB = 2 * 1024 * 1024 bytes）
        self.max_file_size = 2 * 1024 * 1024
        
        # 通知识别关键字
        self.notice_keywords = ['关于', '通知', '公告', '转发', '发布', '印发']
        self.skip_keywords = ['首页', '下一页', '上一页', '尾页', '返回', '更多', '详情', '搜索']
        
        # 统计信息
        self.stats = {
            'total_files_found': 0,
            'excel_files_downloaded': 0,
            'archives_downloaded': 0,
            'archives_rejected': 0,
            'files_skipped_error': 0,
            'files_skipped_size': 0,  # 新增：因文件过大跳过的数量
            'total_size_downloaded': 0,
            'excel_files_in_archives': 0
        }
        
        print(f"🔧 初始化修复版Excel下载爬虫:")
        print(f"   原始URL: {self.original_url}")
        print(f"   解析后基础URL: {self.base_url}")
        print(f"   起始页码: {self.start_page}")
        print(f"   域名: {self.domain}")
        print(f"   文件大小限制: {self.format_size(self.max_file_size)}")

    def parse_base_url(self, url):
        """解析URL，提取基础URL和起始页码"""
        url = url.rstrip('/')
        
        # 检查是否包含具体页面
        if 'index_' in url and '.html' in url:
            # 提取页码
            match = re.search(r'index_(\d+)\.html', url)
            if match:
                start_page = int(match.group(1))
                # 构造基础URL（去掉具体页面）
                base_url = re.sub(r'/index_\d+\.html$', '', url)
                print(f"🔍 检测到从第{start_page}页开始爬取")
                return base_url, start_page
        
        elif 'index.html' in url:
            # 第一页
            base_url = url.replace('/index.html', '')
            return base_url, 1
        
        # 默认情况
        if not url.endswith('/'):
            url += '/'
        return url.rstrip('/'), 1

    def get_page_url(self, page_num):
        """构造分页URL - 修复版"""
        # 计算实际页码
        actual_page = self.start_page + page_num - 1
        
        if actual_page == 1:
            # 第一页
            return f"{self.base_url}/index.html"
        else:
            # 其他页
            return f"{self.base_url}/index_{actual_page}.html"

    def create_robust_session(self):
        """创建稳定的requests会话"""
        session = requests.Session()
        
        retry_strategy = Retry(
            total=3,
            backoff_factor=1,
            status_forcelist=[429, 500, 502, 503, 504],
            allowed_methods=["HEAD", "GET", "OPTIONS"]
        )
        
        adapter = HTTPAdapter(max_retries=retry_strategy)
        session.mount("http://", adapter)
        session.mount("https://", adapter)
        
        session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
            'Accept-Encoding': 'gzip, deflate, br',
            'Connection': 'keep-alive',
            'Upgrade-Insecure-Requests': '1',
            'Cache-Control': 'max-age=0'
        })
        
        return session

    def choose_download_folder(self):
        """使用GUI选择下载文件夹"""
        try:
            # 创建隐藏的根窗口
            root = tk.Tk()
            root.withdraw()
            root.attributes('-topmost', True)
            
            # 显示文件夹选择对话框
            folder_path = filedialog.askdirectory(
                title="选择Excel文件下载保存文件夹",
                initialdir=os.getcwd()
            )
            
            root.destroy()
            
            if folder_path:
                # 创建带时间戳的子文件夹
                timestamp = time.strftime("%Y%m%d_%H%M%S")
                domain_name = self.domain.replace('.', '_')
                subfolder = f"excel_files_{domain_name}_{timestamp}"
                full_path = os.path.join(folder_path, subfolder)
                
                os.makedirs(full_path, exist_ok=True)
                print(f"📁 选择的下载文件夹: {full_path}")
                return full_path
            else:
                print("❌ 未选择文件夹，使用默认路径")
                return None
                
        except Exception as e:
            print(f"❌ 文件夹选择失败: {e}")
            return None

    def check_file_size(self, url):
        """检查文件大小，返回文件大小（字节）或None"""
        try:
            print(f"       📏 检查文件大小...")
            # 发送HEAD请求获取文件信息
            response = self.session.head(url, timeout=30, allow_redirects=True)
            
            if response.status_code == 200:
                # 尝试从Content-Length头获取文件大小
                content_length = response.headers.get('content-length')
                if content_length:
                    file_size = int(content_length)
                    print(f"       📊 文件大小: {self.format_size(file_size)}")
                    return file_size
                else:
                    print(f"       ⚠️  服务器未提供文件大小信息")
                    return None
            else:
                print(f"       ❌ HEAD请求失败: {response.status_code}")
                return None
                
        except Exception as e:
            print(f"       ❌ 检查文件大小失败: {e}")
            return None

    def check_archive_contains_excel(self, file_path):
        """检查压缩包是否包含Excel文件"""
        try:
            excel_files = []
            file_extension = os.path.splitext(file_path)[1].lower()
            
            if file_extension == '.zip':
                # 检查ZIP文件
                with zipfile.ZipFile(file_path, 'r') as zip_file:
                    file_list = zip_file.namelist()
                    for file_name in file_list:
                        if any(ext in file_name.lower() for ext in self.excel_extensions):
                            excel_files.append(file_name)
                            
            elif file_extension == '.rar' and RARFILE_AVAILABLE:
                # 检查RAR文件
                with rarfile.RarFile(file_path, 'r') as rar_file:
                    file_list = rar_file.namelist()
                    for file_name in file_list:
                        if any(ext in file_name.lower() for ext in self.excel_extensions):
                            excel_files.append(file_name)
                            
            elif file_extension == '.7z':
                # 7z文件需要py7zr库，这里先跳过
                print(f"       ⚠️  7Z文件内容检测暂不支持，保留文件")
                return True, ["7z文件内容检测暂不支持"]
                
            else:
                print(f"       ⚠️  不支持的压缩格式: {file_extension}")
                return False, []
            
            if excel_files:
                print(f"       ✅ 发现 {len(excel_files)} 个Excel文件:")
                for excel_file in excel_files[:5]:  # 最多显示5个
                    print(f"          📊 {excel_file}")
                if len(excel_files) > 5:
                    print(f"          ... 还有 {len(excel_files) - 5} 个Excel文件")
                return True, excel_files
            else:
                print(f"       ❌ 压缩包内未发现Excel文件")
                return False, []
                
        except Exception as e:
            print(f"       ❌ 检查压缩包内容失败: {e}")
            return False, []

    def should_download_file(self, file_info):
        """判断是否应该下载文件"""
        file_type = file_info['file_type'].lower()
        
        # Excel文件直接下载
        if 'excel' in file_type:
            return True, "Excel文件，直接下载"
        
        # 压缩文件需要检查大小后下载
        if any(archive_type in file_type for archive_type in ['zip', 'rar', '7z']):
            return True, "压缩文件，需要检查大小和内容"
        
        return False, "不支持的文件类型"

    def safe_request(self, url, timeout=30, max_retries=3):
        """安全的网络请求"""
        for attempt in range(max_retries):
            try:
                print(f"    尝试请求 (第{attempt + 1}次): {url[:80]}...")
                time.sleep(random.uniform(1, 3))
                
                response = self.session.get(url, timeout=timeout)
                response.encoding = 'utf-8'
                
                if response.status_code == 200:
                    print(f"    ✅ 请求成功")
                    return response
                else:
                    print(f"    ❌ HTTP错误: {response.status_code}")
                    
            except Exception as e:
                print(f"    ❌ 请求错误 (第{attempt + 1}次): {e}")
                if attempt < max_retries - 1:
                    wait_time = (attempt + 1) * 5
                    print(f"    等待{wait_time}秒后重试...")
                    time.sleep(wait_time)
        
        print(f"    ❌ 请求最终失败: {url}")
        return None

    def extract_notice_links(self, html_content, page_url):
        """提取通知链接"""
        soup = BeautifulSoup(html_content, 'html.parser')
        notice_links = []
        
        print(f"    🔍 开始分析页面结构...")
        
        # 查找所有链接
        all_links = soup.find_all('a', href=True)
        print(f"    📊 页面总链接数: {len(all_links)}")
        
        for link in all_links:
            text = link.get_text().strip()
            href = link.get('href', '')
            
            # 过滤条件
            if (len(text) > 10 and 
                any(keyword in text for keyword in self.notice_keywords) and
                not any(skip in text for skip in self.skip_keywords) and
                href and href != '#'):
                
                # 构造完整URL
                if href.startswith('http'):
                    full_url = href
                elif href.startswith('./'):
                    full_url = urljoin(page_url, href)
                elif href.startswith('/'):
                    parsed_url = urlparse(page_url)
                    full_url = f"{parsed_url.scheme}://{parsed_url.netloc}{href}"
                else:
                    full_url = urljoin(page_url, href)
                
                # 确保是同域名的链接
                if self.domain in full_url:
                    notice_links.append({
                        'title': text,
                        'url': full_url,
                        'original_href': href
                    })
                    print(f"    ✅ 找到通知: {text[:40]}...")
        
        # 去重
        unique_links = []
        seen_urls = set()
        for link in notice_links:
            if link['url'] not in seen_urls:
                unique_links.append(link)
                seen_urls.add(link['url'])
        
        print(f"    📊 去重后通知数: {len(unique_links)}")
        return unique_links

    def extract_target_files(self, html_content, base_url):
        """提取目标文件链接（Excel和压缩文件）"""
        target_files = []
        
        # 方法1: 查找HTML中的直接链接
        soup = BeautifulSoup(html_content, 'html.parser')
        all_links = soup.find_all('a', href=True)
        
        for link in all_links:
            href = link.get('href', '')
            text = link.get_text().strip()
            
            # 检查是否是目标文件类型
            if any(ext in href.lower() for ext in self.target_extensions):
                # 构造完整URL
                if href.startswith('http'):
                    file_url = href
                elif href.startswith('./'):
                    file_url = urljoin(base_url, href)
                elif href.startswith('/'):
                    parsed_url = urlparse(base_url)
                    file_url = f"{parsed_url.scheme}://{parsed_url.netloc}{href}"
                else:
                    file_url = urljoin(base_url, href)
                
                # 确定文件类型
                file_type = self.get_file_type(href)
                
                target_files.append({
                    'title': text if text else f'未命名{file_type}文件',
                    'url': file_url,
                    'original_href': href,
                    'file_type': file_type,
                    'source': 'html_link'
                })
                print(f"       📎 HTML链接{file_type}: {text[:40]}...")
        
        # 方法2: 查找JavaScript中的文件路径
        js_files = self.extract_javascript_files(html_content, base_url)
        target_files.extend(js_files)
        
        return target_files

    def extract_javascript_files(self, html_content, base_url):
        """从JavaScript代码中提取文件路径"""
        js_files = []
        
        # 查找script标签中的内容
        soup = BeautifulSoup(html_content, 'html.parser')
        scripts = soup.find_all('script')
        
        js_content = ''
        for script in scripts:
            if script.string:
                js_content += script.string + '\n'
        
        # 方法1: 检测动态生成的附件链接模式 (新增)
        # 查找 var content2='文件路径1;文件路径2' 和 var appfilesname='文件名1;文件名2' 模式
        content_pattern = r"var\s+content2\s*=\s*['\"]([^'\"]+)['\"]"
        name_pattern = r"var\s+appfilesname\s*=\s*['\"]([^'\"]+)['\"]"
        
        content_match = re.search(content_pattern, js_content, re.IGNORECASE)
        name_match = re.search(name_pattern, js_content, re.IGNORECASE)
        
        if content_match and name_match:
            print(f"       🔍 发现动态附件生成模式")
            
            # 解析文件路径和文件名
            file_paths = content_match.group(1).split(';')
            file_names = name_match.group(1).split(';')
            
            print(f"       📊 动态附件数量: {len(file_paths)}")
            
            # 处理每个文件
            for i, file_path in enumerate(file_paths):
                file_path = file_path.strip()
                if not file_path:
                    continue
                
                # 检查是否是目标文件类型
                if any(ext in file_path.lower() for ext in self.target_extensions):
                    # 获取对应的文件名
                    file_title = file_names[i].strip() if i < len(file_names) else f"附件{i+1}"
                    
                    # 构造完整URL
                    if file_path.startswith('./'):
                        file_url = urljoin(base_url, file_path)
                    elif file_path.startswith('/'):
                        parsed_url = urlparse(base_url)
                        file_url = f"{parsed_url.scheme}://{parsed_url.netloc}{file_path}"
                    elif file_path.startswith('http'):
                        file_url = file_path
                    else:
                        file_url = urljoin(base_url, file_path)
                    
                    # 确定文件类型
                    file_type = self.get_file_type(file_path)
                    
                    js_files.append({
                        'title': file_title,
                        'url': file_url,
                        'original_href': file_path,
                        'file_type': file_type,
                        'source': 'javascript_dynamic'
                    })
                    print(f"       📎 动态{file_type}: {file_title[:40]}...")
        
        # 方法2: 传统的正则表达式模式检测
        file_patterns = []
        for ext in self.target_extensions:
            patterns = [
                rf"var\s+\w+\s*=\s*['\"](\./[^'\"]*\{ext})['\"]",
                rf"content\s*=\s*['\"](\./[^'\"]*\{ext})['\"]",
                rf"['\"](\./[^'\"]*\{ext})['\"]",
                rf"['\"]([^'\"]*\{ext})['\"]",
                rf"href\s*=\s*['\"]([^'\"]*\{ext})['\"]"
            ]
            file_patterns.extend(patterns)
        
        found_files = set()  # 使用set避免重复
        
        for pattern in file_patterns:
            matches = re.findall(pattern, js_content, re.IGNORECASE)
            for match in matches:
                if match not in found_files:
                    found_files.add(match)
                    
                    # 构造完整URL
                    if match.startswith('./'):
                        file_url = urljoin(base_url, match)
                    elif match.startswith('/'):
                        parsed_url = urlparse(base_url)
                        file_url = f"{parsed_url.scheme}://{parsed_url.netloc}{match}"
                    elif match.startswith('http'):
                        file_url = match
                    else:
                        file_url = urljoin(base_url, match)
                    
                    # 确定文件类型和文件名
                    file_type = self.get_file_type(match)
                    filename = os.path.basename(match)
                    
                    js_files.append({
                        'title': f"JavaScript文件: {filename}",
                        'url': file_url,
                        'original_href': match,
                        'file_type': file_type,
                        'source': 'javascript_pattern'
                    })
                    print(f"       📎 JavaScript {file_type}: {filename}")
        
        return js_files

    def get_file_type(self, filename):
        """根据文件扩展名确定文件类型"""
        filename_lower = filename.lower()
        if '.xlsx' in filename_lower or '.xls' in filename_lower:
            return 'Excel'
        elif '.zip' in filename_lower:
            return 'ZIP压缩'
        elif '.rar' in filename_lower:
            return 'RAR压缩'
        elif '.7z' in filename_lower:
            return '7Z压缩'
        else:
            return '未知'

    def download_and_check_file(self, file_info, notice_title):
        """下载文件并检查内容（如果是压缩文件）"""
        try:
            print(f"       📥 准备下载: {file_info['title']}")
            
            # 对于压缩文件，先检查文件大小
            if any(archive_type in file_info['file_type'].lower() for archive_type in ['zip', 'rar', '7z']):
                file_size = self.check_file_size(file_info['url'])
                
                if file_size is not None and file_size > self.max_file_size:
                    print(f"       ❌ 文件过大 ({self.format_size(file_size)} > {self.format_size(self.max_file_size)})，跳过下载")
                    self.stats['files_skipped_size'] += 1
                    return None, False
                elif file_size is not None:
                    print(f"       ✅ 文件大小合适 ({self.format_size(file_size)})，继续下载")
            
            # 开始下载
            response = self.session.get(file_info['url'], timeout=60, stream=True)
            response.raise_for_status()
            
            # 确定文件名
            filename = self.get_safe_filename(file_info, notice_title)
            filepath = os.path.join(self.download_dir, filename)
            
            # 检查文件是否已存在
            if os.path.exists(filepath):
                print(f"       ⏭️  文件已存在，跳过下载: {filename}")
                
                # 如果是压缩文件，仍需检查内容
                if any(archive_type in file_info['file_type'].lower() for archive_type in ['zip', 'rar', '7z']):
                    contains_excel, excel_files = self.check_archive_contains_excel(filepath)
                    if contains_excel:
                        self.stats['archives_downloaded'] += 1
                        self.stats['excel_files_in_archives'] += len(excel_files)
                        return filepath, True
                    else:
                        print(f"       🗑️  删除不包含Excel的压缩文件: {filename}")
                        os.remove(filepath)
                        self.stats['archives_rejected'] += 1
                        return None, False
                else:
                    self.stats['excel_files_downloaded'] += 1
                    return filepath, True
            
            # 下载文件
            total_size = int(response.headers.get('content-length', 0))
            downloaded_size = 0
            
            # 对于压缩文件，在下载过程中也检查大小限制
            if any(archive_type in file_info['file_type'].lower() for archive_type in ['zip', 'rar', '7z']):
                if total_size > 0 and total_size > self.max_file_size:
                    print(f"       ❌ 下载过程中发现文件过大 ({self.format_size(total_size)} > {self.format_size(self.max_file_size)})，停止下载")
                    self.stats['files_skipped_size'] += 1
                    return None, False
            
            with open(filepath, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
                        downloaded_size += len(chunk)
                        
                        # 对于压缩文件，检查下载大小是否超限
                        if any(archive_type in file_info['file_type'].lower() for archive_type in ['zip', 'rar', '7z']):
                            if downloaded_size > self.max_file_size:
                                print(f"       ❌ 下载过程中文件大小超限 ({self.format_size(downloaded_size)} > {self.format_size(self.max_file_size)})，停止下载")
                                f.close()
                                os.remove(filepath)  # 删除不完整的文件
                                self.stats['files_skipped_size'] += 1
                                return None, False
                        
                        # 显示下载进度（每1MB显示一次）
                        if downloaded_size % (1024 * 1024) == 0:
                            if total_size > 0:
                                progress = (downloaded_size / total_size) * 100
                                print(f"       📊 下载进度: {progress:.1f}% ({downloaded_size}/{total_size} bytes)")
            
            self.stats['total_size_downloaded'] += downloaded_size
            
            # 显示下载成功信息
            if downloaded_size < 1024:
                size_str = f"{downloaded_size} bytes"
            elif downloaded_size < 1024 * 1024:
                size_str = f"{downloaded_size / 1024:.1f} KB"
            else:
                size_str = f"{downloaded_size / (1024 * 1024):.2f} MB"
            
            print(f"       ✅ 下载成功: {filename} ({size_str})")
            
            # 如果是Excel文件，直接保留
            if 'excel' in file_info['file_type'].lower():
                self.stats['excel_files_downloaded'] += 1
                return filepath, True
            
            # 如果是压缩文件，检查内容
            if any(archive_type in file_info['file_type'].lower() for archive_type in ['zip', 'rar', '7z']):
                print(f"       🔍 检查压缩包内容...")
                contains_excel, excel_files = self.check_archive_contains_excel(filepath)
                
                if contains_excel:
                    print(f"       ✅ 保留包含Excel文件的压缩包")
                    self.stats['archives_downloaded'] += 1
                    self.stats['excel_files_in_archives'] += len(excel_files)
                    return filepath, True
                else:
                    print(f"       🗑️  删除不包含Excel的压缩文件: {filename}")
                    os.remove(filepath)
                    self.stats['archives_rejected'] += 1
                    return None, False
            
            # 其他类型文件，保留
            return filepath, True
            
        except Exception as e:
            self.stats['files_skipped_error'] += 1
            print(f"       ❌ 下载失败: {e}")
            return None, False

    def get_safe_filename(self, file_info, notice_title):
        """生成安全的文件名"""
        # 从URL中提取原始文件名
        original_filename = os.path.basename(file_info['url'])
        
        # 如果没有扩展名，根据文件类型添加
        if not any(ext in original_filename.lower() for ext in self.target_extensions):
            if file_info['file_type'] == 'Excel':
                original_filename += '.xlsx'
            elif file_info['file_type'] == 'ZIP压缩':
                original_filename += '.zip'
            elif file_info['file_type'] == 'RAR压缩':
                original_filename += '.rar'
            elif file_info['file_type'] == '7Z压缩':
                original_filename += '.7z'
        
        # 清理文件名中的非法字符
        safe_filename = re.sub(r'[<>:"/\\|?*]', '_', original_filename)
        
        # 如果文件名太短或无意义，使用通知标题
        if len(safe_filename) < 5 or safe_filename.startswith('W020'):
            # 从通知标题生成有意义的文件名
            title_part = re.sub(r'[<>:"/\\|?*]', '_', notice_title[:30])
            timestamp = str(int(time.time()))
            
            # 保持原有扩展名
            original_ext = ''
            for ext in self.target_extensions:
                if ext in original_filename.lower():
                    original_ext = ext
                    break
            
            safe_filename = f"{title_part}_{timestamp}{original_ext}"
        
        return safe_filename

    def format_size(self, size_bytes):
        """格式化文件大小显示"""
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        elif size_bytes < 1024 * 1024 * 1024:
            return f"{size_bytes / (1024 * 1024):.1f} MB"
        else:
            return f"{size_bytes / (1024 * 1024 * 1024):.1f} GB"

    def crawl(self, max_pages):
        """开始爬取文件"""
        downloaded_files = []
        total_notices = 0
        
        print(f"🕷️  开始修复版Excel下载爬虫...")
        print(f"🌐 目标网站: {self.original_url}")
        print(f"📄 爬取页数: {max_pages} (从第{self.start_page}页开始)")
        print(f"📁 下载目录: {self.download_dir}")
        print(f"📏 文件大小限制: {self.format_size(self.max_file_size)}")
        print(f"🎯 策略: 直接下载Excel，检测压缩包大小和内容")
        print("=" * 80)
        
        for page in range(1, max_pages + 1):
            page_url = self.get_page_url(page)
            actual_page = self.start_page + page - 1
            
            print(f"\n📄 正在爬取第{page}/{max_pages}页 (实际第{actual_page}页)")
            print(f"🔗 页面URL: {page_url}")
            
            # 获取页面
            response = self.safe_request(page_url, timeout=30)
            if not response:
                print(f"❌ 第{page}页获取失败，跳过")
                continue
            
            try:
                # 提取通知链接
                notice_links = self.extract_notice_links(response.text, page_url)
                
                print(f"\n✅ 第{page}页找到{len(notice_links)}个通知")
                total_notices += len(notice_links)
                
                # 检查每个通知
                for i, notice in enumerate(notice_links, 1):
                    print(f"\n  🔍 检查通知 {i}/{len(notice_links)}")
                    print(f"     标题: {notice['title'][:60]}...")
                    
                    # 获取通知页面
                    notice_response = self.safe_request(notice['url'], timeout=30)
                    if not notice_response:
                        print(f"     ❌ 通知页面获取失败")
                        continue
                    
                    # 提取目标文件
                    target_files = self.extract_target_files(notice_response.text, notice['url'])
                    
                    if target_files:
                        print(f"     📎 发现 {len(target_files)} 个目标文件:")
                        self.stats['total_files_found'] += len(target_files)
                        
                        for j, target_file in enumerate(target_files, 1):
                            print(f"       📄 文件 {j}: {target_file['title']}")
                            print(f"          类型: {target_file['file_type']}")
                            print(f"          来源: {target_file['source']}")
                            print(f"          URL: {target_file['url']}")
                            
                            # 检查是否应该下载
                            should_download, reason = self.should_download_file(target_file)
                            
                            if should_download:
                                print(f"       ✅ {reason}")
                                # 下载并检查文件
                                downloaded_path, keep_file = self.download_and_check_file(target_file, notice['title'])
                                if downloaded_path and keep_file:
                                    downloaded_files.append({
                                        'notice_title': notice['title'],
                                        'notice_url': notice['url'],
                                        'file_title': target_file['title'],
                                        'file_url': target_file['url'],
                                        'file_type': target_file['file_type'],
                                        'local_path': downloaded_path,
                                        'source': target_file['source']
                                    })
                            else:
                                print(f"       ⏭️  跳过: {reason}")
                            
                            print(f"          " + "-" * 50)
                    else:
                        print(f"     ⚪ 未发现目标文件")
                
            except Exception as e:
                print(f"❌ 处理第{page}页时出错: {e}")
                continue
        
        # 输出最终统计
        print("\n" + "=" * 80)
        print("📊 修复版Excel爬取完成统计:")
        print(f"   总页数: {max_pages} (从第{self.start_page}页开始)")
        print(f"   总通知数: {total_notices}")
        print(f"   发现文件数: {self.stats['total_files_found']}")
        print(f"   Excel文件下载数: {self.stats['excel_files_downloaded']}")
        print(f"   包含Excel的压缩包: {self.stats['archives_downloaded']}")
        print(f"   不含Excel的压缩包(已删除): {self.stats['archives_rejected']}")
        print(f"   因文件过大跳过: {self.stats['files_skipped_size']}")
        print(f"   压缩包内Excel文件数: {self.stats['excel_files_in_archives']}")
        print(f"   因错误跳过: {self.stats['files_skipped_error']}")
        print(f"   下载总大小: {self.format_size(self.stats['total_size_downloaded'])}")
        print(f"   文件大小限制: {self.format_size(self.max_file_size)}")
        print(f"   下载目录: {self.download_dir}")
        
        if downloaded_files:
            print(f"\n📋 保留的文件列表:")
            for i, file_info in enumerate(downloaded_files, 1):
                print(f"  {i}. {os.path.basename(file_info['local_path'])}")
                print(f"     类型: {file_info['file_type']}")
                print(f"     来源通知: {file_info['notice_title'][:50]}...")
                print(f"     文件来源: {file_info['source']}")
                print(f"     本地路径: {file_info['local_path']}")
                print()
        
        return downloaded_files

def main():
    """主函数"""
    print("📊 修复版Excel专用下载爬虫")
    print("修复: 从中间页开始爬取时的URL构造问题")
    print("新增: 文件大小检测，超过2MB的压缩文件不下载")
    print("策略: 直接下载Excel文件，检测压缩包大小和内容")
    print("保留: 包含Excel文件且大小合适的压缩包")
    print("删除: 不包含Excel文件或过大的压缩包")
    print("=" * 70)
    
    # 获取用户输入
    base_url = input("请输入网站URL (可以是具体页面): ").strip()
    if not base_url:
        print("❌ URL不能为空")
        return
    
    try:
        max_pages = int(input("请输入要爬取的页数: ").strip())
        if max_pages <= 0:
            print("❌ 页数必须大于0")
            return
    except ValueError:
        print("❌ 请输入有效的数字")
        return
    
    # 选择下载文件夹
    print("\n📁 请选择Excel文件下载保存位置...")
    spider = FixedExcelSpider(base_url)
    download_dir = spider.choose_download_folder()
    
    if not download_dir:
        # 使用默认目录
        domain = urlparse(base_url).netloc
        download_dir = f"./excel_files_{domain}_{int(time.time())}"
        os.makedirs(download_dir, exist_ok=True)
        print(f"📁 使用默认下载目录: {download_dir}")
    
    # 更新爬虫的下载目录
    spider.download_dir = download_dir
    
    # 开始爬取
    try:
        downloaded_files = spider.crawl(max_pages)
        
        if downloaded_files:
            total_excel_files = spider.stats['excel_files_downloaded'] + spider.stats['excel_files_in_archives']
            print(f"\n🎉 任务完成！")
            print(f"📊 直接下载Excel文件: {spider.stats['excel_files_downloaded']} 个")
            print(f"📦 包含Excel的压缩包: {spider.stats['archives_downloaded']} 个")
            print(f"📋 压缩包内Excel文件: {spider.stats['excel_files_in_archives']} 个")
            print(f"🗑️  删除的空压缩包: {spider.stats['archives_rejected']} 个")
            print(f"📏 因文件过大跳过: {spider.stats['files_skipped_size']} 个")
            print(f"📁 文件保存在: {download_dir}")
            print(f"💾 总下载大小: {spider.format_size(spider.stats['total_size_downloaded'])}")
            
            # 询问是否打开文件夹
            try:
                root = tk.Tk()
                root.withdraw()
                root.attributes('-topmost', True)
                
                result = messagebox.askyesno(
                    "Excel文件下载完成", 
                    f"任务完成！\n"
                    f"Excel文件: {spider.stats['excel_files_downloaded']} 个\n"
                    f"包含Excel的压缩包: {spider.stats['archives_downloaded']} 个\n"
                    f"删除的空压缩包: {spider.stats['archives_rejected']} 个\n"
                    f"因文件过大跳过: {spider.stats['files_skipped_size']} 个\n"
                    f"总下载大小: {spider.format_size(spider.stats['total_size_downloaded'])}\n\n"
                    f"是否打开下载文件夹？",
                    parent=root
                )
                
                if result:
                    import subprocess
                    import platform
                    
                    if platform.system() == "Windows":
                        os.startfile(download_dir)
                    elif platform.system() == "Darwin":  # macOS
                        subprocess.run(["open", download_dir])
                    else:  # Linux
                        subprocess.run(["xdg-open", download_dir])
                
                root.destroy()
                
            except Exception as e:
                print(f"⚠️  无法打开文件夹: {e}")
                
        else:
            print(f"\n⚠️  任务完成，但未找到Excel文件或包含Excel的压缩包")
            print(f"💡 建议: 检查网站是否有Excel文件或包含Excel的压缩包")
            
    except KeyboardInterrupt:
        print(f"\n⏹️  用户中断爬取")
    except Exception as e:
        print(f"\n❌ 爬取过程中出错: {e}")

if __name__ == "__main__":
    main()

