#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
天津医疗采购中心专用爬虫 - 修复版
直接调用AJAX接口获取数据
"""

import requests
import os
import time
import re
import zipfile
import json
from bs4 import BeautifulSoup
from urllib.parse import urljoin, urlparse
import tkinter as tk
from tkinter import filedialog, messagebox

class TianjinSpiderFixed:
    """天津医疗采购中心专用爬虫 - 修复版"""
    
    def __init__(self):
        self.session = requests.Session()
        # 设置User-Agent，模拟浏览器访问
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36',
            'Accept': 'application/json, text/javascript, */*; q=0.01',
            'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
            'Accept-Encoding': 'gzip, deflate',
            'Connection': 'keep-alive',
            'X-Requested-With': 'XMLHttpRequest',  # 重要：标识AJAX请求
            'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8'
        })
        
        self.base_url = "https://www.tjmpc.cn"
        # AJAX数据接口
        self.ajax_url = "https://www.tjmpc.cn/WebSite/Home/NewsListPage"
        # 通知栏目ID
        self.news_column_id = "1d597a6a11e546a2bc09e68e3a53bb85"
        
        # 目标文件扩展名
        self.target_extensions = ['.xlsx', '.xls', '.zip', '.rar', '.7z']
        
        # 统计信息
        self.stats = {
            'pages_crawled': 0,
            'notices_found': 0,
            'notices_checked': 0,
            'files_found': 0,
            'files_downloaded': 0,
            'files_skipped': 0
        }
    
    def choose_download_folder(self):
        """选择下载文件夹"""
        try:
            root = tk.Tk()
            root.withdraw()
            folder = filedialog.askdirectory(title="选择下载文件夹")
            root.destroy()
            return folder
        except:
            # 如果没有图形界面，使用默认目录
            default_dir = os.path.join(os.getcwd(), "downloads")
            print(f"📁 使用默认下载目录: {default_dir}")
            os.makedirs(default_dir, exist_ok=True)
            return default_dir
    
    def get_notices_from_ajax(self, page_index=1):
        """通过AJAX接口获取通知列表"""
        try:
            print(f"    🔗 调用AJAX接口获取第{page_index}页数据...")
            
            # 构造POST数据
            post_data = {
                'PageIndex': page_index,
                'NEWSCOLUMNID': self.news_column_id,
                'ISGJHC': ''
            }
            
            # 发送POST请求
            response = self.session.post(self.ajax_url, data=post_data, timeout=30)
            response.raise_for_status()
            
            print(f"    ✅ AJAX请求成功 ({len(response.text)} 字符)")
            
            # 解析JSON响应
            try:
                data = response.json()
                print(f"    📊 JSON解析成功")
                
                if 'rows' in data and data['rows']:
                    notices = []
                    for row in data['rows']:
                        notice = {
                            'title': row.get('NEWSTITLE', '').strip(),
                            'news_id': row.get('NEWSID', ''),
                            'column_id': row.get('NEWSCOLUMNID', ''),
                            'publish_time': row.get('PUBLISHTIME', ''),
                            'url': f"{self.base_url}/website/home/infoPage?NEWSID={row.get('NEWSID', '')}&NEWSCOLUMNID={row.get('NEWSCOLUMNID', '')}"
                        }
                        
                        # 过滤有效的通知
                        if notice['title'] and notice['news_id']:
                            notices.append(notice)
                    
                    print(f"    📋 解析出 {len(notices)} 个通知")
                    return notices, data.get('total', 0)
                else:
                    print(f"    ⚪ 响应中没有通知数据")
                    return [], 0
                    
            except json.JSONDecodeError as e:
                print(f"    ❌ JSON解析失败: {e}")
                print(f"    响应内容: {response.text[:200]}...")
                return [], 0
                
        except Exception as e:
            print(f"    ❌ AJAX请求失败: {e}")
            return [], 0
    
    def safe_request(self, url, timeout=30):
        """安全的HTTP请求"""
        try:
            print(f"      🔗 访问: {url[:80]}...")
            response = self.session.get(url, timeout=timeout)
            response.raise_for_status()
            response.encoding = 'utf-8'
            print(f"      ✅ 访问成功")
            return response
        except Exception as e:
            print(f"      ❌ 访问失败: {e}")
            return None
    
    def extract_files_from_notice(self, html_content, notice_url):
        """从通知页面提取文件链接"""
        files = []
        soup = BeautifulSoup(html_content, 'html.parser')
        
        # 方法1: 查找HTML中的直接链接
        for link in soup.find_all('a', href=True):
            href = link.get('href', '').strip()
            text = link.get_text().strip()
            
            # 检查是否是文件链接
            if any(ext in href.lower() for ext in self.target_extensions):
                file_url = urljoin(notice_url, href)
                files.append({
                    'url': file_url,
                    'name': text or os.path.basename(href),
                    'source': 'html_link',
                    'original_href': href
                })
        
        # 方法2: 查找JavaScript中的文件路径（类似北京医保局）
        scripts = soup.find_all('script')
        for script in scripts:
            if script.string:
                script_content = script.string
                
                # 查找动态附件模式（类似北京医保局）
                content_match = re.search(r"var\s+content2\s*=\s*['\"]([^'\"]+)['\"]", script_content)
                name_match = re.search(r"var\s+appfilesname\s*=\s*['\"]([^'\"]+)['\"]", script_content)
                
                if content_match and name_match:
                    file_paths = content_match.group(1).split(';')
                    file_names = name_match.group(1).split(';')
                    
                    for j, file_path in enumerate(file_paths):
                        if file_path.strip() and any(ext in file_path.lower() for ext in self.target_extensions):
                            file_url = urljoin(notice_url, file_path)
                            file_name = file_names[j] if j < len(file_names) else f"附件{j+1}"
                            
                            files.append({
                                'url': file_url,
                                'name': file_name,
                                'source': 'javascript_dynamic',
                                'original_href': file_path
                            })
                
                # 查找其他文件路径模式
                file_patterns = [
                    r'["\']([^"\']*\.xlsx?)["\']',
                    r'["\']([^"\']*\.zip)["\']',
                    r'["\']([^"\']*\.rar)["\']',
                    r'["\']([^"\']*\.docx?)["\']',
                    r'["\']([^"\']*\.pdf)["\']'
                ]
                
                for pattern in file_patterns:
                    matches = re.findall(pattern, script_content, re.IGNORECASE)
                    for match in matches:
                        if match and not match.startswith('http') and len(match) > 5:
                            file_url = urljoin(notice_url, match)
                            files.append({
                                'url': file_url,
                                'name': os.path.basename(match),
                                'source': 'javascript',
                                'original_href': match
                            })
        
        # 方法3: 查找特定的文件下载区域
        download_areas = soup.find_all(['div', 'p', 'span'], string=re.compile(r'附件|下载|文件'))
        for area in download_areas:
            parent = area.parent if area.parent else area
            for link in parent.find_all('a', href=True):
                href = link.get('href', '').strip()
                if any(ext in href.lower() for ext in self.target_extensions):
                    file_url = urljoin(notice_url, href)
                    files.append({
                        'url': file_url,
                        'name': link.get_text().strip() or os.path.basename(href),
                        'source': 'download_area',
                        'original_href': href
                    })
        
        # 去重
        unique_files = []
        seen_urls = set()
        for file_info in files:
            if file_info['url'] not in seen_urls:
                seen_urls.add(file_info['url'])
                unique_files.append(file_info)
        
        return unique_files
    
    def download_file(self, file_url, filepath):
        """下载文件"""
        try:
            response = self.session.get(file_url, timeout=60, stream=True)
            response.raise_for_status()
            
            # 检查文件大小
            content_length = response.headers.get('content-length')
            if content_length:
                file_size = int(content_length)
                if file_size > 10 * 1024 * 1024:  # 10MB限制
                    print(f"          ⚠️  文件过大 ({file_size / 1024 / 1024:.1f}MB)，跳过")
                    return False
            
            # 下载文件
            with open(filepath, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
            
            file_size = os.path.getsize(filepath)
            print(f"          ✅ 下载成功 ({file_size} bytes)")
            return True
            
        except Exception as e:
            print(f"          ❌ 下载失败: {e}")
            return False
    
    def check_zip_contains_target(self, zip_path):
        """检查ZIP文件是否包含目标文件"""
        try:
            with zipfile.ZipFile(zip_path, 'r') as zip_file:
                for filename in zip_file.namelist():
                    if any(ext in filename.lower() for ext in ['.xlsx', '.xls', '.doc', '.docx']):
                        return True
            return False
        except:
            return False
    
    def crawl(self, max_pages=3):
        """开始爬取"""
        print("🏥 天津医疗采购中心专用爬虫 - 修复版")
        print("=" * 60)
        
        # 选择下载文件夹
        download_dir = self.choose_download_folder()
        if not download_dir:
            print("❌ 未选择下载文件夹")
            return []
        
        # 创建子文件夹
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        subfolder = os.path.join(download_dir, f"tianjin_files_{timestamp}")
        os.makedirs(subfolder, exist_ok=True)
        print(f"📁 下载文件夹: {subfolder}")
        
        downloaded_files = []
        total_notices = 0
        
        # 爬取每一页
        for page in range(1, max_pages + 1):
            print(f"\n📄 正在爬取第 {page} 页...")
            self.stats['pages_crawled'] += 1
            
            # 通过AJAX获取通知列表
            notices, total = self.get_notices_from_ajax(page)
            
            if not notices:
                print(f"    ⚠️  第{page}页没有获取到通知数据")
                if page == 1:
                    print(f"    💡 可能是接口参数有误或网站结构发生变化")
                break
            
            print(f"    📋 获取到 {len(notices)} 个通知")
            self.stats['notices_found'] += len(notices)
            total_notices = total
            
            # 检查每个通知
            for i, notice in enumerate(notices, 1):
                print(f"\n  🔍 检查通知 {i}/{len(notices)}: {notice['title'][:50]}...")
                print(f"      📅 发布时间: {notice['publish_time']}")
                self.stats['notices_checked'] += 1
                
                # 获取通知详情页
                notice_response = self.safe_request(notice['url'])
                if not notice_response:
                    continue
                
                # 提取文件链接
                files = self.extract_files_from_notice(notice_response.text, notice['url'])
                
                if files:
                    print(f"        📎 发现 {len(files)} 个文件")
                    self.stats['files_found'] += len(files)
                    
                    for j, file_info in enumerate(files, 1):
                        print(f"          📥 文件 {j}: {file_info['name'][:40]}...")
                        print(f"              来源: {file_info['source']}")
                        
                        # 生成安全的文件名
                        safe_name = re.sub(r'[<>:"/\\|?*]', '_', file_info['name'])
                        
                        # 确保文件有正确的扩展名
                        if not any(ext in safe_name.lower() for ext in self.target_extensions):
                            url_lower = file_info['url'].lower()
                            if '.xlsx' in url_lower:
                                safe_name += '.xlsx'
                            elif '.xls' in url_lower:
                                safe_name += '.xls'
                            elif '.zip' in url_lower:
                                safe_name += '.zip'
                            elif '.rar' in url_lower:
                                safe_name += '.rar'
                            elif '.docx' in url_lower:
                                safe_name += '.docx'
                            elif '.doc' in url_lower:
                                safe_name += '.doc'
                            elif '.pdf' in url_lower:
                                safe_name += '.pdf'
                        
                        filepath = os.path.join(subfolder, safe_name)
                        
                        # 检查文件是否已存在
                        if os.path.exists(filepath):
                            print(f"          ⏭️  文件已存在，跳过")
                            self.stats['files_skipped'] += 1
                            continue
                        
                        # 下载文件
                        if self.download_file(file_info['url'], filepath):
                            # 如果是ZIP文件，检查内容
                            if filepath.lower().endswith('.zip'):
                                if self.check_zip_contains_target(filepath):
                                    print(f"          ✅ ZIP文件包含目标文件，保留")
                                    downloaded_files.append({
                                        'local_path': filepath,
                                        'url': file_info['url'],
                                        'title': file_info['name'],
                                        'notice_title': notice['title'],
                                        'source': file_info['source']
                                    })
                                    self.stats['files_downloaded'] += 1
                                else:
                                    print(f"          ❌ ZIP文件不包含目标文件，删除")
                                    os.remove(filepath)
                                    self.stats['files_skipped'] += 1
                            else:
                                downloaded_files.append({
                                    'local_path': filepath,
                                    'url': file_info['url'],
                                    'title': file_info['name'],
                                    'notice_title': notice['title'],
                                    'source': file_info['source']
                                })
                                self.stats['files_downloaded'] += 1
                        else:
                            self.stats['files_skipped'] += 1
                else:
                    print(f"        ⚪ 未发现文件")
        
        # 显示统计结果
        print(f"\n🎉 爬取完成！")
        print(f"📊 统计信息:")
        print(f"   页面数: {self.stats['pages_crawled']}")
        print(f"   通知数: {self.stats['notices_found']} (总共约 {total_notices} 个)")
        print(f"   检查数: {self.stats['notices_checked']}")
        print(f"   文件数: {self.stats['files_found']} (下载了 {self.stats['files_downloaded']} 个)")
        print(f"   跳过数: {self.stats['files_skipped']}")
        print(f"📁 文件位置: {subfolder}")
        
        if downloaded_files:
            print(f"\n📋 下载的文件:")
            for i, file_info in enumerate(downloaded_files, 1):
                print(f"  {i}. {os.path.basename(file_info['local_path'])}")
                print(f"     来自: {file_info['notice_title'][:50]}...")
        
        # 显示完成对话框
        try:
            if downloaded_files:
                messagebox.showinfo("完成", f"爬取完成！\n共下载 {len(downloaded_files)} 个文件\n文件位置: {subfolder}")
            else:
                messagebox.showinfo("完成", f"爬取完成！\n未发现可下载的文件")
        except:
            # 如果没有图形界面，只打印消息
            pass
        
        return downloaded_files

def main():
    """主函数"""
    spider = TianjinSpiderFixed()
    
    print("🏥 天津医疗采购中心专用爬虫 - 修复版")
    print("=" * 50)
    print("✨ 新特性：直接调用AJAX接口获取数据")
    print("=" * 50)
    
    try:
        pages = int(input("请输入要爬取的页数 (默认3页): ").strip() or "3")
    except ValueError:
        pages = 3
    
    print(f"开始爬取前 {pages} 页...")
    
    try:
        downloaded_files = spider.crawl(pages)
        print(f"\n✅ 任务完成！共下载 {len(downloaded_files)} 个文件")
    except KeyboardInterrupt:
        print(f"\n⚠️  用户中断了爬取过程")
    except Exception as e:
        print(f"\n❌ 爬取过程中出错: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()

