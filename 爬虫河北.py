#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
河北省医疗保障局专用爬虫 - 完整版
专为国内网络环境设计，支持地域限制网站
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

class HebeiSpiderComplete:
    """河北省医疗保障局专用爬虫 - 完整版"""
    
    def __init__(self):
        self.session = requests.Session()
        # 设置更真实的国内浏览器请求头
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7',
            'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
            'Accept-Encoding': 'gzip, deflate, br',
            'Connection': 'keep-alive',
            'Upgrade-Insecure-Requests': '1',
            'Sec-Fetch-Dest': 'document',
            'Sec-Fetch-Mode': 'navigate',
            'Sec-Fetch-Site': 'none',
            'Sec-Fetch-User': '?1',
            'Cache-Control': 'max-age=0'
        })
        
        self.base_url = "https://ylbzj.hebei.gov.cn"
        self.list_url_template = "https://ylbzj.hebei.gov.cn/category/67?noTop=1&pageNumber={}"
        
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
    
    def test_connection(self):
        """测试网站连接"""
        print("🔗 测试河北省医疗保障局网站连接...")
        
        test_urls = [
            self.base_url,
            "https://ylbzj.hebei.gov.cn/",
            "http://ylbzj.hebei.gov.cn/"
        ]
        
        for url in test_urls:
            try:
                print(f"   尝试访问: {url}")
                response = self.session.get(url, timeout=10)
                if response.status_code == 200:
                    print(f"✅ 网站可访问！状态码: {response.status_code}")
                    print(f"   响应长度: {len(response.text)} 字符")
                    
                    # 检查是否是正确的页面
                    if '河北' in response.text or '医疗保障' in response.text:
                        print(f"✅ 确认是河北省医疗保障局网站")
                        return True
                    else:
                        print(f"⚠️  页面内容可能不正确")
                        
                elif response.status_code == 403:
                    print(f"❌ 访问被拒绝 (403) - 可能有地域限制")
                elif response.status_code == 404:
                    print(f"❌ 页面不存在 (404)")
                else:
                    print(f"⚠️  状态码: {response.status_code}")
                    
            except requests.exceptions.ConnectionError:
                print(f"❌ 连接失败 - 网络不可达")
            except requests.exceptions.Timeout:
                print(f"❌ 连接超时")
            except Exception as e:
                print(f"❌ 其他错误: {e}")
        
        print(f"\n❌ 无法连接到河北省医疗保障局网站")
        print(f"💡 可能的原因：")
        print(f"   1. 网站有地域访问限制（不允许境外IP）")
        print(f"   2. 需要从中国大陆网络环境访问")
        print(f"   3. 网站暂时维护或故障")
        print(f"   4. 防火墙或网络策略限制")
        
        return False
    
    def safe_request(self, url, timeout=30):
        """安全的HTTP请求"""
        try:
            print(f"    🔗 访问: {url[:80]}...")
            response = self.session.get(url, timeout=timeout)
            response.raise_for_status()
            
            # 自动检测编码
            if response.encoding == 'ISO-8859-1':
                response.encoding = 'utf-8'
            
            print(f"    ✅ 访问成功 ({len(response.text)} 字符)")
            return response
        except Exception as e:
            print(f"    ❌ 访问失败: {e}")
            return None
    
    def get_page_url(self, page_num):
        """构造分页URL"""
        return self.list_url_template.format(page_num)
    
    def extract_notice_links(self, html_content, page_url):
        """提取通知链接"""
        notice_links = []
        soup = BeautifulSoup(html_content, 'html.parser')
        
        # 查找所有链接
        all_links = soup.find_all('a', href=True)
        
        for link in all_links:
            href = link.get('href', '').strip()
            text = link.get_text().strip()
            
            # 检查是否是通知链接
            if self.is_notice_link(text, href):
                full_url = urljoin(page_url, href)
                notice_links.append({
                    'title': text,
                    'url': full_url,
                    'href': href
                })
        
        # 如果没有找到通知链接，尝试其他方法
        if not notice_links:
            print(f"    🔍 未找到标准通知链接，尝试其他方法...")
            
            # 方法2: 查找包含特定class的链接
            for class_name in ['title', 'news-title', 'article-title', 'list-title']:
                class_links = soup.find_all('a', class_=re.compile(class_name, re.I))
                for link in class_links:
                    href = link.get('href', '').strip()
                    text = link.get_text().strip()
                    if len(text) > 8 and href:
                        full_url = urljoin(page_url, href)
                        notice_links.append({
                            'title': text,
                            'url': full_url,
                            'href': href
                        })
            
            # 方法3: 查找列表项中的链接
            list_items = soup.find_all(['li', 'tr', 'div'])
            for item in list_items:
                link = item.find('a', href=True)
                if link:
                    href = link.get('href', '').strip()
                    text = link.get_text().strip()
                    if len(text) > 8 and href and not any(skip in text for skip in ['首页', '下一页', '上一页']):
                        full_url = urljoin(page_url, href)
                        notice_links.append({
                            'title': text,
                            'url': full_url,
                            'href': href
                        })
        
        # 去重
        unique_links = []
        seen_urls = set()
        for link in notice_links:
            if link['url'] not in seen_urls:
                seen_urls.add(link['url'])
                unique_links.append(link)
        
        return unique_links[:20]  # 限制每页最多20个链接
    
    def is_notice_link(self, text, href):
        """判断是否是通知链接"""
        # 检查文本是否包含通知关键字
        notice_keywords = ['关于', '通知', '公告', '转发', '发布', '印发', '征求', '公示', '办法', '规定', '意见']
        if not any(keyword in text for keyword in notice_keywords):
            return False
        
        # 检查文本长度（通知标题通常较长）
        if len(text) < 8:
            return False
        
        # 过滤掉不相关的链接
        skip_keywords = ['首页', '下一页', '上一页', '尾页', '返回', '更多', '详情', '搜索', '导航', '登录', '注册']
        if any(keyword in text for keyword in skip_keywords):
            return False
        
        # 检查href是否看起来像详情页链接
        if href.startswith('javascript:') or href.startswith('#'):
            return False
        
        return True
    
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
        
        # 方法2: 查找JavaScript中的文件路径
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
        download_keywords = ['附件', '下载', '文件', '资料', '材料', '表格', '模板']
        for keyword in download_keywords:
            download_areas = soup.find_all(['div', 'p', 'span', 'td'], string=re.compile(keyword))
            for area in download_areas:
                # 在该区域及其父级元素中查找链接
                for parent in [area, area.parent, area.parent.parent if area.parent else None]:
                    if parent:
                        for link in parent.find_all('a', href=True):
                            href = link.get('href', '').strip()
                            if any(ext in href.lower() for ext in self.target_extensions):
                                file_url = urljoin(notice_url, href)
                                files.append({
                                    'url': file_url,
                                    'name': link.get_text().strip() or os.path.basename(href),
                                    'source': f'download_area_{keyword}',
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
                    print(f"        ⚠️  文件过大 ({file_size / 1024 / 1024:.1f}MB)，跳过")
                    return False
            
            # 下载文件
            with open(filepath, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
            
            file_size = os.path.getsize(filepath)
            print(f"        ✅ 下载成功 ({file_size} bytes)")
            return True
            
        except Exception as e:
            print(f"        ❌ 下载失败: {e}")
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
        print("🏥 河北省医疗保障局专用爬虫 - 完整版")
        print("=" * 60)
        print("⚠️  注意：此网站需要从中国大陆网络环境访问")
        print("=" * 60)
        
        # 测试网站连接
        if not self.test_connection():
            print("\n🔧 故障排除建议：")
            print("   1. 确保您在中国大陆网络环境下运行此程序")
            print("   2. 关闭VPN或代理服务")
            print("   3. 检查防火墙设置")
            print("   4. 稍后重试")
            print("\n📋 如果您在国内网络环境下仍无法访问，请联系网站管理员")
            return []
        
        # 选择下载文件夹
        download_dir = self.choose_download_folder()
        if not download_dir:
            print("❌ 未选择下载文件夹")
            return []
        
        # 创建子文件夹
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        subfolder = os.path.join(download_dir, f"hebei_files_{timestamp}")
        os.makedirs(subfolder, exist_ok=True)
        print(f"📁 下载文件夹: {subfolder}")
        
        downloaded_files = []
        
        # 爬取每一页
        for page in range(1, max_pages + 1):
            print(f"\n📄 正在爬取第 {page} 页...")
            self.stats['pages_crawled'] += 1
            
            # 获取页面URL
            page_url = self.get_page_url(page)
            
            # 获取页面内容
            response = self.safe_request(page_url)
            if not response:
                print(f"    ❌ 无法获取第{page}页内容")
                continue
            
            # 提取通知链接
            notice_links = self.extract_notice_links(response.text, page_url)
            print(f"    📋 发现 {len(notice_links)} 个通知")
            self.stats['notices_found'] += len(notice_links)
            
            if not notice_links:
                print(f"    ⚠️  第{page}页没有找到通知链接")
                if page == 1:
                    print(f"    💡 可能需要调整通知链接识别规则")
                    # 保存页面内容用于调试
                    debug_file = os.path.join(subfolder, f"debug_page_{page}.html")
                    with open(debug_file, 'w', encoding='utf-8') as f:
                        f.write(response.text)
                    print(f"    💾 页面内容已保存到: {debug_file}")
                break
            
            # 检查每个通知
            for i, notice in enumerate(notice_links, 1):
                print(f"\n  🔍 检查通知 {i}/{len(notice_links)}: {notice['title'][:50]}...")
                self.stats['notices_checked'] += 1
                
                # 获取通知详情页
                notice_response = self.safe_request(notice['url'])
                if not notice_response:
                    continue
                
                # 提取文件链接
                files = self.extract_files_from_notice(notice_response.text, notice['url'])
                
                if files:
                    print(f"      📎 发现 {len(files)} 个文件")
                    self.stats['files_found'] += len(files)
                    
                    for j, file_info in enumerate(files, 1):
                        print(f"        📥 文件 {j}: {file_info['name'][:40]}...")
                        print(f"            来源: {file_info['source']}")
                        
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
                            print(f"        ⏭️  文件已存在，跳过")
                            self.stats['files_skipped'] += 1
                            continue
                        
                        # 下载文件
                        if self.download_file(file_info['url'], filepath):
                            # 如果是ZIP文件，检查内容
                            if filepath.lower().endswith('.zip'):
                                if self.check_zip_contains_target(filepath):
                                    print(f"        ✅ ZIP文件包含目标文件，保留")
                                    downloaded_files.append({
                                        'local_path': filepath,
                                        'url': file_info['url'],
                                        'title': file_info['name'],
                                        'notice_title': notice['title'],
                                        'source': file_info['source']
                                    })
                                    self.stats['files_downloaded'] += 1
                                else:
                                    print(f"        ❌ ZIP文件不包含目标文件，删除")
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
                    print(f"      ⚪ 未发现文件")
        
        # 显示统计结果
        print(f"\n🎉 爬取完成！")
        print(f"📊 统计信息:")
        print(f"   页面数: {self.stats['pages_crawled']}")
        print(f"   通知数: {self.stats['notices_found']} (检查了 {self.stats['notices_checked']} 个)")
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
    spider = HebeiSpiderComplete()
    
    print("🏥 河北省医疗保障局专用爬虫 - 完整版")
    print("=" * 60)
    print("⚠️  重要提示：")
    print("   此网站需要从中国大陆网络环境访问")
    print("   请确保您没有使用VPN或代理服务")
    print("=" * 60)
    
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

