#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
北京医保局爬虫 - 适配新网站HTML结构
专门针对 https://ybj.beijing.gov.cn/zczxs/2020_hcgga/ 网站
"""

import requests
import os
import time
import random
from bs4 import BeautifulSoup
from urllib.parse import urljoin
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

def create_robust_session():
    """
    创建一个更稳定的requests会话
    """
    session = requests.Session()
    
    # 设置重试策略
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

def safe_request(session, url, timeout=30, max_retries=3):
    """
    安全的网络请求函数，带有重试机制
    """
    for attempt in range(max_retries):
        try:
            print(f"    尝试请求 (第{attempt + 1}次): {url[:80]}...")
            time.sleep(random.uniform(1, 3))
            
            response = session.get(url, timeout=timeout)
            response.encoding = 'utf-8'
            
            if response.status_code == 200:
                print(f"    请求成功")
                return response
            else:
                print(f"    HTTP错误: {response.status_code}")
                
        except requests.exceptions.Timeout:
            print(f"    请求超时 (第{attempt + 1}次)")
            if attempt < max_retries - 1:
                wait_time = (attempt + 1) * 5
                print(f"    等待{wait_time}秒后重试...")
                time.sleep(wait_time)
                
        except requests.exceptions.ConnectionError as e:
            print(f"    连接错误 (第{attempt + 1}次): {e}")
            if attempt < max_retries - 1:
                wait_time = (attempt + 1) * 5
                print(f"    等待{wait_time}秒后重试...")
                time.sleep(wait_time)
                
        except Exception as e:
            print(f"    其他错误 (第{attempt + 1}次): {e}")
            if attempt < max_retries - 1:
                wait_time = (attempt + 1) * 5
                print(f"    等待{wait_time}秒后重试...")
                time.sleep(wait_time)
    
    print(f"    请求最终失败: {url}")
    return None

def extract_beijing_notice_links(soup, base_url):
    """
    专门提取北京医保局网站的通知链接
    根据实际HTML结构进行适配
    """
    notice_links = []
    
    # 方法1: 查找所有包含通知关键字的链接
    for link in soup.find_all('a', href=True):
        text = link.get_text().strip()
        href = link['href']
        
        # 过滤条件：包含通知相关关键字且长度合适
        if (len(text) > 10 and 
            any(keyword in text for keyword in ['关于', '通知', '公告', '转发']) and
            not any(skip in text for skip in ['首页', '下一页', '上一页', '尾页'])):
            
            full_url = urljoin(base_url, href)
            notice_links.append({
                'title': text,
                'url': full_url
            })
    
    # 方法2: 查找特定的列表结构（如果有的话）
    # 根据观察到的HTML结构，通知通常在li标签中
    list_items = soup.find_all('li')
    for li in list_items:
        link = li.find('a', href=True)
        if link:
            text = link.get_text().strip()
            href = link['href']
            
            if (len(text) > 10 and 
                any(keyword in text for keyword in ['关于', '通知', '公告', '转发']) and
                not any(skip in text for skip in ['首页', '下一页', '上一页', '尾页'])):
                
                full_url = urljoin(base_url, href)
                # 避免重复添加
                if not any(notice['url'] == full_url for notice in notice_links):
                    notice_links.append({
                        'title': text,
                        'url': full_url
                    })
    
    return notice_links

def get_beijing_page_url(base_url, page_num):
    """
    构造北京医保局网站的分页URL
    """
    if page_num == 1:
        return f"{base_url}index.html"
    else:
        # 根据观察，北京医保局的分页可能是 index_2.html, index_3.html 等
        return f"{base_url}index_{page_num}.html"

def beijing_crawl(max_pages=5):
    """
    专门针对北京医保局网站的爬虫
    """
    base_url = "https://ybj.beijing.gov.cn/zczxs/2020_hcgga/"
    download_dir = "./beijing_downloads"
    
    # 创建下载目录
    if not os.path.exists(download_dir):
        os.makedirs(download_dir)
    
    session = create_robust_session()
    
    found_files = []
    total_notices = 0
    successful_checks = 0
    failed_checks = 0
    
    print(f"🏥 开始爬取北京医保局耗材通知公告...")
    print(f"🌐 目标网站: {base_url}")
    print("=" * 60)
    
    for page in range(1, max_pages + 1):
        page_url = get_beijing_page_url(base_url, page)
        
        print(f"\n📄 正在爬取第{page}/{max_pages}页")
        print(f"URL: {page_url}")
        
        # 获取页面
        response = safe_request(session, page_url, timeout=30)
        if not response:
            print(f"❌ 第{page}页获取失败，跳过")
            continue
        
        try:
            soup = BeautifulSoup(response.text, 'html.parser')
            
            # 使用专门的函数提取通知链接
            notice_links = extract_beijing_notice_links(soup, base_url)
            
            print(f"✅ 第{page}页找到{len(notice_links)}个通知")
            total_notices += len(notice_links)
            
            # 显示找到的通知标题（前3个）
            for i, notice in enumerate(notice_links[:3], 1):
                print(f"   {i}. {notice['title'][:50]}...")
            
            if len(notice_links) > 3:
                print(f"   ... 还有{len(notice_links) - 3}个通知")
            
            # 检查每个通知
            for i, notice in enumerate(notice_links, 1):
                print(f"\n  🔍 检查通知 {i}/{len(notice_links)}")
                print(f"     标题: {notice['title'][:60]}...")
                
                # 获取通知页面
                notice_response = safe_request(session, notice['url'], timeout=30)
                if not notice_response:
                    print(f"     ❌ 通知页面获取失败")
                    failed_checks += 1
                    continue
                
                successful_checks += 1
                
                # 检查是否包含关键字
                keywords = ['中选', '集采', '采购结果', '中标', '招标结果', '集中带量采购', '联合采购']
                content_text = notice_response.text
                
                if any(keyword in content_text for keyword in keywords):
                    print(f"     ✅ 发现相关关键字")
                    
                    try:
                        notice_soup = BeautifulSoup(notice_response.text, 'html.parser')
                        
                        # 查找附件
                        attachments_found = 0
                        for link in notice_soup.find_all('a', href=True):
                            href = link['href']
                            text = link.get_text().strip()
                            
                            # 检查文件类型
                            file_extensions = ['.pdf', '.xlsx', '.xls', '.doc', '.docx', '.zip', '.rar']
                            if any(ext in href.lower() for ext in file_extensions):
                                # 检查文件名是否包含相关关键字
                                if (any(keyword in text for keyword in ['中选', '集采', '采购', '中标', '招标', '结果', '清单', '目录']) or
                                    any(keyword in href for keyword in ['中选', '集采', '采购', '中标', '招标'])):
                                    
                                    file_url = urljoin(notice['url'], href)
                                    found_files.append({
                                        'title': text,
                                        'url': file_url,
                                        'notice': notice['title'],
                                        'notice_url': notice['url']
                                    })
                                    attachments_found += 1
                                    print(f"       📎 找到附件: {text[:40]}...")
                        
                        if attachments_found == 0:
                            print(f"     ℹ️  未找到相关附件")
                            
                    except Exception as e:
                        print(f"     ❌ 解析通知页面失败: {e}")
                else:
                    print(f"     ℹ️  无相关关键字")
                
                # 通知间延迟
                time.sleep(random.uniform(2, 4))
            
            # 页面间延迟
            print(f"\n⏳ 页面完成，等待进入下一页...")
            time.sleep(random.uniform(3, 6))
            
        except Exception as e:
            print(f"❌ 解析第{page}页失败: {e}")
    
    # 显示统计信息
    print(f"\n" + "=" * 60)
    print(f"📊 爬取统计:")
    print(f"   总页数: {max_pages}")
    print(f"   总通知数: {total_notices}")
    print(f"   成功检查: {successful_checks}")
    print(f"   失败检查: {failed_checks}")
    print(f"   找到文件: {len(found_files)}")
    print(f"=" * 60)
    
    # 下载文件
    if found_files:
        print(f"\n📥 开始下载{len(found_files)}个文件...")
        
        download_success = 0
        download_failed = 0
        
        for i, file_info in enumerate(found_files, 1):
            print(f"\n📥 下载进度: {i}/{len(found_files)}")
            print(f"   文件: {file_info['title'][:50]}...")
            
            try:
                # 生成安全的文件名
                filename = file_info['title']
                for char in ['/', '\\', ':', '*', '?', '"', '<', '>', '|']:
                    filename = filename.replace(char, '_')
                
                if len(filename) > 100:
                    filename = filename[:100]
                
                # 确保有扩展名
                if not any(ext in filename.lower() for ext in ['.pdf', '.xlsx', '.xls', '.doc', '.docx']):
                    if '.pdf' in file_info['url'].lower():
                        filename += '.pdf'
                    elif '.xlsx' in file_info['url'].lower():
                        filename += '.xlsx'
                    elif '.xls' in file_info['url'].lower():
                        filename += '.xls'
                    elif '.doc' in file_info['url'].lower():
                        filename += '.doc'
                    else:
                        filename += '.unknown'
                
                filepath = os.path.join(download_dir, filename)
                
                # 检查文件是否已存在
                if os.path.exists(filepath):
                    print(f"   ⏭️  文件已存在，跳过")
                    download_success += 1
                    continue
                
                # 下载文件
                file_response = safe_request(session, file_info['url'], timeout=60)
                if file_response:
                    with open(filepath, 'wb') as f:
                        f.write(file_response.content)
                    
                    file_size = os.path.getsize(filepath)
                    print(f"   ✅ 下载成功: {filename} ({file_size} bytes)")
                    download_success += 1
                else:
                    print(f"   ❌ 下载失败")
                    download_failed += 1
                
                time.sleep(random.uniform(2, 5))
                
            except Exception as e:
                print(f"   ❌ 下载异常: {e}")
                download_failed += 1
        
        print(f"\n" + "=" * 60)
        print(f"📊 下载统计:")
        print(f"   下载成功: {download_success}")
        print(f"   下载失败: {download_failed}")
        print(f"   文件保存在: {download_dir}")
        print(f"=" * 60)
    
    else:
        print(f"\n❌ 未找到任何相关文件")
    
    # 保存结果日志
    log_file = os.path.join(download_dir, 'beijing_crawl_log.txt')
    with open(log_file, 'w', encoding='utf-8') as f:
        f.write(f"北京医保局爬取日志\n")
        f.write(f"爬取时间: {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"目标网站: {base_url}\n")
        f.write(f"爬取页数: {max_pages}\n")
        f.write(f"总通知数: {total_notices}\n")
        f.write(f"成功检查: {successful_checks}\n")
        f.write(f"失败检查: {failed_checks}\n")
        f.write(f"找到文件数: {len(found_files)}\n\n")
        
        f.write("找到的文件列表:\n")
        for i, file_info in enumerate(found_files, 1):
            f.write(f"{i}. {file_info['title']}\n")
            f.write(f"   URL: {file_info['url']}\n")
            f.write(f"   来源: {file_info['notice'][:60]}...\n\n")
    
    print(f"\n📝 详细日志已保存到: {log_file}")
    return found_files

if __name__ == "__main__":
    print("🏥 北京医保局耗材通知公告爬虫")
    print("🌐 专门适配 https://ybj.beijing.gov.cn/zczxs/2020_hcgga/")
    print("=" * 60)
    
    try:
        max_pages_input = input("请输入要爬取的页数 (建议先测试3-5页): ").strip()
        max_pages = int(max_pages_input) if max_pages_input else 5
    except ValueError:
        max_pages = 5
    
    print(f"\n开始爬取，目标页数: {max_pages}")
    
    try:
        beijing_crawl(max_pages=max_pages)
    except KeyboardInterrupt:
        print(f"\n\n⚠️  用户中断爬取")
    except Exception as e:
        print(f"\n\n❌ 程序异常: {e}")
    
    print(f"\n🎉 程序结束")

