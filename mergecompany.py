import os
import re
import pandas as pd
from pathlib import Path
from difflib import SequenceMatcher
import jieba
from collections import defaultdict
import shutil
import tkinter as tk
from tkinter import messagebox, simpledialog

def clean_company_name(name):
    """
    清理公司名称，去除常见的后缀和前缀
    """
    # 去除文件扩展名
    name = name.replace('.xlsx', '').replace('.xls', '')
    
    # 常见的公司后缀
    suffixes = [
        '有限公司', '股份有限公司', '有限责任公司', '集团有限公司', 
        '科技有限公司', '医疗科技有限公司', '贸易有限公司',
        '投资有限公司', '控股有限公司', '实业有限公司',
        '生物科技有限公司', '医疗器械有限公司',
        'Co.,Ltd', 'Co.Ltd', 'Ltd', 'Inc', 'Corp', 'Corporation',
        '公司', '集团', '企业', '中心', '医院', '研究所'
    ]
    
    # 常见的地区前缀
    prefixes = [
        '北京', '上海', '广州', '深圳', '杭州', '苏州', '南京', '武汉',
        '成都', '西安', '重庆', '天津', '青岛', '大连', '厦门', '长春',
        '郑州', '长沙', '济南', '合肥', '福州', '昆明', '贵阳', '南昌',
        '中国', '美国', '德国', '日本', '韩国', '英国', '法国', '意大利',
        '瑞士', '荷兰', '丹麦', '瑞典', '芬兰', '挪威', '澳大利亚'
    ]
    
    original_name = name
    
    # 去除后缀
    for suffix in sorted(suffixes, key=len, reverse=True):
        if name.endswith(suffix):
            name = name[:-len(suffix)]
            break
    
    # 去除前缀（地区名）
    for prefix in prefixes:
        if name.startswith(prefix):
            name = name[len(prefix):]
            break
    
    # 去除括号内容
    name = re.sub(r'\([^)]*\)', '', name)
    name = re.sub(r'（[^）]*）', '', name)
    
    # 去除特殊字符和空格
    name = re.sub(r'[^\w\u4e00-\u9fff]', '', name)
    
    return name.strip() if name.strip() else original_name

def calculate_similarity(name1, name2):
    """
    计算两个公司名称的相似度
    """
    # 清理名称
    clean1 = clean_company_name(name1)
    clean2 = clean_company_name(name2)
    
    # 如果清理后的名称相同，相似度为1
    if clean1 == clean2:
        return 1.0
    
    # 使用SequenceMatcher计算相似度
    similarity = SequenceMatcher(None, clean1, clean2).ratio()
    
    # 检查是否一个是另一个的子串
    if clean1 in clean2 or clean2 in clean1:
        similarity = max(similarity, 0.8)
    
    # 检查是否有共同的核心词汇
    words1 = set(jieba.lcut(clean1))
    words2 = set(jieba.lcut(clean2))
    
    if words1 and words2:
        common_words = words1.intersection(words2)
        if common_words:
            word_similarity = len(common_words) / max(len(words1), len(words2))
            similarity = max(similarity, word_similarity * 0.9)
    
    return similarity

def find_similar_companies(file_list, threshold=0.7):
    """
    找出相似的公司名称
    """
    similar_groups = []
    processed = set()
    
    for i, file1 in enumerate(file_list):
        if file1 in processed:
            continue
            
        group = [file1]
        processed.add(file1)
        
        for j, file2 in enumerate(file_list[i+1:], i+1):
            if file2 in processed:
                continue
                
            similarity = calculate_similarity(file1, file2)
            if similarity >= threshold:
                group.append(file2)
                processed.add(file2)
        
        if len(group) > 1:
            similar_groups.append(group)
    
    return similar_groups

def merge_excel_files(file_paths, output_path, merged_company_name):
    """
    合并多个Excel文件的数据
    """
    all_data = []
    
    for file_path in file_paths:
        try:
            # 读取Excel文件
            df = pd.read_excel(file_path, dtype=str)
            
            # 如果文件不为空，添加到合并列表
            if not df.empty:
                # 统一公司名称
                if '公司' in df.columns:
                    df['公司'] = merged_company_name
                
                all_data.append(df)
                print(f"  成功读取: {file_path.name} ({len(df)} 条记录)")
            else:
                print(f"  跳过空文件: {file_path.name}")
                
        except Exception as e:
            print(f"  读取文件失败: {file_path.name}, 错误: {e}")
            continue
    
    if not all_data:
        print(f"  警告: 没有成功读取任何数据")
        return False
    
    # 合并所有数据
    merged_df = pd.concat(all_data, ignore_index=True)
    
    # 去重（基于手机号）
    if '手机' in merged_df.columns:
        original_count = len(merged_df)
        merged_df = merged_df.drop_duplicates(subset=['手机'], keep='first')
        print(f"  去重前: {original_count} 条，去重后: {len(merged_df)} 条")
    
    # 保存合并后的文件
    try:
        merged_df.to_excel(output_path, index=False)
        print(f"  合并文件已保存: {output_path}")
        return True
    except Exception as e:
        print(f"  保存合并文件失败: {e}")
        return False

def create_backup_directory(source_dir):
    """
    创建备份目录
    """
    backup_dir = source_dir.parent / f"{source_dir.name}_backup"
    backup_dir.mkdir(exist_ok=True)
    return backup_dir

def backup_files(file_paths, backup_dir):
    """
    备份原始文件
    """
    for file_path in file_paths:
        try:
            backup_path = backup_dir / file_path.name
            shutil.copy2(file_path, backup_path)
        except Exception as e:
            print(f"备份文件失败: {file_path.name}, 错误: {e}")

def copy_remaining_files(source_dir, output_dir, processed_files):
    """
    复制所有未处理的文件到输出目录
    """
    print(f"\n=== 复制剩余文件到输出目录 ===")
    
    # 获取所有Excel文件
    all_files = []
    for file_path in source_dir.glob('*.xlsx'):
        all_files.append(file_path)
    for file_path in source_dir.glob('*.xls'):
        all_files.append(file_path)
    
    # 找出未处理的文件
    remaining_files = [f for f in all_files if f.name not in processed_files]
    
    print(f"总文件数: {len(all_files)}")
    print(f"已处理文件数: {len(processed_files)}")
    print(f"剩余文件数: {len(remaining_files)}")
    
    copied_count = 0
    for file_path in remaining_files:
        try:
            output_path = output_dir / file_path.name
            shutil.copy2(file_path, output_path)
            copied_count += 1
            print(f"  复制: {file_path.name}")
        except Exception as e:
            print(f"  复制失败: {file_path.name}, 错误: {e}")
    
    print(f"成功复制 {copied_count} 个剩余文件")
    return copied_count

def complete_merge_with_all_files(directory_path, threshold=0.7, interactive=True):
    """
    完整的合并工具：包含合并后的表格、不重复的独立表格、以及用户选择不合并的表格
    """
    directory = Path(directory_path)
    
    # 获取所有Excel文件
    excel_files = []
    for file_path in directory.glob('*.xlsx'):
        excel_files.append(file_path.name)
    for file_path in directory.glob('*.xls'):
        excel_files.append(file_path.name)
    
    print(f"找到 {len(excel_files)} 个Excel文件")
    
    # 找出相似的公司
    similar_groups = find_similar_companies(excel_files, threshold)
    
    print(f"发现 {len(similar_groups)} 组相似的公司")
    
    # 创建备份目录
    backup_dir = create_backup_directory(directory)
    print(f"备份目录: {backup_dir}")
    
    # 创建完整输出目录
    output_dir = directory.parent / f"{directory.name}_complete_output"
    output_dir.mkdir(exist_ok=True)
    print(f"完整输出目录: {output_dir}")
    
    # 记录所有已处理的文件
    processed_files = set()
    
    merged_count = 0
    skipped_count = 0
    
    if similar_groups:
        print(f"\n=== 处理相似公司组 ===")
        
        for i, group in enumerate(similar_groups, 1):
            print(f"\n--- 第 {i} 组相似公司 ({len(group)} 个文件) ---")
            for file_name in group:
                clean_name = clean_company_name(file_name)
                print(f"  - {file_name} -> 清理后: {clean_name}")
            
            # 如果是交互模式，询问用户是否合并
            if interactive:
                # 建议的合并名称（使用最短的清理后名称）
                clean_names = [clean_company_name(f) for f in group]
                suggested_name = min(clean_names, key=len)
                
                root = tk.Tk()
                root.withdraw()
                
                # 询问是否合并
                file_list_str = "\n".join([f"  • {f}" for f in group])
                confirm = messagebox.askyesno(
                    "确认合并", 
                    f"是否合并以下 {len(group)} 个文件？\n\n{file_list_str}\n\n建议合并名称: {suggested_name}"
                )
                
                if not confirm:
                    print(f"  跳过第 {i} 组，文件将单独保留")
                    skipped_count += 1
                    # 不合并的文件稍后会被复制到输出目录
                    continue
                
                # 询问合并后的公司名称
                merged_name = simpledialog.askstring(
                    "输入合并名称",
                    f"请输入合并后的公司名称:",
                    initialvalue=suggested_name
                )
                
                if not merged_name:
                    print(f"  跳过第 {i} 组（未输入名称），文件将单独保留")
                    skipped_count += 1
                    continue
            else:
                # 非交互模式，自动使用最短的清理后名称
                clean_names = [clean_company_name(f) for f in group]
                merged_name = min(clean_names, key=len)
            
            print(f"  合并名称: {merged_name}")
            
            # 备份原始文件
            file_paths = [directory / f for f in group]
            backup_files(file_paths, backup_dir)
            
            # 合并文件
            output_path = output_dir / f"{merged_name}.xlsx"
            success = merge_excel_files(file_paths, output_path, merged_name)
            
            if success:
                merged_count += 1
                # 记录已处理的文件
                processed_files.update(group)
                print(f"  ✓ 第 {i} 组合并成功")
            else:
                print(f"  ✗ 第 {i} 组合并失败，文件将单独保留")
    else:
        print("没有发现需要合并的相似公司")
    
    # 复制所有剩余文件（包括不重复的独立表格和用户选择不合并的表格）
    remaining_count = copy_remaining_files(directory, output_dir, processed_files)
    
    # 统计最终结果
    total_output_files = len(list(output_dir.glob('*.xlsx'))) + len(list(output_dir.glob('*.xls')))
    
    print(f"\n=== 完整处理结果 ===")
    print(f"原始文件总数: {len(excel_files)}")
    print(f"发现相似组数: {len(similar_groups)}")
    print(f"成功合并组数: {merged_count}")
    print(f"跳过合并组数: {skipped_count}")
    print(f"独立文件数量: {remaining_count}")
    print(f"最终输出文件数: {total_output_files}")
    print(f"备份目录: {backup_dir}")
    print(f"完整输出目录: {output_dir}")
    
    # 显示详细统计
    print(f"\n=== 输出目录内容统计 ===")
    print(f"- 合并后的公司文件: {merged_count} 个")
    print(f"- 独立的公司文件: {remaining_count} 个")
    print(f"- 总计: {total_output_files} 个文件")
    
    return {
        'total_input': len(excel_files),
        'similar_groups': len(similar_groups),
        'merged_groups': merged_count,
        'skipped_groups': skipped_count,
        'independent_files': remaining_count,
        'total_output': total_output_files,
        'output_dir': output_dir,
        'backup_dir': backup_dir
    }

def main():
    """
    主函数
    """
    print("=== 完整公司表格合并工具 ===")
    print("输出将包含：合并后的表格 + 不重复的独立表格 + 用户选择不合并的表格")
    
    # 设置目录路径
    directory_path = "C:\\Work\\Tset\\测试combine\\finalresult3"

    # 询问相似度阈值
    root = tk.Tk()
    root.withdraw()
    
    threshold_str = simpledialog.askstring(
        "设置相似度阈值",
        "请输入相似度阈值 (0.0-1.0，推荐0.7):",
        initialvalue="0.7"
    )
    
    try:
        threshold = float(threshold_str) if threshold_str else 0.7
        threshold = max(0.0, min(1.0, threshold))  # 限制在0-1之间
    except:
        threshold = 0.7
    
    print(f"使用相似度阈值: {threshold}")
    
    # 询问是否交互模式
    interactive = messagebox.askyesno(
        "选择模式",
        "是否使用交互模式？\n\n是：每组都会询问是否合并\n否：自动合并所有相似组"
    )
    
    print(f"交互模式: {'是' if interactive else '否'}")
    
    # 执行完整合并
    result = complete_merge_with_all_files(directory_path, threshold, interactive)
    
    # 显示最终结果
    messagebox.showinfo(
        "处理完成",
        f"""完整处理结果：

原始文件: {result['total_input']} 个
相似组数: {result['similar_groups']} 组
成功合并: {result['merged_groups']} 组
独立文件: {result['independent_files']} 个

最终输出: {result['total_output']} 个文件
输出目录: {result['output_dir'].name}

所有文件都已包含在输出目录中！"""
    )

if __name__ == "__main__":
    main()

