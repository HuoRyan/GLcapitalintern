import os
import re
import tempfile
from pathlib import Path
import pandas as pd
import shutil
from openpyxl import load_workbook

def extract_mobile(cell):
    """
    如果 cell 中存在连续 11 位并且以 1 开头的数字，则返回该数字；否则返回 None。
    同时处理带有 "86" 或 "(86)" 前缀的号码。
    """
    if pd.isna(cell):
        return None
    s = str(cell).strip()

    # 尝试去除 "86" 或 "(86)" 前缀
    s = re.sub(r'^\s*(\+?86|\(86\))\s*[-—–]*\s*', '', s)

    # 移除所有非数字字符
    s_cleaned = re.sub(r"\D", "", s)

    # 检查剩余的数字是否是 11 位且以 1 开头
    return s_cleaned if len(s_cleaned) == 11 and s_cleaned.startswith("1") else None

def extract_phone_number(cell):
    """
    提取电话号码（包括手机和固话）
    """
    if pd.isna(cell):
        return None
    
    s = str(cell).strip()
    if not s or s == 'nan':
        return None
    
    # 首先尝试提取手机号
    mobile = extract_mobile(cell)
    if mobile:
        return mobile
    
    # 如果不是手机号，检查是否是固话或其他电话格式
    # 移除常见的分隔符，保留数字和连字符
    cleaned = re.sub(r'[^\d\-\+\(\)]', '', s)
    
    # 检查是否包含足够的数字
    digits_only = re.sub(r'\D', '', cleaned)
    if len(digits_only) >= 7:  # 至少7位数字
        return s  # 返回原始格式的电话号码
    
    return None

def is_chinese_name(s):
    """
    检查字符串是否为有效的中文姓名（1到6个汉字）。
    Returns the cleaned Chinese name string if valid, otherwise None.
    """
    if pd.isna(s):
        return None
    s_str = str(s).strip()
    chinese_cleaned_s = re.sub(r'[^\u4e00-\u9fff]', '', s_str)
    if bool(re.fullmatch(r"[\u4e00-\u9fff]{1,6}", chinese_cleaned_s)):
        return chinese_cleaned_s
    return None

def is_english_name(s):
    """
    检查字符串是否为有效的英文姓名。
    允许大小写字母、空格、连字符(-)、点(.)。
    Returns the cleaned English name string if valid, otherwise None.
    """
    if pd.isna(s):
        return None
    s_str = str(s).strip()
    
    # Remove any non-alphanumeric, non-space, non-hyphen, non-dot characters
    english_cleaned_s = re.sub(r'[^a-zA-Z\s.-]', '', s_str)
    
    # Check for overall length and valid characters
    if not bool(re.fullmatch(r"[a-zA-Z\s.-]{2,50}", english_cleaned_s)):
        return None
    
    # Check for at least one letter
    if not re.search(r'[a-zA-Z]', english_cleaned_s):
        return None
        
    # More refined check for names
    parts = english_cleaned_s.strip().split()
    if len(parts) >= 2:
        # Check if at least one part is capitalized (common for names)
        if any(part and part[0].isupper() for part in parts):
            return english_cleaned_s.strip()
    
    # Option 2: A single capitalized word
    if len(parts) == 1 and parts[0].istitle() and len(parts[0]) > 1:
        return english_cleaned_s.strip()
        
    return None

def extract_year_from_name(name_string):
    """
    从文件名或Sheet名中提取四位年份数字（2005-2025之间）。
    """
    if pd.isna(name_string):
        return None
    
    s = str(name_string)
    years_raw = re.findall(r'(?<!\d)(20[0-2][0-9])(?!\d)', s) 
    
    valid_years = []
    for year_str in years_raw:
        try:
            year_int = int(year_str)
            if 2005 <= year_int <= 2025:
                valid_years.append(year_int)
        except ValueError:
            pass
    
    # 如果找到多个有效年份，取最大的
    if valid_years:
        return max(valid_years)
    return None

# 关键词列表
name_keys = ["姓名", "名字", "name", "full name", "english name", "first name", "last name","中文名", "name-c", "name-e"]
phone_keys = [ "手机", "mobile",'cell phone','移动电话','联系方式', "tel", "moblie"]  # 注意包含拼写错误的moblie
dept_keys = ["部门", "dep", "department",'sba','division','dvision','bu','function','divison','TA', "dept"]
pos_keys = ["职务", "职位", "岗位",'position', "title", "经理", "销售",'职能',"designation"]
loc_keys = ["地点", "驻地", "location", "loc","工作地",'office','城市']

def find_multiple_headers_corrected(df_full_sheet, header_row_idx):
    """
    修正版的多表头识别函数，确保能识别出所有区域包括区域3
    """
    if header_row_idx >= df_full_sheet.shape[0]:
        return []
    
    header_row = df_full_sheet.iloc[header_row_idx].astype(str).str.lower()
    
    # 寻找所有包含dep关键词的列
    dep_columns = []
    for col_idx, cell_content in enumerate(header_row):
        if any(dept_key in cell_content for dept_key in dept_keys):
            dep_columns.append(col_idx)
    
    print(f"    找到dep关键词的列: {dep_columns}")
    
    if not dep_columns:
        # 如果没有找到dep关键词，将整行作为一个区域处理
        return [(0, df_full_sheet.shape[1] - 1)]
    
    # 修正的区域分割逻辑 - 正确处理多个dep列
    header_regions = []
    
    if len(dep_columns) == 1:
        # 只有一个dep列的情况
        dep_col = dep_columns[0]
        remaining_cols = df_full_sheet.shape[1] - dep_col - 1
        if remaining_cols >= 4:  # 如果后面还有至少4列，分成两个区域
            mid_point = dep_col + (remaining_cols // 2)
            header_regions = [(0, mid_point), (mid_point + 1, df_full_sheet.shape[1] - 1)]
        else:
            header_regions = [(0, df_full_sheet.shape[1] - 1)]
    
    elif len(dep_columns) == 2:
        # 两个dep列的情况
        header_regions = [
            (0, dep_columns[1] - 1),
            (dep_columns[1], df_full_sheet.shape[1] - 1)
        ]
    
    elif len(dep_columns) >= 3:
        # 三个或更多dep列的情况 - 这是关键修正
        for i in range(len(dep_columns)):
            if i == 0:
                # 第一个区域：从0到第二个dep列之前
                start_col = 0
                end_col = dep_columns[1] - 1
            else:
                # 后续区域：从当前dep列到下一个dep列之前（或到最后）
                start_col = dep_columns[i]
                if i < len(dep_columns) - 1:
                    end_col = dep_columns[i + 1] - 1
                else:
                    end_col = df_full_sheet.shape[1] - 1
            
            # 确保区域有效
            if start_col <= end_col and end_col < df_full_sheet.shape[1]:
                header_regions.append((start_col, end_col))
    
    print(f"    识别出的表头区域: {header_regions}")
    return header_regions

def process_single_header_region_corrected(df_full_sheet, header_row_idx, start_col, end_col, sheet_info_t, region_idx, sheet_name):
    """
    修正版的单个表头区域处理函数，按照原程序格式输出
    """
    print(f"      处理表头区域{region_idx}: 列 {start_col} 到 {end_col}")
    
    # 在该区域内寻找各种列
    region_header = df_full_sheet.iloc[header_row_idx, start_col:end_col+1].astype(str).str.lower()
    
    found_column_indices = {
        "name_cols": [],
        "phone_col": None,
        "dept_col": None,
        "pos_col": None,
        "loc_col": None
    }
    
    for local_idx, cell_content in enumerate(region_header):
        global_col_idx = start_col + local_idx
        
        if any(name_key in cell_content for name_key in name_keys):
            found_column_indices["name_cols"].append(global_col_idx)
        if any(phone_key in cell_content for phone_key in phone_keys):
            if found_column_indices["phone_col"] is None:
                found_column_indices["phone_col"] = global_col_idx
        if any(dept_key in cell_content for dept_key in dept_keys):
            if found_column_indices["dept_col"] is None:
                found_column_indices["dept_col"] = global_col_idx
        if any(pos_key in cell_content for pos_key in pos_keys):
            if found_column_indices["pos_col"] is None:
                found_column_indices["pos_col"] = global_col_idx
        if any(loc_key in cell_content for loc_key in loc_keys):
            if found_column_indices["loc_col"] is None:
                found_column_indices["loc_col"] = global_col_idx
    
    print(f"        区域内找到的列: {found_column_indices}")
    
    # 如果没有找到明确的姓名列，尝试在该区域内寻找包含姓名数据的列
    if not found_column_indices["name_cols"]:
        for col_idx in range(start_col, end_col + 1):
            if col_idx < df_full_sheet.shape[1]:
                # 检查该列是否包含姓名数据
                name_count = 0
                for row_idx in range(header_row_idx + 1, min(header_row_idx + 10, df_full_sheet.shape[0])):
                    cell_value = df_full_sheet.iloc[row_idx, col_idx]
                    if is_chinese_name(cell_value) or is_english_name(cell_value):
                        name_count += 1
                
                if name_count >= 2:  # 如果该列有2个或以上的姓名，认为是姓名列
                    found_column_indices["name_cols"].append(col_idx)
                    if len(found_column_indices["name_cols"]) >= 2:  # 最多找两个姓名列
                        break
    
    # 如果没有找到明确的电话列，尝试在该区域内寻找包含电话数据的列
    if found_column_indices["phone_col"] is None:
        for col_idx in range(start_col, end_col + 1):
            if col_idx < df_full_sheet.shape[1]:
                # 检查该列是否包含电话数据
                phone_count = 0
                for row_idx in range(header_row_idx + 1, min(header_row_idx + 10, df_full_sheet.shape[0])):
                    cell_value = df_full_sheet.iloc[row_idx, col_idx]
                    if extract_phone_number(cell_value):  # 使用更宽松的电话号码检测
                        phone_count += 1
                
                if phone_count >= 1:  # 如果该列有1个或以上的电话，认为是电话列
                    found_column_indices["phone_col"] = col_idx
                    break
    
    # 处理数据行
    extracted_data = []
    
    if found_column_indices["name_cols"] or found_column_indices["phone_col"] is not None:
        name_col_idx_primary = found_column_indices["name_cols"][0] if found_column_indices["name_cols"] else None
        name_col_idx_secondary = found_column_indices["name_cols"][1] if len(found_column_indices["name_cols"]) > 1 else None
        phone_col_idx = found_column_indices["phone_col"]
        dept_col_idx = found_column_indices["dept_col"]
        pos_col_idx = found_column_indices["pos_col"]
        loc_col_idx = found_column_indices["loc_col"]
        
        # 寻找该区域的部门信息
        region_dept = None
        # 首先在部门列中寻找
        if dept_col_idx is not None:
            for row_idx in range(header_row_idx + 1, df_full_sheet.shape[0]):
                dept_value = str(df_full_sheet.iloc[row_idx, dept_col_idx]).strip()
                if dept_value and dept_value != 'nan' and len(dept_value) > 1:
                    region_dept = dept_value
                    break
        
        # 如果部门列没有找到，在该区域的第一列寻找部门信息
        if region_dept is None:
            for row_idx in range(header_row_idx + 1, df_full_sheet.shape[0]):
                first_col_value = str(df_full_sheet.iloc[row_idx, start_col]).strip()
                if first_col_value and first_col_value != 'nan' and len(first_col_value) > 1:
                    # 检查是否包含部门相关的中文字符
                    if any(char in first_col_value for char in ['部', '室', '组', '科', '处', '司', '院', '中心']):
                        region_dept = first_col_value
                        break
        
        # 如果还是没找到，尝试从sheet名称推断部门
        if region_dept is None:
            sheet_dept_mapping = {
                'Supporting': '总经理室',
                'Pharmaceuticals': '影像部', 
                'RCC': '呼吸部',
                'Syneture': '缝线部',
                'Patient Care': '病人护理部',
                'Medical': '常需部',
                'Surgical': '外科部',
                'Valleylab': 'Valleylab部',
                'IO': 'IO部',
                'Distribution Sales': '经销商销售部'
            }
            region_dept = sheet_dept_mapping.get(sheet_name, f'{sheet_name}部')
        
        print(f"        区域部门: {region_dept}")
        
        data_rows_start_idx = header_row_idx + 1
        current_dept = region_dept
        
        for r_abs_idx in range(data_rows_start_idx, df_full_sheet.shape[0]):
            current_name = None
            current_phone = None
            current_position = ""
            current_location = ""
            
            # 检查第一列是否有新的部门信息
            first_col_value = str(df_full_sheet.iloc[r_abs_idx, start_col]).strip()
            if first_col_value and first_col_value != 'nan' and len(first_col_value) > 1:
                if any(char in first_col_value for char in ['部', '室', '组', '科', '处', '司', '院', '中心']):
                    current_dept = first_col_value
            
            # 提取姓名（优先中文名）
            if name_col_idx_primary is not None and name_col_idx_primary < df_full_sheet.shape[1]:
                original_name_cell_content_primary = df_full_sheet.iloc[r_abs_idx, name_col_idx_primary]
                current_name = is_chinese_name(original_name_cell_content_primary)
                if current_name is None:
                    current_name = is_english_name(original_name_cell_content_primary)
            
            # 如果第一个姓名列没有找到有效姓名，尝试第二个姓名列
            if current_name is None and name_col_idx_secondary is not None and name_col_idx_secondary < df_full_sheet.shape[1]:
                original_name_cell_content_secondary = df_full_sheet.iloc[r_abs_idx, name_col_idx_secondary]
                current_name = is_chinese_name(original_name_cell_content_secondary)
                if current_name is None:
                    current_name = is_english_name(original_name_cell_content_secondary)
            
            # 提取电话（使用更宽松的检测）
            if phone_col_idx is not None and phone_col_idx < df_full_sheet.shape[1]:
                original_phone_cell_content = df_full_sheet.iloc[r_abs_idx, phone_col_idx]
                current_phone = extract_phone_number(original_phone_cell_content)
            
            # 提取职位
            if pos_col_idx is not None and pos_col_idx < df_full_sheet.shape[1]:
                pos_cell_content = str(df_full_sheet.iloc[r_abs_idx, pos_col_idx]).strip()
                if pos_cell_content and pos_cell_content != 'nan':
                    current_position = pos_cell_content
            
            # 提取地点
            if loc_col_idx is not None and loc_col_idx < df_full_sheet.shape[1]:
                loc_cell_content = str(df_full_sheet.iloc[r_abs_idx, loc_col_idx]).strip()
                if loc_cell_content and loc_cell_content != 'nan':
                    current_location = loc_cell_content
            
            # 修改条件：只要有姓名就保存记录（不强制要求手机号）
            if current_name and current_phone:
                # 按照原程序的格式创建记录
                record = {
                    "公司": "",  # 稍后填充
                    "姓名": current_name,
                    "部门": current_dept or "",
                    "职务": current_position,
                    "驻地": current_location,
                    "手机": current_phone,
                    "入司时间": "",
                    "信息时效": sheet_info_t or "",
                    "沟通记录": "",
                    "信息更新": "",
                    "备注": ""
                }
                extracted_data.append(record)
    
    print(f"        区域提取到 {len(extracted_data)} 条记录")
    return extracted_data

def process_excel_file_with_multiple_headers_corrected(input_file_path, company_name="泰科医疗", default_info_t="2010", output_file_path=None):
    """
    修正版的主处理函数：使用多表头识别逻辑处理Excel文件，按原程序格式输出
    """
    input_excel_file = Path(input_file_path)
    
    if not input_excel_file.exists():
        print(f"错误：文件不存在 {input_file_path}")
        return None
    
    print(f"开始处理文件: {input_excel_file.name}")
    
    # 存储所有提取的数据
    all_extracted_data = []
    invalid_sheets_summary = []
    
    try:
        # 读取Excel文件
        book = pd.ExcelFile(str(input_excel_file))
    except Exception as e:
        print(f"无法读取文件: {input_excel_file.name}，错误: {e}")
        return None

    for sheet in book.sheet_names:
        print(f"    正在处理 Sheet: {sheet}")
        
        # 提取年份作为信息时效
        sheet_info_t = None
        extracted_year_from_filename = extract_year_from_name(input_excel_file.name)
        extracted_year_from_sheetname = extract_year_from_name(sheet)
        
        if extracted_year_from_filename:
            sheet_info_t = str(extracted_year_from_filename)
        elif extracted_year_from_sheetname:
            sheet_info_t = str(extracted_year_from_sheetname)
        else:
            sheet_info_t = default_info_t
        
        print(f"      本表格的信息时效: {sheet_info_t}")

        try:
            df_full_sheet = pd.read_excel(
                str(input_excel_file),
                sheet_name=sheet,
                header=None,
                dtype=str
            ).fillna("")

            # 寻找表头行
            header_row = None
            preview = df_full_sheet.head(10).copy()
            
            # 优先寻找包含多个dep关键词的行
            max_dep_count = 0
            best_header_row = None
            
            for i in range(min(10, preview.shape[0])):
                row = preview.iloc[i].astype(str).str.lower()
                
                # 计算该行包含的dep关键词数量
                dep_count = 0
                for cell_content in row:
                    if any(dept_key in cell_content for dept_key in dept_keys):
                        dep_count += 1
                
                # 检查是否包含其他关键词
                has_name_key = any(any(k in cell_content for k in name_keys) for cell_content in row)
                has_phone_key = any(any(k in cell_content for k in phone_keys) for cell_content in row)
                
                # 如果这行有更多的dep关键词，或者有其他关键词，认为是更好的表头行
                if dep_count > max_dep_count or (dep_count > 0 and (has_name_key or has_phone_key)):
                    max_dep_count = dep_count
                    best_header_row = i
                    if dep_count >= 2:  # 如果找到有2个或以上dep关键词的行，优先选择
                        header_row = i
                        break
            
            # 如果没有找到多dep关键词的行，使用最佳候选行
            if header_row is None and best_header_row is not None:
                header_row = best_header_row
            
            # 如果还是没有找到，假设第2行是表头
            if header_row is None:
                header_row = 2 if df_full_sheet.shape[0] > 2 else 0
                print(f"      使用默认表头行: 第 {header_row} 行")
            else:
                print(f"      找到表头行: 第 {header_row} 行 (包含{max_dep_count}个dep关键词)")
            
            # 使用修正的多表头识别逻辑
            if header_row is not None:
                # 识别多个表头区域
                header_regions = find_multiple_headers_corrected(df_full_sheet, header_row)
                
                if header_regions:
                    sheet_has_valid_data = False
                    
                    # 处理每个表头区域
                    for region_idx, (start_col, end_col) in enumerate(header_regions, 1):
                        region_data = process_single_header_region_corrected(
                            df_full_sheet, header_row, start_col, end_col, sheet_info_t, region_idx, sheet
                        )
                        
                        if region_data:
                            all_extracted_data.extend(region_data)
                            sheet_has_valid_data = True
                    
                    if sheet_has_valid_data:
                        print(f"      Sheet {sheet} 处理完成")
                    else:
                        invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (未找到有效数据)")
                        print(f"      Sheet {sheet} 未找到有效数据")
                else:
                    invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (未识别到表头区域)")
                    print(f"      Sheet {sheet} 未识别到表头区域")
            else:
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (未找到表头行)")
                print(f"      Sheet {sheet} 未找到表头行")

        except Exception as e:
            invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (处理时出错: {e})")
            print(f"      Sheet {sheet} 处理时出错: {e}")

    # 输出结果
    print(f"\n处理完成！")
    print(f"总共提取到 {len(all_extracted_data)} 条有效记录")

    if all_extracted_data:
        # 转换为DataFrame并按照原程序格式处理
        df_new_data = pd.DataFrame(all_extracted_data)
        df_new_data["公司"] = company_name
        df_new_data["信息时效"] = df_new_data["信息时效"].replace('', default_info_t)
        df_new_data["手机"] = df_new_data["手机"].astype(str)
        
        # 去重处理（按手机号去重，保留最新的记录）
        final_df = df_new_data.drop_duplicates(subset=["手机"], keep="first")
        
        # 确保列顺序符合原程序格式
        target_cols = ["公司", "姓名", "部门", "职务", "驻地", "手机",
                       "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
        for col in target_cols:
            if col not in final_df.columns:
                final_df[col] = ""
        final_df = final_df[target_cols]
        
        # 统计部门信息
        dept_stats = final_df['部门'].value_counts()
        print(f"\n部门统计:")
        for dept, count in dept_stats.items():
            print(f"  {dept}: {count} 条记录")
        
        # 统计有部门信息的记录数
        has_dept_count = final_df['部门'].notna().sum()
        print(f"\n有部门信息的记录数: {has_dept_count}")
        print(f"有部门信息的记录比例: {has_dept_count/len(final_df)*100:.1f}%")
        
        # 保存结果
        if output_file_path is None:
            output_file_path = f"/home/ubuntu/{company_name}_最终修正版.xlsx"
        
        final_df.to_excel(output_file_path, index=False)
        print(f"\n结果已保存到: {output_file_path}")
        
        # 显示前几条记录作为示例
        print(f"\n前5条记录示例:")
        print(final_df.head().to_string())
        
        return final_df

    if invalid_sheets_summary:
        print(f"\n无效Sheet汇总:")
        for invalid_info in invalid_sheets_summary:
            print(f"  {invalid_info}")
    
    return None

# 主程序入口
if __name__ == "__main__":
    # 示例用法
    input_file = "/home/ubuntu/upload/2010-08-03泰科list.xls"
    company_name = "泰科医疗"
    default_info_t = "2010"
    output_file = f"/home/ubuntu/{company_name}_最终修正版.xlsx"
    
    result = process_excel_file_with_multiple_headers_corrected(
        input_file, company_name, default_info_t, output_file
    )
    
    if result is not None:
        print("\n程序执行成功！")
    else:
        print("\n程序执行失败！")

