import os
import re
import tempfile
import shutil
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
import win32com.client
from tkinter import filedialog, messagebox, simpledialog
import tkinter as tk

def find_excel_files(folder_path):
    """
    在指定文件夹中查找所有Excel文件（.xls和.xlsx）
    """
    excel_files = []
    folder = Path(folder_path)
    
    # 查找.xls文件
    excel_files.extend(folder.glob("*.xls"))
    # 查找.xlsx文件
    excel_files.extend(folder.glob("*.xlsx"))
    
    # 排序以确保处理顺序一致
    excel_files.sort()
    
    return excel_files

def try_open_excel_with_passwords(file_path, passwords):
    """
    尝试用不同密码打开Excel文件
    返回: (是否成功, 工作簿对象, 错误信息)
    """
    excel_app = None
    try:
        excel_app = win32com.client.Dispatch("Excel.Application")
        excel_app.DisplayAlerts = False
        
        for pwd in passwords:
            try:
                wb = excel_app.Workbooks.Open(str(file_path), ReadOnly=True, Password=pwd)
                return True, wb, None
            except Exception as e:
                continue
        
        # 所有密码都失败
        return False, None, "所有密码尝试失败"
        
    except Exception as e:
        return False, None, f"Excel应用程序错误: {e}"

def scan_header_columns(df, max_scan_rows=20):
    """
    扫描前N行，确定姓名和电话列的位置
    返回: (表头行索引, 姓名列索引, 电话列索引)
    """
    print(f"      开始扫描前{max_scan_rows}行，寻找姓名和电话列...")
    
    name_keys = ["姓名", "名字", "name", "full name", "english name", "first name", "last name", "中文名"]
    phone_keys = ["手机", "mobile", 'cell phone', '移动电话', '联系方式', 'mp', 'phone', 'tel']
    
    scan_rows = min(max_scan_rows, len(df))
    
    # 扫描每一行，寻找包含姓名和电话关键词的行
    for i in range(scan_rows):
        row = df.iloc[i]
        name_col_index = None
        phone_col_index = None
        
        # 检查这一行的每一列
        for j, cell in enumerate(row):
            cell_str = str(cell).strip().lower()
            
            # 检查是否包含姓名关键词
            if name_col_index is None and any(key in cell_str for key in name_keys):
                name_col_index = j
                print(f"        在第{i}行第{j}列找到姓名关键词: {cell}")
            
            # 检查是否包含电话关键词
            if phone_col_index is None and any(key in cell_str for key in phone_keys):
                phone_col_index = j
                print(f"        在第{i}行第{j}列找到电话关键词: {cell}")
        
        # 如果在同一行找到了姓名和电话列，认为这是表头行
        if name_col_index is not None and phone_col_index is not None:
            print(f"      ✓ 确定表头行: 第{i}行，姓名列: {name_col_index}，电话列: {phone_col_index}")
            return i, name_col_index, phone_col_index
    
    print(f"      ✗ 在前{scan_rows}行中未找到完整的表头信息")
    return None, None, None

def is_person_data_row(row_data):
    """
    判断是否为人员数据行（无表头格式）
    特征：英文姓名 + 中文姓名 + 手机号的组合
    """
    if len(row_data) < 3:
        return False
    
    col0 = str(row_data[0]).strip()
    col1 = str(row_data[1]).strip()
    col2 = str(row_data[2]).strip()
    
    # 英文姓名模式：首字母大写的两个或多个单词
    english_name_pattern = bool(re.match(r'^[A-Z][a-z]+ [A-Z][a-z]+', col0))
    
    # 中文姓名模式：2-4个汉字
    chinese_name_pattern = bool(re.match(r'^[\u4e00-\u9fff]{2,4}$', col1))
    
    # 手机号模式：11位数字，以1开头
    phone_cleaned = re.sub(r'\D', '', col2)
    phone_pattern = bool(re.match(r'^1[3-9]\d{9}$', phone_cleaned))
    
    return english_name_pattern and chinese_name_pattern and phone_pattern

def find_data_start_row(df):
    """
    找到数据开始的行号（无表头格式）
    """
    for i in range(len(df)):
        row = df.iloc[i]
        if is_person_data_row(row):
            return i
    return None

def detect_table_type(df):
    """
    检测表格类型：优先使用两阶段表头检测
    """
    print(f"      正在检测表格类型...")
    
    # 第一阶段：尝试两阶段表头检测
    header_row, name_col, phone_col = scan_header_columns(df)
    if header_row is not None:
        print(f"      检测结果: 有表头格式（两阶段检测）")
        return 'with_header_v2'
    
    # 第二阶段：检测无表头格式
    data_start_row = find_data_start_row(df)
    if data_start_row is not None:
        print(f"      检测结果: 无表头格式")
        return 'without_header'
    
    print(f"      检测结果: 未知格式")
    return 'unknown'

def infer_column_structure(df, data_start_row):
    """
    基于数据内容推断列结构（无表头格式）
    """
    if data_start_row is None:
        return None
    
    # 分析前几行数据来推断列结构
    sample_rows = df.iloc[data_start_row:data_start_row+min(5, len(df)-data_start_row)]
    
    column_types = {}
    
    for col_idx in range(df.shape[1]):
        col_data = sample_rows.iloc[:, col_idx]
        
        # 分析这一列的数据特征
        english_name_count = 0
        chinese_name_count = 0
        phone_count = 0
        email_count = 0
        extension_count = 0
        
        for value in col_data:
            value_str = str(value).strip()
            
            if re.match(r'^[A-Z][a-z]+ [A-Z][a-z]+', value_str):
                english_name_count += 1
            elif re.match(r'^[\u4e00-\u9fff]{2,4}$', value_str):
                chinese_name_count += 1
            elif re.match(r'^1[3-9]\d{9}$', re.sub(r'\D', '', value_str)):
                phone_count += 1
            elif '@' in value_str and '.' in value_str:
                email_count += 1
            elif re.match(r'^\d{3,5}$', value_str):
                extension_count += 1
        
        # 根据匹配数量确定列类型
        if english_name_count >= 3:
            column_types[col_idx] = 'english_name'
        elif chinese_name_count >= 3:
            column_types[col_idx] = 'chinese_name'
        elif phone_count >= 3:
            column_types[col_idx] = 'phone'
        elif email_count >= 3:
            column_types[col_idx] = 'email'
        elif extension_count >= 3:
            column_types[col_idx] = 'extension'
    
    return column_types

def extract_mobile(cell):
    """提取手机号"""
    if pd.isna(cell):
        return None
    s = str(cell).strip()
    s = re.sub(r'^\s*(\+?86|\(86\))\s*[-—–]*\s*', '', s)
    s_cleaned = re.sub(r'\D', '', s)
    return s_cleaned if len(s_cleaned) == 11 and s_cleaned.startswith('1') else None

def is_chinese_name(s):
    """识别中文姓名"""
    if pd.isna(s):
        return None
    s_str = str(s).strip()
    chinese_cleaned_s = re.sub(r'[^\u4e00-\u9fff]', '', s_str)
    if bool(re.fullmatch(r'[\u4e00-\u9fff]{1,6}', chinese_cleaned_s)):
        return chinese_cleaned_s
    return None

def is_english_name(s):
    """识别英文姓名"""
    if pd.isna(s):
        return None
    s_str = str(s).strip()
    english_cleaned_s = re.sub(r'[^a-zA-Z\s.-]', '', s_str)
    if not bool(re.fullmatch(r'[a-zA-Z\s.-]{2,50}', english_cleaned_s)):
        return None
    if not re.search(r'[a-zA-Z]', english_cleaned_s):
        return None
    parts = english_cleaned_s.strip().split()
    if len(parts) >= 2:
        if any(part and part[0].isupper() for part in parts):
            return english_cleaned_s.strip()
    if len(parts) == 1 and parts[0].istitle() and len(parts[0]) > 1:
        return english_cleaned_s.strip()
    return None

def is_department_header_row(row_data, num_cols):
    """判断是否为部门标题行（改进版）"""
    first_col = str(row_data[0]).strip() if pd.notna(row_data[0]) else ""
    if not first_col or first_col in ['nan', '']:
        return False
    
    # 首先排除明显的人员数据行
    # 检查是否包含手机号模式
    phone_pattern = re.search(r'1[3-9]\d{9}', first_col)
    if phone_pattern:
        return False
    
    # 检查是否为英文姓名格式
    english_name_pattern = re.match(r'^[A-Z][a-z]+ [A-Z][a-z]+', first_col)
    if english_name_pattern:
        return False
    
    # 检查其他列是否为空（放宽条件）
    non_empty_count = 0
    
    for j in range(1, min(num_cols, len(row_data))):
        cell_content = str(row_data[j]).strip() if pd.notna(row_data[j]) else ""
        if cell_content and cell_content != 'nan':
            non_empty_count += 1
    
    # 允许最多2个其他列有内容（更灵活的判断）
    other_cols_mostly_empty = non_empty_count <= 2
    
    # 排除特定模式
    exclude_patterns = ['fax:', 'tel:', 'phone:', '@', '.com', '.cn', 'http', '：']
    first_col_lower = first_col.lower()
    if any(pattern in first_col_lower for pattern in exclude_patterns):
        return False
    
    # 增加部门关键词识别
    department_keywords = ['部门', 'department', 'dept', 'division', 'team', 'group', 
                          'finance', 'hr', 'admin', 'sales', 'marketing', 'it', 'tech',
                          'gm', 'manager', 'director', 'office', 'qa', 'ra', 'endoscopy',
                          'neurovascular', 'cardiology', 'rhythm', 'interventional']
    
    # 如果包含部门关键词，更容易被识别为部门
    has_dept_keyword = any(keyword in first_col_lower for keyword in department_keywords)
    
    if has_dept_keyword and other_cols_mostly_empty:
        return True  # 包含部门关键词且其他列基本为空
    
    # 长度判断：部门名称通常不会太长
    if len(first_col) > 30:
        return False
    
    # 检查是否为纯中文姓名（2-4个汉字），但允许部门相关的中文词汇
    chinese_only = re.match(r'^[\u4e00-\u9fff]+$', first_col)
    if chinese_only:
        # 如果是纯中文，检查是否包含部门相关词汇
        chinese_dept_keywords = ['部', '科', '室', '组', '队', '处', '司', '厅', '局', '院']
        has_chinese_dept = any(keyword in first_col for keyword in chinese_dept_keywords)
        if not has_chinese_dept and len(first_col) <= 4:
            return False  # 可能是人名
    
    # 最终判断：其他列基本为空，且不是明显的非部门内容
    return other_cols_mostly_empty

def clean_department_name(dept_name):
    """清理部门名称（改进版）"""
    if not dept_name:
        return ""
    cleaned = str(dept_name).strip()
    
    # 减少清理的后缀，保留更多信息
    suffixes_to_remove = [".", ":", "："]
    for suffix in suffixes_to_remove:
        if cleaned.endswith(suffix):
            cleaned = cleaned[:-len(suffix)].strip()
    
    return cleaned

def extract_department_from_filename(filename):
    """从文件名中提取可能的部门信息"""
    filename_lower = filename.lower()
    
    # 常见部门关键词
    dept_patterns = {
        'finance': '财务部',
        'hr': '人力资源部', 
        'admin': '行政部',
        'sales': '销售部',
        'marketing': '市场部',
        'it': 'IT部',
        'tech': '技术部',
        'gm': '总经理办公室',
        'shanghai': '上海',
        'beijing': '北京',
        'guangzhou': '广州',
        'shenzhen': '深圳'
    }
    
    for pattern, dept_name in dept_patterns.items():
        if pattern in filename_lower:
            return dept_name
    
    return ""

def process_headerless_table(df_full_sheet, sheet_name, filename):
    """
    处理无表头表格（改进版）
    """
    print(f"      检测到无表头格式，开始处理...")
    
    # 找到数据开始行
    data_start_row = find_data_start_row(df_full_sheet)
    if data_start_row is None:
        return [], f"无法找到有效的人员数据行"
    
    print(f"      数据开始行: 第{data_start_row}行")
    
    # 推断列结构
    column_types = infer_column_structure(df_full_sheet, data_start_row)
    if not column_types:
        return [], f"无法推断列结构"
    
    print(f"      推断的列结构: {column_types}")
    
    # 尝试从文件名提取部门信息
    filename_dept = extract_department_from_filename(filename)
    if filename_dept:
        print(f"      从文件名识别到部门: {filename_dept}")
    
    # 提取数据
    extracted_records = []
    
    for i in range(data_start_row, len(df_full_sheet)):
        row = df_full_sheet.iloc[i]
        
        # 验证是否为有效的人员数据行
        if not is_person_data_row(row):
            continue
        
        # 提取各字段
        english_name = None
        chinese_name = None
        mobile = None
        
        # 提取英文姓名
        english_col = next((col for col, type_ in column_types.items() if type_ == 'english_name'), None)
        if english_col is not None:
            english_name = is_english_name(row[english_col])
        
        # 提取中文姓名
        chinese_col = next((col for col, type_ in column_types.items() if type_ == 'chinese_name'), None)
        if chinese_col is not None:
            chinese_name = is_chinese_name(row[chinese_col])
        
        # 提取手机号
        phone_col = next((col for col, type_ in column_types.items() if type_ == 'phone'), None)
        if phone_col is not None:
            mobile = extract_mobile(row[phone_col])
        
        # 组合姓名
        full_name = None
        if english_name and chinese_name:
            full_name = f"{english_name} {chinese_name}"
        elif english_name:
            full_name = english_name
        elif chinese_name:
            full_name = chinese_name
        
        # 验证必要字段
        if full_name and mobile:
            record = {
                "姓名": full_name,
                "部门": filename_dept,  # 使用从文件名提取的部门信息
                "职务": "",
                "手机": mobile
            }
            extracted_records.append(record)
    
    print(f"      无表头格式处理完成，提取了 {len(extracted_records)} 条记录")
    if filename_dept:
        print(f"      所有记录的部门设置为: {filename_dept}")
    
    return extracted_records, None

def process_header_table_v2(df_full_sheet, sheet_name, filename):
    """
    处理有表头表格（两阶段检测版本）
    """
    print(f"      检测到有表头格式，开始两阶段处理...")
    
    # 第一阶段：确定表头位置和列索引
    header_row_index, name_col_index, phone_col_index = scan_header_columns(df_full_sheet)
    
    if header_row_index is None:
        return [], f"两阶段检测失败：无法确定表头位置"
    
    print(f"      两阶段检测成功: 表头行={header_row_index}, 姓名列={name_col_index}, 电话列={phone_col_index}")
    
    # 第二阶段：按照原有逻辑处理数据（包含部门识别）
    extracted_records = []
    current_department = ""
    filename_dept = extract_department_from_filename(filename)
    
    # 如果从文件名识别到部门，作为默认部门
    if filename_dept:
        current_department = filename_dept
        print(f"      从文件名识别到默认部门: {filename_dept}")
    
    department_found_count = 0
    
    for i in range(header_row_index + 1, len(df_full_sheet)):
        row = df_full_sheet.iloc[i]
        
        # 检查是否为部门标题行（使用改进的算法）
        if is_department_header_row(row, df_full_sheet.shape[1]):
            dept_name = str(row[0]).strip()
            current_department = clean_department_name(dept_name)
            department_found_count += 1
            print(f"        识别到部门: {current_department}")
            continue
        
        # 提取姓名和手机号
        name_cell = row[name_col_index] if name_col_index < len(row) else ""
        phone_cell = row[phone_col_index] if phone_col_index < len(row) else ""
        
        # 处理姓名
        chinese_name = is_chinese_name(name_cell)
        english_name = is_english_name(name_cell)
        
        combined_name = None
        if chinese_name and english_name:
            combined_name = f"{english_name} {chinese_name}"
        elif chinese_name:
            combined_name = chinese_name
        elif english_name:
            combined_name = english_name
        
        # 处理手机号
        mobile = extract_mobile(phone_cell)
        
        # 验证并添加记录
        if combined_name and mobile:
            record = {
                "姓名": combined_name,
                "部门": current_department,
                "职务": "",
                "手机": mobile
            }
            extracted_records.append(record)
    
    print(f"      两阶段处理完成，提取了 {len(extracted_records)} 条记录")
    print(f"      识别到 {department_found_count} 个部门标题行")
    
    return extracted_records, None

def process_single_excel_file(input_excel_file, temp_dir, passwords, all_extracted_data, invalid_sheets_summary):
    """
    处理单个Excel文件（改进版）
    返回: (是否成功处理, 处理的记录数)
    """
    print(f"开始处理文件: {input_excel_file.name}")
    
    # 检查文件类型
    if input_excel_file.suffix.lower() == '.xls':
        # 处理.xls文件，需要转换为.xlsx
        print(f"  正在转换 .xls 文件到 .xlsx: {input_excel_file.name}")
        
        success, wb, error_msg = try_open_excel_with_passwords(input_excel_file, passwords)
        
        if not success:
            invalid_sheets_summary.append(f"{input_excel_file.name} (无法打开或解密: {error_msg})")
            print(f"  跳过文件 {input_excel_file.name} (无法打开或解密: {error_msg})")
            return False, 0
        
        # 转换为.xlsx
        xlsx_path = temp_dir / f"{input_excel_file.stem}.xlsx"
        excel_app = None
        try:
            excel_app = win32com.client.Dispatch("Excel.Application")
            excel_app.DisplayAlerts = False
            wb.SaveAs(str(xlsx_path), FileFormat=51)  # 51 = xlsx
            wb.Close()
            converted_excel_file = xlsx_path
            print(f"  转换完成: {xlsx_path.name}")
        except Exception as e:
            invalid_sheets_summary.append(f"{input_excel_file.name} (转换时出错: {e})")
            print(f"  跳过文件 {input_excel_file.name} (转换时出错: {e})")
            if wb:
                wb.Close()
            return False, 0
        finally:
            if excel_app:
                try:
                    excel_app.Quit()
                except:
                    pass
                del excel_app
    
    elif input_excel_file.suffix.lower() == '.xlsx':
        converted_excel_file = input_excel_file
    else:
        invalid_sheets_summary.append(f"{input_excel_file.name} (不支持的文件类型)")
        return False, 0
    
    # 读取Excel文件
    try:
        book = pd.ExcelFile(str(converted_excel_file))
    except Exception as e:
        invalid_sheets_summary.append(f"{input_excel_file.name} (无法读取文件: {e})")
        print(f"  跳过文件 {input_excel_file.name} (无法读取文件: {e})")
        return False, 0
    
    file_record_count = 0
    
    # 处理每个Sheet
    for sheet in book.sheet_names:
        print(f"    正在处理 Sheet: {sheet}")
        
        try:
            # 处理合并单元格
            workbook_openpyxl = None
            try:
                workbook_openpyxl = load_workbook(filename=str(converted_excel_file))
                sheet_openpyxl = workbook_openpyxl[sheet]
                
                for merged_cell_range in sheet_openpyxl.merged_cells.ranges:
                    min_col, min_row, max_col, max_row = merged_cell_range.bounds
                    merged_value = sheet_openpyxl.cell(row=min_row, column=min_col).value
                    
                    for row in range(min_row, max_row + 1):
                        for col in range(min_col, max_col + 1):
                            sheet_openpyxl.cell(row=row, column=col, value=merged_value)
                
                workbook_openpyxl.save(str(converted_excel_file))
                print(f"      Sheet {sheet}: 合并单元格已填充。")
            
            except Exception as e:
                print(f"      警告: Sheet {sheet} 处理合并单元格时发生错误 ({e})，将跳过合并单元格填充。")
            finally:
                if workbook_openpyxl:
                    workbook_openpyxl.close()
            
            # 读取Sheet数据
            df_full_sheet = pd.read_excel(
                str(converted_excel_file),
                sheet_name=sheet,
                header=None,
                dtype=str
            ).fillna("")
            
            if df_full_sheet.empty:
                print(f"      Sheet {sheet} 为空，跳过。")
                continue
            
            # 检测表格类型并处理（使用改进的两阶段算法）
            table_type = detect_table_type(df_full_sheet)
            
            if table_type == 'with_header_v2':
                extracted_records, error_msg = process_header_table_v2(df_full_sheet, sheet, input_excel_file.name)
            elif table_type == 'without_header':
                extracted_records, error_msg = process_headerless_table(df_full_sheet, sheet, input_excel_file.name)
            else:
                extracted_records = []
                error_msg = "无法识别表格类型"
            
            if error_msg:
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} ({error_msg})")
                print(f"      Sheet {sheet} 处理失败: {error_msg}")
                continue
            
            if extracted_records:
                # 转换为DataFrame并添加到总数据中
                df_records = pd.DataFrame(extracted_records)
                all_extracted_data.append(df_records)
                file_record_count += len(extracted_records)
                print(f"      Sheet {sheet} 处理完成，提取了 {len(extracted_records)} 条记录.")
                
                # 显示部门统计
                if df_records["部门"].notna().any() and (df_records["部门"] != "").any():
                    dept_stats = df_records["部门"].value_counts()
                    print(f"      部门统计: {dict(dept_stats)}")
            else:
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (未提取到有效数据)")
                print(f"      Sheet {sheet} 未提取到有效数据")
        
        except Exception as e:
            invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (处理时发生意外错误: {e})")
            print(f"      Sheet {sheet} 处理失败: {e}")
            continue
    
    print(f"  文件 {input_excel_file.name} 处理完成，总共提取了 {file_record_count} 条记录")
    return True, file_record_count

def select_input_folder(title):
    """选择输入文件夹"""
    root = tk.Tk()
    root.withdraw()
    folder_path = filedialog.askdirectory(title=title)
    root.destroy()
    return folder_path

def main():
    """主函数"""
    print("=== 姓名电话表格批量处理程序（两阶段表头识别+增强部门识别） ===")
    
    # 选择输入文件夹
    input_folder = select_input_folder("请选择包含Excel文件的文件夹")
    if not input_folder:
        print("未选择文件夹，程序退出。")
        return
    
    # 查找Excel文件
    excel_files = find_excel_files(input_folder)
    if not excel_files:
        messagebox.showinfo("提示", "在选择的文件夹中未找到Excel文件（.xls或.xlsx）")
        return
    
    print(f"找到 {len(excel_files)} 个Excel文件:")
    for f in excel_files:
        print(f"  - {f.name}")
    
    # 密码列表
    passwords = [None, "loveamber", "LOVEAMBER", "123456", "password", "123", "111111", "000000"]
    
    # 创建临时目录
    temp_dir = Path(tempfile.mkdtemp(prefix="batch_xls2xlsx_"))
    
    try:
        # 批量处理
        all_extracted_data = []
        invalid_sheets_summary = []
        
        total_files = len(excel_files)
        processed_files = 0
        successful_files = 0
        total_records = 0
        
        for i, excel_file in enumerate(excel_files, 1):
            print(f"\n{'='*60}")
            print(f"处理进度: {i}/{total_files} - {excel_file.name}")
            print(f"{'='*60}")
            
            try:
                success, record_count = process_single_excel_file(
                    excel_file, temp_dir, passwords, all_extracted_data, invalid_sheets_summary
                )
                
                processed_files += 1
                if success:
                    successful_files += 1
                    total_records += record_count
                
                print(f"当前进度: 已处理 {processed_files}/{total_files} 个文件，成功 {successful_files} 个，累计提取 {total_records} 条记录")
                
            except Exception as e:
                invalid_sheets_summary.append(f"{excel_file.name} (文件处理失败: {e})")
                print(f"  文件 {excel_file.name} 处理失败: {e}")
                processed_files += 1
        
        print(f"\n{'='*60}")
        print(f"批量处理完成！")
        print(f"总文件数: {total_files}")
        print(f"成功处理: {successful_files}")
        print(f"失败文件: {total_files - successful_files}")
        print(f"总提取记录: {total_records}")
        print(f"{'='*60}")
        
        if not all_extracted_data:
            messagebox.showinfo("提示", "未从任何文件中提取到有效数据")
            return
        
        # 合并所有数据
        df_new_data = pd.concat(all_extracted_data, ignore_index=True)
        
        # 显示部门统计
        print(f"\n=== 部门识别统计 ===")
        if df_new_data["部门"].notna().any() and (df_new_data["部门"] != "").any():
            dept_stats = df_new_data["部门"].value_counts()
            print(f"识别到的部门:")
            for dept, count in dept_stats.items():
                if dept:  # 只显示非空部门
                    print(f"  {dept}: {count}人")
            
            empty_dept_count = len(df_new_data[df_new_data["部门"] == ""])
            if empty_dept_count > 0:
                print(f"  未识别部门: {empty_dept_count}人")
        else:
            print("未识别到任何部门信息")
        
        # 获取用户输入
        root = tk.Tk()
        root.withdraw()
        
        company_name = simpledialog.askstring("输入信息", "请输入公司名称:")
        if not company_name:
            company_name = "未知公司"
        
        default_year = simpledialog.askstring("输入信息", "请输入默认信息时效年份:", initialvalue="2024")
        if not default_year:
            default_year = "2024"
        
        root.destroy()
        
        # 添加必要的列
        df_new_data["公司"] = company_name
        df_new_data["驻地"] = ""
        df_new_data["入司时间"] = ""
        df_new_data["信息时效"] = default_year
        df_new_data["沟通记录"] = ""
        df_new_data["信息更新"] = ""
        df_new_data["备注"] = ""
        
        # 重新排列列顺序
        column_order = ["公司", "姓名", "部门", "职务", "驻地", "手机", "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
        df_new_data = df_new_data.reindex(columns=column_order, fill_value="")
        
        # 选择输出文件
        output_file = filedialog.asksaveasfilename(
            title="保存结果文件",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=f"{company_name}_批量处理结果.xlsx"
        )
        
        if not output_file:
            print("未选择输出文件，程序退出。")
            return
        
        out_filepath = Path(output_file)
        
        # 与现有文件合并（如果存在）
        if out_filepath.exists():
            print("检测到现有结果文件，正在合并...")
            old_df = pd.read_excel(out_filepath, dtype=str)
            combined_all_records = pd.concat([old_df, df_new_data], ignore_index=True)
            
            # 按手机号去重，保留最新信息
            merged_records_dict = {}
            for index, row in combined_all_records.iterrows():
                mobile_number = row["手机"]
                if mobile_number in merged_records_dict:
                    # 智能合并逻辑
                    existing_record = merged_records_dict[mobile_number]
                    for col in combined_all_records.columns:
                        if pd.isna(existing_record[col]) or existing_record[col] == "":
                            existing_record[col] = row[col]
                        elif col == "信息时效":
                            try:
                                if int(row[col]) > int(existing_record[col]):
                                    existing_record[col] = row[col]
                            except:
                                pass
                else:
                    merged_records_dict[mobile_number] = row.copy()
            
            final_df = pd.DataFrame(list(merged_records_dict.values()))
        else:
            final_df = df_new_data.drop_duplicates(subset=["手机"], keep="first")
        
        # 保存结果
        final_df.to_excel(out_filepath, index=False)
        
        # 显示结果
        result_message = f"批量处理完成！\n\n"
        result_message += f"处理文件数: {successful_files}/{total_files}\n"
        result_message += f"提取记录数: {len(final_df)}\n"
        result_message += f"结果已保存到: {out_filepath}\n\n"
        
        if final_df["部门"].notna().any() and (final_df["部门"] != "").any():
            dept_stats = final_df["部门"].value_counts()
            result_message += f"部门统计:\n"
            for dept, count in dept_stats.items():
                if dept:  # 只显示非空部门
                    result_message += f"  {dept}: {count}人\n"
            
            empty_dept_count = len(final_df[final_df["部门"] == ""])
            if empty_dept_count > 0:
                result_message += f"  未识别部门: {empty_dept_count}人\n"
        
        messagebox.showinfo("处理完成", result_message)
        
        # 显示错误报告
        if invalid_sheets_summary:
            report_message = f"在处理过程中，以下文件或Sheet未被处理或未提取到有效数据：\n" + "\n".join(invalid_sheets_summary)
            messagebox.showwarning(
                "部分文件或Sheet未处理或无有效数据",
                report_message
            )
            print("\n--- 报告未处理的文件或Sheet ---")
            print(report_message)
        
        print(f"\n程序执行完成！结果已保存到: {out_filepath}")
    
    finally:
        # 清理临时文件夹
        if temp_dir.exists():
            try:
                # 尝试多次删除，处理文件占用问题
                import time
                max_attempts = 3
                for attempt in range(max_attempts):
                    try:
                        shutil.rmtree(temp_dir)
                        print(f"\n临时文件夹已清理: {temp_dir}")
                        break
                    except OSError as e:
                        if attempt < max_attempts - 1:
                            print(f"第{attempt + 1}次清理失败，等待后重试...")
                            time.sleep(1)
                        else:
                            print(f"警告: 无法删除临时文件夹 {temp_dir}")
                            print(f"错误详情: {e}")
                            print("这不会影响程序功能，可能的原因：")
                            print("1. Excel文件仍被其他程序打开")
                            print("2. 文件被系统进程占用")
                            print("解决方案：")
                            print("1. 关闭所有Excel程序后手动删除该文件夹")
                            print("2. 重启计算机后删除")
                            print("3. 忽略此警告，不影响程序正常使用")
            except Exception as e:
                print(f"清理临时文件时发生意外错误: {e}")
                print("这不会影响程序功能。")

if __name__ == "__main__":
    main()

