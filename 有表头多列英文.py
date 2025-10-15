import os
import re
import tempfile
from pathlib import Path
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import win32com.client  # Windows only
import shutil # 用于清理临时文件夹
from openpyxl import load_workbook # 新增导入 openpyxl

# —— 界面初始化 ——
root = tk.Tk()
root.withdraw() # 隐藏主窗口

def select_input_folder(prompt):
    """
    让用户选择一个包含 Excel 文件的输入文件夹。
    """
    folder_path = filedialog.askdirectory(title=prompt)
    if not folder_path:
        messagebox.showerror("错误", "未选择输入文件夹，程序终止。")
        exit()
    return Path(folder_path)

def select_folder(prompt): # Renamed from select_output_folder to be more general
    """
    让用户选择一个文件夹。
    """
    path = filedialog.askdirectory(title=prompt)
    if not path:
        messagebox.showerror("错误", f"未选择 {prompt}，程序终止。")
        exit()
    return Path(path)

# —— 2. 定义提取与校验函数 ——
def extract_mobile(cell):
    """
    如果 cell 中存在连续 11 位并且以 1 开头的数字，则返回该数字；否则返回 None。
    同时处理带有 "86" 或 "(86)" 前缀的号码。
    """
    if pd.isna(cell):
        return None
    s = str(cell).strip()

    # 尝试去除 "86" 或 "(86)" 前缀
    # 匹配开头的 "86"、"+86"、"(86)"，以及它们后面可能存在的空格或短横线
    s = re.sub(r'^\s*(\+?86|\(86\))\s*[-—–]*\s*', '', s)

    # 移除所有非数字字符
    s_cleaned = re.sub(r"\D", "", s)

    # 检查剩余的数字是否是 11 位且以 1 开头
    return s_cleaned if len(s_cleaned) == 11 and s_cleaned.startswith("1") else None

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
    english_cleaned_s = re.sub(r'[^a-zA-Z\s.-]', '', s_str)
    if bool(re.fullmatch(r"[a-zA-Z\s.-]{2,30}", english_cleaned_s.strip())):
        if re.search(r'[a-zA-Z]', english_cleaned_s): # 确保包含至少一个字母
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
    
    if valid_years:
        return max(valid_years)
    return None

# 关键词列表
name_keys = ["姓名", "名字", "name", "full name", "english name", "first name", "last name","中文名"]
phone_keys = [ "手机", "mobile",'cell phone']
dept_keys = ["部门", "dep", "department",'sba','division','dvision','sbu','fuc']
pos_keys = ["职务", "职位", "岗位",'position', "title", "经理", "销售",'职能']
loc_keys = ["地点", "驻地", "location", "loc","工作地",'office','城市']


def find_all_table_headers_and_data(df_full_sheet, sheet_name, file_name, sheet_info_t):
    """
    在整个 DataFrame 中寻找唯一的表头行，然后分析其是否为复合表头，并提取数据。
    返回一个包含所有找到的有效数据行的列表。
    """
    all_extracted_data_from_sheet = []
    num_rows, num_cols = df_full_sheet.shape
    
    header_row_idx = -1

    # 1. 确定唯一的表头行 (优先选择包含'姓名'和'手机'的行)
    # 搜索范围缩小到前10行，避免误判
    for r_idx_candidate in range(min(10, num_rows)):
        potential_header_row_content = df_full_sheet.iloc[r_idx_candidate, :].astype(str).str.lower()
        
        name_col_indices_in_row = []
        phone_col_indices_in_row = []

        for j in range(num_cols):
            cell_content = potential_header_row_content.iloc[j]
            if any(k in cell_content for k in name_keys):
                name_col_indices_in_row.append(j)
            if any(k in cell_content for k in phone_keys):
                phone_col_indices_in_row.append(j)
        
        # 验证是否至少有一个有效的姓名-手机对，且手机在姓名右侧
        found_valid_pair = False
        for name_idx in name_col_indices_in_row:
            for phone_idx in phone_col_indices_in_row:
                # 手机列必须在姓名列右边，且距离不超过10列
                if phone_idx > name_idx and (phone_idx - name_idx) <= 10:
                    header_row_idx = r_idx_candidate
                    found_valid_pair = True
                    break
            if found_valid_pair:
                break
        
        if found_valid_pair:
            break # 找到表头行，跳出循环

    if header_row_idx == -1:
        print(f"      Sheet {sheet_name}: 未找到有效的表头行。")
        return []

    print(f"      Sheet {sheet_name}: 确定表头行为第 {header_row_idx + 1} 行。")

    # 2. 复合表头分解：确定每个子表格的列范围和映射
    header_row_content_lower = df_full_sheet.iloc[header_row_idx, :].astype(str).str.lower()
    
    # 找到所有潜在的姓名列
    all_name_col_indices = []
    for j in range(num_cols):
        if any(k in header_row_content_lower.iloc[j] for k in name_keys):
            all_name_col_indices.append(j)
    all_name_col_indices.sort() # 从左到右排序

    sub_table_infos = [] # 存储每个子表格的 {'name_col', 'phone_col', 'dept_col', 'pos_col', 'loc_col', 'start_col', 'end_col'}

    # processed_cols_set 现在只记录已被分配到有效子表格的列，避免重复处理
    processed_cols_set = set()

    # 遍历所有找到的姓名列，尝试将其作为子表格的起点
    for name_col_idx_candidate in all_name_col_indices:
        # 如果当前姓名列已经被某个有效子表格包含，则跳过
        if name_col_idx_candidate in processed_cols_set:
            continue

        # 在姓名列的右边寻找手机列
        phone_col_idx = -1
        # 搜索范围从当前姓名列开始，向右最多 10 列
        search_end_for_phone = min(name_col_idx_candidate + 10, num_cols) 
        for j in range(name_col_idx_candidate + 1, search_end_for_phone): # 手机列必须在姓名列右边
            if any(k in header_row_content_lower.iloc[j] for k in phone_keys):
                phone_col_idx = j
                break
        
        if phone_col_idx == -1:
            continue # 未找到匹配的手机列，跳过当前姓名列作为子表头

        # 找到了一个有效的姓名-手机对
        current_sub_table_col_map = {
            'name': name_col_idx_candidate,
            'phone': phone_col_idx,
            'dept': None,
            'pos': None,
            'loc': None
        }

        # 确定这个子表格的有效列范围
        # start_col: 从当前姓名列向左搜索第一个非空列作为起始，或者当前姓名列
        # 同时确保不越过已被其他子表格占用的列
        current_sub_table_start_col = name_col_idx_candidate
        for j in range(name_col_idx_candidate - 1, -1, -1):
            if j in processed_cols_set: # 如果遇到已被处理的列，则停止向左扩展
                current_sub_table_start_col = j + 1
                break
            if str(df_full_sheet.iloc[header_row_idx, j]).strip() != "":
                current_sub_table_start_col = j
            else:
                break # 遇到空白列，停止向左扩展
        
        # end_col: 找到下一个未处理的姓名列的前一列，或整个工作表末尾
        current_sub_table_end_col = num_cols - 1
        for next_name_idx_candidate in all_name_col_indices:
            # 找到下一个位于当前姓名列右侧且尚未被处理的姓名列
            if next_name_idx_candidate > name_col_idx_candidate:
                # 检查这个 next_name_idx_candidate 是否已经被处理
                is_processed_by_other_sub_table = False
                for existing_sub_table in sub_table_infos:
                    if existing_sub_table['start_col'] <= next_name_idx_candidate <= existing_sub_table['end_col']:
                        is_processed_by_other_sub_table = True
                        break
                
                if not is_processed_by_other_sub_table:
                    current_sub_table_end_col = next_name_idx_candidate - 1
                    break # 找到下一个未处理的姓名列作为边界，跳出循环
        
        # 在这个确定的子表格列范围内寻找其他关键词
        # 搜索范围为从当前子表格的起始列到当前子表格的结束列
        for j in range(current_sub_table_start_col, current_sub_table_end_col + 1):
            # 确保不重复使用姓名和手机列的索引
            if j == name_col_idx_candidate or j == phone_col_idx: continue
            
            cell_content = header_row_content_lower.iloc[j]
            if current_sub_table_col_map['dept'] is None and any(k in cell_content for k in dept_keys):
                current_sub_table_col_map['dept'] = j
            elif current_sub_table_col_map['pos'] is None and any(k in cell_content for k in pos_keys):
                current_sub_table_col_map['pos'] = j
            elif current_sub_table_col_map['loc'] is None and any(k in cell_content for k in loc_keys):
                current_sub_table_col_map['loc'] = j
        
        # 验证这个潜在表头的有效性：检查下方是否有足够多的有效数据行
        valid_data_rows_count = 0
        # 检查表头下方10行，防止数据过少或表格数据并非从表头紧邻开始
        for data_row_check_idx in range(header_row_idx + 1, min(header_row_idx + 1 + 10, num_rows)): 
            current_name_val = None
            if current_sub_table_col_map['name'] < num_cols:
                original_name_cell_content = df_full_sheet.iloc[data_row_check_idx, current_sub_table_col_map['name']]
                current_name_val = is_chinese_name(original_name_cell_content)
                if current_name_val is None:
                    current_name_val = is_english_name(original_name_cell_content)
            
            mobile_val = None
            if current_sub_table_col_map['phone'] < num_cols:
                phone_cell_content = df_full_sheet.iloc[data_row_check_idx, current_sub_table_col_map['phone']]
                mobile_val = extract_mobile(phone_cell_content)
            
            if current_name_val is not None and mobile_val is not None:
                valid_data_rows_count += 1
            
            if valid_data_rows_count >= 3: # 找到至少 3 行有效数据才认为是一个有效的子表格
                break
        
        if valid_data_rows_count < 3:
            # 如果没有足够的有效数据，则不认为这是一个有效的子表格
            # 但不将这些列标记为processed，因为它们可能属于另一个有效的子表格
            continue 

        # 这是一个有效的子表格，将其添加到列表中
        sub_table_infos.append({
            'col_map': current_sub_table_col_map,
            'start_col': current_sub_table_start_col,
            'end_col': current_sub_table_end_col
        })
        
        # 将当前子表格的所有列标记为已处理，防止后续的姓名列重新检查这些列
        # 这里应该精确标记所有属于这个子表格的列
        for col_idx_mark in range(current_sub_table_start_col, current_sub_table_end_col + 1):
            processed_cols_set.add(col_idx_mark)
        
    if not sub_table_infos:
        print(f"      Sheet {sheet_name}: 未能成功分解复合表头，或未找到任何有效子表格。")
        return []

    print(f"      Sheet {sheet_name}: 共识别到 {len(sub_table_infos)} 个子表格。")

    # 3. 遍历每个子表格并提取数据
    for sub_table_idx, table_info in enumerate(sub_table_infos):
        col_map = table_info['col_map']
        start_col = table_info['start_col']
        # end_col is used for debugging print, not for data extraction range directly
        # The data extraction range is defined by the name/phone columns within this sub-table
        # and the vertical extent of data.

        print(f"        正在处理第 {sub_table_idx + 1} 个子表格 (列范围: {start_col+1}-{table_info['end_col']+1})")
        print(f"          姓名列: {col_map['name']+1}, 手机列: {col_map['phone']+1}, "
              f"部门列: {col_map['dept']+1 if col_map['dept'] is not None else '无'}, "
              f"职务列: {col_map['pos']+1 if col_map['pos'] is not None else '无'}, "
              f"驻地列: {col_map['loc']+1 if col_map['loc'] is not None else '无'}")

        data_rows_start_idx = header_row_idx + 1
        
        # 确定这个子表格的数据结束位置
        # 连续3行姓名和手机都为空，则认为表格数据结束
        table_data_end_idx = num_rows # 默认到工作表末尾
        empty_rows_threshold = 3 # 连续空行阈值
        current_empty_rows = 0

        for r_abs_idx in range(data_rows_start_idx, num_rows):
            # 检查当前行在当前子表格的姓名和手机列是否为空
            # 仅检查当前子表格的姓名和手机列，而不是整个行
            name_cell_content = df_full_sheet.iloc[r_abs_idx, col_map['name']]
            phone_cell_content = df_full_sheet.iloc[r_abs_idx, col_map['phone']]
            
            is_name_empty = pd.isna(name_cell_content) or str(name_cell_content).strip() == ""
            is_phone_empty = pd.isna(phone_cell_content) or str(phone_cell_content).strip() == ""

            if is_name_empty and is_phone_empty:
                current_empty_rows += 1
            else:
                current_empty_rows = 0 # 重置计数

            # 如果连续空行达到阈值，则停止
            if current_empty_rows >= empty_rows_threshold:
                table_data_end_idx = r_abs_idx - empty_rows_threshold + 1
                break
        
        # 提取数据
        for r_abs_idx in range(data_rows_start_idx, table_data_end_idx):
            current_name = None
            if col_map['name'] < num_cols:
                original_name_cell_content = df_full_sheet.iloc[r_abs_idx, col_map['name']]
                current_name = is_chinese_name(original_name_cell_content)
                if current_name is None:
                    current_name = is_english_name(original_name_cell_content)

            mobile = None
            if col_map['phone'] < num_cols:
                phone_cell_content = df_full_sheet.iloc[r_abs_idx, col_map['phone']]
                mobile = extract_mobile(phone_cell_content)

            if mobile is None or current_name is None:
                continue # 跳过没有有效姓名或手机的行

            department = ""
            if col_map['dept'] is not None and col_map['dept'] < num_cols:
                department = str(df_full_sheet.iloc[r_abs_idx, col_map['dept']]).strip()
            
            position = ""
            if col_map['pos'] is not None and col_map['pos'] < num_cols:
                position = str(df_full_sheet.iloc[r_abs_idx, col_map['pos']]).strip()

            location = ""
            if col_map['loc'] is not None and col_map['loc'] < num_cols:
                location = str(df_full_sheet.iloc[r_abs_idx, col_map['loc']]).strip()

            final_info_t_for_row = sheet_info_t if sheet_info_t else ""

            all_extracted_data_from_sheet.append({
                "公司": "",
                "姓名": current_name,
                "部门": department,
                "职务": position,
                "驻地": location,
                "手机": mobile,
                "入司时间": "",
                "信息时效": final_info_t_for_row,
                "沟通记录": "",
                "信息更新": "",
                "备注": ""
            })
    
    return all_extracted_data_from_sheet


# —— 主程序流程 (保持不变) ——
# 存储所有文件处理后的有效数据，最终会合并
all_files_results = []
# 存储所有文件处理过程中遇到的无效 sheet 信息
overall_invalid_sheets_summary = []

# —— 1. 选择输入目录 ——
input_folder = select_input_folder("请选择包含 Excel 文件的输入文件夹")

# 遍历输入文件夹中的所有 Excel 文件
excel_files_found = list(input_folder.rglob("*.xls")) + list(input_folder.rglob("*.xlsx"))

if not excel_files_found:
    messagebox.showwarning("提示", f"在文件夹 '{input_folder}' 及其子文件夹中未找到任何 Excel 文件 (.xls 或 .xlsx)。")
    exit()

print(f"开始处理 {len(excel_files_found)} 个 Excel 文件...")

for input_excel_file in excel_files_found:
    print(f"\n--- 正在处理文件: {input_excel_file.name} ---")
    temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_"))
    converted_excel_file = input_excel_file 

    current_file_invalid_sheets = []
    excel_app = None 

    try:
        # —— 2. 处理 .xls 文件转换成 .xlsx ——
        if input_excel_file.suffix.lower() == '.xls':
            print(f"  正在转换 .xls 文件到 .xlsx: {input_excel_file.name}")
            xlsx_path = temp_dir / (input_excel_file.stem + ".xlsx")
            
            try:
                excel_app = win32com.client.Dispatch("Excel.Application")
                excel_app.DisplayAlerts = False 

                opened = False
                passwords = [None, "loveamber", "LOVEAMBER"] 

                for pwd in passwords:
                    try:
                        wb = excel_app.Workbooks.Open(str(input_excel_file), ReadOnly=True, Password=pwd)
                        opened = True
                        break
                    except Exception as open_e:
                        print(f"  尝试用密码 '{pwd}' 打开文件失败: {open_e}")
                        continue

                if not opened:
                    current_file_invalid_sheets.append(f"{input_excel_file.name} (无法打开或解密)")
                    print(f"  跳过文件 {input_excel_file.name} (无法打开或解密).")
                    continue
                
                wb.SaveAs(str(xlsx_path), FileFormat=51)  # 51 = xlsx
                wb.Close()
                converted_excel_file = xlsx_path
                print(f"  转换完成: {xlsx_path.name}")

            except Exception as e:
                current_file_invalid_sheets.append(f"{input_excel_file.name} (转换时出错: {e})")
                print(f"  跳过文件 {input_excel_file.name} (转换时出错: {e}).")
                continue
            finally:
                if excel_app is not None:
                    try:
                        excel_app.Quit()
                    except Exception as quit_e:
                        print(f"  警告: 关闭 Excel 应用程序时出错: {quit_e}")
                    finally:
                        if excel_app:
                            del excel_app
                        excel_app = None 

        elif input_excel_file.suffix.lower() == '.xlsx':
            print(f"  文件已是 .xlsx 格式，无需转换: {input_excel_file.name}")
            pass
        else:
            current_file_invalid_sheets.append(f"{input_excel_file.name} (不支持的文件类型，已跳过)")
            print(f"  跳过文件 {input_excel_file.name} (不支持的文件类型).")
            continue

        # —— 3. 处理 Excel 文件的所有 Sheet ——
        try:
            book = pd.ExcelFile(str(converted_excel_file))
        except Exception as e:
            current_file_invalid_sheets.append(f"{input_excel_file.name} (无法读取文件: {e})")
            print(f"  跳过文件 {input_excel_file.name} (无法读取文件: {e}).")
            continue

        for sheet in book.sheet_names:
            print(f"    正在处理 Sheet: {sheet}")
            workbook_openpyxl = None
            
            # --- 尝试从文件名或Sheet名提取年份作为信息时效 ---
            sheet_info_t = None
            extracted_year_from_filename = extract_year_from_name(input_excel_file.name)
            extracted_year_from_sheetname = extract_year_from_name(sheet)
            
            if extracted_year_from_filename:
                sheet_info_t = str(extracted_year_from_filename)
            elif extracted_year_from_sheetname:
                sheet_info_t = str(extracted_year_from_sheetname)
            
            print(f"      本表格的信息时效（根据文件名/Sheet名识别）: {sheet_info_t if sheet_info_t else '未识别，将使用默认值'}")

            try:
                df_full_sheet = pd.read_excel(
                    str(converted_excel_file),
                    sheet_name=sheet,
                    header=None,
                    dtype=str
                ).fillna("")

                # --- 处理合并单元格并填充 df_full_sheet ---
                try:
                    workbook_openpyxl = load_workbook(filename=str(converted_excel_file))
                    sheet_openpyxl = workbook_openpyxl[sheet]

                    for merged_cell_range in sheet_openpyxl.merged_cells.ranges:
                        min_col_idx, min_row_idx, max_col_idx, max_row_idx = merged_cell_range.bounds
                        
                        main_cell_value = df_full_sheet.iloc[min_row_idx - 1, min_col_idx - 1]

                        df_full_sheet.iloc[
                            min_row_idx - 1 : max_row_idx,
                            min_col_idx - 1 : max_col_idx
                        ] = main_cell_value
                    
                    print(f"      Sheet {sheet}: 合并单元格已填充。")

                except Exception as e:
                    print(f"      警告: Sheet {sheet} 处理合并单元格时发生错误 ({e})，将跳过合并单元格填充。")
                finally:
                    if workbook_openpyxl:
                        workbook_openpyxl.close()
                
                # --- 调用新的函数来处理多个表头和数据 ---
                # 注意：这里调用的是修改后的 find_all_table_headers_and_data 函数
                extracted_data = find_all_table_headers_and_data(df_full_sheet, sheet, input_excel_file.name, sheet_info_t)
                
                if extracted_data:
                    all_files_results.extend([pd.DataFrame([row]) for row in extracted_data]) # 将每个字典转换为DataFrame并添加到列表中
                    print(f"      Sheet {sheet} 处理完成，提取到 {len(extracted_data)} 条有效数据.")
                else:
                    current_file_invalid_sheets.append(f"{input_excel_file.name} -> {sheet} (未找到有效表头或有效数据)")
                    print(f"      Sheet {sheet} 未找到有效表头或有效数据.")

            except Exception as e:
                current_file_invalid_sheets.append(f"{input_excel_file.name} -> {sheet} (处理时发生意外错误: {e})")
                print(f"      Sheet {sheet} 处理失败: {e}")
    finally:
        if temp_dir.exists():
            try:
                shutil.rmtree(temp_dir)
            except OSError as e:
                print(f"警告: 无法删除临时文件夹 {temp_dir}。错误: {e}")
        
        overall_invalid_sheets_summary.extend(current_file_invalid_sheets)

print("\n--- 所有文件处理完毕 ---")

# —— 4. 报告所有无效 sheet ——
if overall_invalid_sheets_summary:
    report_message = "在处理过程中，以下文件或 Sheet 未被处理或未提取到有效数据：\n" + "\n".join(overall_invalid_sheets_summary)
    messagebox.showwarning(
        "部分文件/Sheet 未处理或无有效数据",
        report_message
    )
    print("\n--- 报告未处理的文件/Sheet ---")
    print(report_message)


# —— 5. 请求公司/时效/输出目录 ——
company = simpledialog.askstring("公司名称", "请输入公司名称：")
if not company:
    messagebox.showerror("错误", "未输入公司名称，程序终止。")
    exit()

default_info_t = simpledialog.askstring("信息时效", "请输入默认信息时效（如 201202），用于未能从文件名/Sheet名提取到年份的表格：")
if not default_info_t:
    messagebox.showerror("错误", "未输入默认信息时效，程序终止。")
    exit()

output_dir = select_folder("请选择结果输出目录")


# —— 6. 合并 & 去重 & 导出 ——
final_df = pd.DataFrame()

if all_files_results:
    print("\n--- 正在合并和去重数据 ---")
    df_new_data = pd.concat(all_files_results, ignore_index=True)
    df_new_data["公司"] = company
    
    df_new_data["信息时效"] = df_new_data["信息时效"].replace('', default_info_t)
    df_new_data["手机"] = df_new_data["手机"].astype(str)

    output_filename = f"{company}.xlsx"
    out_filepath = Path(output_dir) / output_filename

    if out_filepath.exists():
        try:
            print(f"  发现现有结果文件 '{out_filepath.name}'，尝试合并...")
            old_df = pd.read_excel(out_filepath, dtype=str)
            old_df["手机"] = old_df["手机"].astype(str)
            
            combined_all_records = pd.concat([old_df, df_new_data], ignore_index=True)
            
            merged_records_dict = {}

            for index, row in combined_all_records.iterrows():
                mobile_number = row["手机"]
                
                if mobile_number not in merged_records_dict:
                    merged_records_dict[mobile_number] = row.to_dict()
                else:
                    existing_record = merged_records_dict[mobile_number]
                    
                    for col in combined_all_records.columns:
                        if col == "手机":
                            continue

                        new_value = str(row[col]).strip() if not pd.isna(row[col]) else ""
                        existing_value = str(existing_record.get(col, "")).strip()

                        if col == "信息时效":
                            try:
                                new_time_val = int(new_value) if new_value.isdigit() else 0
                                existing_time_val = int(existing_value) if existing_value.isdigit() else 0
                                
                                if new_time_val > existing_time_val:
                                    merged_records_dict[mobile_number][col] = new_value
                                elif not existing_value and new_value: 
                                     merged_records_dict[mobile_number][col] = new_value
                            except ValueError:
                                if new_value and not existing_value:
                                     merged_records_dict[mobile_number][col] = new_value
                                elif new_value and existing_value: 
                                     merged_records_dict[mobile_number][col] = new_value

                        elif col == "公司":
                            if new_value and (not existing_value or new_value != existing_value):
                                merged_records_dict[mobile_number][col] = new_value
                        else:
                            if new_value:
                                merged_records_dict[mobile_number][col] = new_value
            
            final_df = pd.DataFrame(list(merged_records_dict.values()))
            
            target_cols = ["公司", "姓名", "部门", "职务", "驻地", "手机",
                           "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
            for col in target_cols:
                if col not in final_df.columns:
                    final_df[col] = ""
            final_df = final_df[target_cols]
            
            print(f"  合并和去重完成，总计 {len(final_df)} 条记录.")

        except Exception as e:
            messagebox.showwarning("警告", f"无法读取或合并现有结果文件 {out_filepath.name}，将只保存本次处理的新数据。错误: {e}")
            print(f"  警告: 无法读取或合并现有结果文件。将只保存本次处理的新数据。错误: {e}")
            final_df = df_new_data.drop_duplicates(subset=["手机"], keep="first")
            print(f"  本次新数据去重完成，总计 {len(final_df)} 条记录.")
    else:
        print(f"  未发现现有结果文件，将保存本次处理的新数据...")
        final_df = df_new_data.drop_duplicates(subset=["手机"], keep="first")
        print(f"  本次新数据去重完成，总计 {len(final_df)} 条记录.")
else:
    cols = ["公司", "姓名", "部门", "职务", "驻地", "手机",
            "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
    final_df = pd.DataFrame(columns=cols)
    output_filename = f"{company}.xlsx"
    out_filepath = Path(output_dir) / output_filename
    print("\n没有从任何文件中提取到有效数据。将创建一个空的结果文件。")

out_filepath.parent.mkdir(parents=True, exist_ok=True)
final_df.to_excel(out_filepath, index=False)
messagebox.showinfo("完成", f"所有文件处理完毕，结果已合并保存到：\n{out_filepath}")
print(f"\n最终结果已保存到：{out_filepath}")