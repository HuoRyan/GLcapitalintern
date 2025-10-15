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

def select_input_file(prompt):
    """
    让用户选择一个 Excel 文件。
    """
    file_path = filedialog.askopenfilename(
        title=prompt,
        filetypes=[("Excel files", "*.xls *.xlsx")]
    )
    if not file_path:
        messagebox.showerror("错误", "未选择输入文件，程序终止。")
        exit()
    return Path(file_path)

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
    # Corrected: Use s_str on the right side of re.sub
    chinese_cleaned_s = re.sub(r'[^\u4e00-\u9fff]', '', s_str)
    if bool(re.fullmatch(r"[\u4e00-\u9fff]{1,6}", chinese_cleaned_s)):
        return chinese_cleaned_s
    return None

def is_english_name(s):
    """
    检查字符串是否为有效的英文姓名。
    允许大小写字母、空格、连字符(-)、点(.)。
    Returns the cleaned English name string if valid, otherwise None.
    
    Revised: Made stricter to reduce false positives for non-names.
    Requires at least two distinct parts (e.g., "First Last") or a single capitalized word longer than 1 character.
    This helps avoid matching single words like "Operation" or "Product".
    """
    if pd.isna(s):
        return None
    s_str = str(s).strip()
    
    # Remove any non-alphanumeric, non-space, non-hyphen, non-dot characters
    english_cleaned_s = re.sub(r'[^a-zA-Z\s.-]', '', s_str)
    
    # Check for overall length and valid characters
    if not bool(re.fullmatch(r"[a-zA-Z\s.-]{2,50}", english_cleaned_s)): # Increased max length
        return None
    
    # Check for at least one letter
    if not re.search(r'[a-zA-Z]', english_cleaned_s):
        return None
        
    # More refined check for names:
    # Option 1: At least two words (e.g., "First Last")
    parts = english_cleaned_s.strip().split()
    if len(parts) >= 2:
        # Check if at least one part is capitalized (common for names)
        if any(part and part[0].isupper() for part in parts):
            return english_cleaned_s.strip()
    
    # Option 2: A single capitalized word (e.g., "Amber", "Forrest")
    # And it's not a common single word that could be a department/title
    if len(parts) == 1 and parts[0].istitle() and len(parts[0]) > 1:
        # Add some heuristics to avoid common single word false positives if needed.
        # For now, just a capitalized word.
        return english_cleaned_s.strip()
        
    return None

# 新增函数：从字符串中提取年份
def extract_year_from_name(name_string):
    """
    从文件名或Sheet名中提取四位年份数字（2005-2025之间）。
    """
    if pd.isna(name_string):
        return None
    
    s = str(name_string)

    # 查找所有连续的四位数字，并且确保它不是其他数字的一部分 (例如，不从 20100501 中提取 1005)
    # (?<!\d) 负向后瞻：确保前面不是数字，避免匹配到长数字中的片段
    # (20[0-2][0-9]) 捕获组：匹配 2000-2029 之间的年份
    # (?!\d) 负向前瞻：确保后面不是数字，避免匹配到长数字中的片段
    years_raw = re.findall(r'(?<!\d)(20[0-2][0-9])(?!\d)', s) 
    
    valid_years = []
    for year_str in years_raw:
        try:
            year_int = int(year_str)
            if 2005 <= year_int <= 2025:
                valid_years.append(year_int)
        except ValueError:
            # Should not happen if regex is correct, but good for robustness
            pass
    
    # 如果找到多个有效年份，取最大的
    if valid_years:
        return max(valid_years)
    return None

# 修改后的部门识别相关函数
def is_department_header_row(row_data, num_cols, key_col_indices=None):
    """
    判断是否为部门标题行
    特征：第一列有内容，关键列为空或NaN，且第一列内容符合部门特征
    
    Args:
        row_data: 行数据
        num_cols: 总列数
        key_col_indices: 关键列索引列表（姓名列、手机列等），如果为None则检查前6列
    """
    first_col = str(row_data[0]).strip() if pd.notna(row_data[0]) else ''
    
    # 第一列必须有内容且不是常见的人名格式
    if not first_col or first_col in ['nan', '']:
        return False
    
    # 确定要检查的关键列
    if key_col_indices is None:
        # 如果没有指定关键列，默认检查前6列（通常包含姓名、手机、职务等关键信息）
        check_cols = list(range(1, min(6, num_cols, len(row_data))))
    else:
        # 使用指定的关键列索引
        check_cols = [idx for idx in key_col_indices if idx < len(row_data) and idx > 0]
    
    # 检查关键列是否为空
    key_cols_empty = True
    for j in check_cols:
        cell_content = str(row_data[j]).strip() if pd.notna(row_data[j]) else ''
        if cell_content and cell_content != 'nan':
            key_cols_empty = False
            break
    
    if not key_cols_empty:
        return False
    
    # 排除明显不是部门的内容
    first_col_lower = first_col.lower()
    
    # 排除包含联系方式的行
    exclude_patterns = [
        'fax', 'tel', 'phone', '@', '.com', '.cn', 'www.',
        '电话', '传真', '地址', '邮编', '邮箱',
        '010-', '021-', '020-', '0755-',  # 常见区号
        '北京', '上海', '广州', '深圳', '天津', '重庆',  # 城市名（通常在地址中）
        '大街', '路', '号', '室', '层', '楼',  # 地址关键词
        '有限公司', '股份', 'ltd', 'inc', 'corp',  # 公司名称
    ]
    
    # 如果包含这些模式，不认为是部门
    if any(pattern in first_col_lower for pattern in exclude_patterns):
        return False
    
    # 排除过长的内容（通常是地址或描述）
    if len(first_col) > 50:
        return False
    
    # 排除包含大量数字的内容（通常是地址或电话）
    digit_count = sum(1 for c in first_col if c.isdigit())
    if digit_count > len(first_col) * 0.3:  # 如果数字超过30%，可能不是部门名
        return False
    
    # 排除明显的表头
    header_patterns = ['name', 'mobile', 'title', 'position', '姓名', '手机', '职务', '职位']
    if any(pattern in first_col_lower for pattern in header_patterns):
        return False
    
    return True

def clean_department_name(dept_name):
    """
    清理部门名称，去除多余的符号和空格
    """
    if not dept_name:
        return ""
    
    # 去除首尾空格
    cleaned = str(dept_name).strip()
    
    # 去除常见的后缀和前缀
    suffixes_to_remove = ['.', ':', '：', '部门', 'Department', 'Dept', 'Division', 'Div']
    for suffix in suffixes_to_remove:
        if cleaned.endswith(suffix):
            cleaned = cleaned[:-len(suffix)].strip()
    
    # 去除多余的空格
    cleaned = re.sub(r'\s+', ' ', cleaned)
    
    return cleaned

# 关键词列表
name_keys = ["姓名", "名字", "name", "full name", "english name", "first name", "last name","中文名"]
phone_keys = [ "手机", "mobile",'cellphone','移动电话','联系方式', 'mp']
dept_keys = ["部门", "dep", "department",'sba','division','dvision','bu','function','divison','TA'] # 更新了部门关键词
pos_keys = ["职务", "职位", "岗位",'position', "title", "经理", "销售",'职能',"designation"]
loc_keys = ["地点", "驻地", "location", "loc","工作地",'office','城市']

# —— 主程序流程 ——
# 存储所有文件处理后的有效数据，最终会合并
all_extracted_data = []
# 存储处理过程中遇到的无效 sheet 信息
invalid_sheets_summary = []

# —— 1. 选择输入文件 ——
input_excel_file = select_input_file("请选择要处理的 Excel 文件")

print(f"开始处理文件: {input_excel_file.name}")

# 临时存放 .xlsx 的文件夹（用于 .xls 转换）
temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_"))
converted_excel_file = input_excel_file # 默认设置为原始文件路径

excel_app = None # Initialize excel COM object to None

try:
    # —— 2. 处理 .xls 文件转换成 .xlsx ——
    if input_excel_file.suffix.lower() == '.xls':
        print(f"  正在转换 .xls 文件到 .xlsx: {input_excel_file.name}")
        xlsx_path = temp_dir / (input_excel_file.stem + ".xlsx")
        
        try:
            excel_app = win32com.client.Dispatch("Excel.Application")
            excel_app.DisplayAlerts = False 

            opened = False
            passwords = [None, "loveamber", "LOVEAMBER"] # Your password list

            for pwd in passwords:
                try:
                    wb = excel_app.Workbooks.Open(str(input_excel_file), ReadOnly=True, Password=pwd)
                    opened = True
                    break
                except Exception as open_e:
                    print(f"  尝试用密码 '{pwd}' 打开文件失败: {open_e}")
                    continue

            if not opened:
                invalid_sheets_summary.append(f"{input_excel_file.name} (无法打开或解密)")
                print(f"  跳过文件 {input_excel_file.name} (无法打开或解密).")
                # Need to exit here or handle the flow for this specific file.
                # Since it's a single file, we can terminate if it can't be opened.
                messagebox.showerror("错误", f"无法打开或解密文件: {input_excel_file.name}，程序终止。")
                exit()
            
            wb.SaveAs(str(xlsx_path), FileFormat=51)  # 51 = xlsx
            wb.Close()
            converted_excel_file = xlsx_path
            print(f"  转换完成: {xlsx_path.name}")

        except Exception as e:
            invalid_sheets_summary.append(f"{input_excel_file.name} (转换时出错: {e})")
            print(f"  跳过文件 {input_excel_file.name} (转换时出错: {e}).")
            messagebox.showerror("错误", f"文件转换失败: {input_excel_file.name}，程序终止。错误: {e}")
            exit()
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
        invalid_sheets_summary.append(f"{input_excel_file.name} (不支持的文件类型，已跳过)")
        print(f"  跳过文件 {input_excel_file.name} (不支持的文件类型).")
        messagebox.showerror("错误", f"不支持的文件类型: {input_excel_file.name}，程序终止。")
        exit()

    # —— 3. 处理 Excel 文件的所有 Sheet ——
    try:
        book = pd.ExcelFile(str(converted_excel_file))
    except Exception as e:
        invalid_sheets_summary.append(f"{input_excel_file.name} (无法读取文件: {e})")
        print(f"  跳过文件 {input_excel_file.name} (无法读取文件: {e}).")
        messagebox.showerror("错误", f"无法读取文件: {input_excel_file.name}，程序终止。错误: {e}")
        exit()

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
                    
                    # Corrected line: Get the value directly from the openpyxl cell
                    main_cell_value = sheet_openpyxl.cell(row=min_row_idx, column=min_col_idx).value
                    
                    # Fill the corresponding range in the pandas DataFrame
                    # Adjusting indices for pandas (0-based) vs openpyxl (1-based)
                    df_full_sheet.iloc[
                        min_row_idx - 1 : max_row_idx,
                        min_col_idx - 1 : max_col_idx
                    ] = str(main_cell_value).strip() if main_cell_value is not None else ""
                
                print(f"      Sheet {sheet}: 合并单元格已填充。")

            except Exception as e:
                print(f"      警告: Sheet {sheet} 处理合并单元格时发生错误 ({e})，将跳过合并单元格填充。")
            finally:
                if workbook_openpyxl:
                    workbook_openpyxl.close()

            preview = df_full_sheet.head(10).copy()

            header_row = None
            found_column_indices = {
                "name_cols": [],
                "phone_col": None,
                "dept_col": None,
                "pos_col": None,
                "loc_col": None
            }
            
            # Stores the actual header row for each column type if found
            header_identified_cols = {
                "name_header_idx": [],
                "phone_header_idx": None,
                "dept_header_idx": None,
                "pos_header_idx": None,
                "loc_header_idx": None
            }


            # —— 3.2 尝试"有表头"情形：在前 10 行（当作可能的表头）搜索"列名"关键词 ——
            for i in range(min(10, preview.shape[0])): # Iterate through potential header rows
                row = preview.iloc[i].astype(str).str.lower()
                
                current_row_potential_cols = {
                    "name": [], "phone": [], "dept": [], "pos": [], "loc": []
                }

                for j, cell_content in enumerate(row):
                    if any(k in cell_content for k in name_keys):
                        current_row_potential_cols["name"].append(j)
                    if any(k in cell_content for k in phone_keys):
                        current_row_potential_cols["phone"].append(j)
                    if any(k in cell_content for k in dept_keys):
                        current_row_potential_cols["dept"].append(j)
                    if any(k in cell_content for k in pos_keys):
                        current_row_potential_cols["pos"].append(j)
                    if any(k in cell_content for k in loc_keys):
                        current_row_potential_cols["loc"].append(j)
                
                # If we find a header row with both name and phone
                if current_row_potential_cols["name"] and current_row_potential_cols["phone"]:
                    header_row = i # This row is likely the header
                    
                    # Prioritize columns explicitly identified by headers
                    if current_row_potential_cols["name"]:
                        # Pick the first identified name column as primary
                        header_identified_cols["name_header_idx"].append(current_row_potential_cols["name"][0])
                        # If there's another name column close by, consider it secondary
                        for n_idx in current_row_potential_cols["name"]:
                            if n_idx != current_row_potential_cols["name"][0] and len(header_identified_cols["name_header_idx"]) < 2:
                                if abs(n_idx - current_row_potential_cols["name"][0]) <= 3:
                                    header_identified_cols["name_header_idx"].append(n_idx)
                                    break
                    
                    if current_row_potential_cols["phone"]:
                        header_identified_cols["phone_header_idx"] = current_row_potential_cols["phone"][0]
                    
                    if current_row_potential_cols["dept"] and header_identified_cols["dept_header_idx"] is None:
                        header_identified_cols["dept_header_idx"] = current_row_potential_cols["dept"][0]
                    
                    if current_row_potential_cols["pos"] and header_identified_cols["pos_header_idx"] is None:
                        header_identified_cols["pos_header_idx"] = current_row_potential_cols["pos"][0]
                        
                    if current_row_potential_cols["loc"] and header_identified_cols["loc_header_idx"] is None:
                        header_identified_cols["loc_header_idx"] = current_row_potential_cols["loc"][0]
                    
                    break # Found header, exit loop

            # Populate found_column_indices based on identified headers
            found_column_indices["name_cols"] = header_identified_cols["name_header_idx"]
            found_column_indices["phone_col"] = header_identified_cols["phone_header_idx"]
            found_column_indices["dept_col"] = header_identified_cols["dept_header_idx"]
            found_column_indices["pos_col"] = header_identified_cols["pos_header_idx"]
            found_column_indices["loc_col"] = header_identified_cols["loc_header_idx"]

            # —— 3.3 如果找到了 header_row，并且同时识别到了姓名和电话的列，就按"有表头"处理 ——
            if header_row is not None and found_column_indices["name_cols"] and found_column_indices["phone_col"] is not None:
                sheet_has_valid_data = False

                name_col_idx_primary = found_column_indices["name_cols"][0]
                name_col_idx_secondary = found_column_indices["name_cols"][1] if len(found_column_indices["name_cols"]) > 1 else None
                phone_col_idx = found_column_indices["phone_col"]
                dept_col_idx = found_column_indices["dept_col"]
                pos_col_idx = found_column_indices["pos_col"]
                loc_col_idx = found_column_indices["loc_col"]

                data_rows_start_idx = header_row + 1
                
                # 构建关键列索引列表，用于部门识别
                key_col_indices = []
                if name_col_idx_primary is not None:
                    key_col_indices.append(name_col_idx_primary)
                if name_col_idx_secondary is not None:
                    key_col_indices.append(name_col_idx_secondary)
                if phone_col_idx is not None:
                    key_col_indices.append(phone_col_idx)
                if pos_col_idx is not None:
                    key_col_indices.append(pos_col_idx)
                
                print(f"      关键列索引: {key_col_indices}")
                
                # 修改：初始化当前部门变量
                current_department = ""

                for r_abs_idx in range(data_rows_start_idx, df_full_sheet.shape[0]):
                    row_data = df_full_sheet.iloc[r_abs_idx]
                    
                    # 修改：使用新的部门识别逻辑，只检查关键列
                    if is_department_header_row(row_data, df_full_sheet.shape[1], key_col_indices):
                        potential_dept = clean_department_name(row_data[0])
                        # 只有当清理后的部门名称不为空且长度合理时才更新
                        if potential_dept and len(potential_dept) > 0 and len(potential_dept) <= 50:
                            current_department = potential_dept
                            print(f"      识别到部门: {current_department}")
                        continue  # 跳过部门标题行，继续处理下一行
                    
                    # 原有的人员信息处理逻辑
                    current_name_part1 = None
                    if name_col_idx_primary < df_full_sheet.shape[1]:
                        original_name_cell_content_primary = df_full_sheet.iloc[r_abs_idx, name_col_idx_primary]
                        current_name_part1 = is_chinese_name(original_name_cell_content_primary)
                        if current_name_part1 is None:
                            current_name_part1 = is_english_name(original_name_cell_content_primary)

                    current_name_part2 = None
                    if name_col_idx_secondary is not None and name_col_idx_secondary < df_full_sheet.shape[1]:
                        original_name_cell_content_secondary = df_full_sheet.iloc[r_abs_idx, name_col_idx_secondary]
                        current_name_part2 = is_chinese_name(original_name_cell_content_secondary)
                        if current_name_part2 is None:
                            current_name_part2 = is_english_name(original_name_cell_content_secondary)

                    current_name = None
                    if current_name_part1 is not None and current_name_part2 is not None:
                        current_name = f"{current_name_part1} {current_name_part2}".strip()
                    elif current_name_part1 is not None:
                        current_name = current_name_part1
                    elif current_name_part2 is not None:
                        current_name = current_name_part2
                    
                    mobile = None
                    if phone_col_idx < df_full_sheet.shape[1]:
                        phone_cell_content = df_full_sheet.iloc[r_abs_idx, phone_col_idx]
                        mobile = extract_mobile(phone_cell_content)

                    if mobile is None or current_name is None:
                        continue

                    # 修改：优先使用识别到的部门，如果没有则使用表格中的部门列
                    department = current_department
                    if not department and dept_col_idx is not None and dept_col_idx < df_full_sheet.shape[1]:
                        dept_cell_content = str(df_full_sheet.iloc[r_abs_idx, dept_col_idx]).strip()
                        if dept_cell_content and dept_cell_content != 'nan':
                            department = dept_cell_content
                    
                    position = ""
                    if pos_col_idx is not None and pos_col_idx < df_full_sheet.shape[1]:
                        pos_cell_content = str(df_full_sheet.iloc[r_abs_idx, pos_col_idx]).strip()
                        if pos_cell_content and pos_cell_content != 'nan':
                            position = pos_cell_content

                    location = ""
                    if loc_col_idx is not None and loc_col_idx < df_full_sheet.shape[1]:
                        loc_cell_content = str(df_full_sheet.iloc[r_abs_idx, loc_col_idx]).strip()
                        if loc_cell_content and loc_cell_content != 'nan':
                            location = loc_cell_content

                    final_info_t_for_row = sheet_info_t if sheet_info_t else ""

                    tmp = pd.DataFrame([{
                        "公司": "",
                        "姓名": current_name,
                        "部门": department,  # 使用识别到的部门或表格中的部门
                        "职务": position,
                        "驻地": location,
                        "手机": mobile,
                        "入司时间": "",
                        "信息时效": final_info_t_for_row,
                        "沟通记录": "",
                        "信息更新": "",
                        "备注": ""
                    }])

                    if not tmp.empty:
                        all_extracted_data.append(tmp)
                        sheet_has_valid_data = True

                if not sheet_has_valid_data:
                    invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (有表头，但所有列对提取后均无有效数据)")
                    print(f"      Sheet {sheet} 无有效数据.")
                else:
                    print(f"      Sheet {sheet} 处理完成，有有效数据.")

            # —— 3.4 如果未能识别到有效表头（姓名和电话列），则跳过此 Sheet ——
            else:
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (未找到有效表头：无法识别姓名列和电话列)")
                print(f"      Sheet {sheet} 未找到有效表头，已跳过。")
                continue # Skip to the next sheet

        except Exception as e:
            invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (处理时发生意外错误: {e})")
            print(f"      Sheet {sheet} 处理失败: {e}")
finally:
    # 清理临时文件夹
    if temp_dir.exists():
        try:
            shutil.rmtree(temp_dir)
        except OSError as e:
            print(f"警告: 无法删除临时文件夹 {temp_dir}。错误: {e}")

print("\n--- 文件处理完毕 ---")

# —— 4. 报告所有无效 sheet ——
if invalid_sheets_summary:
    report_message = "在处理过程中，以下 Sheet 未被处理或未提取到有效数据：\n" + "\n".join(invalid_sheets_summary)
    messagebox.showwarning(
        "部分 Sheet 未处理或无有效数据",
        report_message
    )
    print("\n--- 报告未处理的 Sheet ---")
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

if all_extracted_data:
    print("\n--- 正在合并和去重数据 ---")
    df_new_data = pd.concat(all_extracted_data, ignore_index=True)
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

    # 导出到 Excel
    try:
        final_df.to_excel(out_filepath, index=False)
        print(f"\n--- 处理完成 ---")
        print(f"结果已保存到: {out_filepath}")
        messagebox.showinfo("处理完成", f"数据处理完成！\n\n总计处理 {len(final_df)} 条记录。\n结果已保存到:\n{out_filepath}")
    except Exception as e:
        messagebox.showerror("保存失败", f"无法保存结果文件。错误: {e}")
        print(f"保存失败: {e}")

else:
    print("\n--- 处理完成 ---")
    print("未提取到任何有效数据。")
    messagebox.showwarning("处理完成", "未提取到任何有效数据。请检查输入文件格式。")

# 关闭 tkinter 主窗口
root.destroy()

