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
# import pythoncom # Optional: If you need to explicitly manage COM initialization/uninitialization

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
    检查字符串是否为有效的中文姓名（1到4个汉字）。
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
    """
    if pd.isna(s):
        return None
    s_str = str(s).strip()
    english_cleaned_s = re.sub(r'[^a-zA-Z\s.-]', '', s_str)
    if bool(re.fullmatch(r"[a-zA-Z\s.-]{2,30}", english_cleaned_s.strip())):
        if re.search(r'[a-zA-Z]', english_cleaned_s): # 确保包含至少一个字母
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

# 关键词列表
name_keys = ["姓名", "名字", "name", "full name", "english name", "first name", "last name","中文名"]
phone_keys = [ "手机", "mobile",'cell phone','cell','移动电话']
dept_keys = ["部门", "dep", "department",'sba','division','dvision','sbu','function','modality','bu'] # 更新了部门关键词
pos_keys = ["职务", "职位", "岗位",'position', "title", "经理", "销售",'职能','responsibility']
loc_keys = ["地点", "驻地", "location", "loc","工作地",'office','城市','区域']

# —— 主程序流程 ——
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
    # 临时存放 .xlsx 的文件夹（用于 .xls 转换）
    temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_"))
    converted_excel_file = input_excel_file # 默认设置为原始文件路径

    current_file_invalid_sheets = [] # 存储当前文件处理失败的sheet信息
    
    excel_app = None # Initialize excel COM object to None for each file and inner try block

    try:
        # —— 2. 处理 .xls 文件转换成 .xlsx ——
        if input_excel_file.suffix.lower() == '.xls':
            print(f"  正在转换 .xls 文件到 .xlsx: {input_excel_file.name}")
            xlsx_path = temp_dir / (input_excel_file.stem + ".xlsx")
            
            try:
                # pythoncom.CoInitialize() # Optional: If you see COM errors related to threading/initialization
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
                        # Log specific open errors
                        print(f"  尝试用密码 '{pwd}' 打开文件失败: {open_e}")
                        continue

                if not opened:
                    current_file_invalid_sheets.append(f"{input_excel_file.name} (无法打开或解密)")
                    print(f"  跳过文件 {input_excel_file.name} (无法打开或解密).")
                    continue # Skip this file, move to the next in the outer loop
                
                wb.SaveAs(str(xlsx_path), FileFormat=51)  # 51 = xlsx
                wb.Close()
                converted_excel_file = xlsx_path
                print(f"  转换完成: {xlsx_path.name}")

            except Exception as e:
                # Catch any specific error related to excel COM object here
                current_file_invalid_sheets.append(f"{input_excel_file.name} (转换时出错: {e})")
                print(f"  跳过文件 {input_excel_file.name} (转换时出错: {e}).")
                continue # Skip this file, move to the next in the outer loop
            finally:
                # Ensure excel_app object is properly closed and released
                if excel_app is not None:
                    try:
                        excel_app.Quit()
                    except Exception as quit_e:
                        print(f"  警告: 关闭 Excel 应用程序时出错: {quit_e}")
                    finally:
                        # Explicitly release COM object reference
                        if excel_app: # Check if it's still a valid object before del
                            del excel_app
                        excel_app = None 
                        # pythoncom.CoUninitialize() # Optional: If pythoncom.CoInitialize() was called

        elif input_excel_file.suffix.lower() == '.xlsx':
            print(f"  文件已是 .xlsx 格式，无需转换: {input_excel_file.name}")
            pass # Already XLSX, no conversion needed
        else:
            current_file_invalid_sheets.append(f"{input_excel_file.name} (不支持的文件类型，已跳过)")
            print(f"  跳过文件 {input_excel_file.name} (不支持的文件类型).")
            continue

        # —— 3. 处理 Excel 文件的所有 Sheet ——
        try:
            # Pandas ExcelFile object is typically lightweight and doesn't hold files open tightly
            book = pd.ExcelFile(str(converted_excel_file))
        except Exception as e:
            current_file_invalid_sheets.append(f"{input_excel_file.name} (无法读取文件: {e})")
            print(f"  跳过文件 {input_excel_file.name} (无法读取文件: {e}).")
            continue # Skip this file, move to the next in the outer loop

        for sheet in book.sheet_names:
            print(f"    正在处理 Sheet: {sheet}")
            workbook_openpyxl = None # Initialize for finally block
            
            # --- 尝试从文件名或Sheet名提取年份作为信息时效 ---
            sheet_info_t = None
            extracted_year_from_filename = extract_year_from_name(input_excel_file.name)
            extracted_year_from_sheetname = extract_year_from_name(sheet)
            
            if extracted_year_from_filename:
                sheet_info_t = str(extracted_year_from_filename)
            elif extracted_year_from_sheetname:
                sheet_info_t = str(extracted_year_from_sheetname)
            
            # 保留显示提取到的年份，如果为None则显示"未识别"
            print(f"      本表格的信息时效（根据文件名/Sheet名识别）: {sheet_info_t if sheet_info_t else '未识别，将使用默认值'}")
            # --- 年份提取逻辑结束 ---

            try:
                df_full_sheet = pd.read_excel(
                    str(converted_excel_file),
                    sheet_name=sheet,
                    header=None,
                    dtype=str
                ).fillna("")

                # --- 处理合并单元格并填充 df_full_sheet ---
                try:
                    # 使用 openpyxl 再次加载工作簿以获取合并单元格信息
                    # Removed read_only=True to prevent potential issues with merged_cells attribute
                    workbook_openpyxl = load_workbook(filename=str(converted_excel_file))
                    sheet_openpyxl = workbook_openpyxl[sheet]

                    # 遍历所有合并单元格区域并填充 df_full_sheet
                    for merged_cell_range in sheet_openpyxl.merged_cells.ranges:
                        min_col_idx, min_row_idx, max_col_idx, max_row_idx = merged_cell_range.bounds
                        
                        # Get value from df_full_sheet (which pandas already read)
                        main_cell_value = df_full_sheet.iloc[min_row_idx - 1, min_col_idx - 1]

                        # Fill the entire merged range in df_full_sheet
                        df_full_sheet.iloc[
                            min_row_idx - 1 : max_row_idx,
                            min_col_idx - 1 : max_col_idx
                        ] = main_cell_value
                    
                    print(f"      Sheet {sheet}: 合并单元格已填充。")

                except Exception as e:
                    print(f"      警告: Sheet {sheet} 处理合并单元格时发生错误 ({e})，将跳过合并单元格填充。")
                finally:
                    # Ensure the openpyxl workbook is closed to release file handle
                    if workbook_openpyxl:
                        workbook_openpyxl.close()
                # --- 合并单元格代码块结束 ---

                preview = df_full_sheet.head(10).copy()

                header_row = None
                found_column_indices = {
                    "name_cols": [],
                    "phone_col": None,
                    "dept_col": None,
                    "pos_col": None,
                    "loc_col": None
                }

                # —— 3.2 尝试“有表头”情形：在前 10 行（当作可能的表头）搜索“列名”关键词 ——
                for i in range(min(10, preview.shape[0])):
                    row = preview.iloc[i].astype(str).str.lower()
                    
                    potential_cols = {
                        "name": [], "phone": [], "dept": [], "pos": [], "loc": []
                    }

                    for j, cell_content in enumerate(row):
                        if any(k in cell_content for k in name_keys):
                            potential_cols["name"].append(j)
                        if any(k in cell_content for k in phone_keys):
                            potential_cols["phone"].append(j)
                        if any(k in cell_content for k in dept_keys):
                            potential_cols["dept"].append(j)
                        if any(k in cell_content for k in pos_keys):
                            potential_cols["pos"].append(j)
                        if any(k in cell_content for k in loc_keys):
                            potential_cols["loc"].append(j)

                    if potential_cols["name"] and potential_cols["phone"]:
                        best_name_idx = -1
                        best_phone_idx = -1
                        min_dist = float('inf')

                        for n_idx in potential_cols["name"]:
                            for p_idx in potential_cols["phone"]:
                                if p_idx > n_idx and (p_idx - n_idx) < min_dist:
                                    min_dist = (p_idx - n_idx)
                                    best_name_idx = n_idx
                                    best_phone_idx = p_idx
                        
                        if best_name_idx != -1 and best_phone_idx != -1:
                            header_row = i
                            found_column_indices["name_cols"].append(best_name_idx)
                            found_column_indices["phone_col"] = best_phone_idx

                            for j_idx in potential_cols["name"]:
                                if j_idx != best_name_idx and j_idx != best_phone_idx and len(found_column_indices["name_cols"]) < 2:
                                    if abs(j_idx - best_name_idx) <= 3:
                                        found_column_indices["name_cols"].append(j_idx)
                                        break

                            for col_type, indices in potential_cols.items():
                                if col_type not in ["name", "phone"]:
                                    for idx in indices:
                                        if idx not in found_column_indices["name_cols"] and idx != found_column_indices["phone_col"]:
                                            if col_type == "dept" and found_column_indices["dept_col"] is None: # 仍旧是取第一个部门列
                                                found_column_indices["dept_col"] = idx
                                            elif col_type == "pos" and found_column_indices["pos_col"] is None:
                                                found_column_indices["pos_col"] = idx
                                            elif col_type == "loc" and found_column_indices["loc_col"] is None:
                                                found_column_indices["loc_col"] = idx
                            
                            found_column_indices["name_cols"].sort()
                            break

                # —— 3.3 如果找到了 header_row，就按“有表头”处理 ——
                if header_row is not None and found_column_indices["name_cols"] and found_column_indices["phone_col"] is not None:
                    sheet_has_valid_data = False

                    name_col_idx_primary = found_column_indices["name_cols"][0]
                    name_col_idx_secondary = found_column_indices["name_cols"][1] if len(found_column_indices["name_cols"]) > 1 else None
                    phone_col_idx = found_column_indices["phone_col"]
                    dept_col_idx = found_column_indices["dept_col"]
                    pos_col_idx = found_column_indices["pos_col"]
                    loc_col_idx = found_column_indices["loc_col"]

                    data_rows_start_idx = header_row + 1

                    for r_abs_idx in range(data_rows_start_idx, df_full_sheet.shape[0]):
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

                        department = ""
                        if dept_col_idx is not None and dept_col_idx < df_full_sheet.shape[1]:
                            department = str(df_full_sheet.iloc[r_abs_idx, dept_col_idx]).strip()
                        
                        position = ""
                        if pos_col_idx is not None and pos_col_idx < df_full_sheet.shape[1]:
                            position = str(df_full_sheet.iloc[r_abs_idx, pos_col_idx]).strip()

                        location = ""
                        if loc_col_idx is not None and loc_col_idx < df_full_sheet.shape[1]:
                            location = str(df_full_sheet.iloc[r_abs_idx, loc_col_idx]).strip()

                        # 应用 Sheet 级别的信息时效，如果未从文件名/Sheet名提取到，则保留空，后续统一填入
                        final_info_t_for_row = sheet_info_t if sheet_info_t else ""

                        tmp = pd.DataFrame([{
                            "公司": "",
                            "姓名": current_name,
                            "部门": department,
                            "职务": position,
                            "驻地": location,
                            "手机": mobile,
                            "入司时间": "",
                            "信息时效": final_info_t_for_row, # 应用提取到的年份或空
                            "沟通记录": "",
                            "信息更新": "",
                            "备注": ""
                        }])

                        if not tmp.empty:
                            all_files_results.append(tmp)
                            sheet_has_valid_data = True

                    if not sheet_has_valid_data:
                        current_file_invalid_sheets.append(f"{input_excel_file.name} -> {sheet} (有表头，但所有列对提取后均无有效数据)")
                        print(f"      Sheet {sheet} 无有效数据.")
                    else:
                        print(f"      Sheet {sheet} 处理完成，有有效数据.")


                # —— 3.4 如果 header_row 依旧为 None，就当作“无表头”情形处理 ——
                else:
                    num_rows, num_cols = preview.shape
                    no_header_primary_pair = {"name_col": None, "phone_col": None}
                    
                    for j_name in range(num_cols):
                        for j_phone in range(num_cols):
                            if j_name == j_phone:
                                continue
                            
                            consecutive_valid_rows = 0
                            for i_start_row in range(min(num_rows, 8)):
                                name_val = is_chinese_name(preview.iloc[i_start_row, j_name]) or is_english_name(preview.iloc[i_start_row, j_name])
                                phone_val = extract_mobile(preview.iloc[i_start_row, j_phone])

                                if name_val is not None and phone_val is not None:
                                    consecutive_valid_rows += 1
                                else:
                                    consecutive_valid_rows = 0

                                if consecutive_valid_rows >= 3:
                                    no_header_primary_pair["name_col"] = j_name
                                    no_header_primary_pair["phone_col"] = j_phone
                                    break
                            
                            if no_header_primary_pair["name_col"] is not None:
                                break
                        
                        if no_header_primary_pair["name_col"] is not None:
                            break

                    if no_header_primary_pair["name_col"] is None or no_header_primary_pair["phone_col"] is None:
                        current_file_invalid_sheets.append(f"{input_excel_file.name} -> {sheet} (无表头，前10行无连续三行同时含姓名&电话的列对)")
                        print(f"      Sheet {sheet} (无表头，未找到有效列对).")
                        continue

                    sheet_has_valid_data = False

                    name_col_idx_primary = no_header_primary_pair["name_col"]
                    phone_col_idx = no_header_primary_pair["phone_col"]
                    
                    for r_abs_idx in range(df_full_sheet.shape[0]):
                        current_name = None
                        if name_col_idx_primary < df_full_sheet.shape[1]:
                            original_name_cell_content_primary = df_full_sheet.iloc[r_abs_idx, name_col_idx_primary]
                            current_name = is_chinese_name(original_name_cell_content_primary)
                            if current_name is None:
                                current_name = is_english_name(original_name_cell_content_primary)
                        
                        mobile = None
                        if phone_col_idx < df_full_sheet.shape[1]:
                            phone_cell_content = df_full_sheet.iloc[r_abs_idx, phone_col_idx]
                            mobile = extract_mobile(phone_cell_content)

                        if mobile is None or current_name is None:
                            continue
                        
                        # 应用 Sheet 级别的信息时效，如果未从文件名/Sheet名提取到，则保留空，后续统一填入
                        final_info_t_for_row = sheet_info_t if sheet_info_t else ""

                        tmp = pd.DataFrame([{
                            "公司": "",
                            "姓名": current_name,
                            "部门": "",
                            "职务": "",
                            "驻地": "",
                            "手机": mobile,
                            "入司时间": "",
                            "信息时效": final_info_t_for_row, # 应用提取到的年份或空
                            "沟通记录": "",
                            "信息更新": "",
                            "备注": ""
                        }])

                        if not tmp.empty:
                            all_files_results.append(tmp)
                            sheet_has_valid_data = True

                    if not sheet_has_valid_data:
                        current_file_invalid_sheets.append(f"{input_excel_file.name} -> {sheet} (无表头，但所有列对提取后均无有效数据)")
                        print(f"      Sheet {sheet} 无有效数据.")
                    else:
                        print(f"      Sheet {sheet} 处理完成，有有效数据.")

            except Exception as e:
                current_file_invalid_sheets.append(f"{input_excel_file.name} -> {sheet} (处理时发生意外错误: {e})")
                print(f"      Sheet {sheet} 处理失败: {e}")
    finally:
        # 清理当前文件的临时文件夹
        if temp_dir.exists():
            try:
                shutil.rmtree(temp_dir)
            except OSError as e:
                print(f"警告: 无法删除临时文件夹 {temp_dir}。错误: {e}")
        
        # 将当前文件的无效 sheet 信息添加到总列表中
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
# 这一步放在所有文件处理完之后
company = simpledialog.askstring("公司名称", "请输入公司名称：")
if not company:
    messagebox.showerror("错误", "未输入公司名称，程序终止。")
    exit()

# info_t 现在作为默认值，如果表格中未提取到年份，则使用此值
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
    
    # 填充那些未能从文件名/Sheet名获取到信息时效的行
    # 确保 info_t 字段在df_new_data中是str类型，以便后续比较
    df_new_data["信息时效"] = df_new_data["信息时效"].replace('', default_info_t)
    df_new_data["手机"] = df_new_data["手机"].astype(str)

    output_filename = f"{company}.xlsx"
    out_filepath = Path(output_dir) / output_filename

    if out_filepath.exists():
        try:
            print(f"  发现现有结果文件 '{out_filepath.name}'，尝试合并...")
            old_df = pd.read_excel(out_filepath, dtype=str)
            old_df["手机"] = old_df["手机"].astype(str)
            
            # --- 新的合并去重逻辑 ---
            combined_all_records = pd.concat([old_df, df_new_data], ignore_index=True)
            
            # 初始化一个字典来存储每个手机号的最终记录
            merged_records_dict = {}

            # 遍历所有记录
            for index, row in combined_all_records.iterrows():
                mobile_number = row["手机"]
                
                # 如果是新的手机号，直接添加
                if mobile_number not in merged_records_dict:
                    merged_records_dict[mobile_number] = row.to_dict()
                else:
                    # 如果手机号已存在，进行信息补充和覆盖
                    existing_record = merged_records_dict[mobile_number]
                    
                    for col in combined_all_records.columns:
                        if col == "手机":
                            continue # 手机号是合并键，跳过

                        new_value = str(row[col]).strip() if not pd.isna(row[col]) else ""
                        existing_value = str(existing_record.get(col, "")).strip()

                        if col == "信息时效":
                            # 时效信息：以时间大的为准
                            try:
                                # 尝试将时效信息转换为整数进行比较，更精确地处理YYMM格式
                                # 例如 '201005' > '200912'
                                new_time_val = int(new_value) if new_value.isdigit() else 0
                                existing_time_val = int(existing_value) if existing_value.isdigit() else 0
                                
                                if new_time_val > existing_time_val:
                                    merged_records_dict[mobile_number][col] = new_value
                                # 如果相等或新值更小，但现有为空，新值不为空，则更新
                                elif not existing_value and new_value: 
                                     merged_records_dict[mobile_number][col] = new_value
                            except ValueError: # Handle cases where info_t might not be purely numeric
                                # 如果转换失败，或者不是纯数字，则优先选择非空的值，新值覆盖旧值
                                if new_value and not existing_value:
                                     merged_records_dict[mobile_number][col] = new_value
                                elif new_value and existing_value: # 如果两者都存在且非数字，新值覆盖旧值
                                     merged_records_dict[mobile_number][col] = new_value

                        # 针对公司字段的特殊处理：新数据有值，旧数据无值则更新；新旧都有，新数据覆盖旧数据。
                        # （与之前版本保持一致，因为它满足“新加入信息”的要求）
                        elif col == "公司":
                            if new_value and (not existing_value or new_value != existing_value):
                                merged_records_dict[mobile_number][col] = new_value
                        else:
                            # 其他字段：新值不为空，则覆盖旧值（无论旧值是否为空）
                            if new_value:
                                merged_records_dict[mobile_number][col] = new_value
            
            final_df = pd.DataFrame(list(merged_records_dict.values()))
            
            # 确保列顺序正确
            target_cols = ["公司", "姓名", "部门", "职务", "驻地", "手机",
                           "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
            # 确保所有目标列都在 final_df 中，如果缺失则添加空列
            for col in target_cols:
                if col not in final_df.columns:
                    final_df[col] = ""
            final_df = final_df[target_cols] # 重新排序
            
            print(f"  合并和去重完成，总计 {len(final_df)} 条记录.")
            # --- 新的合并去重逻辑结束 ---

        except Exception as e:
            messagebox.showwarning("警告", f"无法读取或合并现有结果文件 {out_filepath.name}，将只保存本次处理的新数据。错误: {e}")
            print(f"  警告: 无法读取或合并现有结果文件。将只保存本次处理的新数据。错误: {e}")
            # 如果合并失败，退回到只对新数据去重并保存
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

# 确保目录存在，以防万一
out_filepath.parent.mkdir(parents=True, exist_ok=True)
final_df.to_excel(out_filepath, index=False)
messagebox.showinfo("完成", f"所有文件处理完毕，结果已合并保存到：\n{out_filepath}")
print(f"\n最终结果已保存到：{out_filepath}")