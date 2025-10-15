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
    修改后的手机号提取函数：只取前11位数字作为手机号信息
    如果 cell 中存在连续数字，取前11位并且以 1 开头的数字作为手机号；否则返回 None。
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

    # 修改：只取前11位数字，如果长度大于等于11位且以1开头
    if len(s_cleaned) >= 11 and s_cleaned.startswith("1"):
        return s_cleaned[:11]  # 只取前11位
    else:
        return None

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

# 关键词列表
name_keys = ["姓名", "名字", "name", "full name", "english name", "first name", "last name","中文名"]
phone_keys = [ "手机", "mobile",'cell phone','移动电话','联系方式']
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

                    current_phone = None
                    if phone_col_idx < df_full_sheet.shape[1]:
                        original_phone_cell_content = df_full_sheet.iloc[r_abs_idx, phone_col_idx]
                        current_phone = extract_mobile(original_phone_cell_content)

                    # 如果有姓名和电话，就记录
                    if (current_name_part1 or current_name_part2) and current_phone:
                        sheet_has_valid_data = True

                        # 合并姓名
                        combined_name = ""
                        if current_name_part1:
                            combined_name += current_name_part1
                        if current_name_part2:
                            if combined_name:
                                combined_name += " " + current_name_part2
                            else:
                                combined_name = current_name_part2

                        # 提取其他信息
                        current_dept = ""
                        if dept_col_idx is not None and dept_col_idx < df_full_sheet.shape[1]:
                            dept_cell_content = df_full_sheet.iloc[r_abs_idx, dept_col_idx]
                            if not pd.isna(dept_cell_content) and str(dept_cell_content).strip():
                                current_dept = str(dept_cell_content).strip()

                        current_pos = ""
                        if pos_col_idx is not None and pos_col_idx < df_full_sheet.shape[1]:
                            pos_cell_content = df_full_sheet.iloc[r_abs_idx, pos_col_idx]
                            if not pd.isna(pos_cell_content) and str(pos_cell_content).strip():
                                current_pos = str(pos_cell_content).strip()

                        current_loc = ""
                        if loc_col_idx is not None and loc_col_idx < df_full_sheet.shape[1]:
                            loc_cell_content = df_full_sheet.iloc[r_abs_idx, loc_col_idx]
                            if not pd.isna(loc_cell_content) and str(loc_cell_content).strip():
                                current_loc = str(loc_cell_content).strip()

                        # 构建记录
                        record = {
                            "公司": "",
                            "姓名": combined_name,
                            "部门": current_dept,
                            "职务": current_pos,
                            "驻地": current_loc,
                            "手机": current_phone,
                            "入司时间": "",
                            "信息时效": sheet_info_t if sheet_info_t else "",
                            "沟通记录": "",
                            "信息更新": "",
                            "备注": f"来源: {sheet}"
                        }
                        all_extracted_data.append(record)

                if not sheet_has_valid_data:
                    invalid_sheets_summary.append(f"{sheet} (有表头但无有效数据)")
                    print(f"      Sheet {sheet}: 有表头但无有效数据。")
                else:
                    print(f"      Sheet {sheet}: 有表头，已提取数据。")

            # —— 3.4 如果没有找到表头，尝试"无表头"情形：逐行扫描 ——
            else:
                sheet_has_valid_data = False
                print(f"      Sheet {sheet}: 未找到有效表头，尝试无表头模式。")

                for r_abs_idx in range(df_full_sheet.shape[0]):
                    row_data = df_full_sheet.iloc[r_abs_idx]

                    # 遍历该行的每个单元格，寻找姓名和电话的组合
                    for c_idx in range(len(row_data)):
                        cell_content = row_data.iloc[c_idx]
                        if pd.isna(cell_content) or not str(cell_content).strip():
                            continue

                        # 检查当前单元格是否为姓名
                        current_name = is_chinese_name(cell_content)
                        if current_name is None:
                            current_name = is_english_name(cell_content)

                        if current_name:
                            # 在相邻单元格中寻找电话
                            current_phone = None
                            for offset in [-2, -1, 1, 2]:  # 检查前后2个单元格
                                adjacent_c_idx = c_idx + offset
                                if 0 <= adjacent_c_idx < len(row_data):
                                    adjacent_cell_content = row_data.iloc[adjacent_c_idx]
                                    current_phone = extract_mobile(adjacent_cell_content)
                                    if current_phone:
                                        break

                            # 如果找到了姓名和电话的组合
                            if current_phone:
                                sheet_has_valid_data = True

                                # 尝试提取部门信息（通常在姓名前面）
                                current_dept = ""
                                if c_idx > 0:
                                    dept_candidate = row_data.iloc[c_idx - 1]
                                    if not pd.isna(dept_candidate) and str(dept_candidate).strip():
                                        dept_str = str(dept_candidate).strip()
                                        # 简单检查：如果不是姓名也不是电话，可能是部门
                                        if not is_chinese_name(dept_str) and not is_english_name(dept_str) and not extract_mobile(dept_str):
                                            current_dept = dept_str

                                # 构建记录
                                record = {
                                    "公司": "",
                                    "姓名": current_name,
                                    "部门": current_dept,
                                    "职务": "",
                                    "驻地": "",
                                    "手机": current_phone,
                                    "入司时间": "",
                                    "信息时效": sheet_info_t if sheet_info_t else "",
                                    "沟通记录": "",
                                    "信息更新": "",
                                    "备注": f"来源: {sheet}"
                                }
                                all_extracted_data.append(record)

                if not sheet_has_valid_data:
                    invalid_sheets_summary.append(f"{sheet} (无表头且无有效数据)")
                    print(f"      Sheet {sheet}: 无表头且无有效数据。")
                else:
                    print(f"      Sheet {sheet}: 无表头，已提取数据。")

        except Exception as e:
            invalid_sheets_summary.append(f"{sheet} (处理时出错: {e})")
            print(f"      Sheet {sheet}: 处理时出错: {e}")

    # —— 4. 处理提取到的数据 ——
    if all_extracted_data:
        print(f"\n文件处理完毕，共提取 {len(all_extracted_data)} 条有效记录。")
        
        # 报告无效的 sheet
        if invalid_sheets_summary:
            print(f"\n以下 Sheet 未能处理或无有效数据：")
            for invalid_info in invalid_sheets_summary:
                print(f"  - {invalid_info}")

        # 转换为 DataFrame
        final_df = pd.DataFrame(all_extracted_data)

        # 获取用户输入的公司名称和默认信息时效
        company_name = simpledialog.askstring("输入公司名称", "请输入公司名称:")
        if not company_name:
            company_name = "未知公司"

        default_info_t = simpledialog.askstring("输入默认信息时效", "请输入默认信息时效（如2012）:")
        if not default_info_t:
            default_info_t = "2012"

        # 填充公司名称
        final_df["公司"] = company_name

        # 填充信息时效（如果为空）
        final_df["信息时效"] = final_df["信息时效"].replace('', default_info_t)

        # 按手机号去重，保留第一条记录
        final_df = final_df.drop_duplicates(subset=["手机"], keep="first")

        # 确保列顺序
        target_cols = ["公司", "姓名", "部门", "职务", "驻地", "手机", "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
        final_df = final_df[target_cols]

        # 选择输出文件夹
        output_folder = select_folder("请选择输出文件夹")
        output_filename = output_folder / f"{company_name}_通讯录整理结果.xlsx"

        # 保存结果
        final_df.to_excel(output_filename, index=False)

        print(f"\n处理完成！")
        print(f"总共整理了 {len(final_df)} 条有效联系人信息")
        print(f"结果已保存到: {output_filename}")

        # 显示前几条记录作为示例
        print(f"\n前5条记录示例：")
        print(final_df.head().to_string(index=False))

        messagebox.showinfo("处理完成", f"成功处理了 {len(final_df)} 条联系人信息！\n结果已保存到: {output_filename}")

    else:
        print("\n未提取到任何有效数据。")
        messagebox.showwarning("处理完成", "未提取到任何有效数据。")

finally:
    # —— 5. 清理临时文件 ——
    if temp_dir.exists():
        try:
            shutil.rmtree(temp_dir)
            print(f"\n临时文件夹已清理: {temp_dir}")
        except Exception as cleanup_e:
            print(f"\n警告: 清理临时文件夹时出错: {cleanup_e}")

print("\n程序执行完毕。")

