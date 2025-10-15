import os
import re
import tempfile
from pathlib import Path
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import win32com.client  # Windows only
import shutil # 用于清理临时文件夹

# —— 界面初始化 ——
root = tk.Tk()
root.withdraw() # 隐藏主窗口

def select_excel_file(prompt):
    """
    让用户选择一个 .xls 或 .xlsx 文件。
    """
    file_path = filedialog.askopenfilename(
        title=prompt,
        filetypes=[("Excel files", "*.xls *.xlsx"), ("All files", "*.*")]
    )
    if not file_path:
        messagebox.showerror("错误", "未选择文件，程序终止。")
        exit()
    return Path(file_path)

def select_folder(prompt):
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
    """
    if pd.isna(cell):
        return None
    s = re.sub(r"\D", "", str(cell))
    return s if len(s) == 11 and s.startswith("1") else None

def is_chinese_name(s):
    """
    检查字符串是否为有效的中文姓名（1到4个汉字）。
    Returns the cleaned Chinese name string if valid, otherwise None.
    """
    if pd.isna(s):
        return None
    s_str = str(s).strip()
    chinese_cleaned_s = re.sub(r'[^\u4e00-\u9fff]', '', s_str)
    if bool(re.fullmatch(r"[\u4e00-\u9fff]{1,4}", chinese_cleaned_s)):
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

# 关键词列表
name_keys = ["姓名", "名字", "name", "full name", "english name", "first name", "last name"]
phone_keys = ["电话", "手机", "mobile", "mp","直拨",'cell phone']
dept_keys = ["部门", "dep", "department"]
pos_keys = ["职务", "职位", "岗位", "position", "title", "经理", "销售"]
loc_keys = ["地点", "驻地", "location", "loc", "city", "城市","工作地"]

def count_non_empty_cells(row_series):
    """计算Series（DataFrame的一行）中非空单元格的数量。"""
    # 假设空字符串也算空，根据实际数据情况可以调整
    return row_series.astype(str).apply(lambda x: x.strip() != '').sum()


# —— 主程序流程 ——
all_results = [] # 存储当前文件所有sheet的有效数据
invalid_sheets_summary = [] # 存储当前文件处理失败的sheet信息

# —— 1. 选择单个 Excel 文件 ——
input_excel_file = select_excel_file("请选择要处理的 Excel 文件")

# 临时存放 .xlsx 的文件夹（用于 .xls 转换）
temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_"))
converted_excel_file = input_excel_file # 默认设置为原始文件路径

# —— 2. 处理 .xls 文件转换成 .xlsx ——
# 只有当文件是 .xls 格式时才进行转换
if input_excel_file.suffix.lower() == '.xls':
    xlsx_path = temp_dir / (input_excel_file.stem + ".xlsx")
    excel = None
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.DisplayAlerts = False
        passwords = [None, "loveamber", "LOVEAMBER"]

        opened = False
        for pwd in passwords:
            try:
                wb = excel.Workbooks.Open(str(input_excel_file), ReadOnly=True, Password=pwd)
                opened = True
                break
            except Exception:
                continue

        if not opened:
            messagebox.showerror("错误", f"无法打开或解密文件: {input_excel_file.name}。程序终止。")
            if excel: excel.Quit()
            # Clean up temp directory if conversion fails for .xls file
            if temp_dir.exists():
                shutil.rmtree(temp_dir)
            exit()

        wb.SaveAs(str(xlsx_path), FileFormat=51)  # 51 = xlsx
        wb.Close()
        converted_excel_file = xlsx_path
    except Exception as e:
        messagebox.showerror("错误", f"文件转换时出错: {e}。程序终止。")
        if excel: excel.Quit()
        # Clean up temp directory if conversion fails for .xls file
        if temp_dir.exists():
            shutil.rmtree(temp_dir)
        exit()
    finally:
        if excel: excel.Quit()
elif input_excel_file.suffix.lower() == '.xlsx':
    # If it's already an XLSX, no conversion is needed.
    pass
else:
    # Handle other unexpected file types, though select_excel_file should prevent this
    messagebox.showerror("错误", "不支持的文件类型。请选择 .xls 或 .xlsx 文件。")
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()

# —— 3. 处理 Excel 文件的所有 Sheet ——
try:
    book = pd.ExcelFile(str(converted_excel_file))
except Exception as e:
    messagebox.showerror("错误", f"无法读取文件: {converted_excel_file.name}。错误: {e}。程序终止。")
    # Clean up temp directory if reading fails
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()

for sheet in book.sheet_names:
    try:
        # 完整读取整个sheet的数据
        df_full_sheet = pd.read_excel(
            str(converted_excel_file),
            sheet_name=sheet,
            header=None, # 读取时不带表头
            dtype=str
        ).fillna("")

        # —— 3.1 先用 header=None 读取前 10 行作为 preview ——
        preview = df_full_sheet.head(10).copy()

        header_row = None
        # Modified: store column indices for name(s), phone, department, position, location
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
            
            current_row_potential_names = []
            
            # Identify all potential column indices for each type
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

            # Prioritize finding a primary name and phone column pair first
            if potential_cols["name"] and potential_cols["phone"]:
                # Try to find the closest phone to a name
                best_name_idx = -1
                best_phone_idx = -1
                min_dist = float('inf')

                # Find the primary name and phone column that are "closest"
                for n_idx in potential_cols["name"]:
                    for p_idx in potential_cols["phone"]:
                        # Ensure phone is not to the left of name, or very far
                        if p_idx > n_idx and (p_idx - n_idx) < min_dist:
                            min_dist = (p_idx - n_idx)
                            best_name_idx = n_idx
                            best_phone_idx = p_idx
                
                if best_name_idx != -1 and best_phone_idx != -1:
                    header_row = i
                    found_column_indices["name_cols"].append(best_name_idx)
                    found_column_indices["phone_col"] = best_phone_idx

                    # Now, try to find a second name column.
                    # It should be different from primary name and phone, and also a name keyword match.
                    # And ideally, close to the primary name column.
                    for j_idx in potential_cols["name"]:
                        if j_idx != best_name_idx and j_idx != best_phone_idx and len(found_column_indices["name_cols"]) < 2:
                             # Arbitrary: second name column should be within 3 columns of the primary name column
                             if abs(j_idx - best_name_idx) <= 3:
                                found_column_indices["name_cols"].append(j_idx)
                                break # Found a second name column

                    # Now, assign other columns if found in this header row
                    for col_type, indices in potential_cols.items():
                        if col_type not in ["name", "phone"]: # Already handled name and phone
                            for idx in indices:
                                # Ensure it's not one of the name or phone columns already found
                                if idx not in found_column_indices["name_cols"] and idx != found_column_indices["phone_col"]:
                                    if col_type == "dept" and found_column_indices["dept_col"] is None:
                                        found_column_indices["dept_col"] = idx
                                    elif col_type == "pos" and found_column_indices["pos_col"] is None:
                                        found_column_indices["pos_col"] = idx
                                    elif col_type == "loc" and found_column_indices["loc_col"] is None:
                                        found_column_indices["loc_col"] = idx
                    
                    # Sort name columns for consistent processing
                    found_column_indices["name_cols"].sort()
                    break # Found header row, break from outer loop


        # —— 3.3 如果找到了 header_row，就按“有表头”处理 ——
        if header_row is not None and found_column_indices["name_cols"] and found_column_indices["phone_col"] is not None:
            sheet_has_valid_data = False

            name_col_idx_primary = found_column_indices["name_cols"][0]
            name_col_idx_secondary = found_column_indices["name_cols"][1] if len(found_column_indices["name_cols"]) > 1 else None
            phone_col_idx = found_column_indices["phone_col"]
            dept_col_idx = found_column_indices["dept_col"]
            pos_col_idx = found_column_indices["pos_col"]
            loc_col_idx = found_column_indices["loc_col"]

            # 从 header_row + 1 行开始遍历数据行
            data_rows_start_idx = header_row + 1

            for r_abs_idx in range(data_rows_start_idx, df_full_sheet.shape[0]):
                # Extracting Name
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
                
                # Extracting Phone
                mobile = None
                if phone_col_idx < df_full_sheet.shape[1]:
                    phone_cell_content = df_full_sheet.iloc[r_abs_idx, phone_col_idx]
                    mobile = extract_mobile(phone_cell_content)

                if mobile is None or current_name is None: # 手机号或姓名不合法，跳过
                    continue

                # Extracting Department, Position, Location
                department = ""
                if dept_col_idx is not None and dept_col_idx < df_full_sheet.shape[1]:
                    department = str(df_full_sheet.iloc[r_abs_idx, dept_col_idx]).strip()
                
                position = ""
                if pos_col_idx is not None and pos_col_idx < df_full_sheet.shape[1]:
                    position = str(df_full_sheet.iloc[r_abs_idx, pos_col_idx]).strip()

                location = ""
                if loc_col_idx is not None and loc_col_idx < df_full_sheet.shape[1]:
                    location = str(df_full_sheet.iloc[r_abs_idx, loc_col_idx]).strip()

                tmp = pd.DataFrame([{
                    "公司": "",
                    "姓名": current_name,
                    "部门": department,
                    "职务": position,
                    "驻地": location,
                    "手机": mobile,
                    "入司时间": "",
                    "信息时效": "",
                    "沟通记录": "",
                    "信息更新": "",
                    "备注": ""
                }])

                if not tmp.empty:
                    all_results.append(tmp)
                    sheet_has_valid_data = True

            if not sheet_has_valid_data:
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (有表头，但所有列对提取后均无有效数据)")


        # —— 3.4 如果 header_row 依旧为 None，就当作“无表头”情形处理 ——
        else:
            num_rows, num_cols = preview.shape
            # For no-header, we still need to find a primary name and phone column based on data patterns
            # We will only identify the primary name and phone columns here.
            # Other columns (dept, pos, loc) will not be automatically identified without headers.
            no_header_primary_pair = {"name_col": None, "phone_col": None}
            
            # Iterate through all possible name and phone column pairs
            for j_name in range(num_cols):
                for j_phone in range(num_cols):
                    if j_name == j_phone:
                        continue
                    
                    consecutive_valid_rows = 0
                    # Check for 3 consecutive rows with valid name and phone
                    for i_start_row in range(min(num_rows, 8)): # Check preview for up to 8 rows
                        name_val = is_chinese_name(preview.iloc[i_start_row, j_name]) or is_english_name(preview.iloc[i_start_row, j_name])
                        phone_val = extract_mobile(preview.iloc[i_start_row, j_phone])

                        if name_val is not None and phone_val is not None:
                            consecutive_valid_rows += 1
                        else:
                            consecutive_valid_rows = 0 # Reset if not consecutive

                        if consecutive_valid_rows >= 3:
                            no_header_primary_pair["name_col"] = j_name
                            no_header_primary_pair["phone_col"] = j_phone
                            break # Found a good pair, stop checking for this j_name/j_phone combination
                    
                    if no_header_primary_pair["name_col"] is not None: # If a pair is found
                        break # Break out of j_phone loop
                
                if no_header_primary_pair["name_col"] is not None: # If a pair is found
                    break # Break out of j_name loop


            if no_header_primary_pair["name_col"] is None or no_header_primary_pair["phone_col"] is None:
                invalid_sheets_summary.append(f"{input_excel_file.name.split('/')[-1]} -> {sheet} (无表头，前10行无连续三行同时含姓名&电话的列对)")
                continue

            # From df_full_sheet, process data based on the identified primary name and phone columns
            sheet_has_valid_data = False

            name_col_idx_primary = no_header_primary_pair["name_col"]
            phone_col_idx = no_header_primary_pair["phone_col"]
            
            # For "no-header" case, we won't try to find a second name column or other specific columns
            # as it's unreliable without explicit headers.

            for r_abs_idx in range(df_full_sheet.shape[0]): # 遍历所有行
                # Extracting Name
                current_name = None
                if name_col_idx_primary < df_full_sheet.shape[1]:
                    original_name_cell_content_primary = df_full_sheet.iloc[r_abs_idx, name_col_idx_primary]
                    current_name = is_chinese_name(original_name_cell_content_primary)
                    if current_name is None:
                        current_name = is_english_name(original_name_cell_content_primary)
                
                # Extracting Phone
                mobile = None
                if phone_col_idx < df_full_sheet.shape[1]:
                    phone_cell_content = df_full_sheet.iloc[r_abs_idx, phone_col_idx]
                    mobile = extract_mobile(phone_cell_content)

                if mobile is None or current_name is None:
                    continue

                # For no-header, Department, Position, Location will remain empty as we don't have headers to identify them.
                tmp = pd.DataFrame([{
                    "公司": "",
                    "姓名": current_name,
                    "部门": "", # No header, so empty
                    "职务": "", # No header, so empty
                    "驻地": "", # No header, so empty
                    "手机": mobile,
                    "入司时间": "",
                    "信息时效": "",
                    "沟通记录": "",
                    "信息更新": "",
                    "备注": ""
                }])

                if not tmp.empty:
                    all_results.append(tmp)
                    sheet_has_valid_data = True

            if not sheet_has_valid_data:
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (无表头，但所有列对提取后均无有效数据)")
    except Exception as e:
        invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (处理时发生意外错误: {e})")


# —— 4. 请求公司/时效/输出目录 ——
company = simpledialog.askstring("公司名称", "请输入公司名称：")
if not company:
    messagebox.showerror("错误", "未输入公司名称，程序终止。")
    # Clean up temp directory if exit
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()
info_t = simpledialog.askstring("信息时效", "请输入信息时效（如 201202）：")
if not info_t:
    messagebox.showerror("错误", "未输入信息时效，程序终止。")
    # Clean up temp directory if exit
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()
output_dir = select_folder("请选择结果输出目录")

# —— 5. 合并 & 去重 & 导出 ——
final_df = pd.DataFrame() # 用于存储最终的合并结果

if all_results:
    # 先将所有收集到的数据合并
    df_new_data = pd.concat(all_results, ignore_index=True)
    df_new_data["公司"] = company
    df_new_data["信息时效"] = info_t

    # 确保手机列是可哈希的类型
    df_new_data["手机"] = df_new_data["手机"].astype(str)

    # 最终输出文件名只保留公司名
    output_filename = f"{company}.xlsx"
    out_filepath = Path(output_dir) / output_filename

    if out_filepath.exists():
        try:
            old_df = pd.read_excel(out_filepath, dtype=str)
            old_df["手机"] = old_df["手机"].astype(str)

            # 合并新旧数据
            combined_df = pd.concat([old_df, df_new_data], ignore_index=True)

            # 根据手机号分组，并保留信息更多的一行
            combined_df['info_count'] = combined_df.apply(count_non_empty_cells, axis=1)

            final_df = combined_df.loc[combined_df.groupby('手机')['info_count'].idxmax()].reset_index(drop=True)

            # 移除辅助的 info_count 列
            final_df = final_df.drop(columns=['info_count'])

        except Exception as e:
            messagebox.showwarning("警告", f"无法读取或合并现有结果文件 {out_filepath.name}，将只保存本次处理的新数据。错误: {e}")
            final_df = df_new_data.drop_duplicates(subset=["手机"], keep="first") # 此时只对本次新数据去重
    else:
        final_df = df_new_data.drop_duplicates(subset=["手机"], keep="first") # 如果文件不存在，直接对本次新数据去重
else:
    cols = ["公司", "姓名", "部门", "职务", "驻地", "手机",
            "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
    final_df = pd.DataFrame(columns=cols)
    output_filename = f"{company}.xlsx" # 即使没有数据，也定义输出文件名
    out_filepath = Path(output_dir) / output_filename


# 确保目录存在，以防万一
out_filepath.parent.mkdir(parents=True, exist_ok=True)
final_df.to_excel(out_filepath, index=False)
messagebox.showinfo("完成", f"文件处理完毕，结果已保存到：\n{out_filepath}")

# —— 6. 报告无效 sheet ——
if invalid_sheets_summary:
    messagebox.showwarning(
        "部分 Sheet 未处理或无有效数据",
        f"在处理文件 {input_excel_file.name} 时，以下 Sheet 未被处理或未提取到有效数据：\n" + "\n".join(invalid_sheets_summary)
    )

# —— 7. 清理临时文件 ——
if temp_dir.exists(): # 确保临时目录存在才清理
    try:
        shutil.rmtree(temp_dir)
    except OSError as e:
        messagebox.showwarning("清理失败", f"无法删除临时文件夹：{temp_dir}\n错误：{e}")