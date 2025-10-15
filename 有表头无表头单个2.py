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


# 关键词：仅用于有表头时识别列名
name_keys = ["姓名", "名字", "name", "full name", "english name", "first name", "last name"]
phone_keys = ["电话", "手机", "mobile", "mp","直拨"]

# 新增：职位关键词
position_keys = ["部", "销售", "经理", "行政", "财务", "hr", "finance", "sale", "mkt", "lss","admin","cts","market","cas"]
# 新增：避开的职位关键词
position_avoid_keys = ["chris", "john", "mary", "姓名", "电话", "手机", "名字"] # 示例关键词，你可以根据需要添加

def find_position_info(df_full_sheet, name_row_idx, name_col_idx, search_rows_up=15, search_cols_side=2):
    """
    从指定姓名单元格开始，在限定的矩形区域内（向上15行，姓名列及左右各2列）搜索最近的职位信息。
    df_full_sheet: 包含整个sheet数据的DataFrame (header=None)
    name_row_idx: 姓名单元格的行索引 (基于 df_full_sheet)
    name_col_idx: 姓名单元格的列索引 (基于 df_full_sheet)
    search_rows_up: 向上搜索的最大行数 (从姓名行向上)
    search_cols_side: 向左和向右搜索的最大列数
    """
    best_position = ""
    min_manhattan_dist = float('inf')

    num_rows, num_cols = df_full_sheet.shape

    # 定义搜索的矩形区域的精确边界
    start_row = max(0, name_row_idx - search_rows_up)
    end_row = name_row_idx + 1 # +1 是因为 range 是开区间，包含姓名行

    start_col = max(0, name_col_idx - search_cols_side)
    end_col = min(num_cols, name_col_idx + search_cols_side + 1)


    for r in range(start_row, end_row):
        for c in range(start_col, end_col):
            # 跳过姓名单元格自身，因为姓名不是职位
            if r == name_row_idx and c == name_col_idx:
                continue

            cell_content = str(df_full_sheet.iloc[r, c]).strip().lower()

            # 检查单元格内容是否包含任何 *避免* 关键词
            if any(key in cell_content for key in position_avoid_keys):
                continue # 如果包含避免关键词，则跳过此单元格

            # 计算曼哈顿距离
            manhattan_dist = abs(r - name_row_idx) + abs(c - name_col_idx)

            # 检查单元格内容是否包含任何职位关键词
            for key in position_keys:
                if key in cell_content:
                    if manhattan_dist < min_manhattan_dist:
                        best_position = df_full_sheet.iloc[r, c].strip()
                        min_manhattan_dist = manhattan_dist
                    break # 找到一个关键词就跳出内层循环，检查下一个单元格（为了找到最近的）

    return best_position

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
temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_")) #
converted_excel_file = input_excel_file # 默认设置为原始文件路径

# —— 2. 处理 .xls 文件转换成 .xlsx ——
# 只有当文件是 .xls 格式时才进行转换
if input_excel_file.suffix.lower() == '.xls': #
    xlsx_path = temp_dir / (input_excel_file.stem + ".xlsx") #
    excel = None
    try:
        excel = win32com.client.Dispatch("Excel.Application") #
        excel.DisplayAlerts = False #
        passwords = [None, "loveamber", "LOVEAMBER"] #

        opened = False #
        for pwd in passwords: #
            try:
                wb = excel.Workbooks.Open(str(input_excel_file), ReadOnly=True, Password=pwd) #
                opened = True #
                break #
            except Exception: #
                continue #

        if not opened: #
            messagebox.showerror("错误", f"无法打开或解密文件: {input_excel_file.name}。程序终止。") #
            if excel: excel.Quit() #
            # Clean up temp directory if conversion fails for .xls file
            if temp_dir.exists():
                shutil.rmtree(temp_dir)
            exit() #

        wb.SaveAs(str(xlsx_path), FileFormat=51)  # 51 = xlsx
        wb.Close() #
        converted_excel_file = xlsx_path #
    except Exception as e:
        messagebox.showerror("错误", f"文件转换时出错: {e}。程序终止。") #
        if excel: excel.Quit() #
        # Clean up temp directory if conversion fails for .xls file
        if temp_dir.exists():
            shutil.rmtree(temp_dir)
        exit() #
    finally:
        if excel: excel.Quit() #
elif input_excel_file.suffix.lower() == '.xlsx':
    # If it's already an XLSX, no conversion is needed.
    # We still create temp_dir but don't use it for this file.
    # It will be cleaned up at the end.
    pass # No action needed, converted_excel_file is already set to input_excel_file
else:
    # Handle other unexpected file types, though select_excel_file should prevent this
    messagebox.showerror("错误", "不支持的文件类型。请选择 .xls 或 .xlsx 文件。")
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()

# —— 3. 处理 Excel 文件的所有 Sheet ——
try:
    book = pd.ExcelFile(str(converted_excel_file)) #
except Exception as e:
    messagebox.showerror("错误", f"无法读取文件: {converted_excel_file.name}。错误: {e}。程序终止。") #
    # Clean up temp directory if reading fails
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit() #

for sheet in book.sheet_names: #
    try:
        # 完整读取整个sheet的数据用于职位搜索
        df_full_sheet = pd.read_excel( #
            str(converted_excel_file), #
            sheet_name=sheet, #
            header=None, # 读取时不带表头
            dtype=str #
        ).fillna("") #

        # —— 3.1 先用 header=None 读取前 10 行作为 preview ——
        preview = df_full_sheet.head(10).copy() # 从完整数据中获取前10行预览

        header_row = None #
        found_name_phone_pairs = [] #

        # —— 3.2 尝试“有表头”情形：在前 10 行（当作可能的表头）搜索“列名”关键词 ——
        for i in range(min(10, preview.shape[0])): #
            row = preview.iloc[i].astype(str).str.lower() #

            current_row_potential_names = [] #
            current_row_potential_phones = [] #

            for j, cell in enumerate(row): #
                if any(k in cell for k in name_keys): #
                    current_row_potential_names.append(j) #
                if any(k in cell for k in phone_keys): #
                    current_row_potential_phones.append(j) #

            temp_pairs = [] #
            phones_to_check = list(current_row_potential_phones) #

            for name_idx in sorted(current_row_potential_names): #
                closest_phone_idx = None #
                min_dist = float('inf') #

                for phone_idx in phones_to_check: #
                    if phone_idx > name_idx and (phone_idx - name_idx) < min_dist: #
                        min_dist = phone_idx - name_idx #
                        closest_phone_idx = phone_idx #

                if closest_phone_idx is not None: #
                    temp_pairs.append({"name": name_idx, "phone": closest_phone_idx}) #
                    phones_to_check.remove(closest_phone_idx) #

            if temp_pairs: #
                header_row = i #
                found_name_phone_pairs = temp_pairs #
                break #

        # —— 3.3 如果找到了 header_row，就按“有表头”处理 ——
        if header_row is not None: #
            sheet_has_valid_data = False #

            for pair in found_name_phone_pairs: #
                name_col_idx = pair["name"] # 这是基于 df_full_sheet 的索引
                phone_col_idx = pair["phone"] # 这是基于 df_full_sheet 的索引

                # 确保列索引在 df_full_sheet 的列范围内
                if name_col_idx >= df_full_sheet.shape[1] or phone_col_idx >= df_full_sheet.shape[1]: #
                    continue #

                # 从 header_row + 1 行开始遍历数据行
                data_rows_start_idx = header_row + 1 #

                for r_abs_idx in range(data_rows_start_idx, df_full_sheet.shape[0]): #
                    original_name_cell_content = df_full_sheet.iloc[r_abs_idx, name_col_idx]
                    current_name = is_chinese_name(original_name_cell_content) # 优先检查是否为中文名

                    # 如果找到了中文名
                    if current_name is not None:
                        # 检查右边一个单元格是否有英文名
                        if name_col_idx + 1 < df_full_sheet.shape[1]: # 确保不会越界
                            adjacent_cell_content = df_full_sheet.iloc[r_abs_idx, name_col_idx + 1]
                            english_name_found = is_english_name(adjacent_cell_content)
                            if english_name_found:
                                current_name = f"{current_name} {english_name_found}" # 组合姓名

                    # 如果没有中文名，尝试直接将当前单元格作为英文名处理
                    if current_name is None:
                        current_name = is_english_name(original_name_cell_content)

                    phone_cell_content = df_full_sheet.iloc[r_abs_idx, phone_col_idx] #
                    mobile = extract_mobile(phone_cell_content) #

                    if mobile is None or current_name is None: # 手机号或姓名不合法，跳过
                        continue #

                    # 搜索职位信息
                    position_found = find_position_info(df_full_sheet, r_abs_idx, name_col_idx, search_rows_up=15, search_cols_side=2) #

                    tmp = pd.DataFrame([{ #
                        "公司": "", #
                        "姓名": current_name, # 使用处理后的姓名
                        "部门": "", #
                        "职务": position_found, # 使用搜索到的职位
                        "驻地": "", #
                        "手机": mobile, #
                        "入司时间": "", #
                        "信息时效": "", #
                        "沟通记录": "", #
                        "信息更新": "", #
                        "备注": "" #
                    }])

                    if not tmp.empty: #
                        all_results.append(tmp) #
                        sheet_has_valid_data = True #

            if not sheet_has_valid_data: #
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (有表头，但所有列对提取后均无有效数据)") #


        # —— 3.4 如果 header_row 依旧为 None，就当作“无表头”情形处理 ——
        else:
            num_rows, num_cols = preview.shape #
            no_header_name_phone_pairs = [] #

            for j_name in range(num_cols): #
                for j_phone in range(j_name + 1, num_cols): #
                    found_consecutive_3_rows = False #

                    if num_rows < 3: #
                        continue #

                    for i_start_row in range(min(num_rows - 2, 8)): #
                        # For no-header, we need to check if we can find 3 consecutive Chinese names or English names
                        # We'll check for valid names (either Chinese or English) and mobiles
                        # If a column has valid Chinese names, we'll try to find English names to their right.
                        # This logic needs to be careful to not conflate the primary name column with the English name column.

                        # Let's simplify this preview check: just confirm the NAME column has a valid name, and PHONE column has a valid phone
                        # The combined name logic will happen in the main processing loop.
                        name_val_0 = is_chinese_name(preview.iloc[i_start_row + 0, j_name]) or is_english_name(preview.iloc[i_start_row + 0, j_name])
                        name_val_1 = is_chinese_name(preview.iloc[i_start_row + 1, j_name]) or is_english_name(preview.iloc[i_start_row + 1, j_name])
                        name_val_2 = is_chinese_name(preview.iloc[i_start_row + 2, j_name]) or is_english_name(preview.iloc[i_start_row + 2, j_name])

                        if (name_val_0 is not None and extract_mobile(preview.iloc[i_start_row + 0, j_phone]) is not None and #
                            name_val_1 is not None and extract_mobile(preview.iloc[i_start_row + 1, j_phone]) is not None and #
                            name_val_2 is not None and extract_mobile(preview.iloc[i_start_row + 2, j_phone]) is not None): #
                            no_header_name_phone_pairs.append({"name": j_name, "phone": j_phone}) #
                            found_consecutive_3_rows = True #
                            break #

            if not no_header_name_phone_pairs: #
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (无表头，前10行无连续三行同时含姓名&电话的列对)") #
                continue #

            # 从 df_full_sheet 获取数据
            sheet_has_valid_data = False #

            for pair in no_header_name_phone_pairs: #
                name_col_idx = pair["name"] #
                phone_col_idx = pair["phone"] #

                if name_col_idx >= df_full_sheet.shape[1] or phone_col_idx >= df_full_sheet.shape[1]: #
                    continue #

                # 循环数据行，提取姓名、手机、并搜索职位
                for r_abs_idx in range(df_full_sheet.shape[0]): # 遍历所有行
                    original_name_cell_content = df_full_sheet.iloc[r_abs_idx, name_col_idx]
                    current_name = is_chinese_name(original_name_cell_content) # 优先检查是否为中文名

                    # 如果找到了中文名
                    if current_name is not None:
                        # 检查右边一个单元格是否有英文名
                        if name_col_idx + 1 < df_full_sheet.shape[1]: # 确保不会越界
                            adjacent_cell_content = df_full_sheet.iloc[r_abs_idx, name_col_idx + 1]
                            english_name_found = is_english_name(adjacent_cell_content)
                            if english_name_found:
                                current_name = f"{current_name} {english_name_found}" # 组合姓名

                    # 如果没有中文名，尝试直接将当前单元格作为英文名处理
                    if current_name is None:
                        current_name = is_english_name(original_name_cell_content)

                    phone_cell_content = df_full_sheet.iloc[r_abs_idx, phone_col_idx] #
                    mobile = extract_mobile(phone_cell_content) #

                    if mobile is None or current_name is None: #
                        continue #

                    # 搜索职位信息
                    position_found = find_position_info(df_full_sheet, r_abs_idx, name_col_idx, search_rows_up=15, search_cols_side=2) #

                    tmp = pd.DataFrame([{ #
                        "公司": "", #
                        "姓名": current_name, # 使用处理后的姓名
                        "部门": "", #
                        "职务": position_found, #
                        "驻地": "", #
                        "手机": mobile, #
                        "入司时间": "", #
                        "信息时效": "", #
                        "沟通记录": "", #
                        "信息更新": "", #
                        "备注": "" #
                    }])

                    if not tmp.empty: #
                        all_results.append(tmp) #
                        sheet_has_valid_data = True #

            if not sheet_has_valid_data: #
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (无表头，但所有列对提取后均无有效数据)") #
    except Exception as e:
        invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (处理时发生意外错误: {e})") #


# —— 4. 请求公司/时效/输出目录 ——
company = simpledialog.askstring("公司名称", "请输入公司名称：") #
if not company: #
    messagebox.showerror("错误", "未输入公司名称，程序终止。") #
    # Clean up temp directory if exit
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit() #
info_t = simpledialog.askstring("信息时效", "请输入信息时效（如 201202）：") #
if not info_t: #
    messagebox.showerror("错误", "未输入信息时效，程序终止。") #
    # Clean up temp directory if exit
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit() #
output_dir = select_folder("请选择结果输出目录") #

# —— 5. 合并 & 去重 & 导出 ——
final_df = pd.DataFrame() # 用于存储最终的合并结果

if all_results: #
    # 先将所有收集到的数据合并
    df_new_data = pd.concat(all_results, ignore_index=True) #
    df_new_data["公司"] = company #
    df_new_data["信息时效"] = info_t #

    # 确保手机列是可哈希的类型
    df_new_data["手机"] = df_new_data["手机"].astype(str) #

    # 最终输出文件名只保留公司名
    output_filename = f"{company}.xlsx" #
    out_filepath = Path(output_dir) / output_filename #

    if out_filepath.exists(): #
        try:
            old_df = pd.read_excel(out_filepath, dtype=str) #
            old_df["手机"] = old_df["手机"].astype(str) #

            # 合并新旧数据
            combined_df = pd.concat([old_df, df_new_data], ignore_index=True) #

            # 根据手机号分组，并保留信息更多的一行
            combined_df['info_count'] = combined_df.apply(count_non_empty_cells, axis=1) #

            final_df = combined_df.loc[combined_df.groupby('手机')['info_count'].idxmax()].reset_index(drop=True) #

            # 移除辅助的 info_count 列
            final_df = final_df.drop(columns=['info_count']) #

        except Exception as e:
            messagebox.showwarning("警告", f"无法读取或合并现有结果文件 {out_filepath.name}，将只保存本次处理的新数据。错误: {e}") #
            final_df = df_new_data.drop_duplicates(subset=["手机"], keep="first") # 此时只对本次新数据去重
    else:
        final_df = df_new_data.drop_duplicates(subset=["手机"], keep="first") # 如果文件不存在，直接对本次新数据去重
else:
    cols = ["公司", "姓名", "部门", "职务", "驻地", "手机", #
            "入司时间", "信息时效", "沟通记录", "信息更新", "备注"] #
    final_df = pd.DataFrame(columns=cols) #
    output_filename = f"{company}.xlsx" # 即使没有数据，也定义输出文件名
    out_filepath = Path(output_dir) / output_filename #


# 确保目录存在，以防万一
out_filepath.parent.mkdir(parents=True, exist_ok=True) #
final_df.to_excel(out_filepath, index=False) #
messagebox.showinfo("完成", f"文件处理完毕，结果已保存到：\n{out_filepath}") #

# —— 6. 报告无效 sheet ——
if invalid_sheets_summary: #
    messagebox.showwarning( #
        "部分 Sheet 未处理或无有效数据", #
        f"在处理文件 {input_excel_file.name} 时，以下 Sheet 未被处理或未提取到有效数据：\n" + "\n".join(invalid_sheets_summary) #
    )

# —— 7. 清理临时文件 ——
if temp_dir.exists(): # 确保临时目录存在才清理
    try:
        shutil.rmtree(temp_dir) #
    except OSError as e: #
        messagebox.showwarning("清理失败", f"无法删除临时文件夹：{temp_dir}\n错误：{e}") #