import os
import re
import tempfile
from pathlib import Path
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import win32com.client  # Windows only
import shutil
import traceback # 导入 traceback 模块用于打印详细错误信息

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
    print(f"DEBUG: 选择了文件: {file_path}")
    return Path(file_path)

def select_folder(prompt):
    """
    让用户选择一个文件夹。
    """
    path = filedialog.askdirectory(title=prompt)
    if not path:
        messagebox.showerror("错误", f"未选择 {prompt}，程序终止。")
        exit()
    print(f"DEBUG: 选择了输出目录: {path}")
    return Path(path)

# —— 2. 定义提取与校验函数 ——
def extract_mobile(cell):
    """
    如果 cell 中存在连续 11 位并且以 1 开头的数字，则返回该数字；否则返回 None。
    """
    if pd.isna(cell):
        return None
    s = re.sub(r"\D", "", str(cell))
    mobile = s if len(s) == 11 and s.startswith("1") else None
    # print(f"DEBUG: 提取手机号 '{cell}' -> '{mobile}'") # 调试手机号提取，如果太多输出可以注释掉
    return mobile

def is_chinese_name(s):
    """
    检查字符串是否为有效的中文姓名（1到4个汉字）。
    Returns the cleaned Chinese name string if valid, otherwise None.
    """
    if pd.isna(s):
        return None
    s_str = str(s).strip()
    chinese_cleaned_s = re.sub(r'[^\u4e00-\u9fff]', '', s_str)
    is_valid = bool(re.fullmatch(r"[\u4e00-\u9fff]{1,4}", chinese_cleaned_s))
    # print(f"DEBUG: 检查中文名 '{s_str}' -> {is_valid} ({chinese_cleaned_s})") # 调试姓名提取
    return chinese_cleaned_s if is_valid else None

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
    is_valid = bool(re.fullmatch(r"[a-zA-Z\s.-]{2,30}", english_cleaned_s.strip())) and re.search(r'[a-zA-Z]', english_cleaned_s)
    # print(f"DEBUG: 检查英文名 '{s_str}' -> {is_valid} ({english_cleaned_s})") # 调试姓名提取
    return english_cleaned_s.strip() if is_valid else None

def is_valid_any_name(s):
    """
    检查字符串是否为有效姓名（中文或英文）。
    """
    return is_chinese_name(s) is not None or is_english_name(s) is not None

# 关键词：识别列名
# 为了避免 'phone' 关键词匹配到 'company'，将 'company_keys' 放在 'phone_keys' 之前处理，
# 并且确保一旦某个关键列（公司、姓名、电话）的索引被确定，就不会再被其他无关关键词覆盖。
company_keys = ["公司", "company", "unit", "企业", "公司名称"] 
name_keys = ["姓名", "名字", "name", "full name", "english name", "first name", "last name"]
phone_keys = ["电话", "手机", "mobile", "直拨", "cell phone", "cellphone"] 
dept_keys = ["部门", "dep", "department"]
pos_keys = ["职务", "职位", "岗位", "position", "title", "经理", "销售", "team"]
loc_keys = ["地点", "驻地", "location", "loc", "city", "城市", "工作地"]
comm_keys = ["沟通记录", "comment", "discussion", "talk"]
remark_keys = ["备注", "remark", "notes", "product", "education"]

# 定义所有目标输出列的名称，用于确保 DataFrame 结构一致
OUTPUT_COLUMNS = ["公司", "姓名", "部门", "职务", "驻地", "手机", 
                  "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]

def count_non_empty_cells(row_series):
    """计算Series（DataFrame的一行）中非空单元格的数量。"""
    return row_series.astype(str).apply(lambda x: x.strip() != '').sum()


# —— 主程序流程 ——
all_results = [] # 存储当前文件所有sheet的有效数据
invalid_sheets_summary = [] # 存储当前文件处理失败的sheet信息

# —— 1. 选择单个 Excel 文件 ——
input_excel_file = select_excel_file("请选择要处理的 Excel 文件")

# 临时存放 .xlsx 的文件夹（用于 .xls 转换）
temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_"))
converted_excel_file = input_excel_file # 默认设置为原始文件路径
print(f"DEBUG: 临时目录: {temp_dir}")

# —— 2. 处理 .xls 文件转换成 .xlsx ——
if input_excel_file.suffix.lower() == '.xls':
    xlsx_path = temp_dir / (input_excel_file.stem + ".xlsx")
    excel = None
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.DisplayAlerts = False
        passwords = [None, "loveamber", "LOVEAMBER"]

        opened = False
        print(f"DEBUG: 尝试打开 .xls 文件: {input_excel_file.name}")
        for pwd in passwords:
            try:
                wb = excel.Workbooks.Open(str(input_excel_file), ReadOnly=True, Password=pwd)
                opened = True
                print(f"DEBUG: 文件 {input_excel_file.name} 成功打开 (密码: {pwd if pwd else '无'})。")
                break
            except Exception:
                print(f"DEBUG: 尝试打开文件失败 (密码: {pwd if pwd else '无'})。")
                continue

        if not opened:
            messagebox.showerror("错误", f"无法打开或解密文件: {input_excel_file.name}。程序终止。")
            if excel: excel.Quit()
            if temp_dir.exists():
                shutil.rmtree(temp_dir)
            exit()

        wb.SaveAs(str(xlsx_path), FileFormat=51)  # 51 = xlsx
        wb.Close()
        converted_excel_file = xlsx_path
        print(f"DEBUG: 文件已转换为 XLSX 格式: {converted_excel_file}")
    except Exception as e:
        messagebox.showerror("错误", f"文件转换时出错: {e}。程序终止。")
        print(f"DEBUG: 文件转换错误: {e}")
        traceback.print_exc()
        if excel: excel.Quit()
        if temp_dir.exists():
            shutil.rmtree(temp_dir)
        exit()
    finally:
        if excel: excel.Quit()
elif input_excel_file.suffix.lower() == '.xlsx':
    print(f"DEBUG: 文件已经是 XLSX 格式，无需转换。")
    pass
else:
    messagebox.showerror("错误", "不支持的文件类型。请选择 .xls 或 .xlsx 文件。")
    print(f"DEBUG: 不支持的文件类型: {input_excel_file.suffix}")
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()

# —— 3. 处理 Excel 文件的所有 Sheet ——
try:
    book = pd.ExcelFile(str(converted_excel_file), engine='openpyxl') # Explicitly specify engine
    print(f"DEBUG: 成功加载 Excel 文件。包含 Sheet: {book.sheet_names}")
except Exception as e:
    messagebox.showerror("错误", f"无法读取文件: {converted_excel_file.name}。错误: {e}。程序终止。")
    print(f"DEBUG: 读取 Excel 文件错误: {e}")
    traceback.print_exc()
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()

for sheet in book.sheet_names:
    print(f"\n--- 正在处理 Sheet: {sheet} ---") # Debugging: 打印当前处理的Sheet
    try:
        # 完整读取整个sheet的数据用于预览和表头识别
        df_full_sheet = pd.read_excel(
            str(converted_excel_file),
            sheet_name=sheet,
            header=None, # 读取时不带表头
            dtype=str,
            engine='openpyxl'
        ).fillna("")
        print(f"DEBUG: Sheet '{sheet}' 已加载为 df_full_sheet，形状: {df_full_sheet.shape}")

        # —— 3.1 从 df_full_sheet 获取前 10 行作为 preview ——
        preview = df_full_sheet.head(10).copy()
        print(f"DEBUG: 预览前 10 行数据:")
        print(preview.to_string()) # 使用 to_string() 避免截断显示

        header_row = None
        # 初始化列索引字典
        idx = {"company": None, "name": None, "phone": None, "dept": None, "pos": None, "loc": None, "comm": None, "remark": None}
        print(f"DEBUG: 初始列索引 (idx): {idx}")

        # —— 3.2 尝试在 preview 中搜索列名关键词，识别表头行 ——
        for i in range(min(10, preview.shape[0])):
            row = preview.iloc[i].astype(str).str.lower()
            print(f"DEBUG: 检查第 {i} 行作为潜在表头: {row.tolist()}")
            
            # 使用一个临时字典来存储当前行扫描到的索引
            current_row_idx = {k: None for k in idx} 
            
            for j, cell_content in enumerate(row):
                # 预处理单元格内容，移除所有空白字符
                cleaned_cell = re.sub(r"\s+", "", cell_content)
                
                # 优先匹配关键列，一旦匹配到就不再尝试覆盖
                if current_row_idx["company"] is None and any(k in cleaned_cell for k in company_keys):
                    current_row_idx["company"] = j
                if current_row_idx["name"] is None and any(k in cleaned_cell for k in name_keys):
                    current_row_idx["name"] = j
                if current_row_idx["phone"] is None and any(k in cleaned_cell for k in phone_keys):
                    current_row_idx["phone"] = j
                
                # 其他列可以继续匹配
                if current_row_idx["dept"] is None and any(k in cleaned_cell for k in dept_keys):
                    current_row_idx["dept"] = j
                if current_row_idx["pos"] is None and any(k in cleaned_cell for k in pos_keys):
                    current_row_idx["pos"] = j
                if current_row_idx["loc"] is None and any(k in cleaned_cell for k in loc_keys):
                    current_row_idx["loc"] = j
                if current_row_idx["comm"] is None and any(k in cleaned_cell for k in comm_keys):
                    current_row_idx["comm"] = j
                if current_row_idx["remark"] is None and any(k in cleaned_cell for k in remark_keys):
                    current_row_idx["remark"] = j

            # 一个有效的表头行必须至少包含公司、姓名和电话列
            if current_row_idx["company"] is not None and current_row_idx["name"] is not None and current_row_idx["phone"] is not None:
                header_row = i
                idx = current_row_idx # 如果找到有效表头，更新全局idx
                print(f"DEBUG: 找到表头行在索引: {header_row}")
                print(f"DEBUG: 最终识别到的列索引 (idx): {idx}")
                break
        
        if header_row is None:
            print(f"DEBUG: 未能在前 10 行中找到有效的表头行。")


        # —— 3.3 如果找到了 header_row，就按“有表头”处理 ——
        if header_row is not None:
            df = pd.read_excel(
                str(converted_excel_file),
                sheet_name=sheet,
                header=header_row,
                dtype=str,
                engine='openpyxl'
            ).fillna("")
            print(f"DEBUG: Sheet '{sheet}' 已加载为 df，使用表头行 {header_row}。形状: {df.shape}")
            print(f"DEBUG: DataFrame ({sheet}) 的实际列名: {df.columns.tolist()}") # 打印实际列名

            # 对公司、部门、职务、驻地列进行向下填充，因为它们通常重复
            for key in ("company", "dept", "pos", "loc"):
                c_idx = idx[key]
                if c_idx is not None:
                    try:
                        # 尝试获取列名。如果原始索引 c_idx 对应的列名不在 df.columns 中
                        # 说明 header_row 之后的列结构发生了变化，需要更灵活地查找
                        if c_idx < len(df.columns): # 检查数字索引是否有效
                            col_name_from_df = df.columns[c_idx] # 获取该索引处的列名
                            if col_name_from_df in df.columns: # 再次确认列名存在
                                df[col_name_from_df] = df[col_name_from_df].replace('', pd.NA).ffill().fillna("")
                                print(f"DEBUG: 列 '{col_name_from_df}' (原始索引 {c_idx}) 已向下填充。")
                            else:
                                idx[key] = None # 如果列名不在df.columns中，则设为None
                                print(f"DEBUG: 警告: 原始索引 {c_idx} 对应的列名 '{col_name_from_df}' 在 DataFrame 中不存在。'{key}' 列的索引已设为 None。")
                        else:
                            idx[key] = None # 如果索引越界，说明该列不存在于实际的DataFrame中
                            print(f"DEBUG: 警告: 原始索引 {c_idx} 超出 DataFrame 列范围。'{key}' 列的索引已设为 None。")
                    except IndexError: # 如果c_idx超出了df.columns的范围
                        idx[key] = None
                        print(f"DEBUG: 警告: 访问索引 {c_idx} 时发生 IndexError。'{key}' 列的索引已设为 None。")
                    except Exception as fill_err:
                        print(f"DEBUG: 填充列 '{key}' 时发生错误: {fill_err}")
                        traceback.print_exc()

            # 将找到的列索引映射到 df 中的实际列名
            cols = df.columns.tolist()
            def get_col_name(index_val):
                if index_val is None:
                    return None
                if 0 <= index_val < len(cols):
                    return cols[index_val]
                return None

            company_col = get_col_name(idx["company"])
            name_col = get_col_name(idx["name"])
            phone_col = get_col_name(idx["phone"])
            dept_col = get_col_name(idx["dept"])
            pos_col = get_col_name(idx["pos"])
            loc_col = get_col_name(idx["loc"])
            comm_col = get_col_name(idx["comm"])
            remark_col = get_col_name(idx["remark"])
            
            print(f"DEBUG: 映射后的列名: 公司={company_col}, 姓名={name_col}, 手机={phone_col}, 部门={dept_col}, 职务={pos_col}, 驻地={loc_col}, 沟通记录={comm_col}, 备注={remark_col}")

            processed_rows = []
            for r_idx in range(df.shape[0]):
                # print(f"DEBUG: 处理 Sheet '{sheet}' 的第 {r_idx} 行...")
                
                company_val = ""
                # 安全地获取公司值
                if company_col is not None and company_col in df.columns:
                    company_val = df[company_col].iloc[r_idx].strip()
                
                if not company_val:
                    # print(f"DEBUG: 跳过行 {r_idx} (原始行 {header_row + 1 + r_idx})，因为公司名称为空或无效: '{company_val}'")
                    continue

                original_name_cell_content = ""
                if name_col is not None and name_col in df.columns:
                    original_name_cell_content = df[name_col].iloc[r_idx]
                
                current_name = is_chinese_name(original_name_cell_content)

                if current_name is not None:
                    if idx["name"] is not None and (idx["name"] + 1) < len(cols):
                        adjacent_col_name = cols[idx["name"] + 1]
                        if adjacent_col_name in df.columns:
                            adjacent_cell_content = df[adjacent_col_name].iloc[r_idx]
                            english_name_found = is_english_name(adjacent_cell_content)
                            if english_name_found:
                                current_name = f"{current_name} {english_name_found}"
                
                if current_name is None:
                    current_name = is_english_name(original_name_cell_content)

                if current_name is None:
                    # print(f"DEBUG: 跳过行 {r_idx} (原始行 {header_row + 1 + r_idx})，因为姓名无效: '{original_name_cell_content}'")
                    continue

                mobile = None
                if phone_col is not None and phone_col in df.columns:
                    mobile = extract_mobile(df[phone_col].iloc[r_idx])
                
                if mobile is None:
                    # print(f"DEBUG: 跳过行 {r_idx} (原始行 {header_row + 1 + r_idx})，因为手机号无效: '{df[phone_col].iloc[r_idx] if phone_col and phone_col in df.columns else 'N/A'}'")
                    continue
                
                # 安全地获取其他列的值
                dept_val = df[dept_col].iloc[r_idx].strip() if dept_col is not None and dept_col in df.columns else ""
                pos_val = df[pos_col].iloc[r_idx].strip() if pos_col is not None and pos_col in df.columns else ""
                loc_val = df[loc_col].iloc[r_idx].strip() if loc_col is not None and loc_col in df.columns else ""
                comm_val = df[comm_col].iloc[r_idx].strip() if comm_col is not None and comm_col in df.columns else ""
                remark_val = df[remark_col].iloc[r_idx].strip() if remark_col is not None and remark_col in df.columns else ""

                processed_rows.append({
                    "公司": company_val,
                    "姓名": current_name,
                    "部门": dept_val,
                    "职务": pos_val,
                    "驻地": loc_val,
                    "手机": mobile,
                    "入司时间": "",
                    "信息时效": "",
                    "沟通记录": comm_val,
                    "信息更新": "",
                    "备注": remark_val
                })

            # 关键修改：即使 processed_rows 为空，也用 OUTPUT_COLUMNS 强制创建 DataFrame，确保列名存在
            tmp_df = pd.DataFrame(processed_rows, columns=OUTPUT_COLUMNS)
            
            # 这行代码在循环内部的 `if not company_val: continue` 已经处理了，理论上这里不再需要，但保留作为双重检查
            if not tmp_df.empty: # 只有当DataFrame不为空时才进行过滤，避免对空DataFrame操作
                tmp_df = tmp_df[tmp_df["公司"].astype(str).str.strip() != '']
            
            print(f"DEBUG: Sheet '{sheet}' 提取到 {len(tmp_df)} 条有效数据。")

            if tmp_df.empty:
                invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (有表头，但未提取到任何有效数据或有效公司信息)")
            else:
                all_results.append(tmp_df)

        # —— 3.4 如果 header_row 依旧为 None，则视为处理失败 ——
        else:
            invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (未找到有效的表头行：至少需要包含公司、姓名和电话列)")
            print(f"DEBUG: Sheet '{sheet}' 未找到有效的表头行。")
            continue # 处理下一个 Sheet

    except Exception as e:
        invalid_sheets_summary.append(f"{input_excel_file.name} -> {sheet} (处理时发生意外错误: {e})")
        print(f"DEBUG: Sheet '{sheet}' 发生错误: {e}") # Debugging: 打印具体错误
        traceback.print_exc() # Debugging: 打印完整堆栈信息
        continue

# —— 4. 请求信息时效和输出目录 ——
info_t = simpledialog.askstring("信息时效", "请输入信息时效（如 201202）：")
if not info_t:
    messagebox.showerror("错误", "未输入信息时效，程序终止。")
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()
output_dir = select_folder("请选择结果输出目录")
if not output_dir:
    messagebox.showerror("错误", "未选择结果输出目录，程序终止。")
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()

# —— 5. 合并 & 按公司分类导出 ——
if all_results:
    final_combined_df = pd.concat(all_results, ignore_index=True)
    final_combined_df["信息时效"] = info_t
    
    # 确保 '手机' 列为字符串类型，以便正确去重
    final_combined_df["手机"] = final_combined_df["手机"].astype(str)
    print(f"DEBUG: 所有 Sheet 合并后的总数据量: {len(final_combined_df)} 条。")

    unique_companies = final_combined_df["公司"].unique()
    print(f"DEBUG: 识别到的唯一公司数量: {len(unique_companies)}")

    for company_name in unique_companies:
        company_df = final_combined_df[final_combined_df["公司"] == company_name].copy()

        # 提示用户确认或修改公司名称
        modified_company_name = simpledialog.askstring(
            "确认公司名称",
            f"请确认或修改公司名称 '{company_name}'：",
            initialvalue=company_name
        )

        if not modified_company_name:
            messagebox.showwarning("警告", f"公司名称 '{company_name}' 未确认或为空，将跳过该公司的导出。")
            print(f"DEBUG: 跳过公司 '{company_name}' 的导出，因为名称未确认或为空。")
            continue
        
        # 使用（可能已修改的）公司名称更新 '公司' 列
        company_df["公司"] = modified_company_name

        # 处理去重并与现有文件合并
        output_filename = f"{modified_company_name}.xlsx"
        out_filepath = Path(output_dir) / output_filename
        print(f"DEBUG: 正在处理公司 '{modified_company_name}'，输出路径: {out_filepath}")

        if out_filepath.exists():
            try:
                old_df = pd.read_excel(out_filepath, dtype=str, engine='openpyxl')
                old_df["手机"] = old_df["手机"].astype(str)
                print(f"DEBUG: 发现现有文件，旧数据量: {len(old_df)}")

                # 合并并基于 '手机' 进行去重，保留信息更完整的那一行
                combined_with_old_df = pd.concat([old_df, company_df], ignore_index=True)
                combined_with_old_df['info_count'] = combined_with_old_df.apply(count_non_empty_cells, axis=1)
                final_company_df = combined_with_old_df.loc[combined_with_old_df.groupby('手机')['info_count'].idxmax()].reset_index(drop=True)
                final_company_df = final_company_df.drop(columns=['info_count'])
                print(f"DEBUG: 合并并去重后 '{modified_company_name}' 的数据量: {len(final_company_df)}")

            except Exception as e:
                messagebox.showwarning("警告", f"无法读取或合并现有文件 {out_filepath.name}，将只保存本次处理的新数据。错误: {e}")
                print(f"DEBUG: 读取/合并旧文件错误: {e}")
                traceback.print_exc()
                final_company_df = company_df.drop_duplicates(subset=["手机"], keep="first")
        else:
            final_company_df = company_df.drop_duplicates(subset=["手机"], keep="first")
            print(f"DEBUG: 无现有文件，直接去重后 '{modified_company_name}' 的数据量: {len(final_company_df)}")
        
        # 确保输出目录存在
        out_filepath.parent.mkdir(parents=True, exist_ok=True)
        final_company_df.to_excel(out_filepath, index=False)
        messagebox.showinfo("导出完成", f"公司 {modified_company_name} 的数据已保存到：\n{out_filepath}")
        print(f"DEBUG: 公司 '{modified_company_name}' 数据已导出。")

else:
    messagebox.showinfo("完成", "未从文件中提取到任何有效数据。")
    print(f"DEBUG: 没有提取到任何有效数据。")

# —— 6. 报告无效 sheet ——
if invalid_sheets_summary:
    report_message = f"在处理文件 {input_excel_file.name} 时，以下 Sheet 未被处理或未提取到有效数据：\n" + "\n".join(invalid_sheets_summary)
    messagebox.showwarning("部分 Sheet 未处理或无有效数据", report_message)
    print(f"DEBUG: 无效 Sheet 总结:\n{report_message}")

# —— 7. 清理临时文件 ——
if temp_dir.exists():
    try:
        shutil.rmtree(temp_dir)
        print(f"DEBUG: 临时文件夹已清理: {temp_dir}")
    except OSError as e:
        messagebox.showwarning("清理失败", f"无法删除临时文件夹：{temp_dir}\n错误：{e}")
        print(f"DEBUG: 清理临时文件夹失败: {e}")
        traceback.print_exc()