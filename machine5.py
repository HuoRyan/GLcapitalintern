import os
import re
import tempfile
from pathlib import Path
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import win32com.client  # Windows only

# —— 界面初始化 ——
root = tk.Tk()
root.withdraw()

def select_folder(prompt):
    path = filedialog.askdirectory(title=prompt)
    if not path:
        messagebox.showerror("错误", f"未选择 {prompt}，程序终止。")
        exit()
    return Path(path)

# —— 1. 选择包含 Excel 文件的文件夹 ——
input_folder = select_folder("请选择包含 Excel (.xls 或 .xlsx) 文件的文件夹")

# 临时存放 .xlsx 的文件夹（用于 .xls 转换）
temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_"))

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
    检查字符串是否为有效的中文姓名。
    - 先清理非汉字字符和多余空格。
    - 匹配 1 到 4 个汉字（放宽姓名长度）。
    """
    if pd.isna(s):
        return False

    s_str = str(s).strip()
    # 移除所有非汉字字符
    cleaned_s = re.sub(r'[^\u4e00-\u9fff]', '', s_str)

    # 匹配 1 到 4 个汉字，可以根据实际情况进一步放宽或调整
    return bool(re.fullmatch(r"[\u4e00-\u9fff]{1,4}", cleaned_s))


# 关键词：仅用于有表头时识别列名
name_keys = ["姓名", "名字", "name"]
phone_keys = ["电话", "手机", "mobile", "mp"]
# 部门、职务、驻地关键词暂时不使用

all_results = [] # 存储所有文件所有sheet的有效数据
invalid_sheets_summary = [] # 存储所有处理失败的sheet信息

# —— 遍历文件夹中的所有 Excel 文件 ——
excel_files = list(input_folder.glob("*.xls")) + list(input_folder.glob("*.xlsx"))

if not excel_files:
    messagebox.showerror("错误", f"在 {input_folder.name} 中未找到任何 .xls 或 .xlsx 文件。程序终止。")
    exit()

for input_excel_file in excel_files:
    converted_excel_file = input_excel_file
    current_file_invalid_sheets = [] # 记录当前文件内遇到的问题

    # —— 2.1 处理 .xls 文件转换成 .xlsx ——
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
                current_file_invalid_sheets.append(f"{input_excel_file.name} (无法打开或解密)")
                if excel: excel.Quit()
                continue # 跳过当前文件，处理下一个

            wb.SaveAs(str(xlsx_path), FileFormat=51)  # 51 = xlsx
            wb.Close()
            converted_excel_file = xlsx_path
        except Exception as e:
            current_file_invalid_sheets.append(f"{input_excel_file.name} (转换时出错: {e})")
            if excel: excel.Quit()
            continue # 跳过当前文件
        finally:
            if excel: excel.Quit()

    # —— 3. 处理每个 Excel 文件的所有 Sheet ——
    try:
        book = pd.ExcelFile(str(converted_excel_file))
    except Exception as e:
        current_file_invalid_sheets.append(f"{converted_excel_file.name} (无法读取文件: {e})")
        invalid_sheets_summary.extend(current_file_invalid_sheets)
        continue # 跳过当前文件

    for sheet in book.sheet_names:
        try:
            # —— 3.1 先用 header=None 读取前 10 行作为 preview ——
            preview = pd.read_excel(
                str(converted_excel_file),
                sheet_name=sheet,
                header=None,
                nrows=10,
                dtype=str
            ).fillna("")

            header_row = None
            found_name_phone_pairs = []

            # —— 3.2 尝试“有表头”情形：在前 10 行（当作可能的表头）搜索“列名”关键词 ——
            for i in range(min(10, preview.shape[0])):
                row = preview.iloc[i].astype(str).str.lower()

                current_row_potential_names = []
                current_row_potential_phones = []

                for j, cell in enumerate(row):
                    if any(k in cell for k in name_keys) and "english name" not in cell:
                        current_row_potential_names.append(j)
                    if any(k in cell for k in phone_keys):
                        current_row_potential_phones.append(j)

                temp_pairs = []
                phones_to_check = list(current_row_potential_phones)

                for name_idx in sorted(current_row_potential_names):
                    closest_phone_idx = None
                    min_dist = float('inf')

                    for phone_idx in phones_to_check:
                        if phone_idx > name_idx and (phone_idx - name_idx) < min_dist:
                            min_dist = phone_idx - name_idx
                            closest_phone_idx = phone_idx

                    if closest_phone_idx is not None:
                        temp_pairs.append({"name": name_idx, "phone": closest_phone_idx})
                        phones_to_check.remove(closest_phone_idx)

                if temp_pairs:
                    header_row = i
                    found_name_phone_pairs = temp_pairs
                    break

            # —— 3.3 如果找到了 header_row，就按“有表头”处理 ——
            if header_row is not None:
                df = pd.read_excel(
                    str(converted_excel_file),
                    sheet_name=sheet,
                    header=header_row,
                    dtype=str
                ).fillna("")

                sheet_has_valid_data = False

                for pair in found_name_phone_pairs:
                    name_col_idx = pair["name"]
                    phone_col_idx = pair["phone"]

                    if name_col_idx >= len(df.columns) or phone_col_idx >= len(df.columns):
                        continue

                    name_col = df.columns[name_col_idx]
                    phone_col = df.columns[phone_col_idx]

                    tmp = pd.DataFrame({
                        "公司": "",
                        "姓名": df[name_col].astype(str).str.strip(),
                        "部门": "",
                        "职务": "",
                        "驻地": "",
                        "手机": df[phone_col].apply(extract_mobile),
                        "入司时间": "",
                        "信息时效": "",
                        "沟通记录": "",
                        "信息更新": "",
                        "备注": ""
                    })
                    tmp = tmp.dropna(subset=["手机"])
                    tmp = tmp[tmp["姓名"].apply(is_chinese_name)]

                    if not tmp.empty:
                        all_results.append(tmp)
                        sheet_has_valid_data = True

                if not sheet_has_valid_data:
                    current_file_invalid_sheets.append(f"{converted_excel_file.name} -> {sheet} (有表头，但所有列对提取后均无有效数据)")


            # —— 3.4 如果 header_row 依旧为 None，就当作“无表头”情形处理 ——
            else:
                num_rows, num_cols = preview.shape
                no_header_name_phone_pairs = []

                for j_name in range(num_cols):
                    for j_phone in range(j_name + 1, num_cols):
                        found_consecutive_3_rows = False

                        if num_rows < 3:
                            continue

                        for i_start_row in range(min(num_rows - 2, 8)):
                            if all(is_chinese_name(preview.iloc[i_start_row + offset, j_name]) and
                                   extract_mobile(preview.iloc[i_start_row + offset, j_phone]) is not None
                                   for offset in (0, 1, 2)):
                                no_header_name_phone_pairs.append({"name": j_name, "phone": j_phone})
                                found_consecutive_3_rows = True
                                break

                if not no_header_name_phone_pairs:
                    current_file_invalid_sheets.append(f"{converted_excel_file.name} -> {sheet} (无表头，前10行无连续三行同时含姓名&电话的列对)")
                    continue

                df_full = pd.read_excel(
                    str(converted_excel_file),
                    sheet_name=sheet,
                    header=None,
                    dtype=str
                ).fillna("")

                sheet_has_valid_data = False

                for pair in no_header_name_phone_pairs:
                    name_col_idx = pair["name"]
                    phone_col_idx = pair["phone"]

                    if name_col_idx >= df_full.shape[1] or phone_col_idx >= df_full.shape[1]:
                        continue

                    tmp = pd.DataFrame({
                        "公司": "",
                        "姓名": df_full.iloc[:, name_col_idx].astype(str).str.strip(),
                        "部门": "",
                        "职务": "",
                        "驻地": "",
                        "手机": df_full.iloc[:, phone_col_idx].apply(extract_mobile),
                        "入司时间": "",
                        "信息时效": "",
                        "沟通记录": "",
                        "信息更新": "",
                        "备注": ""
                    })

                    tmp = tmp.dropna(subset=["手机"])
                    tmp = tmp[tmp["姓名"].apply(is_chinese_name)]

                    if not tmp.empty:
                        all_results.append(tmp)
                        sheet_has_valid_data = True

                if not sheet_has_valid_data:
                    current_file_invalid_sheets.append(f"{converted_excel_file.name} -> {sheet} (无表头，但所有列对提取后均无有效数据)")
        except Exception as e:
            current_file_invalid_sheets.append(f"{converted_excel_file.name} -> {sheet} (处理时发生意外错误: {e})")

    # 将当前文件的无效 sheet 信息汇总到总列表
    invalid_sheets_summary.extend(current_file_invalid_sheets)


# —— 4. 请求公司/时效/输出目录 ——
company = simpledialog.askstring("公司名称", "请输入公司名称：")
if not company:
    messagebox.showerror("错误", "未输入公司名称，程序终止。")
    exit()
info_t = simpledialog.askstring("信息时效", "请输入信息时效（如 201202）：")
if not info_t:
    messagebox.showerror("错误", "未输入信息时效，程序终止。")
    exit()
output_dir = select_folder("请选择结果输出目录")

# —— 5. 合并 & 去重 & 导出 ——
for df in all_results:
    df["公司"] = company
    df["信息时效"] = info_t

if all_results:
    result = pd.concat(all_results, ignore_index=True)
    # 确保手机列是可哈希的类型，以进行去重
    result["手机"] = result["手机"].astype(str)
    # 最终去重，保留第一条
    result = result.drop_duplicates(subset=["手机"], keep="first")
else:
    cols = ["公司", "姓名", "部门", "职务", "驻地", "手机",
            "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
    result = pd.DataFrame(columns=cols)

output_filename = f"{company}.xlsx" # 统一的输出文件名
out = Path(output_dir) / output_filename
if out.exists():
    try:
        old = pd.read_excel(out, dtype=str)
        # 确保旧数据的手机列也是字符串类型
        old["手机"] = old["手机"].astype(str)
        # 合并旧数据和新数据，再进行去重
        result = pd.concat([old, result], ignore_index=True) \
                    .drop_duplicates(subset=["手机"], keep="first")
    except Exception as e:
        messagebox.showwarning("警告", f"无法读取或合并现有结果文件 {out.name}，将只保存本次处理的新数据。错误: {e}")
        # 如果合并失败，则直接保存当前结果
        pass

result.to_excel(out, index=False)
messagebox.showinfo("完成", f"所有文件已处理完毕，结果已保存到：\n{out}")

# —— 6. 报告无效 sheet ——
if invalid_sheets_summary:
    messagebox.showwarning(
        "部分文件/Sheet 未处理或无有效数据",
        "在处理过程中，以下文件或其部分 Sheet 未被处理或未提取到有效数据：\n" + "\n".join(invalid_sheets_summary)
    )

# —— 7. 清理临时文件 ——
if temp_dir.exists(): # 确保临时目录存在才清理
    try:
        import shutil
        shutil.rmtree(temp_dir)
    except OSError as e:
        messagebox.showwarning("清理失败", f"无法删除临时文件夹：{temp_dir}\n错误：{e}")