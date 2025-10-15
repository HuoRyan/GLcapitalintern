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
root.withdraw()

def select_folder(prompt):
    """
    弹出文件夹选择对话框，如果用户未选择则终止程序。
    """
    path = filedialog.askdirectory(title=prompt)
    if not path:
        messagebox.showerror("错误", f"未选择 {prompt}，程序终止。")
        exit()
    return Path(path)

# —— 1. 选择包含 .xls 的文件夹 ——
xls_folder = select_folder("请选择包含 .xls 文件的文件夹")
# 临时存放 .xlsx 的文件夹
temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_"))
print(f"临时文件将存放于: {temp_dir}") # 打印临时文件夹路径，方便调试

# —— 2. 批量解密并转换 .xls → .xlsx ——
excel = None # 初始化 excel 变量
converted_files = []
invalid_sheets = [] # 用于记录无法打开或处理的 sheets/files

try:
    excel = win32com.client.Dispatch("Excel.Application")
    excel.DisplayAlerts = False # 不显示 Excel 警告信息
    passwords = [None, "loveamber", "LOVEAMBER"] # 尝试的密码列表

    for xls_file in xls_folder.glob("*.xls"):
        print(f"尝试处理文件: {xls_file.name}")
        opened = False
        wb = None
        for pwd in passwords:
            try:
                # 尝试以只读模式打开 Excel 文件，并尝试密码
                wb = excel.Workbooks.Open(str(xls_file), ReadOnly=True, Password=pwd)
                opened = True
                print(f"  成功打开文件: {xls_file.name}")
                break
            except Exception as e:
                print(f"  尝试密码 '{pwd}' 失败，错误: {e}")
                continue
        if not opened:
            invalid_sheets.append(f"{xls_file.name} (无法打开或解密)")
            print(f"  无法打开文件: {xls_file.name}")
            continue

        xlsx_path = temp_dir / (xls_file.stem + ".xlsx")
        try:
            # 将 .xls 保存为 .xlsx 格式 (FileFormat=51)
            wb.SaveAs(str(xlsx_path), FileFormat=51)
            converted_files.append(xlsx_path)
            print(f"  成功转换为: {xlsx_path.name}")
        except Exception as e:
            invalid_sheets.append(f"{xls_file.name} (转换为 .xlsx 失败: {e})")
            print(f"  转换文件失败: {xls_file.name}, 错误: {e}")
        finally:
            if wb:
                wb.Close() # 确保关闭工作簿

except Exception as e:
    messagebox.showerror("Excel 自动化错误", f"初始化或转换 Excel 文件时发生错误: {e}")
    # 确保在出错时也尝试关闭 Excel 应用程序
    if excel:
        excel.Quit()
    # 清理临时文件，即使出错也尽量清理
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()

finally:
    # 确保在程序结束时关闭 Excel 应用程序
    if excel:
        excel.Quit()

if not converted_files:
    messagebox.showerror("错误", "未找到可处理的 .xls 文件或所有文件转换失败。程序终止。")
    # 清理临时文件
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()

# —— 3. 定义提取与校验函数 ——
def extract_mobile(cell):
    """
    如果 cell 中存在连续 11 位并且以 1 开头的数字，则返回该数字；否则返回 None。
    """
    if pd.isna(cell):
        return None
    s = re.sub(r"\D", "", str(cell))
    return s if len(s) == 11 and s.startswith("1") else None

def is_valid_name(s):
    """
    检查字符串是否为有效姓名（中文、英文、或中英文组合，长度合理）。
    允许汉字、英文字母、空格、点和连字符。
    """
    if pd.isna(s):
        return False
    s = str(s).strip()
    # 允许汉字、英文字母、空格、点和连字符，长度在 1-30 之间（可根据实际情况调整）
    # 确保不是全空白或只有特殊字符
    if not s or re.fullmatch(r"^[. -]*$", s): # if it only contains spaces, hyphens or dots, it's not a valid name
        return False
    return bool(re.fullmatch(r"[\u4e00-\u9fffA-Za-z\s\.\-]{1,30}", s))

# 关键词：仅用于有表头时识别列名
name_keys = ["姓名", "名字", "name"]
phone_keys = ["电话", "手机", "mobile", "mp"]
dept_keys = ["部门", "dep", "department"]
pos_keys = ["职务", "职位", "岗位", "position", "title", "经理", "销售"]
loc_keys = ["地点", "驻地", "location", "loc", "city", "城市","工作地"]

all_results = []

for xlsx_file in converted_files:
    print(f"开始处理转换后的文件: {xlsx_file.name}")
    try:
        book = pd.ExcelFile(str(xlsx_file), engine='openpyxl') # 明确指定 engine
    except Exception as e:
        invalid_sheets.append(f"{xlsx_file.name} (无法打开文件或解析: {e})")
        print(f"  无法打开或解析文件: {xlsx_file.name}, 错误: {e}")
        continue

    for sheet in book.sheet_names:
        print(f"  处理 Sheet: {sheet}")
        try:
            # —— 3.1 先用 header=None 读取前 10 行作为 preview ——
            preview = pd.read_excel(
                str(xlsx_file),
                sheet_name=sheet,
                header=None,
                nrows=10,
                dtype=str,
                engine='openpyxl' # 显式指定引擎，解决 xlrd 错误
            ).fillna("")

            header_row = None
            idx = {"name": None, "phone": None, "dept": None, "pos": None, "loc": None}

            # —— 3.2 尝试“有表头”情形：在前 10 行（当作可能的表头）搜索“列名”关键词 ——
            for i in range(min(10, preview.shape[0])):
                row = preview.iloc[i].astype(str).str.lower()
                for j, cell_content in enumerate(row): # Renamed to cell_content for clarity
                    # Preprocess cell_content by removing all whitespace
                    cleaned_cell = re.sub(r"\s+", "", cell_content) # Remove all whitespace

                    if idx["name"] is None and any(k in cleaned_cell for k in name_keys) and "englishname" not in cleaned_cell: # Also clean "english name"
                        idx["name"] = j
                    if idx["phone"] is None and any(k in cleaned_cell for k in phone_keys):
                        idx["phone"] = j
                    if idx["dept"] is None and any(k in cleaned_cell for k in dept_keys):
                        idx["dept"] = j
                    if idx["pos"] is None and any(k in cleaned_cell for k in pos_keys):
                        idx["pos"] = j
                    if idx["loc"] is None and any(k in cleaned_cell for k in loc_keys):
                        idx["loc"] = j
                if idx["name"] is not None and idx["phone"] is not None:
                    header_row = i
                    break

            # —— 3.3 如果找到了 header_row，就按“有表头”处理 ——
            if header_row is not None:
                df = pd.read_excel(
                    str(xlsx_file),
                    sheet_name=sheet,
                    header=header_row,
                    dtype=str,
                    engine='openpyxl' # 显式指定引擎
                ).fillna("")

                for key in ("dept", "pos", "loc"):
                    c = idx[key]
                    if c is not None and c < len(df.columns):
                        col_name = df.columns[c]
                        df[col_name] = df[col_name].fillna(method="ffill").fillna("")

                cols = df.columns.tolist()
                def col(i):
                    return cols[i] if i is not None and i < len(cols) else None

                name_col = col(idx["name"])
                phone_col = col(idx["phone"])
                dept_col = col(idx["dept"])
                pos_col = col(idx["pos"])
                loc_col = col(idx["loc"])

                tmp = pd.DataFrame({
                    "公司": "",
                    "姓名": df[name_col].astype(str).str.strip() if name_col else "",
                    "部门": df[dept_col].astype(str).str.strip() if dept_col else "",
                    "职务": df[pos_col].astype(str).str.strip() if pos_col else "",
                    "驻地": df[loc_col].astype(str).str.strip() if loc_col else "",
                    "手机": df[phone_col].apply(extract_mobile) if phone_col else None,
                    "入司时间": "",
                    "信息时效": "",
                    "沟通记录": "",
                    "信息更新": "",
                    "备注": ""
                })
                tmp = tmp.dropna(subset=["手机"])
                tmp = tmp[tmp["姓名"].apply(is_valid_name)]
                if tmp.empty:
                    invalid_sheets.append(f"{xlsx_file.name} -> {sheet} (有表头，但无有效数据)")
                    print(f"    Sheet: {sheet} (有表头，但无有效数据)")
                else:
                    all_results.append(tmp)
                    print(f"    Sheet: {sheet} (有表头，提取 {len(tmp)} 条数据)")

            # —— 3.4 如果 header_row 依旧为 None，就当作“无表头”情形处理 ——
            else:
                num_rows, num_cols = preview.shape
                name_col_idx = None
                phone_col_idx = None

                # —— 新的：在前 10 行里寻找满足“连续 3 行含姓名&电话的列对” ——
                for j in range(num_cols):
                    for k in range(num_cols):
                        if j == k:
                            continue
                        # 检查从 i=0 到 i=7，是否存在某个 i 使得 i,i+1,i+2 三行都在列 j 有中文姓名，列 k 有手机号码
                        found = False
                        for i in range(max(0, num_rows - 10), 8):  # 前 10 行的起点最多到 7
                            if all(is_valid_name(preview.iloc[i + offset, j]) and
                                   extract_mobile(preview.iloc[i + offset, k]) is not None
                                   for offset in (0, 1, 2)):
                                name_col_idx = j
                                phone_col_idx = k
                                found = True
                                break
                        if found:
                            break
                    if name_col_idx is not None:
                        break

                # 如果没有找到满足连续三行条件的列对，则跳过该 sheet
                if name_col_idx is None or phone_col_idx is None:
                    invalid_sheets.append(f"{xlsx_file.name} -> {sheet} (无表头，前10行无连续三行同时含姓名&电话)")
                    print(f"    Sheet: {sheet} (无表头，前10行无连续三行同时含姓名&电话)")
                    continue

                # 在前 10 行再尝试寻找 dept/pos/loc 列（关键词匹配）
                dept_col_idx = None
                pos_col_idx = None
                loc_col_idx = None
                for i in range(num_rows):
                    row = preview.iloc[i].astype(str).str.lower()
                    for j, cell_content in enumerate(row): # Renamed to cell_content for clarity
                        cleaned_cell = re.sub(r"\s+", "", cell_content) # Remove all whitespace
                        if dept_col_idx is None and any(k in cleaned_cell for k in dept_keys):
                            dept_col_idx = j
                        if pos_col_idx is None and any(k in cleaned_cell for k in pos_keys):
                            pos_col_idx = j
                        if loc_col_idx is None and any(k in cleaned_cell for k in loc_keys):
                            loc_col_idx = j
                    if dept_col_idx is not None and pos_col_idx is not None and loc_col_idx is not None:
                        break

                df_full = pd.read_excel(
                    str(xlsx_file),
                    sheet_name=sheet,
                    header=None,
                    dtype=str,
                    engine='openpyxl' # 显式指定引擎
                ).fillna("")

                tmp = pd.DataFrame({
                    "公司": "",
                    "姓名": df_full.iloc[:, name_col_idx].astype(str).str.strip(),
                    "部门": df_full.iloc[:, dept_col_idx].astype(str).str.strip() if dept_col_idx is not None else "",
                    "职务": df_full.iloc[:, pos_col_idx].astype(str).str.strip() if pos_col_idx is not None else "",
                    "驻地": df_full.iloc[:, loc_col_idx].astype(str).str.strip() if loc_col_idx is not None else "",
                    "手机": df_full.iloc[:, phone_col_idx].apply(extract_mobile),
                    "入司时间": "",
                    "信息时效": "",
                    "沟通记录": "",
                    "信息更新": "",
                    "备注": ""
                })

                tmp = tmp.dropna(subset=["手机"])
                tmp = tmp[tmp["姓名"].apply(is_valid_name)]
                if tmp.empty:
                    invalid_sheets.append(f"{xlsx_file.name} -> {sheet} (无表头，但提取后无有效数据)")
                    print(f"    Sheet: {sheet} (无表头，但提取后无有效数据)")
                else:
                    all_results.append(tmp)
                    print(f"    Sheet: {sheet} (无表头，提取 {len(tmp)} 条数据)")

        except Exception as e:
            invalid_sheets.append(f"{xlsx_file.name} -> {sheet} (处理失败: {e})")
            print(f"  处理 Sheet 失败: {xlsx_file.name} -> {sheet}, 错误: {e}")
            continue # 跳过当前 sheet，处理下一个

# —— 4. 请求公司/时效/输出目录 ——
company = simpledialog.askstring("公司名称", "请输入公司名称：")
if not company:
    messagebox.showerror("错误", "未输入公司名称，程序终止。")
    # 清理临时文件
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()
info_t = simpledialog.askstring("信息时效", "请输入信息时效（如 201202）：")
if not info_t:
    messagebox.showerror("错误", "未输入信息时效，程序终止。")
    # 清理临时文件
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    exit()
output_dir = select_folder("请选择结果输出目录")

# —— 5. 合并 & 去重 & 导出 ——
for df in all_results:
    df["公司"] = company
    df["信息时效"] = info_t

if all_results:
    result = pd.concat(all_results, ignore_index=True)
else:
    cols = ["公司", "姓名", "部门", "职务", "驻地", "手机",
            "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
    result = pd.DataFrame(columns=cols)

out = Path(output_dir) / f"{company}.xlsx"
if out.exists():
    try:
        old = pd.read_excel(out, dtype=str, engine='openpyxl') # 显式指定引擎
        result = pd.concat([old, result], ignore_index=True) \
                    .drop_duplicates(subset=["手机"], keep="first")
    except Exception as e:
        messagebox.showwarning("文件合并警告", f"尝试读取并合并现有结果文件时出错: {e}\n将仅保存本次提取的数据。")
        print(f"合并现有结果文件出错: {e}")
        # 如果合并失败，就只保存当前结果
        pass

try:
    result.to_excel(out, index=False)
    messagebox.showinfo("完成", f"已保存到：\n{out}")
except Exception as e:
    messagebox.showerror("保存失败", f"保存结果文件时发生错误: {e}")
    print(f"保存结果文件失败: {e}")

# —— 6. 报告无效 sheet ——
if invalid_sheets:
    messagebox.showwarning(
        "无效 Sheet 列表",
        "以下 sheet 未被处理或处理失败：\n" + "\n".join(invalid_sheets)
    )

# —— 7. 清理临时文件夹 ——
if temp_dir.exists():
    try:
        shutil.rmtree(temp_dir)
        print(f"已清理临时文件夹: {temp_dir}")
    except OSError as e:
        print(f"清理临时文件夹失败: {temp_dir}, 错误: {e}")
        messagebox.showwarning("清理警告", f"无法删除临时文件夹: {temp_dir}\n请手动删除。")