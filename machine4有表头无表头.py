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

# —— 1. 选择包含 .xls 的文件夹 ——
xls_folder = select_folder("请选择包含 .xls 文件的文件夹")
# 临时存放 .xlsx 的文件夹
temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_"))

# —— 2. 批量解密并转换 .xls → .xlsx ——
excel = win32com.client.Dispatch("Excel.Application")
excel.DisplayAlerts = False
passwords = [None, "loveamber", "LOVEAMBER"]
converted_files = []
invalid_sheets = []

for xls_file in xls_folder.glob("*.xls"):
    opened = False
    # 尝试打开
    for pwd in passwords:
        try:
            wb = excel.Workbooks.Open(str(xls_file), ReadOnly=True, Password=pwd)
            opened = True
            break
        except Exception:
            continue
    if not opened:
        invalid_sheets.append(f"{xls_file.name} (无法打开解密)")
        continue

    # 转存为 .xlsx
    xlsx_path = temp_dir / (xls_file.stem + ".xlsx")
    wb.SaveAs(str(xlsx_path), FileFormat=51)  # 51 = xlsx
    wb.Close()
    converted_files.append(xlsx_path)

excel.Quit()

if not converted_files:
    messagebox.showerror("错误", "未找到可处理的 .xls 文件。程序终止。")
    exit()

# —— 3. 定义提取与校验函数 ——
def extract_mobile(cell):
    if pd.isna(cell):
        return None
    s = re.sub(r"\D", "", str(cell))
    return s if len(s) == 11 and s.startswith("1") else None

def is_chinese_name(s):
    return bool(re.fullmatch(r"[\u4e00-\u9fff]{1,3}", str(s).strip()))

# 关键词
name_keys = ["姓名", "名字", "name"]
phone_keys = ["电话", "手机", "mobile", "mp"]
dept_keys = ["部门", "dep", "department"]
pos_keys = ["职务", "职位", "岗位", "position", 'title']
loc_keys = ["地点", "驻地", "location", "loc", 'city', '城市']

all_results = []

# 遍历转换后的 .xlsx
for xlsx_file in converted_files:
    book = pd.ExcelFile(str(xlsx_file))
    for sheet in book.sheet_names:
        # 读取前10行预览
        preview = pd.read_excel(str(xlsx_file), sheet_name=sheet,
                                header=None, nrows=10, dtype=str).fillna("")
        header_row = None
        idx = {"name": None, "phone": None, "dept": None, "pos": None, "loc": None}
        # 查找 header
        for i in range(min(10, preview.shape[0])):
            row = preview.iloc[i].astype(str).str.lower()
            # 检测列索引
            for j, cell in enumerate(row):
                # 检测姓名列：包含 name，但不包含 english name
                if idx["name"] is None and any(k in cell for k in name_keys) and "english name" not in cell:
                    idx["name"] = j
                if idx["phone"] is None and any(k in cell for k in phone_keys):
                    idx["phone"] = j
                if idx["dept"] is None and any(k in cell for k in dept_keys):
                    idx["dept"] = j
                if idx["pos"] is None and any(k in cell for k in pos_keys):
                    idx["pos"] = j
                if idx["loc"] is None and any(k in cell for k in loc_keys):
                    idx["loc"] = j
            if idx["name"] is not None and idx["phone"] is not None:
                header_row = i
                break

        if header_row is None:
            invalid_sheets.append(f"{xlsx_file.name} -> {sheet} (无效表头)")
            continue

        # 读取完整 sheet
        df = pd.read_excel(str(xlsx_file), sheet_name=sheet,
                           header=header_row, dtype=str).fillna("")

        # 填充部门/职务/驻地空值
        for key in ("dept", "pos", "loc"):
            c = idx[key]
            if c is not None and c < len(df.columns):
                name = df.columns[c]
                df[name] = df[name].fillna(method="ffill").fillna("")

        cols = df.columns.tolist()
        def col(i): return cols[i] if i is not None and i < len(cols) else None

        # 构建结果行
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
        # 过滤
        tmp = tmp.dropna(subset=["手机"])
        tmp = tmp[tmp["姓名"].apply(is_chinese_name)]
        if tmp.empty:
            invalid_sheets.append(f"{xlsx_file.name} -> {sheet} (无有效数据)")
            continue
        all_results.append(tmp)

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
else:
    cols = ["公司", "姓名", "部门", "职务", "驻地", "手机",
            "入司时间", "信息时效", "沟通记录", "信息更新", "备注"]
    result = pd.DataFrame(columns=cols)

out = Path(output_dir) / f"{company}.xlsx"
if out.exists():
    old = pd.read_excel(out, dtype=str)
    result = pd.concat([old, result], ignore_index=True) \
                .drop_duplicates(subset=["手机"], keep="first")
result.to_excel(out, index=False)
messagebox.showinfo("完成", f"已保存到：\n{out}")

# —— 6. 报告无效 sheet ——
if invalid_sheets:
    messagebox.showwarning("无效 Sheet 列表",
                           "以下 sheet 未被处理：\n" + "\n".join(invalid_sheets))