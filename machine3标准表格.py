import pandas as pd
import os
import re
import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox

# --- 0. 选择输入文件 ---
root = tk.Tk()
root.withdraw()
input_file = filedialog.askopenfilename(
    title="选择要处理的 Excel 文件",
    filetypes=[("Excel 文件", "*.xlsx;*.xls")]
)
if not input_file:
    messagebox.showerror("错误", "未选择输入文件，程序终止。")
    exit()

# --- 1. 关键词列表 ---
name_keys      = ["姓名", "名字", "name"]
phone_keys     = ["电话", "手机", "mobile", "mp"]
dept_keys      = ["部门", "dep", "department"]
position_keys  = ["职务", "职位", "岗位", "position"]
location_keys  = ["地点", "驻地", "location", "loc", "地方"]

# 手机清洗函数
def extract_mobile(cell):
    if pd.isna(cell): 
        return None
    s = str(cell)
    nums = re.findall(r"\d+", s)
    # 优先返回 11 位手机号
    for n in nums:
        if len(n)==11 and n.startswith("1"):
            return n
    return "".join(nums) if nums else None

# --- 2. 遍历 sheet 提取各列 ---
xls = pd.ExcelFile(input_file)
partial = []

for sheet in xls.sheet_names:
    # 2.1 预览前 10 行，定位 header 行 & 列索引
    preview = pd.read_excel(input_file, sheet_name=sheet, header=None, nrows=5, dtype=str)
    header_row = None
    idx = {"name":None, "phone":None, "dept":None, "pos":None, "loc":None}

    for i in range(min(10, preview.shape[0])):
        row = preview.iloc[i].fillna("").astype(str).str.lower()
        for j, cell in enumerate(row):
            if idx["name"] is None and any(k.lower() in cell for k in name_keys):
                idx["name"] = j
            if idx["phone"] is None and any(k.lower() in cell for k in phone_keys):
                idx["phone"] = j
            if idx["dept"] is None and any(k.lower() in cell for k in dept_keys):
                idx["dept"] = j
            if idx["pos"] is None and any(k.lower() in cell for k in position_keys):
                idx["pos"] = j
            if idx["loc"] is None and any(k.lower() in cell for k in location_keys):
                idx["loc"] = j
        # 要求：必须同时找到姓名和电话
        if idx["name"] is not None and idx["phone"] is not None:
            header_row = i
            break

    if header_row is None:
        messagebox.showerror("错误", f"Sheet “{sheet}” 10行未同时检测到“姓名”+“电话”，程序终止。")
        exit()

    # 2.2 读取整表
    df = pd.read_excel(input_file, sheet_name=sheet, header=header_row, dtype=str)
    cols = df.columns.tolist()

    # 安全取列名
    def get_header(col_idx):
        return cols[col_idx] if col_idx is not None and col_idx < len(cols) else None

    h_name  = get_header(idx["name"])
    h_phone = get_header(idx["phone"])
    h_dept  = get_header(idx["dept"])
    h_pos   = get_header(idx["pos"])
    h_loc   = get_header(idx["loc"])

    # 2.3 构造清洗后的小表
    tmp = pd.DataFrame({
        "B-姓名":    df[h_name].astype(str).str.strip()    if h_name  else "",
        "C-业务部门": df[h_dept].astype(str).str.strip()    if h_dept  else "",
        "D-职务":    df[h_pos].astype(str).str.strip()     if h_pos   else "",
        "E-驻地":    df[h_loc].astype(str).str.strip()     if h_loc   else "",
        "F-手机":    df[h_phone].apply(extract_mobile)     if h_phone else None,
        # 占位：后面再统一插入公司/时效
        "G-入司时间": "",
        "I-沟通记录": "",
        "J-信息更新": "",
        "K-备注":    ""
    })
    # 丢弃无手机号
    tmp = tmp.dropna(subset=["F-手机"])
    partial.append(tmp)

# --- 3. 清洗完毕后，再让用户输入公司/时效/输出目录 ---
company = simpledialog.askstring("公司名称",   "请输入公司名称：")
if not company:
    messagebox.showerror("错误", "未输入公司名称，程序终止。"); exit()

info_t = simpledialog.askstring("信息时效",   "请输入信息时效（如 201202）：")
if not info_t:
    messagebox.showerror("错误", "未输入信息时效，程序终止。"); exit()

output_dir = filedialog.askdirectory(title="选择输出目录")
if not output_dir:
    messagebox.showerror("错误", "未选择输出目录，程序终止。"); exit()

# --- 4. 插入“A-公司”、“H-信息时效”并合并所有 sheet ---
full = []
for df in partial:
    df.insert(0, "A-公司", company)
    df.insert(7, "H-信息时效", info_t)
    full.append(df)

if full:
    result = pd.concat(full, ignore_index=True)
else:
    cols = ["A-公司","B-姓名","C-业务部门","D-职务","E-驻地","F-手机",
            "G-入司时间","H-信息时效","I-沟通记录","J-信息更新","K-备注"]
    result = pd.DataFrame(columns=cols)

# --- 5. 检查同名文件，合并去重 ---
out_path = os.path.join(output_dir, f"{company}.xlsx")
if os.path.exists(out_path):
    try:
        old = pd.read_excel(out_path, dtype=str)
        merged = pd.concat([old, result], ignore_index=True)
        # 按手机号去重
        merged = merged.drop_duplicates(subset=["F-手机"], keep="first")
        result = merged
    except Exception as e:
        messagebox.showwarning("警告", f"合并旧文件失败，直接覆盖。\n原因：{e}")

# --- 6. 保存 ---
result.to_excel(out_path, index=False)
messagebox.showinfo("完成", f"已保存到：\n{out_path}")
