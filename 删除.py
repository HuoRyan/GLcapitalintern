import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
import os

# —— 配置 ——
name_column_keys = ["姓名", "名字", "name"]  # 支持多种姓名表头
delete_keywords = ["Cardio", "ENCNV", "Core", "Adv"]  # 你可以修改成你想删除的关键词列表

# —— 1. 选择文件 ——
root = tk.Tk()
root.withdraw()

file_path = filedialog.askopenfilename(
    title="选择要处理的 Excel 文件",
    filetypes=[("Excel 文件", "*.xlsx *.xls")]
)
if not file_path:
    messagebox.showerror("错误", "未选择文件，程序终止。")
    exit()

# —— 2. 读取文件 ——
try:
    df = pd.read_excel(file_path)
except Exception as e:
    messagebox.showerror("错误", f"无法读取 Excel 文件：{e}")
    exit()

# —— 3. 查找姓名列 ——
name_col = None
for col in df.columns:
    if any(key in col for key in name_column_keys):
        name_col = col
        break

if name_col is None:
    messagebox.showerror("错误", "未找到姓名列（支持的表头：%s）" % name_column_keys)
    exit()

# —— 4. 处理数据 ——
initial_rows = len(df)
df_filtered = df[~df[name_col].astype(str).apply(lambda x: any(kw in x for kw in delete_keywords))]
final_rows = len(df_filtered)

# —— 5. 选择另存路径 ——
save_path = filedialog.asksaveasfilename(
    title="选择保存路径和文件名",
    defaultextension=".xlsx",
    filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]
)
if not save_path:
    messagebox.showerror("错误", "未选择保存路径，程序终止。")
    exit()

# —— 6. 保存处理结果 ——
try:
    df_filtered.to_excel(save_path, index=False)
    messagebox.showinfo(
        "完成",
        f"处理完成！原有 {initial_rows} 行，现有 {final_rows} 行。\n\n已保存为：{save_path}"
    )
except Exception as e:
    messagebox.showerror("错误", f"保存文件失败：{e}")
    exit()
