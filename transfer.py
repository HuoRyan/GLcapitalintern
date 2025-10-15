import os
from pathlib import Path
import win32com.client  # Windows only
import tkinter as tk
from tkinter import filedialog, messagebox

# 选择文件夹
def select_folder(prompt):
    root = tk.Tk()
    root.withdraw()
    folder = filedialog.askdirectory(title=prompt)
    if not folder:
        messagebox.showerror("错误", f"未选择{prompt}")
        exit()
    return Path(folder)

# 让用户选择输入和输出文件夹
input_folder = select_folder("请选择包含 .xls 文件的文件夹")
output_folder = select_folder("请选择保存 .xlsx 文件的文件夹")
output_folder.mkdir(parents=True, exist_ok=True)

# 初始化 Excel 应用（后台执行）
excel = win32com.client.Dispatch("Excel.Application")
excel.DisplayAlerts = False
passwords = [None, "loveamber", "LOVEAMBER"]

# 遍历输入文件夹下的所有 .xls 文件
for file in input_folder.glob("*.xls"):
    print(f"处理文件: {file.name}")
    opened = False

    # 尝试无密码或指定密码打开
    for pwd in passwords:
        try:
            wb = excel.Workbooks.Open(str(file), False, False, None, pwd)
            opened = True
            break
        except Exception:
            continue

    if not opened:
        print(f"  ⚠ 无法打开（已跳过）: {file.name}")
        continue

    # 保存为 .xlsx
    new_path = output_folder / (file.stem + ".xlsx")
    wb.SaveAs(str(new_path), FileFormat=51)  # 51 = xlsx
    wb.Close()
    print(f"  ✅ 已转换为: {new_path.name}")

excel.Quit()
print("\n全部处理完成。转换文件保存在:", output_folder)
