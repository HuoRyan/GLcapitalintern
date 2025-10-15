import pandas as pd
import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox
from pathlib import Path
import re

# 隐藏主窗口
root = tk.Tk()
root.withdraw()

# 选择多个 Excel 文件
file_paths = filedialog.askopenfilenames(
    title="请选择要合并的 Excel 文件",
    filetypes=[("Excel files", "*.xlsx *.xls")]
)
if not file_paths:
    messagebox.showerror("错误", "未选择任何文件，程序终止。")
    exit()

# 输入信息时效
info_date = simpledialog.askstring("输入信息", "请输入信息时效（如 2025-06-03）：")
if not info_date:
    messagebox.showerror("错误", "未输入信息时效，程序终止。")
    exit()

# 合并所有文件并处理“信息时效”列
all_data = []
for path in file_paths:
    try:
        df = pd.read_excel(path)

        # 标准化“信息时效”列名：优先修改已有列
        if "信息时效" in df.columns:
            df["信息时效"] = info_date
        elif "H-信息时效" in df.columns:
            df.rename(columns={"H-信息时效": "信息时效"}, inplace=True)
            df["信息时效"] = info_date
        else:
            df["信息时效"] = info_date  # 如果列不存在就新增

        all_data.append(df)
    except Exception as e:
        messagebox.showwarning("警告", f"读取文件失败：{path}\n错误信息：{e}")

# 合并并去重
if all_data:
    combined = pd.concat(all_data, ignore_index=True)

    # 去重逻辑：保留相同手机号中“信息时效”较新的记录
    if "手机" in combined.columns and "信息时效" in combined.columns:
        combined["信息时效_sort"] = pd.to_datetime(combined["信息时效"], errors="coerce")
        combined = combined.sort_values(by=["手机", "信息时效_sort"], ascending=[True, False])
        combined = combined.drop_duplicates(subset="手机", keep="first")
        combined.drop(columns=["信息时效_sort"], inplace=True)

    # 固定保存路径 + 用户自定义文件名
    save_dir = Path(r"C:\Work\result")  # ← 修改为你自己的目标文件夹
    save_dir.mkdir(parents=True, exist_ok=True)

    file_name = simpledialog.askstring("输入文件名", "请输入要保存的文件名（不含.xlsx）：")
    if not file_name:
        messagebox.showerror("错误", "未输入文件名，程序终止。")
        exit()

    # 清理文件名中的非法字符
    file_name = re.sub(r'[\\/:*?"<>|\n]', '', file_name)

    save_path = save_dir / f"{file_name}.xlsx"

    # 如果文件已存在，则合并两个文件
    if save_path.exists():
        try:
            existing_data = pd.read_excel(save_path, dtype=str)
            combined = pd.concat([existing_data, combined], ignore_index=True)

            # 再次去重
            if "手机" in combined.columns and "信息时效" in combined.columns:
                combined["信息时效_sort"] = pd.to_datetime(combined["信息时效"], errors="coerce")
                combined = combined.sort_values(by=["手机", "信息时效_sort"], ascending=[True, False])
                combined = combined.drop_duplicates(subset="手机", keep="first")
                combined.drop(columns=["信息时效_sort"], inplace=True)
        except Exception as e:
            messagebox.showwarning("警告", f"读取已存在文件失败：{save_path}\n错误信息：{e}")

    # 保存文件
    combined.to_excel(save_path, index=False)
    print(f"成功保存到：{save_path}")
    messagebox.showinfo("完成", f"成功保存到：\n{save_path}")
else:
    messagebox.showerror("错误", "没有成功读取任何数据，未生成合并文件。")