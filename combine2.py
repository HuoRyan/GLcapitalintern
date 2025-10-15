import pandas as pd
import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox
from pathlib import Path
import re

# 隐藏主窗口
root = tk.Tk()
root.withdraw()

# 选择文件夹
folder_path = filedialog.askdirectory(title="请选择包含 Excel 文件的文件夹")
if not folder_path:
    messagebox.showerror("错误", "未选择文件夹，程序终止。")
    exit()

# 输入信息时效
info_date = simpledialog.askstring("输入信息", "请输入信息时效（如 2025-06-03）：")
if not info_date:
    messagebox.showerror("错误", "未输入信息时效，程序终止。")
    exit()

# 保存路径（固定）
save_dir = Path(r"C:\Work\result")  # ← 修改为你自己的目标文件夹
save_dir.mkdir(parents=True, exist_ok=True)

# 遍历所有 Excel 文件
file_paths = list(Path(folder_path).glob("*.xlsx"))
if not file_paths:
    messagebox.showerror("错误", "文件夹中未找到 Excel 文件，程序终止。")
    exit()

for path in file_paths:
    try:
        df = pd.read_excel(path)

        # 提取第一列的第一个非空值作为公司名
        first_col = df.columns[0]
        raw_company = df[first_col].dropna().astype(str).iloc[0] if not df.empty else ""
        company_name = simpledialog.askstring(
            "确认公司名",
            f"文件：{path.name}\n检测到公司名为：{raw_company}\n请输入最终公司名：",
            initialvalue=raw_company
        )
        if not company_name:
            messagebox.showwarning("跳过", f"未输入公司名称，文件 {path.name} 被跳过。")
            continue

        # 替换/新建信息时效列
        if "信息时效" in df.columns:
            df["信息时效"] = info_date
        elif "H-信息时效" in df.columns:
            df.rename(columns={"H-信息时效": "信息时效"}, inplace=True)
            df["信息时效"] = info_date
        else:
            df["信息时效"] = info_date

        # 去重：先对当前文件进行查重
        if "手机" in df.columns:
            df["信息时效_sort"] = pd.to_datetime(df["信息时效"], errors="coerce")
            df = df.sort_values(by=["手机", "信息时效_sort"], ascending=[True, False])
            df = df.drop_duplicates(subset="手机", keep="first")
            df.drop(columns=["信息时效_sort"], inplace=True)

        # 清理文件名非法字符（包括空格）
        safe_name = re.sub(r'[\\/:*?"<>|\n\s]', '', company_name)
        save_path = save_dir / f"{safe_name}.xlsx"

        # 如果文件已存在，读取旧数据进行合并查重
        if save_path.exists():
            try:
                existing_data = pd.read_excel(save_path, dtype=str)
                df = pd.concat([existing_data, df], ignore_index=True)

                if "手机" in df.columns and "信息时效" in df.columns:
                    df["信息时效_sort"] = pd.to_datetime(df["信息时效"], errors="coerce")
                    df = df.sort_values(by=["手机", "信息时效_sort"], ascending=[True, False])
                    df = df.drop_duplicates(subset="手机", keep="first")
                    df.drop(columns=["信息时效_sort"], inplace=True)
            except Exception as e:
                messagebox.showwarning("合并失败", f"读取已有文件失败：{save_path}\n错误信息：{e}")

        # 保存
        df.to_excel(save_path, index=False)
        print(f"[√] 已保存：{save_path}")

    except Exception as e:
        messagebox.showwarning("处理失败", f"文件处理失败：{path}\n错误信息：{e}")

messagebox.showinfo("完成", f"所有文件已处理完成，保存于：\n{save_dir}")