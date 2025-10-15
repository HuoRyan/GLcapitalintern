import os
import tempfile
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox
import win32com.client  # Windows only
import shutil

# --- Tkinter 界面初始化 ---
root = tk.Tk()
root.withdraw()  # 隐藏主窗口

def select_folder(prompt):
    """
    弹出文件夹选择对话框，如果用户未选择则终止程序。
    """
    path = filedialog.askdirectory(title=prompt)
    if not path:
        messagebox.showerror("错误", f"未选择 {prompt}，程序终止。")
        exit()
    return Path(path)

def main():
    """
    主函数：选择文件夹，批量解密并转换 XLS 到 XLSX。
    """
    xls_folder = select_folder("请选择包含 .xls 文件的文件夹")

    # 创建一个临时文件夹来存放转换后的 .xlsx 文件
    temp_dir = Path(tempfile.mkdtemp(prefix="xls2xlsx_converted_"))
    messagebox.showinfo("提示", f"转换后的临时文件将存放于:\n{temp_dir}\n程序结束后会自动清理。")
    print(f"临时文件将存放于: {temp_dir}")

    excel = None  # Excel 应用程序对象
    converted_files_count = 0
    failed_files = []

    try:
        # 启动 Excel 应用程序
        excel = win32com.client.Dispatch("Excel.Application")
        excel.DisplayAlerts = False  # 不显示 Excel 警告信息
        excel.Visible = False       # 隐藏 Excel 窗口

        passwords = [None, "loveamber", "LOVEAMBER"] # 尝试的密码列表 (None 表示无密码)

        # 遍历选定文件夹中的所有 .xls 文件
        xls_files = list(xls_folder.glob("*.xls"))
        if not xls_files:
            messagebox.showinfo("提示", "所选文件夹中没有找到 .xls 文件。")
            return

        total_files = len(xls_files)
        messagebox.showinfo("开始转换", f"找到 {total_files} 个 .xls 文件，开始批量转换...")

        for i, xls_file in enumerate(xls_files):
            print(f"[{i+1}/{total_files}] 尝试处理文件: {xls_file.name}")
            opened = False
            wb = None
            for pwd in passwords:
                try:
                    # 尝试以只读模式打开 Excel 文件，并尝试密码
                    wb = excel.Workbooks.Open(str(xls_file), ReadOnly=True, Password=pwd)
                    opened = True
                    print(f"  成功打开文件: {xls_file.name}")
                    break  # 成功打开，跳出密码尝试循环
                except Exception:
                    # print(f"  尝试密码 '{pwd}' 失败，错误: {e}") # 可以选择打印详细错误，调试用
                    continue
            
            if not opened:
                failed_files.append(f"{xls_file.name} (无法打开或解密)")
                print(f"  无法打开文件: {xls_file.name}")
                continue # 跳过当前文件，处理下一个

            # 将 .xls 保存为 .xlsx 格式 (FileFormat=51 是 XLSX 格式的枚举值)
            xlsx_path = temp_dir / (xls_file.stem + ".xlsx")
            try:
                wb.SaveAs(str(xlsx_path), FileFormat=51)
                converted_files_count += 1
                print(f"  成功转换为: {xlsx_path.name}")
            except Exception as e:
                failed_files.append(f"{xls_file.name} (转换为 .xlsx 失败: {e})")
                print(f"  转换文件失败: {xls_file.name}, 错误: {e}")
            finally:
                if wb:
                    wb.Close() # 确保关闭工作簿，防止占用

    except Exception as e:
        messagebox.showerror("程序错误", f"处理过程中发生意外错误: {e}\n请确保已安装 Excel 且正常运行。")
        print(f"处理过程中发生意外错误: {e}")
    finally:
        # 确保在程序结束时关闭 Excel 应用程序
        if excel:
            excel.Quit()
            print("Excel 应用程序已关闭。")
        
        # 提示用户临时文件夹的路径，以便检查
        if converted_files_count > 0:
            messagebox.showinfo("转换完成", f"已成功转换 {converted_files_count} 个文件。\n临时文件已保存到：\n{temp_dir}")
        else:
            messagebox.showwarning("转换结果", "没有文件被成功转换。")

        # 清理临时文件夹
        if temp_dir.exists():
            try:
                shutil.rmtree(temp_dir)
                print(f"已清理临时文件夹: {temp_dir}")
            except OSError as e:
                messagebox.showwarning("清理警告", f"无法删除临时文件夹: {temp_dir}\n请手动删除。错误: {e}")
                print(f"清理临时文件夹失败: {temp_dir}, 错误: {e}")

        if failed_files:
            messagebox.showwarning("处理失败文件", "以下文件未能成功打开或转换：\n" + "\n".join(failed_files))

if __name__ == "__main__":
    main()