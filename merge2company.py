import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
from pathlib import Path
import os # 导入 os 模块用于文件删除

class SimpleExcelMerger:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Excel两文件查重合并工具")
        self.root.geometry("450x250")

        self.file1_path = None
        self.file2_path = None

        self.setup_ui()

    def setup_ui(self):
        """设置用户界面"""
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 文件1选择
        ttk.Label(main_frame, text="文件 1:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.file1_label = ttk.Label(main_frame, text="未选择文件", foreground="gray")
        self.file1_label.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(main_frame, text="选择文件", command=lambda: self.select_file(1)).grid(row=0, column=2)

        # 文件2选择
        ttk.Label(main_frame, text="文件 2:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.file2_label = ttk.Label(main_frame, text="未选择文件", foreground="gray")
        self.file2_label.grid(row=1, column=1, sticky=(tk.W, tk.E), padx=5)
        ttk.Button(main_frame, text="选择文件", command=lambda: self.select_file(2)).grid(row=1, column=2)

        # 操作按钮
        ttk.Button(main_frame, text="合并并去重", command=self.merge_and_deduplicate).grid(row=2, column=0, columnspan=3, pady=20)

        # 状态栏
        self.status_var = tk.StringVar()
        self.status_var.set("请选择两个Excel文件进行合并")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        main_frame.columnconfigure(1, weight=1)

    def select_file(self, file_num):
        """选择Excel文件"""
        file_path_str = filedialog.askopenfilename(
            title=f"选择文件 {file_num}",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if file_path_str:
            path_obj = Path(file_path_str)
            if file_num == 1:
                self.file1_path = path_obj
                self.file1_label.config(text=path_obj.name, foreground="black")
            elif file_num == 2:
                self.file2_path = path_obj
                self.file2_label.config(text=path_obj.name, foreground="black")
            self.status_var.set(f"已选择文件 {file_num}: {path_obj.name}")

    def merge_and_deduplicate(self):
        """执行合并和去重操作"""
        if not self.file1_path or not self.file2_path:
            messagebox.showwarning("警告", "请先选择两个Excel文件！")
            return

        if self.file1_path == self.file2_path:
            messagebox.showwarning("警告", "请选择两个不同的文件！")
            return

        self.status_var.set("正在读取并合并文件...")
        self.root.update_idletasks() # 强制刷新UI

        try:
            df1 = pd.read_excel(self.file1_path, dtype=str) # 以字符串形式读取以避免数据类型不一致问题
            df2 = pd.read_excel(self.file2_path, dtype=str)

            # 合并两个DataFrame
            merged_df = pd.concat([df1, df2], ignore_index=True)
            original_count = len(merged_df)

            # 去重：如果存在“手机”列，则按“手机”列去重；否则，按所有列去重
            if '手机' in merged_df.columns:
                merged_df = merged_df.drop_duplicates(subset=['手机'], keep='first')
                deduplicated_count = len(merged_df)
                dedup_msg = f"（按'手机'列去重后：{deduplicated_count} 条）"
            else:
                merged_df = merged_df.drop_duplicates(keep='first')
                deduplicated_count = len(merged_df)
                dedup_msg = f"（按所有列去重后：{deduplicated_count} 条）"

            # 导出文件到第一个文件所在的文件夹
            output_folder = self.file1_path.parent
            # 新文件名：使用第一个文件的文件名，不带后缀
            output_filename_stem = self.file1_path.stem
            output_filename = f"{output_filename_stem}.xlsx" # 默认保存为xlsx
            output_path = output_folder / output_filename

            # 如果输出文件已存在，添加序号避免覆盖
            counter = 1
            while output_path.exists():
                output_filename = f"{output_filename_stem}_{counter}.xlsx"
                output_path = output_folder / output_filename
                counter += 1

            merged_df.to_excel(output_path, index=False)

            # --- 删除原始文件 ---
            deleted_files = []
            try:
                os.remove(self.file1_path)
                deleted_files.append(self.file1_path.name)
            except Exception as e:
                messagebox.showwarning("警告", f"无法删除文件 1 ({self.file1_path.name}): {e}")

            try:
                os.remove(self.file2_path)
                deleted_files.append(self.file2_path.name)
            except Exception as e:
                messagebox.showwarning("警告", f"无法删除文件 2 ({self.file2_path.name}): {e}")
            # --------------------

            messagebox.showinfo(
                "合并完成",
                f"文件合并并去重成功！\n\n"
                f"合并前总记录数：{original_count} 条\n"
                f"{dedup_msg}\n"
                f"输出文件：{output_path.name}\n"
                f"保存路径：{output_folder}\n\n"
                f"已删除原始文件：{', '.join(deleted_files)}"
            )
            self.status_var.set("操作完成！")
            
            # 清空已选择文件，以便用户进行下一次操作
            self.file1_path = None
            self.file2_path = None
            self.file1_label.config(text="未选择文件", foreground="gray")
            self.file2_label.config(text="未选择文件", foreground="gray")


        except FileNotFoundError:
            messagebox.showerror("错误", "文件未找到，请检查路径。")
            self.status_var.set("操作失败：文件未找到")
        except pd.errors.EmptyDataError:
            messagebox.showerror("错误", "所选文件为空，请选择包含数据的Excel文件。")
            self.status_var.set("操作失败：文件为空")
        except Exception as e:
            messagebox.showerror("错误", f"处理文件时发生错误：\n{e}")
            self.status_var.set("操作失败：发生错误")

    def run(self):
        """运行程序"""
        self.root.mainloop()

if __name__ == "__main__":
    app = SimpleExcelMerger()
    app.run()