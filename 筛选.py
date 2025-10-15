import os
import pandas as pd
import shutil
from tkinter import Tk, filedialog
import re # Import regular expression module

def find_keywords_in_excel(folder_path, keywords, header_keywords):
    """
    遍历指定文件夹及其子文件夹中的所有Excel文件，查找关键字，
    并将包含关键字的文件复制到新文件夹。增加表头限制条件。

    Args:
        folder_path (str): 要搜索的根文件夹路径。
        keywords (list): 要查找的关键字列表。
        header_keywords (list): 表头必须包含的关键字列表。
    """

    # 创建一个新文件夹来存放提取的文件
    output_folder_name = "提取文件"
    output_folder_path = os.path.join(folder_path, output_folder_name)
    os.makedirs(output_folder_path, exist_ok=True) # exist_ok=True prevents error if folder already exists

    found_files_count = 0
    total_excel_files = 0

    print(f"开始在文件夹 '{folder_path}' 中查找关键字...")
    print(f"查找产品关键字: {', '.join(keywords)}")
    print(f"表头必须包含关键字: {', '.join(header_keywords)}\n")

    for root, _, files in os.walk(folder_path):
        for file in files:
            if file.endswith(('.xls', '.xlsx')):
                total_excel_files += 1
                file_path = os.path.join(root, file)
                print(f"正在检查文件: {file_path}")

                try:
                    excel_data = pd.ExcelFile(file_path)
                    found_in_file = False

                    for sheet_name in excel_data.sheet_names:
                        # 读取第一个sheet，只读取表头（第一行）
                        # 确保header=None，否则pandas会把第一行当表头处理掉
                        df_header = excel_data.parse(sheet_name, header=None, nrows=1)
                        header_row_str = " ".join(df_header.iloc[0].astype(str).tolist()).lower() # 将表头所有单元格内容拼接成字符串并转小写

                        # 检查表头是否包含指定关键字
                        header_match = False
                        for h_keyword in header_keywords:
                            if h_keyword.lower() in header_row_str:
                                header_match = True
                                print(f"  --> 表头在 Sheet '{sheet_name}' 中找到关键字 '{h_keyword}'。")
                                break # 找到一个表头关键字即可

                        if not header_match:
                            print(f"  --> Sheet '{sheet_name}' 的表头不包含指定关键字，跳过内容检查。")
                            continue # 跳过当前sheet，检查下一个sheet

                        # 如果表头匹配，则继续读取整个sheet并查找产品关键字
                        df_full = excel_data.parse(sheet_name)
                        df_str = df_full.astype(str) # 将所有数据转换为字符串类型以便于搜索

                        # 检查每个单元格是否包含产品关键字
                        for keyword in keywords:
                            keyword_found_in_content = df_str.applymap(lambda x: keyword.lower() in str(x).lower()).any().any()
                            if keyword_found_in_content:
                                print(f"  --> 在 Sheet '{sheet_name}' 内容中找到产品关键字 '{keyword}'。")
                                found_in_file = True
                                break # 找到一个产品关键字就跳出当前关键字循环，继续下一个sheet

                        if found_in_file:
                            break # 如果在某个sheet找到产品关键字，则跳出当前sheet循环，处理下一个文件

                    if found_in_file:
                        # 复制文件到新文件夹
                        shutil.copy(file_path, output_folder_path)
                        found_files_count += 1
                        print(f"  文件已复制到: {output_folder_path}\n")

                except Exception as e:
                    print(f"  处理文件 '{file_path}' 时发生错误: {e}\n")

    print("\n--------------------------------------------------")
    print(f"搜索完成！")
    print(f"共检查了 {total_excel_files} 个Excel文件。")
    print(f"共找到并提取了 {found_files_count} 个符合条件的文件到 '{output_folder_path}'。")
    print("--------------------------------------------------")

if __name__ == "__main__":
    # 定义你要查找的产品关键字列表
    keywords_to_find = [
        "颅骨", "钛材料", "PEEK", "颅骨修补", "颅骨固定", "钛板", "钛网", "钛钉", "钛螺丝", '颅内',
        "脑膜", "人工硬脑膜", "脊膜", "神经补片", "神经修复", "胶原蛋白脑膜", "ePTFE脑膜",
        "止血", "止血纱", "止血粉", "流体明胶", "氧化再生纤维素", "胶原蛋白海绵", "明胶海绵", "微孔多糖", "纤维蛋白胶", "凝血酶", "骨蜡",
        "闭合", "医用胶", "组织密封膜", "纤维蛋白胶", "聚乙二醇水凝胶", "氰基丙烯酸酯",
        "引流", "脑室腹腔分流管", "VP分流", "脑液引流管", "脑室外引流", "EVD", "腰大池引流",
        "人工晶体", "人工关节", # 虽然图片中没有，但常见集采耗材，可以添加
        "吻合器", "弹簧圈", "骨水泥" # 新增的关键字
    ]

    # 定义表头必须包含的关键字列表
    header_keywords_to_find = ["中选", "拟中选", "结果"]

    # 使用Tkinter打开文件夹选择对话框
    root = Tk()
    root.withdraw()  # 隐藏主窗口
    selected_folder = filedialog.askdirectory(title="请选择要搜索的文件夹")

    if selected_folder:
        find_keywords_in_excel(selected_folder, keywords_to_find, header_keywords_to_find)
    else:
        print("未选择文件夹。程序退出。")