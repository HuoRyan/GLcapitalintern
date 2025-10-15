import pandas as pd
import numpy as np
import os
import re
import tkinter as tk
from tkinter import filedialog

# 1. 选择输入文件
root = tk.Tk()
root.withdraw()
input_file = filedialog.askopenfilename(title="选择输入 Excel 文件")
if not input_file:
    print("未选择输入文件，终止。")
    exit()

# 2. 选择输出目录
output_dir = filedialog.askdirectory(title="选择输出目录")
if not output_dir:
    print("未选择输出目录，终止。")
    exit()

# 3. 读取原始数据（跳过前 4 行）
df_raw = pd.read_excel(input_file, header=4)

# 4. 提取手机号（支持中间有空格、破折号）
def extract_mobile(cell):
    matches = re.findall(r'1[\d\s\-]{10,}', str(cell))
    for match in matches:
        cleaned = re.sub(r'\D', '', match)
        if len(cleaned) == 11 and cleaned.startswith('1'):
            return cleaned
    return None

# 5. 构建初步 DataFrame
df_clean = pd.DataFrame({
    'A-公司': 'jjmcocdqiangshengyiliao JJMC-OCD 强生医疗',
    'B-姓名': df_raw.iloc[:, 0].astype(str).str.strip(),
    'F-手机': df_raw.iloc[:, 2].apply(extract_mobile)
})

# 6. 将空手机号字符串也识别为空
df_clean['F-手机'] = df_clean['F-手机'].replace('', np.nan)

# 7. 去除手机号为空的记录
df_clean = df_clean.dropna(subset=['F-手机'])

# 8. 添加信息时效字段
df_clean['H-信息时效'] = '2010'

# 9. 标准列顺序
final_columns = [
    'A-公司', 'B-姓名', 'C-业务部门', 'D-职务', 'E-驻地', 'F-手机',
    'G-入司时间', 'H-信息时效', 'I-沟通记录', 'J-信息更新', 'K-备注'
]

# 10. 添加缺失列（不覆盖已有数据）
for col in final_columns:
    if col not in df_clean.columns or df_clean[col].isnull().all():
        df_clean[col] = ''

df_clean = df_clean[final_columns]

# 11. 合并已有文件（如存在）并去重
file_name = "jjmcocdqiangshengyiliao.xlsx"
output_path = os.path.join(output_dir, file_name)

if os.path.exists(output_path):
    df_existing = pd.read_excel(output_path)
    df_merged = pd.concat([df_existing, df_clean], ignore_index=True)
    df_merged.drop_duplicates(subset=['F-手机'], keep='last', inplace=True)
    df_merged = df_merged[final_columns]
    df_merged.to_excel(output_path, index=False)
else:
    df_clean.to_excel(output_path, index=False)

print(f"✅ 数据已清洗并保存至：{output_path}")
