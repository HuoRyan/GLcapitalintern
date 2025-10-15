import pandas as pd
import os
import re
from pypinyin import lazy_pinyin
import tkinter as tk
from tkinter import filedialog

# 初始化 GUI
root = tk.Tk()
root.withdraw()

# 1. 用户选择源 Excel 文件
source_file = filedialog.askopenfilename(
    title="请选择原始 Excel 文件",
    filetypes=[("Excel 文件", "*.xlsx *.xls")]
)
if not source_file:
    print("❌ 未选择 Excel 文件，程序终止")
    exit()

# 2. 用户选择输出文件夹
output_dir = filedialog.askdirectory(title="请选择保存 Excel 文件的文件夹")
if not output_dir:
    print("❌ 未选择输出文件夹，程序终止")
    exit()

# 3. 读取数据
sheet_name = "Sheet1"
df = pd.read_excel(source_file, sheet_name=sheet_name)

# 合并“备注”列
df['K-备注'] = df[['Remark', '备注']].bfill(axis=1).iloc[:, 0]
df = df.drop(columns=['Remark'], errors='ignore')

# 选取所需列并清理
columns = ['Company', 'Name', 'Dept.', 'Title', 'Loc', 'Mobile', 'K-备注']
df_filtered = df[columns].dropna(subset=['Mobile', 'Name', 'Company'])

# 目标列顺序（A-K命名格式）
final_columns = [
    'A-公司', 'B-姓名', 'C-业务部门', 'D-职务', 'E-驻地', 'F-手机',
    'G-入司时间', 'H-信息时效', 'I-沟通记录', 'J-信息更新', 'K-备注'
]

# 城市前缀（用于剔除拼音命名前缀）
city_prefixes = ['北京', '上海', '广州', '深圳', '南京', '杭州', '成都', '天津', '武汉',
                 '西安', '苏州', '重庆', '珠海', '无锡', '长春', '威海', '山东', '江苏', '青岛', '郑州']

# 遍历每个公司生成文件
for company, group in df_filtered.groupby('Company'):
    clean_company = str(company)
    for city in city_prefixes:
        if clean_company.startswith(city):
            clean_company = clean_company[len(city):]
            break

    # 文件名拼音处理
    pinyin_name = ''.join(lazy_pinyin(clean_company))
    safe_name = re.sub(r'[:\\/*?\[\]/]', '', pinyin_name)[:31]
    full_company = f"{safe_name} {company}"

    # 构建标准格式数据
    df_out = pd.DataFrame({
        'A-公司': full_company,
        'B-姓名': group['Name'],
        'C-业务部门': group['Dept.'],
        'D-职务': group['Title'],
        'E-驻地': group['Loc'],
        'F-手机': group['Mobile'],
        'K-备注': group['K-备注']
    })

    # 添加缺失列
    for col in final_columns:
        if col not in df_out.columns:
            df_out[col] = ''

    df_out = df_out[final_columns]
    output_path = os.path.join(output_dir, f"{safe_name}.xlsx")

    # 如果文件已存在则合并去重（以手机为唯一标识）
    if os.path.exists(output_path):
        df_existing = pd.read_excel(output_path)
        df_combined = pd.concat([df_existing, df_out], ignore_index=True)
        df_combined.drop_duplicates(subset=['F-手机'], keep='last', inplace=True)
        df_combined = df_combined[final_columns]
        df_combined.to_excel(output_path, index=False)
    else:
        df_out.to_excel(output_path, index=False)

print("✅ 所有公司表格已成功生成或更新！")
