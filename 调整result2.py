import pandas as pd
from pathlib import Path

# 固定表头：A-K 这11列的列名
standard_headers = [
    "公司", "姓名", "部门", "职务", "驻地", "手机",
    "入司时间", "信息时效", "沟通记录", "信息更新", "备注"
]

# 要处理的文件夹路径（你可以自行修改）
input_folder = Path(r"C:\Work\result")

for file in input_folder.glob("*.xlsx"):
    print(f"[处理中] {file.name}")
    try:
        # 读取所有数据（保留原始列名）
        df = pd.read_excel(file, dtype=str)
        df.fillna("", inplace=True)

        # 只修改前11列的表头
        current_cols = df.columns.tolist()
        new_cols = []

        for i in range(len(current_cols)):
            if i < 11:
                new_cols.append(standard_headers[i])
            else:
                new_cols.append(current_cols[i])  # 保留原名

        df.columns = new_cols

        # 直接覆盖原文件
        df.to_excel(file, index=False)
        print(f"→ 表头已重命名并保存：{file.name}")

    except Exception as e:
        print(f"[错误] 处理失败 {file.name}：{e}")

print("✅ 所有文件表头已标准化完成。")
