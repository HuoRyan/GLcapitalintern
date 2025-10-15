import pandas as pd
from pathlib import Path

# 替换为你的目录路径
input_folder = Path(r"C:\Work\result")

for file in input_folder.glob("*.xlsx"):
    print(f"[处理中] {file.name}")
    try:
        # 读取整个文件，保留所有列
        df = pd.read_excel(file, dtype=str)
        df.fillna("", inplace=True)

        # 提取前11列 A-K
        fixed_part = df.iloc[:, :11].copy()

        # 剩余所有错位列
        extra_part = df.iloc[:, 11:]

        # 按模11分配错位列合并回 A-K
        for i, col in enumerate(extra_part.columns):
            target_index = i % 11  # 对应 A-K
            target_series = fixed_part.iloc[:, target_index].astype(str).str.strip()
            source_series = extra_part.iloc[:, i].astype(str).str.strip()
            merged = (target_series + " " + source_series).str.strip()
            fixed_part.iloc[:, target_index] = merged

        # 覆盖保存：只保留修复后的前11列，写回原文件
        fixed_part.to_excel(file, index=False)
        print(f"→ 已覆盖保存：{file.name}")

    except Exception as e:
        print(f"[错误] 无法处理 {file.name}: {e}")

print("✅ 所有文件处理完成，均已原地覆盖。")
