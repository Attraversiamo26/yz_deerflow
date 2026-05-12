#!/usr/bin/env python3
"""读取寄递时限对标分析指标大全.xlsx 中滨州市-大同市线路数据进行五环节全景分析"""

import openpyxl
import os

# 查找文件
possible_paths = [
    "/mnt/user-data/uploads/寄递时限对标分析指标大全.xlsx",
    "寄递时限对标分析指标大全.xlsx",
    "../uploads/寄递时限对标分析指标大全.xlsx",
    "/mnt/user-data/workspace/寄递时限对标分析指标大全.xlsx",
]

file_path = None
for p in possible_paths:
    if os.path.exists(p):
        file_path = p
        break

if not file_path:
    print("ERROR: Cannot find the data file")
    exit(1)

print(f"Found file: {file_path}")

# 打开工作簿
wb = openpyxl.load_workbook(file_path, data_only=True)
print(f"Sheet names: {wb.sheetnames}")

# 查看所有sheet
for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    print(f"\n{'='*60}")
    print(f"Sheet: {sheet_name} (rows={ws.max_row}, cols={ws.max_column})")
    print(f"{'='*60}")
    
    # 搜索包含"滨州"或"大同"的行
    found_rows = []
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 200), values_only=False):
        row_values = [cell.value for cell in row]
        row_str = "|".join([str(v) if v is not None else "" for v in row_values])
        if "滨州" in row_str or "大同" in row_str:
            found_rows.append(row_values)
    
    if found_rows:
        print(f"\nFound {len(found_rows)} rows containing '滨州' or '大同':")
        for i, row in enumerate(found_rows):
            print(f"\nRow {i+1}:")
            for j, val in enumerate(row):
                if val is not None:
                    print(f"  Col {j}: {val}")
    
    # 打印前5行了解结构
    print(f"\nFirst 5 rows of sheet '{sheet_name}':")
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=5, values_only=True)):
        print(f"  Row {i+1}: {list(row)}")
