#!/usr/bin/env python3
"""JSONL 文件批量转换为 Excel 文件"""

import json
import sys
from pathlib import Path

try:
    import openpyxl
except ImportError:
    print("正在安装依赖 openpyxl...")
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "-q"])
    import openpyxl


def jsonl_to_excel(jsonl_path: Path, output_path: Path):
    """将单个 JSONL 文件转换为 Excel"""
    rows = []
    with open(jsonl_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line:
                rows.append(json.loads(line))

    if not rows:
        print(f"  跳过（空文件）: {jsonl_path.name}")
        return

    # 收集所有字段名，保持出现顺序
    headers = list(dict.fromkeys(k for row in rows for k in row.keys()))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "data"

    # 写表头
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    # 写数据
    for row_idx, row_data in enumerate(rows, 2):
        for col_idx, header in enumerate(headers, 1):
            value = row_data.get(header, "")
            # 嵌套对象转为 JSON 字符串
            if isinstance(value, (dict, list)):
                value = json.dumps(value, ensure_ascii=False)
            ws.cell(row=row_idx, column=col_idx, value=value)

    wb.save(output_path)
    print(f"  完成: {jsonl_path.name} -> {output_path.name} ({len(rows)} 行)")


def main():
    if len(sys.argv) < 2:
        print("用法: python jsonl2excel.py <文件夹路径或JSONL文件路径>")
        print("示例: python jsonl2excel.py ./data")
        print("      python jsonl2excel.py ./data/test.jsonl")
        sys.exit(1)

    target = Path(sys.argv[1])

    if target.is_file() and target.suffix == ".jsonl":
        files = [target]
    elif target.is_dir():
        files = sorted(target.glob("*.jsonl"))
    else:
        print(f"错误: {target} 不是有效的 JSONL 文件或文件夹")
        sys.exit(1)

    if not files:
        print(f"未找到 JSONL 文件: {target}")
        sys.exit(1)

    print(f"找到 {len(files)} 个 JSONL 文件，开始转换...\n")

    for jsonl_file in files:
        output = jsonl_file.with_suffix(".xlsx")
        try:
            jsonl_to_excel(jsonl_file, output)
        except Exception as e:
            print(f"  失败: {jsonl_file.name} - {e}")

    print("\n全部处理完毕。")


if __name__ == "__main__":
    main()
