# jsonl2excel

JSONL 文件批量转换为 Excel（.xlsx）的命令行工具。

## 安装依赖

```bash
pip install openpyxl
```

> 也可以不装，脚本首次运行时会自动安装。

## 使用方法

```bash
# 转换文件夹内所有 JSONL 文件
python jsonl2excel.py /path/to/folder

# 转换单个文件
python jsonl2excel.py /path/to/file.jsonl
```

输出的 Excel 文件与原文件同目录、同名，后缀为 `.xlsx`。

## 特性

- 自动合并所有行的字段作为表头（支持字段不一致的情况）
- 嵌套的 dict/list 自动序列化为 JSON 字符串
- 跳过空文件，转换失败时不中断其他文件
