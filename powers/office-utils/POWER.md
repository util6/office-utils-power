---
name: "office-utils"
displayName: "办公文档处理工具"
description: "Excel/Word/PDF 内容综合分析工具，支持多格式读写、深度结构分析、智能任务意图推断"
keywords: ["excel", "word", "pdf", "openpyxl", "办公文档", "wps", "文档分析"]
author: "office-utils"
---
# 办公文档处理工具

## Overview

这是一个 Python 办公文档综合分析工具库。核心功能包括：

- **多格式支持**：Excel (.xlsx/.xls/.et)、Word (.docx/.doc/.wps)、PDF、CSV
- **智能分析**：深度 Excel 结构分析，自动推断任务意图
- **标准化输出**：所有函数返回统一格式的字典，便于 AI 理解和处理
- **领域扩展**：支持自定义数据筛选规则（如医保、财务等场景）

## Onboarding

### 1. 检测依赖

```bash
python3 -c "
for p in ['openpyxl','docx','pptx','pdfplumber','xlrd','chardet','xlsxwriter','mcp']:
    try: __import__(p); print(f'✅ {p}')
    except: print(f'❌ {p}')
"
```

### 2. 安装缺失依赖（如有）

```bash
pip install openpyxl python-docx python-pptx pdfplumber xlrd chardet xlsxwriter mcp
```

### 3. 验证

```bash
python3 -c "from office_utils.mcp_server import mcp; print('✅ OK')"
```

### 使用方式

```python
from tools import *

# 分析目录下所有文件
results = analyze_directory('.')

# 读取 Excel
data = read_excel('file.xlsx')

# 深度分析 Excel 结构
result = analyze_excel_structure('file.xlsx')
print_excel_analysis(result)

# 读取 Word
content = read_word('file.docx')

# 读取 PDF
pdf_data = read_pdf('file.pdf')
```

## 核心功能

### MCP 工具（可直接调用）

安装此 Power 后，以下工具可通过 MCP 直接调用：

| 工具名                       | 用途                       |
| ---------------------------- | -------------------------- |
| `get_office_file_info`     | 快速获取文件基本信息       |
| `scan_directory_files`     | 扫描目录下所有 Office 文件 |
| `read_excel_file`          | 读取 Excel 文件            |
| `analyze_excel_file`       | ⭐ 深度分析 Excel 结构     |
| `read_word_file`           | 读取 Word 文档             |
| `read_pdf_file`            | 读取 PDF 文件              |
| `analyze_office_directory` | 分析目录下所有 Office 文件 |
| `write_excel_file`         | 写入 Excel 文件            |
| `write_word_file`          | 写入 Word 文档             |

### Python 函数调用

```python
from tools import *
### 文件信息获取

```python
# 快速获取文件基本信息（不读取数据内容）
info = get_file_info('file.xlsx')

# 识别文件类型
file_type, needs_convert = get_file_type('file.xls')

# 扫描目录下所有 Office 文件
files = scan_office_files('.')
```

### Excel 处理

```python
# 读取 Excel（支持预览模式）
data = read_excel('file.xlsx', preview_rows=10)

# 写入 Excel
write_excel(data, 'output.xlsx', headers=['列1', '列2'])

# 深度分析 Excel 结构
result = analyze_excel_structure('file.xlsx')
print_excel_analysis(result)
```

### Word 处理

```python
# 读取 Word 文档
content = read_word('file.docx')

# 写入 Word 文档
write_word({
    'title': '标题',
    'paragraphs': ['段落1', '段落2'],
    'tables': [{'headers': ['列1', '列2'], 'data': [['值1', '值2']]}]
}, 'output.docx')
```

### PDF 处理

```python
# 读取 PDF（支持表格提取）
pdf_data = read_pdf('file.pdf', extract_tables=True)
```

### 目录分析

```python
# 分析目录下所有 Office 文件
results = analyze_directory('.', preview_rows=5, verbose=True)
```

## Available Steering Files

- **medical-insurance** - 医保工作数据筛选规则（大同市医保中心药店科）

使用 `readSteering` 加载特定领域的规则指南。

## Excel 分析策略

### Sheet 角色识别

| 角色   | 特征                    | 关键词                 |
| ------ | ----------------------- | ---------------------- |
| 汇总表 | 数据少（<10行）、有合计 | 汇总、统计、合计、总计 |
| 明细表 | 数据多（>50行）         | 明细、详情、清单、记录 |
| 模板表 | 几乎无数据、有格式      | 模板、表样、格式       |
| 线索表 | 待核查数据              | 线索、疑点、问题、异常 |

### 关键字段类型

| 类型     | 关键词                 |
| -------- | ---------------------- |
| 标识字段 | 编号、编码、ID、流水号 |
| 金额字段 | 金额、费用、元、万元   |
| 时间字段 | 时间、日期、年月       |
| 数量字段 | 数量、次数、人数、家数 |

## 支持的文件格式

- **Excel**: `.xlsx` 直接处理；`.xls`/`.et` 需先转换为 `.xlsx`
- **Word**: `.docx` 直接处理；`.doc`/`.wps` 需先转换为 `.docx`  
- **PDF**: `.pdf` 直接处理

> 旧格式转换需安装 LibreOffice: `brew install --cask libreoffice`

## 可用函数列表

| 函数                              | 用途                           |
| --------------------------------- | ------------------------------ |
| `get_file_info(path)`           | 快速获取文件基本信息           |
| `get_file_type(path)`           | 识别文件类型，判断是否需要转换 |
| `scan_office_files(path)`       | 扫描目录下的 Office 文件       |
| `convert_to_new_format(path)`   | 将旧格式转换为新格式           |
| `read_excel(path)`              | 读取 Excel 文件                |
| `write_excel(data, path)`       | 写入 Excel 文件                |
| `analyze_excel_structure(path)` | ⭐ 深度分析 Excel 结构         |
| `print_excel_analysis(result)`  | 打印 Excel 分析结果            |
| `read_word(path)`               | 读取 Word 文档                 |
| `write_word(content, path)`     | 写入 Word 文档                 |
| `read_pdf(path)`                | 读取 PDF 文件                  |
| `analyze_directory(path)`       | 分析目录下所有 Office 文件     |
| `to_json(result)`               | 将结果转为 JSON 字符串         |
| `save_analysis(result)`         | 保存分析结果为 JSON 文件       |

## 命令行使用

```bash
# 分析当前目录
python3 -m tools.office_utils

# 分析指定目录
python3 -m tools.office_utils /path/to/folder

# 分析并保存结果
python3 -m tools.office_utils --save
```

## Best Practices

- 优先使用 `openpyxl` 而非 pandas（保留格式、支持合并单元格）
- 大文件使用 `read_only=True` 模式
- 旧版 .xls 文件使用 `xlrd`
- 需要图表时用 `xlsxwriter`
- 使用 `pathlib` 处理路径
- 中文注释，函数要有 docstring
- 生成中间处理程序时，通过运行 `.py` 文件而非命令行直接执行代码

## 产出整理建议

1. **代码统一放 `scripts/` 目录**：新功能以函数形式添加到 一个py中
2. **分析结果输出到 `output/` 目录**：生成的报告、处理后的文件统一存放
3. **命名规范**：`{日期}_{任务}_{类型}.{ext}`，如 `20251205_追溯码核查_分析报告.xlsx`

---

**工具库:** `office_utils/office_utils.py`
**MCP Server:** `office_utils/mcp_server.py`
