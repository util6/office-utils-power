# AI Assistant Instructions

## 工作环境

- 操作系统: macOS
- 主要语言: Python 3
- 办公软件: WPS Office

### 工作内容

常见任务: 分析领导发来的Excel、Word、markdown文件，识别工作内容，处理工作，生成产出

#### 可能的数据筛选规则

本人是大同市医保中心药店科的工作人员，只负责大同市市本级的工作。

**药店科** 体现在：**机构编号约束**: `医疗机构编号` 列或类似的列的数据必须以大写字母 **'P'** 开头（表示零售药店）

**大同市市本级** 体现在：**机构名称约束（排除项）**: `医疗机构名称` 列或类似的列列的数据**不得包含**以下10个区县名中的任意一个：

`新荣`, `左云`, `阳高`, `云州`, `浑源`, `天镇`, `平城区`, `云冈区`, `广灵`, `灵丘`

负责药店范围是:`医疗机构名称` 列或类似的列列的数据**必须包含**以下6家连锁药店品牌名中的任意一个：

`老药工`, `万民`, `阳光`, `同仁堂`, `思迈乐`, `益源`

以上的6家连锁药店品牌名是用于筛选时的简称，在正式文件中，应该用全称：

|  简称  |                 全称                 |
| :----: | :----------------------------------: |
| 老药工 |    大同老药工零售连锁有限责任公司    |
|  万民  |     山西国大万民药房连锁有限公司     |
|  阳光  | 大同市中大阳光大药房连锁有限责任公司 |
| 同仁堂 |  北京同仁堂大同连锁药店有限责任公司  |
| 思迈乐 |      山西思迈乐药业连锁有限公司      |
|  益源  | 国药控股国大药房山西益源连锁有限公司 |

## 支持的文件格式

### Excel类

| 格式      | 说明          | 处理方式             |
| --------- | ------------- | -------------------- |
| `.xlsx` | Excel 2007+   | ✅ 直接用 openpyxl   |
| `.xls`  | Excel 97-2003 | ⚠️ 先转换为 .xlsx  |
| `.et`   | WPS表格       | ⚠️ 先转换为 .xlsx  |
| `.csv`  | 逗号分隔      | 用 pandas 或内置 csv |

### Word类

| 格式      | 说明         | 处理方式              |
| --------- | ------------ | --------------------- |
| `.docx` | Word 2007+   | ✅ 直接用 python-docx |
| `.doc`  | Word 97-2003 | ⚠️ 先转换为 .docx   |
| `.wps`  | WPS文字      | ⚠️ 先转换为 .docx   |

### PPT类

| 格式      | 说明               | 处理方式              |
| --------- | ------------------ | --------------------- |
| `.pptx` | PowerPoint 2007+   | ✅ 直接用 python-pptx |
| `.ppt`  | PowerPoint 97-2003 | ⚠️ 先转换为 .pptx   |
| `.dps`  | WPS演示            | ⚠️ 先转换为 .pptx   |

### PDF类

| 格式     | 处理方式                               |
| -------- | -------------------------------------- |
| `.pdf` | pdfplumber（表格）/ PyPDF2（合并拆分） |

## ⚠️ 重要：旧版/WPS格式处理原则

遇到 `.xls`、`.doc`、`.ppt`、`.et`、`.wps`、`.dps` 等旧版或WPS格式时：

1. **不要使用** xlrd、xlwt 等旧库直接处理
2. **先转换为新版格式**（.xlsx/.docx/.pptx），再用 openpyxl/python-docx 处理
3. 转换方法：用WPS/Office打开后另存为新格式，或用以下脚本批量转换

## 已安装的库

### Office文档处理（推荐）

| 库              | 用途              | 示例                              |
| --------------- | ----------------- | --------------------------------- |
| `openpyxl`    | 读写 .xlsx ⭐首选 | `load_workbook('f.xlsx')`       |
| `python-docx` | 读写 .docx ⭐首选 | `Document('f.docx')`            |
| `python-pptx` | 读写 .pptx ⭐首选 | `Presentation('f.pptx')`        |
| `xlsxwriter`  | 写xlsx+图表       | `xlsxwriter.Workbook('f.xlsx')` |

### 辅助工具

| 库          | 用途                         |
| ----------- | ---------------------------- |
| `chardet` | 自动检测文件编码（处理乱码） |

## Excel处理规范

- 优先使用 `openpyxl` 而非 pandas（保留格式、支持合并单元格）
- 大文件使用 `read_only=True` 模式
- 旧版 .xls 文件使用 `xlrd`
- 需要图表时用 `xlsxwriter`

## Excel分析策略

理解任务意图时，按以下策略分析Excel：

### 1. 快速概览（先看结构）

- 统计sheet数量和名称
- 每个sheet的行列数
- 判断是模板还是数据表

### 2. Sheet角色识别

| 角色   | 特征                    | 关键词                 |
| ------ | ----------------------- | ---------------------- |
| 汇总表 | 数据少（<10行）、有合计 | 汇总、统计、合计、总计 |
| 明细表 | 数据多（>50行）         | 明细、详情、清单、记录 |
| 模板表 | 几乎无数据、有格式      | 模板、表样、格式       |
| 线索表 | 待核查数据              | 线索、疑点、问题、异常 |

### 3. 表头分析（读前3-5行）

- 识别多行表头（合并单元格）
- 提取字段名称
- 标记关键字段（⭐）

关键字段类型：

| 类型     | 关键词                                                              |
| -------- | ------------------------------------------------------------------- |
| 标识字段 | 编号、编码、ID、流水号                                              |
| 金额字段 | 金额、费用、元、万元                                                |
| 时间字段 | 时间、日期、年月                                                    |
| 数量字段 | 数量、次数、人数、家数 |

不包含关键字段也要通过读取sheet名进行意图识别

### 4. 数据预览（读5-10行样本）

- 了解数据格式和内容
- 判断数据质量
- 识别空值情况

### 5. 任务意图推断

根据分析结果推断可能的任务：

- 有模板+有明细 → 需要填写/汇总
- 有线索表 → 需要核查分析
- 数据量大 → 需要筛选统计
- 多个相似sheet → 需要合并对比

### 使用工具函数

```python
from tools import analyze_excel_structure, print_excel_analysis

# 深度分析Excel结构
result = analyze_excel_structure('file.xlsx')
print_excel_analysis(result)

# 返回内容包括：
# - overview: 文件概览
# - sheets: 每个sheet的详细分析
# - task_hints: 任务意图提示
# - key_fields: 关键字段列表
```

## 代码风格

- 中文注释
- 函数要有docstring
- 错误处理要完善
- 使用 `pathlib` 处理路径

## ⭐ 统一工具库

所有处理代码统一放在 `tools/` 目录下，以函数形式组织，方便复用和整理。

### 目录结构

```
tools/
├── __init__.py          # 导出所有函数
└── office_utils.py      # 办公文档处理函数库
```

### 使用方式

```python
from tools import *

# 分析目录下所有文件
results = analyze_directory('.')

# 读取Excel
data = read_excel('file.xlsx')

# 读取Word
content = read_word('file.docx')

# 读取PDF
pdf_data = read_pdf('file.pdf')

# 写入Excel
write_excel(data, 'output.xlsx', headers=['列1', '列2'])

# 写入Word
write_word({'title': '标题', 'paragraphs': ['段落1']}, 'output.docx')
```

### 可用函数

| 函数                              | 用途                                       |
| --------------------------------- | ------------------------------------------ |
| `analyze_directory(path)`       | 分析目录下所有Office文件，自动识别工作类型 |
| `analyze_excel_structure(path)` | ⭐深度分析Excel结构，推断任务意图          |
| `print_excel_analysis(result)`  | 打印Excel分析结果                          |
| `scan_office_files(path)`       | 扫描目录下的Office文件                     |
| `get_file_type(path)`           | 识别文件类型，判断是否需要转换             |
| `convert_to_new_format(path)`   | 将旧格式转换为新格式                       |
| `read_excel(path)`              | 读取Excel文件                              |
| `write_excel(data, path)`       | 写入Excel文件                              |
| `read_word(path)`               | 读取Word文档                               |
| `write_word(content, path)`     | 写入Word文档                               |
| `read_pdf(path)`                | 读取PDF文件                                |

### 命令行使用

```bash
# 分析当前目录
python3 -m tools.office_utils

# 分析指定目录
python3 -m tools.office_utils /path/to/folder
```

## 产出整理建议

1. **代码统一放 `tools/` 目录**：新功能以函数形式添加到 `office_utils.py`
2. **分析结果输出到 `output/` 目录**：生成的报告、处理后的文件统一存放
3. **命名规范**：`{日期}_{任务}_{类型}.{ext}`，如 `20251205_追溯码核查_分析报告.xlsx`
4. 为了保存所有产出，提高执行成功率；生成中间处理程序时，要通过运行一个生成的 `.py 文件，不要用命令行的形式直接执行代码`
