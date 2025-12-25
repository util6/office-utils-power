# office-utils-power

Excel/Word/PDF 办公文档处理 MCP Power，支持多格式读写、深度结构分析。

## 安装

```bash
pip install openpyxl python-docx python-pptx pdfplumber xlrd chardet xlsxwriter mcp
```

## 使用

作为 Kiro Power 安装后，可通过 MCP 调用以下工具：

- `get_office_file_info` - 获取文件信息
- `read_excel_file` / `write_excel_file` - Excel 读写
- `read_word_file` / `write_word_file` - Word 读写  
- `read_pdf_file` - PDF 读取
- `analyze_excel_file` - Excel 深度分析
- `analyze_office_directory` - 目录分析

## 支持格式

- Excel: `.xlsx` 直接处理；`.xls`/`.et` 需先转换
- Word: `.docx` 直接处理；`.doc`/`.wps` 需先转换
- PDF: `.pdf` 直接处理

## License

MIT
