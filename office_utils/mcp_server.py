#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
办公文档处理 MCP Server
基于 mcp 标准库包装 office_utils 工具库
"""

import json
from mcp.server.fastmcp import FastMCP

# 导入工具函数
from .office_utils import (
    get_file_info,
    scan_office_files,
    read_excel,
    write_excel,
    read_word,
    write_word,
    read_pdf,
    analyze_excel_structure,
    analyze_directory,
    to_json,
)

# 创建 MCP Server
mcp = FastMCP("office-utils")


@mcp.tool()
def get_office_file_info(filepath: str) -> str:
    """
    快速获取办公文件基本信息（不读取数据内容）
    
    Args:
        filepath: 文件路径
    
    Returns:
        JSON 格式的文件信息，包含文件名、类型、大小、结构等
    """
    result = get_file_info(filepath)
    return to_json(result)


@mcp.tool()
def scan_directory_files(directory: str = ".") -> str:
    """
    扫描目录下所有 Office 文件
    
    Args:
        directory: 目录路径，默认当前目录
    
    Returns:
        JSON 格式的文件列表
    """
    files = scan_office_files(directory)
    return json.dumps([str(f) for f in files], ensure_ascii=False, indent=2)


@mcp.tool()
def read_excel_file(
    filepath: str,
    sheet_name: str = None,
    preview_rows: int = None,
    header_rows: int = 1
) -> str:
    """
    读取 Excel 文件，返回标准化结构
    
    Args:
        filepath: 文件路径
        sheet_name: 工作表名，None 则读取所有
        preview_rows: 只读取前 N 行数据（None=全部）
        header_rows: 表头占用的行数
    
    Returns:
        JSON 格式的 Excel 数据
    """
    result = read_excel(filepath, sheet_name, preview_rows, header_rows)
    return to_json(result)


@mcp.tool()
def analyze_excel_file(filepath: str) -> str:
    """
    深度分析 Excel 结构，用于理解任务意图
    
    分析内容：
    1. 文件概览：sheet数量、总数据量
    2. 每个sheet的角色判断（汇总表/明细表/模板/配置）
    3. 表头结构（多行表头识别）
    4. 数据特征（数值/文本/日期分布）
    5. 关键字段识别
    6. 任务意图推断
    
    Args:
        filepath: Excel 文件路径
    
    Returns:
        JSON 格式的详细分析结果
    """
    result = analyze_excel_structure(filepath)
    return json.dumps(result, ensure_ascii=False, indent=2)


@mcp.tool()
def read_word_file(filepath: str) -> str:
    """
    读取 Word 文档，返回标准化结构
    
    Args:
        filepath: Word 文件路径
    
    Returns:
        JSON 格式的文档内容，包含段落、标题、表格等
    """
    result = read_word(filepath)
    return to_json(result)


@mcp.tool()
def read_pdf_file(filepath: str, pages: str = None, extract_tables: bool = True) -> str:
    """
    读取 PDF 文件，返回标准化结构
    
    Args:
        filepath: PDF 文件路径
        pages: 要读取的页码，逗号分隔（如 "0,1,2"），None=全部
        extract_tables: 是否提取表格
    
    Returns:
        JSON 格式的 PDF 内容
    """
    page_list = [int(p.strip()) for p in pages.split(",")] if pages else None
    result = read_pdf(filepath, page_list, extract_tables)
    return to_json(result)


@mcp.tool()
def analyze_office_directory(
    directory: str = ".",
    preview_rows: int = 5
) -> str:
    """
    分析目录下所有 Office 文件，返回标准化结构供 AI 理解
    
    Args:
        directory: 目录路径
        preview_rows: 每个文件预览的数据行数
    
    Returns:
        JSON 格式的目录分析结果，包含文件列表、关键词统计、工作类型推断
    """
    result = analyze_directory(directory, preview_rows, verbose=False)
    return to_json(result)


@mcp.tool()
def write_excel_file(
    filepath: str,
    data: str,
    headers: str = None,
    sheet_name: str = "Sheet1"
) -> str:
    """
    写入 Excel 文件
    
    Args:
        filepath: 输出文件路径
        data: JSON 格式的二维数组数据，如 '[["值1","值2"],["值3","值4"]]'
        headers: JSON 格式的表头数组，如 '["列1","列2"]'
        sheet_name: 工作表名称
    
    Returns:
        JSON 格式的写入结果
    """
    data_list = json.loads(data)
    headers_list = json.loads(headers) if headers else None
    result = write_excel(data_list, filepath, headers_list, sheet_name)
    return to_json(result)


@mcp.tool()
def write_word_file(filepath: str, content: str) -> str:
    """
    写入 Word 文档
    
    Args:
        filepath: 输出文件路径
        content: JSON 格式的文档内容，如 '{"title":"标题","paragraphs":["段落1","段落2"]}'
    
    Returns:
        JSON 格式的写入结果
    """
    content_dict = json.loads(content)
    result = write_word(content_dict, filepath)
    return to_json(result)


# 启动入口
if __name__ == "__main__":
    mcp.run()
