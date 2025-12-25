#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
办公文档处理工具库 - 通用版
输出标准化数据结构，供AI理解和处理各类Office任务

核心设计原则：
1. 输出结构标准化 - 所有函数返回统一格式的字典
2. 数据自描述 - 包含元信息，AI可直接理解
3. 渐进式读取 - 支持只读结构/读部分数据/读全部数据
4. 错误友好 - 出错时返回错误信息而非抛异常

使用方式:
    from tools import *
    
    # 快速了解文件结构（不读数据）
    info = get_file_info('file.xlsx')
    
    # 读取数据（可指定范围）
    data = read_excel('file.xlsx', preview_rows=10)
    
    # 分析目录
    results = analyze_directory('.')
"""

import os
import subprocess
import json
from pathlib import Path
from datetime import datetime
from collections import Counter
from typing import List, Dict, Any, Optional, Tuple, Union

# ============================================================================
# 文件格式识别
# ============================================================================

# 支持的格式
EXCEL_NEW = {'.xlsx'}
EXCEL_OLD = {'.xls', '.et'}
WORD_NEW = {'.docx'}
WORD_OLD = {'.doc', '.wps'}
PPT_NEW = {'.pptx'}
PPT_OLD = {'.ppt', '.dps'}
PDF = {'.pdf'}
CSV = {'.csv'}

ALL_OFFICE = EXCEL_NEW | EXCEL_OLD | WORD_NEW | WORD_OLD | PPT_NEW | PPT_OLD | PDF | CSV


def get_file_type(filepath: str) -> Tuple[Optional[str], bool]:
    """
    识别文件类型
    
    Returns:
        (类型, 是否需要转换): ('excel', True) 表示是旧版Excel需要转换
    """
    suffix = Path(filepath).suffix.lower()
    
    if suffix in EXCEL_NEW:
        return 'excel', False
    elif suffix in EXCEL_OLD:
        return 'excel', True
    elif suffix in WORD_NEW:
        return 'word', False
    elif suffix in WORD_OLD:
        return 'word', True
    elif suffix in PPT_NEW:
        return 'ppt', False
    elif suffix in PPT_OLD:
        return 'ppt', True
    elif suffix in PDF:
        return 'pdf', False
    elif suffix in CSV:
        return 'csv', False
    return None, False


def scan_office_files(directory: str = '.') -> List[Path]:
    """扫描目录下所有Office文件"""
    files = []
    for f in Path(directory).iterdir():
        if f.suffix.lower() in ALL_OFFICE and not f.name.startswith('~'):
            files.append(f)
    return sorted(files)


# ============================================================================
# 格式转换
# ============================================================================

def convert_to_new_format(filepath: str, output_dir: str = None) -> Optional[Path]:
    """
    将旧版Office文件转换为新版格式
    需要安装 LibreOffice: brew install --cask libreoffice
    
    Args:
        filepath: 源文件路径
        output_dir: 输出目录，默认同目录
    
    Returns:
        转换后的文件路径
    """
    filepath = Path(filepath)
    output_dir = output_dir or str(filepath.parent)
    
    file_type, needs_convert = get_file_type(str(filepath))
    if not needs_convert:
        return filepath
    
    # 确定目标格式
    if file_type == 'excel':
        target_format = 'xlsx'
    elif file_type == 'word':
        target_format = 'docx'
    elif file_type == 'ppt':
        target_format = 'pptx'
    else:
        return None
    
    # LibreOffice 路径
    soffice_paths = [
        '/Applications/LibreOffice.app/Contents/MacOS/soffice',  # macOS
        '/usr/bin/soffice',  # Linux
        'soffice',  # PATH中
    ]
    
    soffice = None
    for p in soffice_paths:
        if os.path.exists(p) or p == 'soffice':
            soffice = p
            break
    
    if not soffice:
        print(f"⚠️ 未找到LibreOffice，请手动转换: {filepath}")
        return None
    
    try:
        cmd = [soffice, '--headless', '--convert-to', target_format, 
               '--outdir', output_dir, str(filepath)]
        subprocess.run(cmd, check=True, capture_output=True)
        new_path = Path(output_dir) / f"{filepath.stem}.{target_format}"
        print(f"✅ 已转换: {filepath.name} -> {new_path.name}")
        return new_path
    except Exception as e:
        print(f"❌ 转换失败: {filepath.name}, 错误: {e}")
        return None


# ============================================================================
# 标准化输出结构
# ============================================================================

def _make_response(success: bool, data: Any = None, error: str = None, 
                   meta: Dict = None) -> Dict[str, Any]:
    """创建标准化响应结构"""
    return {
        'success': success,
        'data': data,
        'error': error,
        'meta': meta or {},
        'timestamp': datetime.now().isoformat()
    }


# ============================================================================
# 文件信息获取（快速，不读数据）
# ============================================================================

def get_file_info(filepath: str) -> Dict[str, Any]:
    """
    快速获取文件基本信息（不读取数据内容）
    
    Returns:
        {
            'success': True/False,
            'data': {
                'name': 文件名,
                'type': 文件类型(excel/word/pdf),
                'size_bytes': 文件大小,
                'needs_convert': 是否需要转换格式,
                'structure': {  # 结构信息
                    'sheets': [{'name': 表名, 'rows': 行数, 'cols': 列数}],  # Excel
                    'paragraphs_count': 段落数,  # Word
                    'pages_count': 页数,  # PDF
                }
            }
        }
    """
    filepath = Path(filepath)
    
    if not filepath.exists():
        return _make_response(False, error=f"文件不存在: {filepath}")
    
    file_type, needs_convert = get_file_type(str(filepath))
    
    info = {
        'name': filepath.name,
        'path': str(filepath.absolute()),
        'type': file_type,
        'size_bytes': filepath.stat().st_size,
        'size_human': _human_size(filepath.stat().st_size),
        'needs_convert': needs_convert,
        'structure': {}
    }
    
    try:
        if file_type == 'excel':
            info['structure'] = _get_excel_structure(filepath, needs_convert)
        elif file_type == 'word':
            info['structure'] = _get_word_structure(filepath, needs_convert)
        elif file_type == 'pdf':
            info['structure'] = _get_pdf_structure(filepath)
    except Exception as e:
        info['structure_error'] = str(e)
    
    return _make_response(True, data=info)


def _human_size(size_bytes: int) -> str:
    """转换为人类可读的文件大小"""
    for unit in ['B', 'KB', 'MB', 'GB']:
        if size_bytes < 1024:
            return f"{size_bytes:.1f}{unit}"
        size_bytes /= 1024
    return f"{size_bytes:.1f}TB"


def _get_excel_structure(filepath: Path, needs_convert: bool) -> Dict:
    """获取Excel结构信息"""
    if needs_convert:
        import xlrd
        wb = xlrd.open_workbook(str(filepath))
        sheets = [{'name': name, 'rows': wb.sheet_by_name(name).nrows, 
                   'cols': wb.sheet_by_name(name).ncols} for name in wb.sheet_names()]
        return {'sheets': sheets, 'sheet_count': len(sheets)}
    else:
        from openpyxl import load_workbook
        wb = load_workbook(filepath, read_only=True, data_only=True)
        sheets = []
        for name in wb.sheetnames:
            ws = wb[name]
            sheets.append({'name': name, 'rows': ws.max_row, 'cols': ws.max_column})
        wb.close()
        return {'sheets': sheets, 'sheet_count': len(sheets)}


def _get_word_structure(filepath: Path, needs_convert: bool) -> Dict:
    """获取Word结构信息"""
    if needs_convert:
        return {'note': '旧格式Word，需转换后读取'}
    from docx import Document
    doc = Document(filepath)
    return {
        'paragraphs_count': len(doc.paragraphs),
        'tables_count': len(doc.tables),
        'has_tables': len(doc.tables) > 0
    }


def _get_pdf_structure(filepath: Path) -> Dict:
    """获取PDF结构信息"""
    import pdfplumber
    with pdfplumber.open(filepath) as pdf:
        return {'pages_count': len(pdf.pages)}


# ============================================================================
# Excel 处理
# ============================================================================

def read_excel(filepath: str, sheet_name: str = None, 
               preview_rows: int = None, header_rows: int = 1) -> Dict[str, Any]:
    """
    读取Excel文件，返回标准化结构
    
    Args:
        filepath: 文件路径
        sheet_name: 工作表名，None则读取所有
        preview_rows: 只读取前N行数据（None=全部）
        header_rows: 表头占用的行数
    
    Returns:
        {
            'success': True/False,
            'data': {
                'file': 文件名,
                'sheets': [{
                    'name': 表名,
                    'rows': 总行数,
                    'cols': 总列数,
                    'header_rows': 表头行数,
                    'headers': ['列名1', '列名2', ...],
                    'headers_raw': [['第1行表头'], ['第2行表头']],  # 原始多行表头
                    'data_rows': 数据行数,
                    'data': [[值1, 值2, ...], ...],  # 数据内容
                    'preview_only': True/False,  # 是否只是预览
                    'column_types': {'列名': '推断类型'},  # 列类型推断
                }]
            }
        }
    """
    from openpyxl import load_workbook
    
    filepath = Path(filepath)
    file_type, needs_convert = get_file_type(str(filepath))
    
    if needs_convert:
        return _read_excel_xlrd(str(filepath), sheet_name, preview_rows, header_rows)
    
    result = {'file': filepath.name, 'sheets': []}
    
    try:
        wb = load_workbook(filepath, read_only=True, data_only=True)
        sheets_to_read = [sheet_name] if sheet_name else wb.sheetnames
        
        for sn in sheets_to_read:
            if sn not in wb.sheetnames:
                continue
            ws = wb[sn]
            
            sheet_data = {
                'name': sn,
                'rows': ws.max_row,
                'cols': ws.max_column,
                'header_rows': header_rows,
                'headers': [],
                'headers_raw': [],
                'data_rows': max(0, ws.max_row - header_rows),
                'data': [],
                'preview_only': preview_rows is not None,
                'column_types': {}
            }
            
            # 读取原始表头
            for row_idx in range(1, header_rows + 1):
                row_headers = []
                for col_idx in range(1, ws.max_column + 1):
                    val = ws.cell(row=row_idx, column=col_idx).value
                    row_headers.append(str(val).strip() if val else '')
                sheet_data['headers_raw'].append(row_headers)
            
            # 合并表头（取最后一行非空值，或合并多行）
            for col_idx in range(ws.max_column):
                header_parts = [row[col_idx] for row in sheet_data['headers_raw'] if col_idx < len(row) and row[col_idx]]
                sheet_data['headers'].append(header_parts[-1] if header_parts else f'列{col_idx+1}')
            
            # 读取数据
            data_start = header_rows + 1
            data_end = data_start + preview_rows if preview_rows else ws.max_row + 1
            
            for row in ws.iter_rows(min_row=data_start, max_row=min(data_end, ws.max_row + 1), values_only=True):
                sheet_data['data'].append(list(row))
            
            # 推断列类型
            sheet_data['column_types'] = _infer_column_types(sheet_data['headers'], sheet_data['data'])
            
            result['sheets'].append(sheet_data)
        
        wb.close()
        return _make_response(True, data=result)
        
    except Exception as e:
        return _make_response(False, error=str(e))


def _read_excel_xlrd(filepath: str, sheet_name: str = None, 
                     preview_rows: int = None, header_rows: int = 1) -> Dict[str, Any]:
    """使用xlrd读取旧版Excel"""
    import xlrd
    
    result = {'file': Path(filepath).name, 'sheets': []}
    
    try:
        wb = xlrd.open_workbook(filepath)
        sheets_to_read = [sheet_name] if sheet_name else wb.sheet_names()
        
        for sn in sheets_to_read:
            ws = wb.sheet_by_name(sn)
            
            sheet_data = {
                'name': sn,
                'rows': ws.nrows,
                'cols': ws.ncols,
                'header_rows': header_rows,
                'headers': [],
                'headers_raw': [],
                'data_rows': max(0, ws.nrows - header_rows),
                'data': [],
                'preview_only': preview_rows is not None,
                'column_types': {}
            }
            
            # 读取表头
            for row_idx in range(header_rows):
                row_headers = [str(ws.cell_value(row_idx, c)).strip() if ws.cell_value(row_idx, c) else '' 
                              for c in range(ws.ncols)]
                sheet_data['headers_raw'].append(row_headers)
            
            # 合并表头
            for col_idx in range(ws.ncols):
                header_parts = [row[col_idx] for row in sheet_data['headers_raw'] if col_idx < len(row) and row[col_idx]]
                sheet_data['headers'].append(header_parts[-1] if header_parts else f'列{col_idx+1}')
            
            # 读取数据
            data_end = header_rows + preview_rows if preview_rows else ws.nrows
            for row_idx in range(header_rows, min(data_end, ws.nrows)):
                row_data = [ws.cell_value(row_idx, c) for c in range(ws.ncols)]
                sheet_data['data'].append(row_data)
            
            sheet_data['column_types'] = _infer_column_types(sheet_data['headers'], sheet_data['data'])
            result['sheets'].append(sheet_data)
            
        return _make_response(True, data=result)
        
    except Exception as e:
        return _make_response(False, error=str(e))


def _infer_column_types(headers: List[str], data: List[List]) -> Dict[str, str]:
    """推断列的数据类型"""
    import re
    
    types = {}
    if not data:
        return types
    
    for i, header in enumerate(headers):
        if i >= len(data[0]):
            continue
            
        # 采样前10行
        samples = [row[i] for row in data[:10] if i < len(row) and row[i] is not None]
        
        if not samples:
            types[header] = 'empty'
            continue
        
        # 类型判断
        numeric_count = sum(1 for v in samples if isinstance(v, (int, float)) or 
                          (isinstance(v, str) and re.match(r'^-?[\d,.]+$', v.strip())))
        date_count = sum(1 for v in samples if isinstance(v, datetime) or 
                        (isinstance(v, str) and re.match(r'\d{4}[-/]\d{1,2}[-/]\d{1,2}', str(v))))
        
        if date_count > len(samples) * 0.5:
            types[header] = 'datetime'
        elif numeric_count > len(samples) * 0.5:
            types[header] = 'numeric'
        else:
            types[header] = 'text'
    
    return types


def write_excel(data: List[List], filepath: str, headers: List[str] = None, 
                sheet_name: str = 'Sheet1') -> Dict[str, Any]:
    """
    写入Excel文件
    
    Returns:
        {'success': True/False, 'data': {'path': 保存路径, 'rows': 行数}}
    """
    from openpyxl import Workbook
    
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        
        if headers:
            ws.append(headers)
        
        for row in data:
            ws.append(row)
        
        wb.save(filepath)
        return _make_response(True, data={
            'path': str(Path(filepath).absolute()),
            'rows': len(data) + (1 if headers else 0)
        })
    except Exception as e:
        return _make_response(False, error=str(e))


# ============================================================================
# Word 处理
# ============================================================================

def read_word(filepath: str, include_formatting: bool = False) -> Dict[str, Any]:
    """
    读取Word文档，返回标准化结构
    
    Args:
        filepath: 文件路径
        include_formatting: 是否包含格式信息
    
    Returns:
        {
            'success': True/False,
            'data': {
                'file': 文件名,
                'structure': {
                    'paragraphs_count': 段落数,
                    'tables_count': 表格数,
                    'headings_count': 标题数
                },
                'content': {
                    'paragraphs': [{'text': 文本, 'style': 样式, 'level': 标题级别}],
                    'headings': [{'text': 文本, 'level': 级别}],
                    'tables': [{'rows': 行数, 'cols': 列数, 'headers': [], 'data': []}]
                },
                'outline': [标题列表，用于快速了解文档结构]
            }
        }
    """
    from docx import Document
    
    filepath = Path(filepath)
    file_type, needs_convert = get_file_type(str(filepath))
    
    if needs_convert:
        new_path = convert_to_new_format(str(filepath))
        if new_path:
            filepath = new_path
        else:
            return _make_response(False, error='无法转换旧格式Word文件，请手动另存为.docx')
    
    try:
        doc = Document(filepath)
        
        result = {
            'file': filepath.name,
            'structure': {
                'paragraphs_count': len(doc.paragraphs),
                'tables_count': len(doc.tables),
                'headings_count': 0
            },
            'content': {
                'paragraphs': [],
                'headings': [],
                'tables': []
            },
            'outline': []
        }
        
        # 解析段落
        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue
            
            para_info = {'text': text, 'style': para.style.name}
            
            # 识别标题
            if para.style.name.startswith('Heading'):
                try:
                    level = int(para.style.name.replace('Heading ', '').replace('Heading', '1'))
                except:
                    level = 1
                para_info['level'] = level
                result['content']['headings'].append({'text': text, 'level': level})
                result['outline'].append(('  ' * (level - 1)) + text)
                result['structure']['headings_count'] += 1
            
            result['content']['paragraphs'].append(para_info)
        
        # 解析表格
        for table in doc.tables:
            table_info = {
                'rows': len(table.rows),
                'cols': len(table.columns),
                'headers': [],
                'data': []
            }
            
            for i, row in enumerate(table.rows):
                row_data = [cell.text.strip() for cell in row.cells]
                if i == 0:
                    table_info['headers'] = row_data
                else:
                    table_info['data'].append(row_data)
            
            result['content']['tables'].append(table_info)
        
        return _make_response(True, data=result)
        
    except Exception as e:
        return _make_response(False, error=str(e))


def write_word(content: Dict, filepath: str) -> Dict[str, Any]:
    """
    写入Word文档
    
    Args:
        content: {
            'title': 标题,
            'paragraphs': [文本] 或 [{'text': 文本, 'style': 样式}],
            'tables': [{'headers': [], 'data': [[]]}]
        }
    
    Returns:
        {'success': True/False, 'data': {'path': 保存路径}}
    """
    from docx import Document
    
    try:
        doc = Document()
        
        if 'title' in content:
            doc.add_heading(content['title'], level=1)
        
        for para in content.get('paragraphs', []):
            if isinstance(para, str):
                doc.add_paragraph(para)
            elif isinstance(para, dict):
                p = doc.add_paragraph(para.get('text', ''))
                # 可扩展：处理样式
        
        for table_info in content.get('tables', []):
            headers = table_info.get('headers', [])
            data = table_info.get('data', [])
            
            if not headers and not data:
                continue
            
            rows = len(data) + (1 if headers else 0)
            cols = len(headers) if headers else (len(data[0]) if data else 0)
            
            if cols > 0:
                table = doc.add_table(rows=rows, cols=cols)
                table.style = 'Table Grid'
                
                if headers:
                    for i, h in enumerate(headers):
                        table.cell(0, i).text = str(h)
                
                start_row = 1 if headers else 0
                for r_idx, row in enumerate(data):
                    for c_idx, val in enumerate(row[:cols]):
                        table.cell(start_row + r_idx, c_idx).text = str(val) if val else ''
        
        doc.save(filepath)
        return _make_response(True, data={'path': str(Path(filepath).absolute())})
        
    except Exception as e:
        return _make_response(False, error=str(e))


# ============================================================================
# PDF 处理
# ============================================================================

def read_pdf(filepath: str, pages: List[int] = None, 
             extract_tables: bool = True) -> Dict[str, Any]:
    """
    读取PDF文件，返回标准化结构
    
    Args:
        filepath: 文件路径
        pages: 要读取的页码列表（从0开始），None=全部
        extract_tables: 是否提取表格
    
    Returns:
        {
            'success': True/False,
            'data': {
                'file': 文件名,
                'structure': {'pages_count': 页数, 'has_tables': 是否有表格},
                'pages': [{
                    'page_num': 页码,
                    'text': 文本内容,
                    'tables': [{'rows': 行数, 'cols': 列数, 'data': 数据}]
                }]
            }
        }
    """
    import pdfplumber
    
    filepath = Path(filepath)
    
    try:
        result = {
            'file': filepath.name,
            'structure': {'pages_count': 0, 'has_tables': False},
            'pages': []
        }
        
        with pdfplumber.open(filepath) as pdf:
            result['structure']['pages_count'] = len(pdf.pages)
            pages_to_read = pages if pages else range(len(pdf.pages))
            
            for page_num in pages_to_read:
                if page_num >= len(pdf.pages):
                    continue
                    
                page = pdf.pages[page_num]
                page_data = {
                    'page_num': page_num + 1,
                    'text': page.extract_text() or '',
                    'tables': []
                }
                
                if extract_tables:
                    tables = page.extract_tables() or []
                    for table in tables:
                        if table:
                            page_data['tables'].append({
                                'rows': len(table),
                                'cols': len(table[0]) if table else 0,
                                'data': table
                            })
                            result['structure']['has_tables'] = True
                
                result['pages'].append(page_data)
        
        return _make_response(True, data=result)
        
    except Exception as e:
        return _make_response(False, error=str(e))


# ============================================================================
# Excel 深度分析
# ============================================================================

def analyze_excel_structure(filepath: str) -> Dict[str, Any]:
    """
    深度分析Excel结构，用于理解任务意图
    
    分析内容：
    1. 文件概览：sheet数量、总数据量
    2. 每个sheet的角色判断（汇总表/明细表/模板/配置）
    3. 表头结构（多行表头识别）
    4. 数据特征（数值/文本/日期分布）
    5. 关键字段识别
    
    Returns:
        详细的结构分析结果
    """
    from openpyxl import load_workbook
    import re
    
    filepath = Path(filepath)
    result = {
        'file': filepath.name,
        'overview': {},
        'sheets': [],
        'task_hints': [],  # 任务意图提示
        'key_fields': [],  # 关键字段
    }
    
    # 角色判断关键词
    ROLE_PATTERNS = {
        '汇总表': ['汇总', '统计', '合计', '总计', '概览', '总表'],
        '明细表': ['明细', '详情', '清单', '列表', '记录', '数据'],
        '模板': ['模板', '样表', '表样', '格式', '填报'],
        '配置表': ['配置', '参数', '字典', '编码', '对照'],
        '线索表': ['线索', '疑点', '问题', '异常', '风险'],
    }
    
    # 字段类型关键词
    FIELD_TYPES = {
        '标识字段': ['编号', '编码', 'ID', 'id', '代码', '流水号'],
        '名称字段': ['名称', '姓名', '机构', '单位', '药品'],
        '时间字段': ['时间', '日期', '年', '月', '日'],
        '金额字段': ['金额', '费用', '价格', '元', '万元'],
        '数量字段': ['数量', '次数', '人数', '家数', '个数'],
        '状态字段': ['状态', '结果', '情况', '等级', '类型'],
    }
    
    try:
        wb = load_workbook(filepath, read_only=True, data_only=True)
        
        total_rows = 0
        total_data_rows = 0
        
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            
            sheet_info = {
                'name': sheet_name,
                'rows': ws.max_row,
                'cols': ws.max_column,
                'role': '未知',  # 表的角色
                'header_rows': 1,  # 表头行数
                'headers': [],  # 表头
                'header_structure': [],  # 多行表头结构
                'data_preview': [],  # 数据预览
                'field_analysis': [],  # 字段分析
                'data_stats': {},  # 数据统计
            }
            
            total_rows += ws.max_row
            
            # 1. 判断表的角色
            for role, keywords in ROLE_PATTERNS.items():
                if any(kw in sheet_name for kw in keywords):
                    sheet_info['role'] = role
                    break
            
            # 2. 分析表头结构（前5行）
            header_rows = []
            for row_idx in range(1, min(6, ws.max_row + 1)):
                row_data = []
                for col_idx in range(1, min(ws.max_column + 1, 30)):
                    val = ws.cell(row=row_idx, column=col_idx).value
                    row_data.append(str(val).strip() if val else '')
                header_rows.append(row_data)
            
            # 判断表头行数（找到第一行全是数据的行）
            header_row_count = 1
            for i, row in enumerate(header_rows):
                non_empty = [v for v in row if v]
                if non_empty:
                    # 检查是否像数据行（包含数字、日期等）
                    numeric_count = sum(1 for v in non_empty if re.match(r'^[\d.,]+$', v))
                    if numeric_count > len(non_empty) * 0.5 and i > 0:
                        header_row_count = i
                        break
                    header_row_count = i + 1
            
            sheet_info['header_rows'] = min(header_row_count, 3)
            sheet_info['header_structure'] = header_rows[:sheet_info['header_rows']]
            
            # 合并多行表头
            merged_headers = []
            for col_idx in range(len(header_rows[0])):
                header_parts = []
                for row in header_rows[:sheet_info['header_rows']]:
                    if col_idx < len(row) and row[col_idx]:
                        header_parts.append(row[col_idx])
                merged_headers.append(' > '.join(header_parts) if header_parts else f'列{col_idx+1}')
            sheet_info['headers'] = merged_headers
            
            # 3. 数据预览（表头后的前5行）
            data_start = sheet_info['header_rows'] + 1
            for row_idx in range(data_start, min(data_start + 5, ws.max_row + 1)):
                row_data = []
                for col_idx in range(1, min(ws.max_column + 1, 15)):
                    val = ws.cell(row=row_idx, column=col_idx).value
                    if val is not None:
                        val_str = str(val)[:50]
                        row_data.append(val_str)
                    else:
                        row_data.append('')
                if any(row_data):
                    sheet_info['data_preview'].append(row_data)
            
            # 4. 字段分析
            for i, header in enumerate(sheet_info['headers'][:20]):
                field_info = {'name': header, 'type': '其他', 'importance': 'normal'}
                
                for field_type, keywords in FIELD_TYPES.items():
                    if any(kw in header for kw in keywords):
                        field_info['type'] = field_type
                        if field_type in ['标识字段', '金额字段', '时间字段']:
                            field_info['importance'] = 'high'
                        break
                
                sheet_info['field_analysis'].append(field_info)
                
                # 收集关键字段
                if field_info['importance'] == 'high':
                    result['key_fields'].append(header)
            
            # 5. 数据统计
            data_rows = ws.max_row - sheet_info['header_rows']
            sheet_info['data_stats'] = {
                'data_rows': data_rows,
                'is_empty': data_rows <= 0,
                'is_template': data_rows <= 2 and '模板' in sheet_name or '表样' in sheet_name,
                'unique_counts': {},  # 名称字段去重统计
            }
            
            # 对名称字段进行去重统计
            name_field_indices = []
            for i, field in enumerate(sheet_info['field_analysis']):
                if field['type'] == '名称字段':
                    name_field_indices.append((i, field['name']))
            
            if name_field_indices and data_rows > 0:
                data_start = sheet_info['header_rows'] + 1
                for col_idx, field_name in name_field_indices:
                    unique_values = set()
                    for row_idx in range(data_start, ws.max_row + 1):
                        val = ws.cell(row=row_idx, column=col_idx + 1).value
                        if val:
                            unique_values.add(str(val).strip())
                    sheet_info['data_stats']['unique_counts'][field_name] = len(unique_values)
            
            total_data_rows += max(0, data_rows)
            
            # 根据数据量调整角色判断
            if sheet_info['role'] == '未知':
                if data_rows <= 2:
                    sheet_info['role'] = '模板/汇总表'
                elif data_rows > 100:
                    sheet_info['role'] = '明细表'
                else:
                    sheet_info['role'] = '数据表'
            
            result['sheets'].append(sheet_info)
        
        wb.close()
        
        # 文件概览
        result['overview'] = {
            'sheet_count': len(wb.sheetnames),
            'total_rows': total_rows,
            'total_data_rows': total_data_rows,
            'has_template': any(s['data_stats'].get('is_template') for s in result['sheets']),
            'has_detail': any(s['data_stats'].get('data_rows', 0) > 50 for s in result['sheets']),
        }
        
        # 任务意图推断
        if result['overview']['has_template'] and result['overview']['has_detail']:
            result['task_hints'].append('可能需要：根据明细数据填写模板/汇总表')
        if any('线索' in s['role'] for s in result['sheets']):
            result['task_hints'].append('可能需要：核查线索、分析问题')
        if result['overview']['total_data_rows'] > 500:
            result['task_hints'].append('数据量较大，可能需要：数据筛选、统计分析')
        if result['key_fields']:
            result['task_hints'].append(f'关键字段：{", ".join(set(result["key_fields"][:10]))}')
            
    except Exception as e:
        result['error'] = str(e)
    
    return result


def print_excel_analysis(result: Dict):
    """打印Excel分析结果"""
    print(f"\n{'='*70}")
    print(f"📊 Excel深度分析: {result['file']}")
    print('='*70)
    
    ov = result.get('overview', {})
    print(f"\n📋 文件概览")
    print(f"   Sheet数量: {ov.get('sheet_count', 0)}")
    print(f"   总数据行: {ov.get('total_data_rows', 0)}")
    
    if result.get('task_hints'):
        print(f"\n💡 任务意图推断")
        for hint in result['task_hints']:
            print(f"   • {hint}")
    
    for sheet in result.get('sheets', []):
        print(f"\n{'─'*70}")
        print(f"📑 Sheet: {sheet['name']}")
        print(f"   角色: {sheet['role']}")
        print(f"   大小: {sheet['rows']}行 × {sheet['cols']}列")
        print(f"   表头行数: {sheet['header_rows']}")
        
        if sheet.get('headers'):
            print(f"\n   字段列表:")
            for i, h in enumerate(sheet['headers'][:15], 1):
                field_info = sheet['field_analysis'][i-1] if i <= len(sheet['field_analysis']) else {}
                importance = '⭐' if field_info.get('importance') == 'high' else ''
                print(f"   {i:2}. {h} {importance}")
        
        # 显示去重统计
        unique_counts = sheet.get('data_stats', {}).get('unique_counts', {})
        if unique_counts:
            print(f"\n   去重统计:")
            for field_name, count in unique_counts.items():
                data_rows = sheet.get('data_stats', {}).get('data_rows', 0)
                print(f"      {field_name}: {count}个唯一值 (共{data_rows}条记录)")
        
        if sheet.get('data_preview'):
            print(f"\n   数据预览 (前{len(sheet['data_preview'])}行):")
            for row in sheet['data_preview'][:3]:
                preview = ' | '.join(str(v)[:15] for v in row[:6])
                print(f"      {preview}...")


# ============================================================================
# 目录分析
# ============================================================================

def analyze_directory(directory: str = '.', preview_rows: int = 5, 
                      verbose: bool = True) -> Dict[str, Any]:
    """
    分析目录下所有Office文件，返回标准化结构供AI理解
    
    Args:
        directory: 目录路径
        preview_rows: 每个文件预览的数据行数
        verbose: 是否打印详情
    
    Returns:
        {
            'success': True/False,
            'data': {
                'directory': 目录路径,
                'summary': {
                    'total_files': 文件总数,
                    'by_type': {'excel': 数量, 'word': 数量, ...},
                    'total_data_rows': 总数据行数,
                    'keywords': [(关键词, 频次), ...],
                    'work_type_guess': {'类型': 匹配度, ...}
                },
                'files': [{
                    'name': 文件名,
                    'type': 类型,
                    'size': 大小,
                    'structure': 结构信息,
                    'preview': 数据预览
                }]
            }
        }
    """
    directory = Path(directory)
    
    result = {
        'directory': str(directory.absolute()),
        'analyzed_at': datetime.now().isoformat(),
        'summary': {
            'total_files': 0,
            'by_type': {},
            'total_data_rows': 0,
            'keywords': [],
            'work_type_guess': {}
        },
        'files': []
    }
    
    files = scan_office_files(str(directory))
    result['summary']['total_files'] = len(files)
    
    if verbose:
        print(f"发现 {len(files)} 个Office文件")
    
    all_keywords = []
    
    for f in files:
        if verbose:
            print(f"分析: {f.name}")
        
        file_type, needs_convert = get_file_type(str(f))
        
        # 统计类型
        result['summary']['by_type'][file_type] = result['summary']['by_type'].get(file_type, 0) + 1
        
        file_info = {
            'name': f.name,
            'type': file_type,
            'size': _human_size(f.stat().st_size),
            'needs_convert': needs_convert,
            'structure': {},
            'preview': {}
        }
        
        # 根据类型读取
        if file_type == 'excel':
            read_result = read_excel(str(f), preview_rows=preview_rows)
            if read_result['success']:
                data = read_result['data']
                file_info['structure'] = {
                    'sheets': [{'name': s['name'], 'rows': s['rows'], 'cols': s['cols'], 
                               'headers': s['headers'], 'column_types': s['column_types']} 
                              for s in data['sheets']]
                }
                file_info['preview'] = {
                    'sheets': [{'name': s['name'], 'data': s['data'][:preview_rows]} 
                              for s in data['sheets']]
                }
                # 统计
                for s in data['sheets']:
                    result['summary']['total_data_rows'] += s['data_rows']
                    all_keywords.extend(s['headers'])
        
        elif file_type == 'word':
            read_result = read_word(str(f))
            if read_result['success']:
                data = read_result['data']
                file_info['structure'] = data['structure']
                file_info['preview'] = {
                    'outline': data['outline'][:20],
                    'paragraphs': [p['text'][:100] for p in data['content']['paragraphs'][:10]]
                }
                all_keywords.extend([h['text'] for h in data['content']['headings']])
        
        elif file_type == 'pdf':
            read_result = read_pdf(str(f), pages=[0])  # 只读第一页
            if read_result['success']:
                data = read_result['data']
                file_info['structure'] = data['structure']
                if data['pages']:
                    file_info['preview'] = {'first_page_text': data['pages'][0]['text'][:500]}
        
        result['files'].append(file_info)
    
    # 关键词统计
    keyword_counter = Counter(all_keywords)
    result['summary']['keywords'] = keyword_counter.most_common(30)
    
    # 工作类型推断
    work_patterns = {
        '核查/审计': ['核查', '审计', '检查', '线索', '疑点', '违规', '问题', '风险'],
        '统计/汇总': ['汇总', '统计', '合计', '总计', '数量', '金额', '总数'],
        '报告/总结': ['报告', '总结', '情况', '分析', '建议', '附件', '说明'],
        '申报/审批': ['申报', '审批', '申请', '批准', '审核', '备案'],
        '考核/评估': ['考核', '评估', '评分', '得分', '排名', '绩效'],
        '台账/登记': ['台账', '登记', '记录', '清单', '名单', '花名册'],
        '模板/填报': ['模板', '表样', '填报', '格式', '样表'],
    }
    
    for work_type, patterns in work_patterns.items():
        score = sum(freq for kw, freq in result['summary']['keywords'] 
                   for p in patterns if p in kw)
        if score > 0:
            result['summary']['work_type_guess'][work_type] = score
    
    if verbose:
        _print_analysis_report(result)
    
    return _make_response(True, data=result)


def _print_analysis_report(result: Dict):
    """打印分析报告"""
    print("\n" + "="*70)
    print("📊 目录分析报告")
    print("="*70)
    
    summary = result['summary']
    print(f"\n📁 目录: {result['directory']}")
    print(f"📅 时间: {result['analyzed_at']}")
    print(f"📄 文件: {summary['total_files']} 个")
    print(f"   类型分布: {summary['by_type']}")
    print(f"📊 总数据行: {summary['total_data_rows']}")
    
    if summary['work_type_guess']:
        print(f"\n💡 可能的工作类型:")
        for wt, score in sorted(summary['work_type_guess'].items(), key=lambda x: -x[1])[:3]:
            print(f"   • {wt} (匹配度: {score})")
    
    print(f"\n📄 文件详情:")
    for f in result['files']:
        print(f"\n   {f['name']} ({f['type']}, {f['size']})")
        
        if f['type'] == 'excel' and 'sheets' in f.get('structure', {}):
            for sheet in f['structure']['sheets']:
                print(f"      📊 {sheet['name']}: {sheet['rows']}行×{sheet['cols']}列")
                if sheet['headers']:
                    print(f"         字段: {', '.join(sheet['headers'][:6])}...")
        
        elif f['type'] == 'word':
            struct = f.get('structure', {})
            print(f"      段落: {struct.get('paragraphs_count', 0)}, 表格: {struct.get('tables_count', 0)}")
    
    if summary['keywords']:
        print(f"\n🔑 高频关键词: {', '.join(kw for kw, _ in summary['keywords'][:10])}")


# ============================================================================
# 便捷函数：输出为JSON（供AI直接读取）
# ============================================================================

def to_json(result: Dict, indent: int = 2) -> str:
    """将结果转为JSON字符串，方便AI读取"""
    def default_serializer(obj):
        if isinstance(obj, datetime):
            return obj.isoformat()
        if isinstance(obj, Path):
            return str(obj)
        return str(obj)
    
    return json.dumps(result, ensure_ascii=False, indent=indent, default=default_serializer)


def save_analysis(result: Dict, filepath: str = None) -> str:
    """保存分析结果为JSON文件"""
    if filepath is None:
        filepath = f"analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    
    with open(filepath, 'w', encoding='utf-8') as f:
        f.write(to_json(result))
    
    return filepath


# ============================================================================
# 导出功能
# ============================================================================

__all__ = [
    # 文件信息
    'get_file_info',
    'get_file_type',
    'scan_office_files',
    'convert_to_new_format',
    # Excel
    'read_excel',
    'write_excel',
    'analyze_excel_structure',
    'print_excel_analysis',
    # Word
    'read_word',
    'write_word',
    # PDF
    'read_pdf',
    # 目录分析
    'analyze_directory',
    # 工具
    'to_json',
    'save_analysis',
]


# ============================================================================
# 命令行入口
# ============================================================================

if __name__ == '__main__':
    import sys
    
    directory = sys.argv[1] if len(sys.argv) > 1 else '.'
    
    # 分析目录
    result = analyze_directory(directory, verbose=True)
    
    # 可选：保存为JSON
    if '--save' in sys.argv:
        filepath = save_analysis(result['data'])
        print(f"\n💾 分析结果已保存: {filepath}")
