#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SQL脚本与变更单比对工具
根据SQL脚本文件与Excel变更单进行逐行比对，校验SQL中的数据库变更操作是否已在变更单中记录。
"""

import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox, ttk
import threading
import re
import os
import sys
import csv

# 尝试导入 xlrd（用于老旧 .xls 格式）
try:
    import xlrd
    HAS_XLRD = True
except ImportError:
    HAS_XLRD = False

try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
except ImportError:
    messagebox.showerror("缺少依赖", "请安装 openpyxl: pip install openpyxl")
    sys.exit(1)

# ============================================================
# 常量定义
# ============================================================

YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
THIN_BORDER = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

OUTPUT_PATH = os.path.join("D:\\", "校验明细.xlsx")
# 兼容原需求中的 .xls 扩展名，实际使用 .xlsx
if OUTPUT_PATH.endswith(".xls") and not OUTPUT_PATH.endswith(".xlsx"):
    OUTPUT_PATH = OUTPUT_PATH.rsplit(".xls", 1)[0] + ".xlsx"

VALID_OPERATIONS = [
    "add", "comment", "modify", "drop column", "drop",
    "create index", "drop index", "add primary key", "drop primary key"
]

# SQL类型匹配模式（按优先级从高到低）
# 格式: (类型代码, 正则表达式, 描述)
PATTERNS = [
    # 优先级最高：具体的关键字组合（必须放在通用的 ADD/DROP 之前）
    ("D", r"ALTER\s+TABLE\s+(\S+)\s+ADD\s+PRIMARY\s+KEY\s*\((.+)\)", "新增主键"),
    ("F", r"ALTER\s+TABLE\s+(\S+)\s+DROP\s+PRIMARY\s+KEY\s*\((.+)\)", "删除主键"),
    ("E", r"CREATE\s+(UNIQUE\s+)?INDEX\s+(\S+)\s+ON\s+(\S+)\s*\((.+)\)", "新增索引"),
    ("G", r"DROP\s+INDEX\s+(\S+)\s+ON\s+(\S+)\s*\((.+)\)", "删除索引"),
    # 通用 ADD / DROP / MODIFY / CHANGE
    ("A", r"ALTER\s+TABLE\s+(\S+)\s+ADD\s+(?:COLUMN\s+)?(\S+)", "增加字段"),
    ("B", r"ALTER\s+TABLE\s+(\S+)\s+DROP\s+(?:COLUMN\s+)?(\S+)", "删除字段"),
    ("C", r"ALTER\s+TABLE\s+(\S+)\s+MODIFY\s+(?:COLUMN\s+)?(\S+)", "修改字段"),
    ("C", r"ALTER\s+TABLE\s+(\S+)\s+CHANGE\s+(?:COLUMN\s+)?(\S+)", "修改字段"),
]

# 需要跳过的SQL模式
SKIP_PATTERNS = [
    (r"CREATE\s+(DEFINER\s*=\s*\S+\s+)?PROCEDURE\s", "已跳过-存储过程"),
    (r"CREATE\s+(DEFINER\s*=\s*\S+\s+)?FUNCTION\s", "已跳过-函数"),
    (r"CREATE\s+(DEFINER\s*=\s*\S+\s+)?TRIGGER\s", "已跳过-触发器"),
    (r"CREATE\s+(DEFINER\s*=\s*\S+\s+)?EVENT\s", "已跳过-定时任务"),
    (r"^\s*DELIMITER\s", "已跳过-DELIMITER语句"),
]

# ============================================================
# 工具函数
# ============================================================

def strip_backticks(name):
    """去除标识符中的反引号。"""
    if not name:
        return ""
    return name.replace("`", "").strip()


def clean_table_name(table):
    """清理表名，去掉数据库前缀（db.user -> user）。"""
    table = strip_backticks(table)
    if '.' in table:
        table = table.split('.', 1)[1]
    return table.strip()


def extract_fields_from_parens(fields_str):
    """从括号内容中提取字段名列表。
    例如: 'id, name' -> ['id', 'name']
    """
    fields_str = fields_str.strip()
    if not fields_str:
        return []
    return [strip_backticks(f.strip()) for f in fields_str.split(",")]


def make_operation_desc(type_code, table, field_str, idx_name=None):
    """生成人类可读的操作描述。"""
    type_names = {
        "A": "增加字段", "B": "删除字段", "C": "修改字段",
        "D": "新增主键", "E": "新增索引", "F": "删除主键", "G": "删除索引",
    }
    op_name = type_names.get(type_code, "未知操作")
    if type_code in ("A", "B", "C"):
        return f"{table}.{field_str} {op_name}"
    elif type_code in ("D", "F"):
        return f"{table}({field_str}) {op_name}"
    elif type_code in ("E", "G"):
        name = idx_name or ""
        return f"{table}.{name}({field_str}) {op_name}"
    return op_name


# ============================================================
# SQL解析
# ============================================================

def split_sql_statements(sql_text):
    """按分号分割SQL语句，同时识别字符串字面量和引号内的内容。"""
    statements = []
    current = []
    in_single_quote = False
    in_double_quote = False
    in_backtick = False
    in_line_comment = False
    in_block_comment = False

    i = 0
    while i < len(sql_text):
        ch = sql_text[i]
        next_ch = sql_text[i+1] if i+1 < len(sql_text) else ''

        # 行注释 --
        if not in_block_comment and not in_single_quote and not in_double_quote and not in_backtick:
            if ch == '-' and next_ch == '-':
                in_line_comment = True
                current.append(ch)
                i += 1
                continue

        if in_line_comment:
            if ch == '\n':
                in_line_comment = False
            current.append(ch)
            i += 1
            continue

        # 块注释 /* */
        if not in_single_quote and not in_double_quote and not in_backtick:
            if ch == '/' and next_ch == '*':
                in_block_comment = True
                current.append(ch)
                i += 1
                continue
            if ch == '*' and next_ch == '/' and in_block_comment:
                in_block_comment = False
                current.append(ch)
                i += 1
                continue

        if in_block_comment:
            current.append(ch)
            i += 1
            continue

        # 字符串/标识符状态切换
        if ch == "'" and not in_double_quote and not in_backtick:
            in_single_quote = not in_single_quote
        elif ch == '"' and not in_single_quote and not in_backtick:
            in_double_quote = not in_double_quote
        elif ch == '`' and not in_single_quote and not in_double_quote:
            in_backtick = not in_backtick

        # 分号分割（不在字符串/标识符内）
        if ch == ';' and not in_single_quote and not in_double_quote and not in_backtick:
            stmt = ''.join(current).strip()
            if stmt:
                statements.append(stmt)
            current = []
            i += 1
            continue

        current.append(ch)
        i += 1

    # 处理最后一条无分号的语句
    stmt = ''.join(current).strip()
    if stmt:
        statements.append(stmt)

    return statements


def should_skip(sql):
    """检查SQL语句是否需要跳过。返回 (是否跳过, 跳过原因)。"""
    sql_upper = sql.upper().strip()
    for pattern, reason in SKIP_PATTERNS:
        if re.match(pattern, sql_upper, re.IGNORECASE):
            return True, reason
    return False, ""


def classify_sql(sql):
    """对SQL语句进行分类，提取元数据。

    返回: (type_code, type_desc, table, field_str, idx_name, matched_pattern)
    或 ("H", "其他SQL", None, None, None, None)
    """
    sql_stripped = sql.strip()
    for type_code, pattern, type_desc in PATTERNS:
        match = re.match(pattern, sql_stripped, re.IGNORECASE)
        if match:
            groups = match.groups()

            if type_code == "A":
                table = clean_table_name(groups[0])
                field = strip_backticks(groups[1])
                return (type_code, type_desc, table, field, None, pattern)

            elif type_code == "B":
                table = clean_table_name(groups[0])
                field = strip_backticks(groups[1])
                return (type_code, type_desc, table, field, None, pattern)

            elif type_code == "C":
                table = clean_table_name(groups[0])
                field = strip_backticks(groups[1])
                return (type_code, type_desc, table, field, None, pattern)

            elif type_code == "D":
                table = clean_table_name(groups[0])
                fields_paren = groups[1].strip()
                return (type_code, type_desc, table, fields_paren, None, pattern)

            elif type_code == "E":
                idx_name = strip_backticks(groups[1])
                table = clean_table_name(groups[2])
                fields_paren = groups[3].strip()
                return (type_code, type_desc, table, fields_paren, idx_name, pattern)

            elif type_code == "F":
                table = clean_table_name(groups[0])
                fields_paren = groups[1].strip()
                return (type_code, type_desc, table, fields_paren, None, pattern)

            elif type_code == "G":
                idx_name = strip_backticks(groups[0])
                table = clean_table_name(groups[1])
                fields_paren = groups[2].strip()
                return (type_code, type_desc, table, fields_paren, idx_name, pattern)

    return ("H", "其他SQL", None, None, None, None)


# ============================================================
# Excel变更单加载
# ============================================================

def _clean_header(name):
    """去掉列名中的「（必填）」后缀，统一匹配。"""
    if not name:
        return ""
    name = name.strip()
    for suffix in ["（必填）", "(必填)"]:
        if name.endswith(suffix):
            name = name[:-len(suffix)]
            break
    return name.strip()


def _find_header_indices(get_row, row_count, max_col):
    """扫描行找到含「表」「字段」「操作」的标头行。

    参数:
        get_row: 函数(row_idx) -> [cell_value, ...]
        row_count: 最大行数
        max_col: 最大列数

    返回: (data_start_row, col_indices_dict)
        col_indices_dict 中包含清洗后的列名: 列索引 映射
    """
    required_keywords = ["表", "字段", "操作"]

    for row_idx in range(row_count):
        row = get_row(row_idx)
        cleaned = {}
        for c in range(min(len(row), max_col)):
            raw = str(row[c]).strip() if row[c] is not None else ""
            h = _clean_header(raw)
            if h:
                cleaned[h] = c

        matches = sum(1 for kw in required_keywords if kw in cleaned)
        if matches >= 2:
            return cleaned, row_idx

    raise ValueError("未找到包含「表」「字段」「操作」列的表头行，请检查变更单格式")


def _record_from_row(row, col_indices, warnings_list):
    """从行数据中提取一条变更记录。返回 dict 或 None（跳过）。"""
    idx_table = col_indices.get("表")
    idx_field = col_indices.get("字段")
    idx_op = col_indices.get("操作")

    if idx_table is None or idx_field is None or idx_op is None:
        return None

    record = {
        "表": str(row[idx_table]).strip() if idx_table < len(row) and row[idx_table] is not None else "",
        "字段": str(row[idx_field]).strip() if idx_field < len(row) and row[idx_field] is not None else "",
        "操作": str(row[idx_op]).strip().lower() if idx_op < len(row) and row[idx_op] is not None else "",
    }

    if not record["表"] and not record["字段"]:
        return None  # 空白行，终止标记

    if "类型长度" in col_indices:
        ci = col_indices["类型长度"]
        record["类型长度"] = str(row[ci]).strip() if ci < len(row) and row[ci] is not None else ""
    else:
        record["类型长度"] = ""

    if "是否码值字段" in col_indices:
        ci = col_indices["是否码值字段"]
        record["是否码值字段"] = str(row[ci]).strip() if ci < len(row) and row[ci] is not None else ""
    else:
        record["是否码值字段"] = ""

    if record["操作"] not in VALID_OPERATIONS:
        warnings_list.append(f"警告: 未知操作类型 '{record['操作']}'（表={record['表']}, 字段={record['字段']}），已忽略")
        return None

    return record


def load_excel_change_order(filepath):
    """从Excel(.xlsx)文件加载变更单记录。

    自动跳过表头上方的标题行、跳过尾部汇总/说明行。
    列名支持「表（必填）」等带「（必填）」后缀的写法。

    返回: (records, warnings)
    """
    warnings_list = []
    wb = load_workbook(filepath, data_only=True)
    ws = wb.active

    max_row = ws.max_row or 0
    max_col = ws.max_column or 0

    def get_row(row_idx):
        return [ws.cell(row_idx + 1, c + 1).value for c in range(max_col)]

    col_indices, header_row = _find_header_indices(get_row, max_row, max_col)

    records = []
    for r in range(header_row + 1, max_row):
        row = get_row(r)
        rec = _record_from_row(row, col_indices, warnings_list)
        if rec is None:
            # 表+字段 都为空 → 已读到尾部的汇总/说明行，结束
            continue
        records.append(rec)

    wb.close()
    return records, warnings_list


def load_csv_change_order(filepath):
    """从CSV文件加载变更单记录。

    自动跳过表头上方的标题行、跳过尾部汇总/说明行。
    列名支持「表（必填）」等写法。

    返回: (records, warnings)
    """
    warnings_list = []

    content = None
    encodings = ['utf-8-sig', 'utf-8', 'gbk', 'gb2312']
    for enc in encodings:
        try:
            with open(filepath, 'r', encoding=enc) as f:
                content = f.read()
            break
        except (UnicodeDecodeError, UnicodeError):
            continue

    if content is None:
        raise ValueError("无法读取CSV文件，请检查文件编码")

    lines = content.splitlines()
    if not lines:
        raise ValueError("CSV文件为空")

    reader = list(csv.reader(lines))
    max_col = max(len(r) for r in reader) if reader else 0

    def get_row(row_idx):
        if row_idx >= len(reader):
            return []
        row = reader[row_idx]
        return row + [""] * (max_col - len(row))

    col_indices, header_row = _find_header_indices(get_row, len(reader), max_col)

    records = []
    for r in range(header_row + 1, len(reader)):
        row = get_row(r)
        rec = _record_from_row(row, col_indices, warnings_list)
        if rec is None:
            continue
        records.append(rec)

    return records, warnings_list


def load_xls_change_order(filepath):
    """从旧版Excel(.xls)文件加载变更单记录（使用 xlrd）。

    自动跳过表头上方的标题行、跳过尾部汇总/说明行。
    列名支持「表（必填）」等写法。

    返回: (records, warnings)
    """
    if not HAS_XLRD:
        raise ValueError("读取 .xls 文件需要 xlrd 库，请运行: pip install xlrd==1.2.0")

    warnings_list = []
    wb = xlrd.open_workbook(filepath)
    ws = wb.sheet_by_index(0)

    if ws.nrows < 1:
        wb.release_resources()
        raise ValueError("变更单为空")

    max_col = ws.ncols

    def get_row(row_idx):
        if row_idx >= ws.nrows:
            return []
        return [ws.cell(row_idx, c).value for c in range(max_col)]

    col_indices, header_row = _find_header_indices(get_row, ws.nrows, max_col)

    records = []
    for r in range(header_row + 1, ws.nrows):
        row = get_row(r)
        rec = _record_from_row(row, col_indices, warnings_list)
        if rec is None:
            continue
        records.append(rec)

    wb.release_resources()
    return records, warnings_list


def check_match(sql_info, excel_records):
    """检查SQL语句是否在变更单中有匹配记录。

    参数:
        sql_info: classify_sql 的返回值
        excel_records: load_excel_change_order 返回的记录列表

    返回: (is_match: bool, detail: str)
    """
    type_code = sql_info[0]
    type_desc = sql_info[1]
    table = sql_info[2]
    field_or_paren = sql_info[3]
    idx_name = sql_info[4]

    if type_code == "H":
        return True, ""

    if type_code in ("A", "B", "C"):
        field = strip_backticks(field_or_paren) if field_or_paren else ""
        if not field:
            return False, "未能提取字段名"

        # 查找匹配的记录：表名 + 字段名
        matching_records = [
            r for r in excel_records
            if r["表"].lower().strip("`") == table.lower()
            and strip_backticks(r["字段"]).lower() == field.lower()
        ]

        if type_code == "A":
            # 增加字段：需要 add 和 comment 操作都存在
            ops = set(r["操作"] for r in matching_records)
            missing = []
            if "add" not in ops:
                missing.append("add")
            if "comment" not in ops:
                missing.append("comment")
            if missing:
                return False, f"缺少操作: {', '.join(missing)}"
            return True, "add+comment 已记录"

        elif type_code == "B":
            # 删除字段：需要 drop / drop column 操作
            if any(r["操作"] in ("drop column", "drop") for r in matching_records):
                return True, "drop 已记录"
            return False, "未找到 drop 操作"

        elif type_code == "C":
            # 修改字段：需要 modify 或 comment 操作
            if any(r["操作"] in ("modify", "comment") for r in matching_records):
                return True, "modify/comment 已记录"
            return False, "未找到 modify/comment 操作"

    elif type_code in ("D", "F"):
        # 主键操作
        op_target = "add primary key" if type_code == "D" else "drop primary key"
        op_desc = "新增主键" if type_code == "D" else "删除主键"
        fields = extract_fields_from_parens(field_or_paren) if field_or_paren else []
        if not fields:
            return False, "未能提取主键字段名"

        unmatched = []
        for f in fields:
            found = any(
                r["表"].lower().strip("`") == table.lower()
                and (f.lower() in strip_backticks(r["字段"]).lower()
                     or strip_backticks(r["字段"]).lower() == f.lower())
                and r["操作"] == op_target
                for r in excel_records
            )
            if not found:
                unmatched.append(f)

        if unmatched:
            return False, f"字段 {', '.join(unmatched)} 未匹配到{op_desc}记录"
        return True, f"{op_desc}已记录"

    elif type_code in ("E", "G"):
        # 索引操作
        op_target = "create index" if type_code == "E" else "drop index"
        op_desc = "新增索引" if type_code == "E" else "删除索引"
        fields = extract_fields_from_parens(field_or_paren) if field_or_paren else []
        if not fields:
            return False, "未能提取索引字段名"

        unmatched = []
        for f in fields:
            found = any(
                r["表"].lower().strip("`") == table.lower()
                and (f.lower() in strip_backticks(r["字段"]).lower()
                     or strip_backticks(r["字段"]).lower() == f.lower())
                and r["操作"] == op_target
                for r in excel_records
            )
            if not found:
                unmatched.append(f)

        if unmatched:
            return False, f"字段 {', '.join(unmatched)} 未匹配到{op_desc}记录"
        return True, f"{op_desc}已记录"

    return True, ""


# ============================================================
# 输出Excel生成
# ============================================================

def generate_output_excel(results, output_path):
    """生成校验明细Excel文件。

    参数:
        results: 列表，每项为 (行号, sql片段, 类型代码, 操作描述, 校验结果, 备注)
        output_path: 输出文件路径
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "校验明细"

    # 表头
    headers = ["序号", "SQL行号", "SQL语句片段", "操作类型", "校验结果", "备注"]
    header_font = Font(bold=True)
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal='center')

    # 数据行
    for idx, (line_no, sql_snippet, type_code, op_desc, result, remark) in enumerate(results, 1):
        row_no = idx + 1
        ws.cell(row=row_no, column=1, value=idx).border = THIN_BORDER
        ws.cell(row=row_no, column=2, value=line_no).border = THIN_BORDER
        ws.cell(row=row_no, column=3, value=sql_snippet).border = THIN_BORDER
        ws.cell(row=row_no, column=4, value=op_desc).border = THIN_BORDER
        ws.cell(row=row_no, column=5, value=result).border = THIN_BORDER
        ws.cell(row=row_no, column=6, value=remark).border = THIN_BORDER

        # 失败行设置黄色背景
        if result == "失败":
            for col in range(1, 7):
                ws.cell(row=row_no, column=col).fill = YELLOW_FILL

    # 调整列宽
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 50
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 10
    ws.column_dimensions['F'].width = 25

    wb.save(output_path)
    wb.close()


# ============================================================
# 核心比对逻辑
# ============================================================

def run_comparison(sql_path, excel_path, output_callback):
    """执行完整比对流程。

    参数:
        sql_path: SQL脚本文件路径
        excel_path: Excel变更单文件路径
        output_callback: 输出回调函数，接受字符串参数
    """
    results = []
    has_failure = False

    # ---- 1. 读取SQL文件 ----
    output_callback("正在读取SQL文件...")
    sql_text = None
    encodings = ['utf-8', 'gbk', 'gb2312', 'utf-16', 'latin-1']
    for enc in encodings:
        try:
            with open(sql_path, 'r', encoding=enc) as f:
                sql_text = f.read()
            output_callback(f"  SQL文件编码: {enc}")
            break
        except (UnicodeDecodeError, UnicodeError):
            continue

    if sql_text is None:
        output_callback("错误: 无法读取SQL文件，请检查文件编码")
        output_callback("脚本比对未通过！明细请查看 " + OUTPUT_PATH)
        return

    sql_text = sql_text.strip()
    if not sql_text:
        output_callback("错误: SQL脚本为空，无法比对")
        output_callback("脚本比对未通过！明细请查看 " + OUTPUT_PATH)
        return

    # ---- 2. 分割SQL语句 ----
    output_callback("正在解析SQL语句...")
    statements = split_sql_statements(sql_text)
    output_callback(f"  共解析到 {len(statements)} 条SQL语句")

    # ---- 3. 读取变更单 ----
    output_callback("正在读取变更单...")
    try:
        ext = os.path.splitext(excel_path)[1].lower()
        if ext == ".csv":
            output_callback("  检测到CSV格式")
            excel_records, excel_warnings = load_csv_change_order(excel_path)
        elif ext == ".xls":
            output_callback("  检测到旧版Excel(.xls)格式")
            excel_records, excel_warnings = load_xls_change_order(excel_path)
        elif ext == ".xlsx":
            excel_records, excel_warnings = load_excel_change_order(excel_path)
        else:
            raise ValueError(f"不支持的文件格式: {ext}")
    except Exception as e:
        output_callback(f"错误: 变更单格式不正确 - {str(e)}")
        output_callback("脚本比对未通过！明细请查看 " + OUTPUT_PATH)
        return

    output_callback(f"  共加载 {len(excel_records)} 条变更记录")
    for w in excel_warnings:
        output_callback(f"  {w}")

    # ---- 4. 逐条比对 ----
    output_callback("正在进行比对...")
    for i, stmt in enumerate(statements):
        line_no = i + 1
        sql_snippet = stmt[:100] + ('...' if len(stmt) > 100 else '')

        # 检查是否跳过
        skip, skip_reason = should_skip(stmt)
        if skip:
            results.append((line_no, sql_snippet, "跳过", skip_reason, "跳过", skip_reason))
            continue

        # 分类
        sql_info = classify_sql(stmt)
        type_code = sql_info[0]

        if type_code == "H":
            # 其他SQL，跳过
            results.append((line_no, sql_snippet, "其他SQL", "其他SQL", "跳过", "已跳过-其他SQL"))
            continue

        type_desc = sql_info[1]
        op_desc = make_operation_desc(type_code, sql_info[2], sql_info[3], sql_info[4])
        table_name = sql_info[2] or ""

        is_match, detail = check_match(sql_info, excel_records)

        if is_match:
            results.append((line_no, sql_snippet, type_desc, op_desc, "通过", detail))
        else:
            has_failure = True
            fail_msg = f"第{line_no}行：{op_desc} - 校验失败（{detail}）"
            output_callback(fail_msg)
            results.append((line_no, sql_snippet, type_desc, op_desc, "失败", detail))

    # ---- 5. 生成输出Excel ----
    output_callback("正在生成校验报告...")
    try:
        generate_output_excel(results, OUTPUT_PATH)
        output_callback(f"  校验明细已保存至: {OUTPUT_PATH}")
    except Exception as e:
        output_callback(f"错误: 无法写入校验报告 - {str(e)}")
        has_failure = True

    # ---- 6. 输出最终结果 ----
    if has_failure:
        output_callback("")
        output_callback("脚本比对未通过！明细请查看 " + OUTPUT_PATH)
    else:
        output_callback("")
        output_callback("脚本比对通过！明细请查看 " + OUTPUT_PATH)

    output_callback("")
    output_callback(f"总计: {len(results)} 条 | "
                    f"通过: {sum(1 for r in results if r[4] == '通过')} 条 | "
                    f"失败: {sum(1 for r in results if r[4] == '失败')} 条 | "
                    f"跳过: {sum(1 for r in results if r[4] == '跳过')} 条")


# ============================================================
# GUI界面
# ============================================================

# 颜色方案（浅蓝主题）
COLORS = {
    "bg": "#f1f5f9",
    "card": "#ffffff",
    "primary": "#dbeafe",
    "primary_hover": "#bfdbfe",
    "primary_text": "#1e40af",
    "success": "#dcfce7",
    "success_hover": "#bbf7d0",
    "success_text": "#166534",
    "secondary": "#f1f5f9",
    "secondary_hover": "#e2e8f0",
    "secondary_text": "#475569",
    "disabled": "#e2e8f0",
    "disabled_text": "#94a3b8",
    "text": "#1e293b",
    "text_secondary": "#64748b",
    "border": "#cbd5e1",
    "output_bg": "#0f172a",
    "output_fg": "#cbd5e1",
    "font_family": "Microsoft YaHei UI",
    "font_mono": "Consolas",
}


class SqlCompareApp:
    def __init__(self, root):
        self.root = root
        self.root.title("小明的比对工具")
        self.root.geometry("900x660")
        self.root.resizable(True, True)
        self.root.minsize(700, 480)
        self.root.configure(bg=COLORS["bg"])

        self.sql_path = tk.StringVar()
        self.excel_path = tk.StringVar()
        self.running = False

        # ttk 样式（让按钮有圆角）
        self._setup_style()
        self._build_ui()

    def _setup_style(self):
        style = ttk.Style()
        style.theme_use("clam")

        # 选择文件按钮
        style.configure("File.TButton",
                        background=COLORS["primary"],
                        foreground=COLORS["primary_text"],
                        bordercolor=COLORS["border"],
                        lightcolor=COLORS["primary"],
                        darkcolor=COLORS["primary"],
                        padding=(14, 5),
                        font=(COLORS["font_family"], 9))
        style.map("File.TButton",
                  background=[("active", COLORS["primary_hover"])])

        # 开始比对按钮
        style.configure("Start.TButton",
                        background=COLORS["success"],
                        foreground=COLORS["success_text"],
                        bordercolor="#86efac",
                        lightcolor=COLORS["success"],
                        darkcolor=COLORS["success"],
                        padding=(22, 7),
                        font=(COLORS["font_family"], 10, "bold"))
        style.map("Start.TButton",
                  background=[("active", COLORS["success_hover"]),
                              ("disabled", COLORS["disabled"])],
                  foreground=[("disabled", COLORS["disabled_text"])])

        # 清空按钮
        style.configure("Clear.TButton",
                        background=COLORS["secondary"],
                        foreground=COLORS["secondary_text"],
                        bordercolor=COLORS["border"],
                        lightcolor=COLORS["secondary"],
                        darkcolor=COLORS["secondary"],
                        padding=(14, 7),
                        font=(COLORS["font_family"], 9))
        style.map("Clear.TButton",
                  background=[("active", COLORS["secondary_hover"])])

    def _build_ui(self):
        # ====== 主体容器 ======
        container = tk.Frame(self.root, bg=COLORS["bg"])
        container.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)

        # ====== 文件选择卡片 ======
        file_card = tk.Frame(container, bg=COLORS["card"],
                             highlightbackground=COLORS["border"],
                             highlightthickness=1)
        file_card.pack(fill=tk.X)

        file_inner = tk.Frame(file_card, bg=COLORS["card"], padx=20, pady=16)
        file_inner.pack(fill=tk.X)

        section_title = tk.Label(
            file_inner, text="选择文件",
            font=(COLORS["font_family"], 13, "bold"),
            fg=COLORS["text"], bg=COLORS["card"], anchor=tk.W
        )
        section_title.pack(fill=tk.X, pady=(0, 12))

        # SQL脚本行
        sql_row = tk.Frame(file_inner, bg=COLORS["card"])
        sql_row.pack(fill=tk.X, pady=(0, 8))
        self.sql_btn = ttk.Button(sql_row, text="选择SQL脚本",
                                  style="File.TButton",
                                  command=self._select_sql)
        self.sql_btn.pack(side=tk.LEFT)
        self.sql_label = tk.Label(
            sql_row, textvariable=self.sql_path,
            fg=COLORS["text_secondary"], bg=COLORS["card"],
            anchor=tk.W, font=(COLORS["font_family"], 9),
            wraplength=600
        )
        self.sql_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(12, 0))

        # 变更单行
        excel_row = tk.Frame(file_inner, bg=COLORS["card"])
        excel_row.pack(fill=tk.X)
        self.excel_btn = ttk.Button(excel_row, text="选择变更单",
                                    style="File.TButton",
                                    command=self._select_excel)
        self.excel_btn.pack(side=tk.LEFT)
        self.excel_label = tk.Label(
            excel_row, textvariable=self.excel_path,
            fg=COLORS["text_secondary"], bg=COLORS["card"],
            anchor=tk.W, font=(COLORS["font_family"], 9),
            wraplength=600
        )
        self.excel_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(12, 0))

        # ====== 操作按钮区 ======
        action_frame = tk.Frame(container, bg=COLORS["bg"])
        action_frame.pack(fill=tk.X, pady=(14, 0))

        self.start_btn = ttk.Button(action_frame, text="开始比对",
                                    style="Start.TButton",
                                    command=self._start_compare)
        self.start_btn.pack(side=tk.LEFT)

        self.clear_btn = ttk.Button(action_frame, text="清空输出",
                                    style="Clear.TButton",
                                    command=self._clear_output)
        self.clear_btn.pack(side=tk.LEFT, padx=(10, 0))

        # ====== 输出区域 ======
        output_frame = tk.Frame(container, bg=COLORS["bg"])
        output_frame.pack(fill=tk.BOTH, expand=True, pady=(14, 0))

        output_header = tk.Frame(output_frame, bg=COLORS["card"],
                                 highlightbackground=COLORS["border"],
                                 highlightthickness=1)
        output_header.pack(fill=tk.X)

        output_title = tk.Label(
            output_header, text="控制台输出",
            font=(COLORS["font_family"], 12, "bold"),
            fg=COLORS["text"], bg=COLORS["card"],
            padx=16, pady=8, anchor=tk.W
        )
        output_title.pack(fill=tk.X)

        self.output_text = scrolledtext.ScrolledText(
            output_frame, wrap=tk.WORD,
            font=(COLORS["font_mono"], 10),
            bg=COLORS["output_bg"],
            fg=COLORS["output_fg"],
            insertbackground=COLORS["output_fg"],
            bd=0, padx=12, pady=8,
            state=tk.DISABLED
        )
        self.output_text.pack(fill=tk.BOTH, expand=True)

        # 配置文本标签颜色
        self.output_text.tag_config("error", foreground="#f87171")
        self.output_text.tag_config("success", foreground="#4ade80")
        self.output_text.tag_config("info", foreground="#60a5fa")
        self.output_text.tag_config("warning", foreground="#fbbf24")

        # 初始提示
        self._output("小明的比对工具已启动\n", "info")
        self._output("选择SQL脚本和变更单文件后，点击\"开始比对\"即可\n", "")
        self._output("-" * 50 + "\n", "")

        # ====== 底栏 ======
        status_bar = tk.Frame(self.root, bg=COLORS["border"], height=24)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)
        self.status_lbl = tk.Label(
            status_bar, text="就绪",
            font=(COLORS["font_family"], 9),
            fg=COLORS["text_secondary"], bg=COLORS["border"],
            anchor=tk.W, padx=12
        )
        self.status_lbl.pack(fill=tk.X)

    def _select_sql(self):
        path = filedialog.askopenfilename(
            title="选择SQL脚本文件",
            filetypes=[("SQL文件", "*.sql"), ("所有文件", "*.*")]
        )
        if path:
            self.sql_path.set(path)
            self.sql_label.config(fg=COLORS["text"])

    def _select_excel(self):
        path = filedialog.askopenfilename(
            title="选择变更单",
            filetypes=[("变更单文件", "*.xls *.xlsx *.csv"), ("Excel文件", "*.xls *.xlsx"), ("CSV文件", "*.csv"), ("所有文件", "*.*")]
        )
        if path:
            self.excel_path.set(path)
            self.excel_label.config(fg=COLORS["text"])

    def _output(self, text, tag=""):
        self.output_text.config(state=tk.NORMAL)
        self.output_text.insert(tk.END, text, tag)
        self.output_text.see(tk.END)
        self.output_text.config(state=tk.DISABLED)

    def _clear_output(self):
        self.output_text.config(state=tk.NORMAL)
        self.output_text.delete(1.0, tk.END)
        self.output_text.config(state=tk.DISABLED)

    def _start_compare(self):
        if self.running:
            return

        sql_path = self.sql_path.get()
        excel_path = self.excel_path.get()

        if not sql_path:
            messagebox.showwarning("提示", "请先选择SQL脚本文件")
            return
        if not excel_path:
            messagebox.showwarning("提示", "请先选择变更单文件")
        if not sql_path or not excel_path:
            return

        if not os.path.isfile(sql_path):
            messagebox.showerror("错误", "SQL脚本文件不存在")
            return
        if not os.path.isfile(excel_path):
            messagebox.showerror("错误", "变更单文件不存在")
            return

        ext = os.path.splitext(excel_path)[1].lower()
        if ext not in (".xls", ".xlsx", ".csv"):
            messagebox.showerror("错误", "不支持的文件格式，请选择 .xls / .xlsx / .csv 文件")
            return

        self.running = True
        self.start_btn.config(state=tk.DISABLED)
        self.status_lbl.config(text="正在比对...")
        self._output("\n" + "-" * 50 + "\n", "info")
        self._output("开始比对...\n", "info")

        thread = threading.Thread(target=self._do_compare, daemon=True)
        thread.start()

    def _do_compare(self):
        def callback(msg):
            tag = ""
            if "通过！" in msg:
                tag = "success"
            elif "未通过" in msg or "错误" in msg:
                tag = "error"
            elif "警告" in msg:
                tag = "warning"
            else:
                tag = ""
            self.root.after(0, self._output, msg + "\n", tag)

        try:
            run_comparison(self.sql_path.get(), self.excel_path.get(), callback)
            self.root.after(0, lambda: self.status_lbl.config(text="比对完成"))
        except Exception as e:
            self.root.after(0, self._output, f"运行时错误: {str(e)}\n", "error")
            self.root.after(0, lambda: self.status_lbl.config(text="比对出错"))
        finally:
            self.running = False
            self.root.after(0, lambda: self.start_btn.config(state=tk.NORMAL))


# ============================================================
# 入口
# ============================================================

def _enable_dpi_awareness():
    """启用 Windows DPI 感知，解决高DPI屏幕模糊问题。"""
    try:
        import ctypes
        # Windows 10+  Per-Monitor DPI Awareness v2
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def main():
    _enable_dpi_awareness()
    root = tk.Tk()
    # 尝试设置图标，失败不影响运行
    try:
        root.iconbitmap(default=os.path.join(sys._MEIPASS, "icon.ico"))
    except Exception:
        pass
    app = SqlCompareApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
