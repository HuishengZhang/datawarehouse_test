#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
解析 iml_fml_f03_int_income_expns_info_loan.sql 并生成：
1. 程序解析结果的映射文档（按手工模板格式，含常量映射、表关联、where/groupby/having/orderby）
2. 手工映射 vs 程序解析 逐列对比报告

完全基于 SQL 解析（不依赖 parse_script），精确区分 UNION ALL 各分支。

脚本结构：9组映射
  - tmp03 CTAS (1组)
  - tmp04 CTAS with 4 UNION ALL (4组)
  - tmp02 CTAS (1组)
  - tmp01 INSERT (2组)
  - 最终表 INSERT (1组)

手工映射风格：
  - 多源多行：每个 alias.field 引用一行
  - schema 统一 fdw（小写）
  - mapping_rule 去除 as 别名
  - 表关联/where/groupby/having/orderby 从SQL提取
"""

import os, sys, re
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, PROJECT_ROOT)
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'outputs')
os.makedirs(OUTPUT_DIR, exist_ok=True)

TARGET_SCRIPT = 'dml_fdw/iml/iml_fml_f03_int_income_expns_info_loan.sql'
REF_XLSX = os.path.join(PROJECT_ROOT, '参考配置表', '数仓集市元数据解析案例_技术口径.xlsx')
REF_SHEET = 'iml_fml_f03_int_income_expns_in'

# 统一 schema 名（手工映射风格）
UNIFIED_SCHEMA = 'fdw'

# ── Styling ──
HEADER_FILL = PatternFill('solid', start_color='4472C4')
HEADER_FONT = Font(name='Arial', bold=True, color='FFFFFF', size=10)
SECTION_FILL = PatternFill('solid', start_color='D6E4F0')
SECTION_FONT = Font(name='Arial', bold=True, size=10)
DATA_FONT = Font(name='Arial', size=10)
MATCH_FILL = PatternFill('solid', start_color='C6EFCE')
MISS_FILL = PatternFill('solid', start_color='FFC7CE')
THIN_BORDER = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

# ── 9 组的目标表映射 ──
GROUP_TGT_TABLES = {
    1: 'FML_F03_INT_INCOME_EXPNS_INFO_LOAN_TMP03',
    2: 'FML_F03_INT_INCOME_EXPNS_INFO_LOAN_TMP04',
    3: 'FML_F03_INT_INCOME_EXPNS_INFO_LOAN_TMP04',
    4: 'FML_F03_INT_INCOME_EXPNS_INFO_LOAN_TMP04',
    5: 'FML_F03_INT_INCOME_EXPNS_INFO_LOAN_TMP04',
    6: 'FML_F03_INT_INCOME_EXPNS_INFO_LOAN_TMP02',
    7: 'FML_F03_INT_INCOME_EXPNS_INFO_LOAN_TMP01',
    8: 'FML_F03_INT_INCOME_EXPNS_INFO_LOAN_TMP01',
    9: 'FML_F03_INT_INCOME_EXPNS_INFO',
}
N_GROUPS = 9

# ── Per-target-table subgroup labeling ──
_TGT_TABLE_GROUPS = defaultdict(list)
for _gi in range(1, N_GROUPS + 1):
    _TGT_TABLE_GROUPS[GROUP_TGT_TABLES[_gi]].append(_gi)

GROUP_SUB_IDX = {}
GROUP_SUB_TOTAL = {}
for _tgt_table, _group_list in _TGT_TABLE_GROUPS.items():
    _total = len(_group_list)
    for _idx, _gi in enumerate(_group_list, 1):
        GROUP_SUB_IDX[_gi] = _idx
        GROUP_SUB_TOTAL[_gi] = _total

CN_NUMS_IDX = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十']
CN_NUMS_TOTAL = ['一', '两', '三', '四', '五', '六', '七', '八', '九', '十']


def group_label(gi):
    sub_idx = GROUP_SUB_IDX[gi]
    sub_total = GROUP_SUB_TOTAL[gi]
    cn_idx = CN_NUMS_IDX[sub_idx - 1]
    cn_total = CN_NUMS_TOTAL[sub_total - 1] if sub_total <= len(CN_NUMS_TOTAL) else str(sub_total)
    return f'第{cn_idx}组（共{cn_total}组）'


# ── Style helpers ──
def apply_header_style(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL; cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = THIN_BORDER


def apply_data_style(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = DATA_FONT
        cell.alignment = Alignment(vertical='top', wrap_text=True)
        cell.border = THIN_BORDER


def apply_section_style(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = SECTION_FILL; cell.font = SECTION_FONT; cell.border = THIN_BORDER


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w


def normalize(s):
    if s is None: return ''
    return str(s).strip().lower()


def normalize_text(s):
    """归一化文本：去除多余空白、换行，用于子句对比"""
    if s is None: return ''
    return re.sub(r'\s+', ' ', str(s).strip())


# ── SQL parsing helpers ──
def depth_split(expr):
    """Split expression by top-level commas (depth-aware)."""
    parts = []
    depth = 0
    cur = ''
    for ch in expr:
        if ch == '(': depth += 1; cur += ch
        elif ch == ')': depth -= 1; cur += ch
        elif ch == ',' and depth == 0:
            parts.append(cur.strip()); cur = ''
        else:
            cur += ch
    if cur.strip():
        parts.append(cur.strip())
    return parts


def _strip_sql_comments(text):
    """Remove SQL line comments (-- ...) from text, preserving newlines.
    Comment-only lines are removed entirely."""
    lines = text.split('\n')
    result = []
    for line in lines:
        stripped = re.sub(r'--.*$', '', line)
        if stripped.strip():
            result.append(stripped)
    return '\n'.join(result)


def find_matching_paren(s, start):
    """Find matching ')' for '(' at position *start* in string *s*."""
    depth = 0
    for i in range(start, len(s)):
        if s[i] == '(':
            depth += 1
        elif s[i] == ')':
            depth -= 1
            if depth == 0:
                return i
    return -1


def split_by_union(sql):
    """Split SQL by UNION / UNION ALL at depth 0."""
    parts = []
    depth = 0
    cur = ''
    i = 0
    while i < len(sql):
        if depth == 0 and (i == 0 or not (sql[i - 1].isalnum() or sql[i - 1] == '_')):
            m_all = re.match(r'(?i)union\s+all\b', sql[i:])
            if m_all:
                parts.append(cur.strip())
                cur = ''
                i += m_all.end()
                continue
            m_union = re.match(r'(?i)union\b', sql[i:])
            if m_union:
                parts.append(cur.strip())
                cur = ''
                i += m_union.end()
                continue
        ch = sql[i]
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        cur += ch
        i += 1
    if cur.strip():
        parts.append(cur.strip())
    return [p for p in parts if p]


def extract_alias_name(expr):
    """Extract column alias from a SELECT expression like 't.field as col_name'."""
    expr_clean = re.sub(r'--.*$', '', expr).strip()
    # 优先匹配 'as 别名'
    m = re.search(r'(?i)\bas\s+(\w+)\s*$', expr_clean)
    if m:
        return m.group(1).lower()
    # 去除括号内容后再提取别名，避免括号内的 alias.field 干扰
    # 例如: 'row_number()over(partition by t1.dubil_id order by t1.repaybl_dt desc) lv'
    # 去除括号后: 'row_number lv'  -> 最后一个词 'lv' 是别名
    expr_no_parens = re.sub(r'\([^)]*\)', '', expr_clean)
    # 去除函数名后，取最后一个 token 作为别名
    tokens = expr_no_parens.split()
    if not tokens:
        # 回退：用 split('.') 方式
        parts = expr_clean.split('.')
        last = parts[-1].strip()
        m2 = re.search(r'(\w+)', last)
        return m2.group(1).lower() if m2 else ''
    last_token = tokens[-1].strip()
    # 如果最后一个 token 是纯标识符（如 'lv' 或 'subj_id'），取它
    m2 = re.search(r'^(\w+)$', last_token)
    if m2:
        return m2.group(1).lower()
    # 否则用 split('.') 方式
    parts = last_token.split('.')
    last = parts[-1].strip()
    m3 = re.search(r'(\w+)', last)
    return m3.group(1).lower() if m3 else ''


def strip_as_alias(expr):
    """去除表达式末尾的 'as 别名' 或 '别名'。
    例如: 't1.subj_id as subj_id' -> 't1.subj_id'
          'sum(t1.tran_amt) as int_income' -> 'sum(t1.tran_amt)'
          't1.subj_id' -> 't1.subj_id'
    """
    expr_clean = re.sub(r'--.*$', '', expr).strip()
    # 去除末尾的 'as 别名'
    m = re.search(r'(?i)\bas\s+\w+\s*$', expr_clean)
    if m:
        expr_clean = expr_clean[:m.start()].strip()
    return expr_clean


def extract_field_refs(expr):
    """提取表达式中的所有 alias.field 引用（去重，保持顺序）。
    只返回有效的别名引用（排除纯数字）。
    返回 [(alias_lower, field_lower), ...]
    """
    # 去除单引号字符串，避免误匹配（如 'ss.ff6'）
    expr_no_strings = re.sub(r"'[^']*'", '', expr)
    refs = re.findall(r'(\w+)\.(\w+)', expr_no_strings)
    seen = set()
    result = []
    for alias, field in refs:
        alias_lower = alias.lower()
        field_lower = field.lower()
        # 排除纯数字别名（如 0.5 中的 0）
        if alias_lower.isdigit():
            continue
        key = (alias_lower, field_lower)
        if key not in seen:
            seen.add(key)
            result.append((alias_lower, field_lower))
    return result


def is_constant_expr(expr):
    """判断表达式是否为常量（无 alias.field 引用）。"""
    return len(extract_field_refs(expr)) == 0


# ── 表元数据加载（用于 select * 和 exchange subpartition 的字段解析）──
_TABLE_FIELDS_CACHE = None  # 全局缓存: {(schema_upper, table_upper): [field1_upper, field2_upper, ...]}

def load_table_fields_metadata(meta_xlsx=None):
    """加载元数据文件，构建 (schema, table) -> [fields] 映射。
    文件: 参考配置表/数仓集市元数据信息.xlsx, sheet "字段级信息"
    列: 模式英文名 | 表英文名 | 字段英文名 | 字段中文名 | 字段类型
    """
    global _TABLE_FIELDS_CACHE
    if _TABLE_FIELDS_CACHE is not None:
        return _TABLE_FIELDS_CACHE

    if meta_xlsx is None:
        meta_xlsx = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                                 '参考配置表', '数仓集市元数据信息.xlsx')
        if not os.path.exists(meta_xlsx):
            meta_xlsx = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                     '参考配置表', '数仓集市元数据信息.xlsx')

    cache = {}
    if os.path.exists(meta_xlsx):
        wb = openpyxl.load_workbook(meta_xlsx, read_only=True, data_only=True)
        if '字段级信息' in wb.sheetnames:
            ws = wb['字段级信息']
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row and row[0] and row[1] and row[2]:
                    schema = str(row[0]).strip().upper()
                    table = str(row[1]).strip().upper()
                    field = str(row[2]).strip().upper()
                    key = (schema, table)
                    if key not in cache:
                        cache[key] = []
                    cache[key].append(field)
        wb.close()
    _TABLE_FIELDS_CACHE = cache
    return cache


def get_table_fields(schema, table):
    """从元数据缓存获取表的字段列表。返回 [field_lower, ...]；未找到返回 []。"""
    cache = load_table_fields_metadata()
    key = (str(schema).upper(), str(table).upper())
    fields = cache.get(key, [])
    return [f.lower() for f in fields]


# ── 字段/表中文名元数据加载（用于映射文档新增中文名列）──
_FIELD_CN_BY_TABLE_CACHE = None  # (table_upper, field_upper) -> cn_name
_FIELD_CN_BY_NAME_CACHE = None   # field_upper -> {cn_name: count} （用于无表名时的回退匹配）
_TABLE_CN_CACHE = None           # table_upper -> cn_name （来自 sheet1 表级信息）

def load_cn_metadata(meta_xlsx=None):
    """加载字段中文名和表中文名元数据。

    字段中文名来源: sheet "字段级信息"
      列: 模式英文名 | 表英文名 | 字段英文名 | 字段中文名 | 字段类型
      构建: (table_upper, field_upper) -> cn_name ; field_upper -> {cn_name: count}

    表中文名来源: sheet "表级信息"
      列: 模式英文名 | 表英文名 | 表中文名 | 表类型
      构建: table_upper -> cn_name （同名表多模式时取第一个）
    """
    global _FIELD_CN_BY_TABLE_CACHE, _FIELD_CN_BY_NAME_CACHE, _TABLE_CN_CACHE
    if _FIELD_CN_BY_TABLE_CACHE is not None:
        return _FIELD_CN_BY_TABLE_CACHE, _FIELD_CN_BY_NAME_CACHE, _TABLE_CN_CACHE

    if meta_xlsx is None:
        meta_xlsx = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                                 '参考配置表', '数仓集市元数据信息.xlsx')
        if not os.path.exists(meta_xlsx):
            meta_xlsx = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                     '参考配置表', '数仓集市元数据信息.xlsx')

    field_by_table = {}
    field_by_name = {}  # field_upper -> {cn: count}
    table_cn_set = {}   # table_upper -> set(cn)

    if os.path.exists(meta_xlsx):
        wb = openpyxl.load_workbook(meta_xlsx, read_only=True, data_only=True)
        if '字段级信息' in wb.sheetnames:
            ws = wb['字段级信息']
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row and row[1] and row[2] and row[3]:
                    table = str(row[1]).strip().upper()
                    field = str(row[2]).strip().upper()
                    cn = str(row[3]).strip()
                    field_by_table[(table, field)] = cn
                    field_by_name.setdefault(field, {})
                    field_by_name[field][cn] = field_by_name[field].get(cn, 0) + 1
        if '表级信息' in wb.sheetnames:
            ws = wb['表级信息']
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row and row[1] and row[2]:
                    table = str(row[1]).strip().upper()
                    cn = str(row[2]).strip()
                    table_cn_set.setdefault(table, set()).add(cn)
        wb.close()

    # 表中文名：同名表多模式时取第一个（保持稳定）
    table_cn_final = {}
    for t, cns in table_cn_set.items():
        table_cn_final[t] = next(iter(cns))

    _FIELD_CN_BY_TABLE_CACHE = field_by_table
    _FIELD_CN_BY_NAME_CACHE = field_by_name
    _TABLE_CN_CACHE = table_cn_final
    return field_by_table, field_by_name, table_cn_final


def get_field_cn(table, field):
    """获取字段中文名。优先 (table, field) 精确匹配；表名匹配不到时仅按 field 名匹配，
    当中文名不唯一时取出现次数最多的一个（出现次数相同时任取一个）。
    未找到返回空字符串。"""
    if not field:
        return ''
    field_by_table, field_by_name_with_count, _ = load_cn_metadata()
    t = str(table).strip().upper() if table else ''
    f = str(field).strip().upper()
    if t:
        cn = field_by_table.get((t, f))
        if cn:
            return cn
    # 回退：仅按字段名匹配；field_by_name_with_count: field_upper -> {cn: count}
    cn_count = field_by_name_with_count.get(f)
    if cn_count:
        # 取出现次数最多的中文名
        return max(cn_count.items(), key=lambda kv: kv[1])[0]
    return ''


def get_table_cn(table):
    """获取表中文名。未找到返回空字符串。"""
    if not table:
        return ''
    _, _, table_cn = load_cn_metadata()
    t = str(table).strip().upper()
    return table_cn.get(t, '')


# ── Schema 策略推断 ──
def infer_schema_strategy(sql_path):
    """根据脚本所在目录推断目标 schema 和源 schema 提取策略。

    规则：
    - 目标表 Schema：
        dml_fdw/  -> fdw
        dml_rdh/  -> rdw
        dml_hdw/  -> 从 SQL 直接匹配
    - 源表 Schema：
        dml_fdw/itl/ 或 dml_rdh/itl/ -> 从 SQL 取真实模式名 ('real', None)
        dml_fdw/ 其他子目录 -> 固定 fdw ('fixed', 'fdw')
        dml_rdh/ 其他子目录 -> 固定 rdw ('fixed', 'rdw')
        dml_hdw/ -> 从 SQL 取真实模式名 ('real', None)

    返回: (tgt_schema, src_schema_strategy)
        tgt_schema: 'fdw' / 'rdw' / None（None 表示从 SQL 匹配）
        src_schema_strategy: ('real', None) 或 ('fixed', 'fdw'/'rdw')
    """
    # 归一化路径分隔符
    norm_path = sql_path.replace('\\', '/').lower()

    if 'dml_fdw/' in norm_path:
        tgt_schema = 'fdw'
        # 判断是否在 itl 子目录下
        if '/itl/' in norm_path:
            src_schema_strategy = ('real', None)
        else:
            src_schema_strategy = ('fixed', 'fdw')
    elif 'dml_rdh/' in norm_path:
        tgt_schema = 'rdw'
        if '/itl/' in norm_path:
            src_schema_strategy = ('real', None)
        else:
            src_schema_strategy = ('fixed', 'rdw')
    elif 'dml_hdw/' in norm_path:
        tgt_schema = None  # 从 SQL 匹配
        src_schema_strategy = ('real', None)
    else:
        # 默认：fdw
        tgt_schema = 'fdw'
        src_schema_strategy = ('real', None)

    return tgt_schema, src_schema_strategy


# ── 子查询递归解析 ──
def parse_subquery_info(subquery_text, src_schema_strategy=('real', None)):
    """解析子查询，返回 (field_map, alias_to_table, nested_subqueries)。

    - field_map: {输出字段名(lower): 内部表达式(已去 as 别名)}
    - alias_to_table: {别名: 表名}  真实表别名映射（排除子查询）
    - nested_subqueries: {别名: 子查询文本}  嵌套子查询映射

    src_schema_strategy: ('real', None) 从SQL取真实schema；('fixed', 'fdw') 用固定值
    """
    sub_select, sub_from = split_select_from_rest(subquery_text)
    sub_select_clean = _strip_sql_comments(sub_select)
    parts = depth_split(sub_select_clean)
    field_map = {}
    for part in parts:
        out_name = extract_alias_name(part)
        if not out_name:
            continue
        inner_expr = strip_as_alias(part)
        field_map[out_name.lower()] = inner_expr

    # 解析子查询的 FROM/JOIN
    sub_joins, sub_sq_texts = parse_from_clause(sub_from, src_schema_strategy)
    alias_to_table = {}
    nested_subqueries = {}
    for schema, table, alias, jt, jc in sub_joins:
        if table and table != '(subquery)':
            alias_to_table[alias] = (schema, table)
        elif alias and table == '(subquery)':
            # 嵌套子查询文本直接从 parse_from_clause 返回的 subquery_texts 获取
            if alias in sub_sq_texts:
                nested_subqueries[alias] = sub_sq_texts[alias]
            else:
                # 回退方案：在 sub_from 中查找
                nested_text = _extract_subquery_text_by_alias(sub_from, alias)
                if nested_text:
                    nested_subqueries[alias] = nested_text

    return field_map, alias_to_table, nested_subqueries


def _extract_subquery_text_by_alias(from_text, target_alias):
    """从 FROM 文本中提取指定别名的子查询文本。
    返回子查询内部文本（不含外层括号）。
    """
    # 在 from_text 中查找 (select ...) alias 模式
    # 遍历所有 ( 位置，尝试匹配
    i = 0
    while i < len(from_text):
        if from_text[i] == '(':
            # 检查括号内是否以 select 开头
            inner_start = i + 1
            # 跳过空白和注释
            j = inner_start
            while j < len(from_text) and from_text[j] in ' \t\n\r':
                j += 1
            # 检查是否是 select
            if from_text[j:j+6].lower() == 'select':
                paren_end = find_matching_paren(from_text, i)
                if paren_end != -1:
                    # 检查括号后的别名
                    after = from_text[paren_end + 1:].strip()
                    m = re.match(r'(\w+)', after)
                    if m and m.group(1).lower() == target_alias.lower():
                        return from_text[inner_start:paren_end]
        i += 1
    return ''


def _extract_bare_fields(expr):
    """提取表达式中的裸字段名（不带 alias 前缀的标识符）。
    排除：数字、SQL 关键字、函数名（后跟 '(' ）、字符串、alias.field 中的部分。
    返回 [field_lower, ...]（去重，保持顺序）
    """
    expr_no_strings = re.sub(r"'[^']*'", '', expr)
    # 去除 alias.field 引用（整体替换为空，避免误提取 alias 或 field）
    expr_no_refs = re.sub(r'\b\w+\.\w+\b', '', expr_no_strings)
    # 找函数名（标识符后跟 '(' ）
    func_names = set()
    for m in re.finditer(r'\b(\w+)\s*\(', expr_no_strings):
        func_names.add(m.group(1).lower())
    # SQL 非函数关键字
    sql_keywords = {
        'select', 'from', 'where', 'group', 'by', 'having', 'order', 'union',
        'all', 'distinct', 'as', 'and', 'or', 'not', 'in', 'exists', 'between',
        'like', 'is', 'null', 'case', 'when', 'then', 'else', 'end',
        'over', 'partition', 'asc', 'desc', 'dual', 'level', 'connect',
    }
    # 提取所有以字母或下划线开头的标识符
    tokens = re.findall(r'[a-zA-Z_]\w*', expr_no_refs)
    seen = set()
    result = []
    for tok in tokens:
        tl = tok.lower()
        if tl in sql_keywords:
            continue
        if tl in func_names:
            continue
        if tl not in seen:
            seen.add(tl)
            result.append(tl)
    return result


def _extract_and_remove_scalar_subqueries(expr):
    """提取表达式中的标量子查询 (select ... )，返回 (去除子查询后的表达式, [子查询文本列表])。
    标量子查询被替换为 '()' 占位符，避免内部字段被外层误解析。
    """
    subqueries = []
    result = ''
    i = 0
    while i < len(expr):
        if expr[i] == '(':
            j = i + 1
            while j < len(expr) and expr[j] in ' \t\n\r':
                j += 1
            if expr[j:j + 6].lower() == 'select':
                paren_end = find_matching_paren(expr, i)
                if paren_end != -1:
                    sub_text = expr[i + 1:paren_end]
                    subqueries.append(sub_text)
                    result += '()'
                    i = paren_end + 1
                    continue
        result += expr[i]
        i += 1
    return result, subqueries


def resolve_field_to_sources(expr, alias_to_table, subquery_texts, depth=0, src_schema_strategy=('real', None)):
    """递归解析字段表达式到最终真实表的 (schema, table, field) 列表。

    参数:
    - expr: 字段表达式（如 'dubil_id' 或 't1.dubil_id' 或 'sum(bond_par_value)'）
    - alias_to_table: 当前层的 别名→(schema,真实表名) 映射
    - subquery_texts: {别名: 子查询文本}  当前层的子查询映射
    - depth: 递归深度（防止无限递归，最大10层）
    - src_schema_strategy: ('real', None) 从SQL取真实schema；('fixed', 'fdw') 用固定值

    返回: [(schema, table, field), ...]  最终真实表和字段列表（去重，保持顺序）
    """
    if depth > 10:
        return []

    sources = []
    seen = set()

    def add_source(s, t, f):
        if (s, t, f) not in seen:
            seen.add((s, t, f))
            sources.append((s, t, f))

    # 提取标量子查询并从表达式中去除，避免内部字段被外层误解析
    expr_no_scalar, scalar_subqueries = _extract_and_remove_scalar_subqueries(expr)

    # 处理标量子查询内部的字段引用（递归解析到真实表）
    for sq_text in scalar_subqueries:
        sq_field_map, sq_alias_to_table, sq_nested = parse_subquery_info(sq_text, src_schema_strategy)
        for out_field, inner_expr in sq_field_map.items():
            inner_sources = resolve_field_to_sources(
                inner_expr, sq_alias_to_table, sq_nested, depth + 1, src_schema_strategy)
            for s, t, f in inner_sources:
                add_source(s, t, f)

    # 使用去除标量子查询后的表达式处理 alias.field 引用
    expr_no_strings = re.sub(r"'[^']*'", '', expr_no_scalar)
    refs = re.findall(r'(\w+)\.(\w+)', expr_no_strings)
    valid_refs = [(a.lower(), f.lower()) for a, f in refs if not a.isdigit()]

    for alias, field in valid_refs:
        if alias in alias_to_table:
            schema, table = alias_to_table[alias]
            add_source(schema, table, field)
        elif alias in subquery_texts:
            sq_text = subquery_texts[alias]
            sq_field_map, sq_alias_to_table, sq_nested = parse_subquery_info(sq_text, src_schema_strategy)
            if field in sq_field_map:
                inner_expr = sq_field_map[field]
                inner_sources = resolve_field_to_sources(
                    inner_expr, sq_alias_to_table, sq_nested, depth + 1, src_schema_strategy)
                for s, t, f in inner_sources:
                    add_source(s, t, f)
                # 子查询有 UNION 时，也解析其他分支的同名字段
                sq_branches = split_by_union(sq_text)
                if len(sq_branches) > 1:
                    for sq_branch in sq_branches[1:]:
                        sq_fm2, sq_at2, sq_ns2 = parse_subquery_info(sq_branch, src_schema_strategy)
                        if field in sq_fm2:
                            branch_sources = resolve_field_to_sources(
                                sq_fm2[field], sq_at2, sq_ns2, depth + 1, src_schema_strategy)
                            for s, t, f in branch_sources:
                                add_source(s, t, f)
            elif not sq_field_map and len(sq_alias_to_table) == 1:
                # 子查询是 select * from real_table 模式（field_map 为空），
                # 字段直接来自该唯一真实表
                schema, table = list(sq_alias_to_table.values())[0]
                add_source(schema, table, field)
            else:
                # 子查询有部分字段映射（如 select t.*, t1.tran_amt），
                # 但当前字段不在显式映射中，可能来自 alias.* 展开
                # 检查子查询 select 是否有 alias.* 或裸 *，从对应真实表解析
                sub_select, _ = split_select_from_rest(sq_text)
                sub_select_clean = _strip_sql_comments(sub_select)
                sub_parts = depth_split(sub_select_clean)
                for sub_part in sub_parts:
                    sub_part_stripped = sub_part.strip().lower()
                    m_star = re.match(r'^(\w+)\.\*\s*$', sub_part_stripped)
                    if m_star:
                        star_alias = m_star.group(1)
                        if star_alias in sq_alias_to_table:
                            schema, table = sq_alias_to_table[star_alias]
                            fields = get_table_fields(schema, table)
                            if field in fields:
                                add_source(schema, table, field)
                                break
                    elif sub_part_stripped == '*':
                        if len(sq_alias_to_table) == 1:
                            schema, table = list(sq_alias_to_table.values())[0]
                            fields = get_table_fields(schema, table)
                            if field in fields:
                                add_source(schema, table, field)
                                break

    # 如果有 alias.field 引用且已解析出源，直接返回
    if sources:
        return sources

    # 无 alias.field 引用，或未解析出源：处理裸字段（含函数内的裸字段）
    bare_fields = _extract_bare_fields(expr_no_scalar)
    for bare_field in bare_fields:
        found_in_subquery = False
        for sq_alias, sq_text in subquery_texts.items():
            sq_field_map, sq_alias_to_table, sq_nested = parse_subquery_info(sq_text, src_schema_strategy)
            if bare_field in sq_field_map:
                found_in_subquery = True
                inner_expr = sq_field_map[bare_field]
                inner_sources = resolve_field_to_sources(
                    inner_expr, sq_alias_to_table, sq_nested, depth + 1, src_schema_strategy)
                for s, t, f in inner_sources:
                    add_source(s, t, f)
                # 子查询有 UNION 时，也解析其他分支的同名字段
                sq_branches = split_by_union(sq_text)
                if len(sq_branches) > 1:
                    for sq_branch in sq_branches[1:]:
                        sq_fm2, sq_at2, sq_ns2 = parse_subquery_info(sq_branch, src_schema_strategy)
                        if bare_field in sq_fm2:
                            branch_sources = resolve_field_to_sources(
                                sq_fm2[bare_field], sq_at2, sq_ns2, depth + 1, src_schema_strategy)
                            for s, t, f in branch_sources:
                                add_source(s, t, f)
        # 单表回退：未在子查询中找到，且只有一个真实表别名
        if not found_in_subquery and len(alias_to_table) == 1:
            schema, table = list(alias_to_table.values())[0]
            add_source(schema, table, bare_field)
        elif not found_in_subquery and len(alias_to_table) > 1:
            # 多表场景：检查元数据，找到唯一包含该字段的表
            matching_tables = []
            for a, (s, t) in alias_to_table.items():
                fields = get_table_fields(s, t)
                if bare_field in fields:
                    matching_tables.append((s, t))
            if len(matching_tables) == 1:
                s, t = matching_tables[0]
                add_source(s, t, bare_field)

    return sources



# ── FROM/JOIN 解析 ──
def _find_truncate_pos(text):
    """在去注释文本中找顶层 WHERE/GROUP BY/HAVING/ORDER BY/; 的位置。
    返回截断位置（不含），未找到则返回 len(text)。
    """
    clause_keywords = [r'(?i)\bwhere\b', r'(?i)\bgroup\s+by\b',
                       r'(?i)\bhaving\b', r'(?i)\border\s+by\b']
    min_pos = len(text)
    for pattern in clause_keywords:
        for m in re.finditer(pattern, text):
            d = 0
            for ch in text[:m.start()]:
                if ch == '(': d += 1
                elif ch == ')': d -= 1
            if d == 0:
                if m.start() < min_pos:
                    min_pos = m.start()
    # 顶层分号
    for i, ch in enumerate(text):
        if ch == '(':
            end = find_matching_paren(text, i)
            if end == -1:
                break
            continue
        if ch == ')':
            continue
        if ch == ';':
            d = 0
            for c2 in text[:i]:
                if c2 == '(': d += 1
                elif c2 == ')': d -= 1
            if d == 0 and i < min_pos:
                min_pos = i
                break
    return min_pos


def _truncate_at_clause(text):
    """在顶层 WHERE/GROUP BY/HAVING/ORDER BY/; 处截断文本。"""
    return text[:_find_truncate_pos(text)].strip()


def _strip_comments_with_pos(text):
    """去除 SQL 行注释（--...），保留换行和空行，同时构建位置映射。
    返回 (stripped, pos_map)，pos_map[i] = stripped[i] 在原始 text 中的位置。
    """
    stripped_chars = []
    pos_map = []
    i = 0
    n = len(text)
    while i < n:
        if text[i:i+2] == '--':
            while i < n and text[i] != '\n':
                i += 1
        else:
            stripped_chars.append(text[i])
            pos_map.append(i)
            i += 1
    return ''.join(stripped_chars), pos_map


def _normalize_for_compare(text):
    """归一化 SQL 文本用于比较：去注释、合并空白、小写。"""
    no_comments = re.sub(r'--[^\n]*', '', text)
    return re.sub(r'\s+', ' ', no_comments).strip().lower()


def _find_raw_subquery(raw_text, stripped_block):
    """在原始文本（含注释）中查找子查询的原始文本。
    stripped_block 是去注释后的子查询块（含外层括号，可能带别名）。
    返回原始块的内部文本（不含外层括号，含注释），或空字符串。
    """
    # 只取 stripped_block 的括号部分进行比较（排除别名）
    sb_paren_start = stripped_block.find('(')
    if sb_paren_start >= 0:
        sb_paren_end = find_matching_paren(stripped_block, sb_paren_start)
        if sb_paren_end >= 0:
            compare_block = stripped_block[sb_paren_start:sb_paren_end + 1]
        else:
            compare_block = stripped_block
    else:
        compare_block = stripped_block
    target = _normalize_for_compare(compare_block)
    i = 0
    n = len(raw_text)
    while i < n:
        if raw_text[i] == '(':
            # 检查括号内是否以 select 开头（跳过空白和注释）
            j = i + 1
            while j < n:
                if raw_text[j] in ' \t\n\r':
                    j += 1
                elif raw_text[j:j+2] == '--':
                    while j < n and raw_text[j] != '\n':
                        j += 1
                    if j < n:
                        j += 1
                else:
                    break
            if raw_text[j:j+6].lower() == 'select':
                paren_end = find_matching_paren(raw_text, i)
                if paren_end != -1:
                    raw_block = raw_text[i:paren_end + 1]
                    if _normalize_for_compare(raw_block) == target:
                        return raw_text[i + 1:paren_end]
                    i = paren_end + 1
                    continue
        i += 1
    return ''


def parse_from_clause(from_text, src_schema_strategy=('real', None)):
    """解析 FROM 子句文本，返回 (joins 列表, subquery_texts 映射)。

    joins 每个元素: (schema, table, alias, join_type, join_condition)
    第一个表（主表）join_type='', join_condition=''

    subquery_texts: {别名: 子查询内部文本}  用于递归解析字段映射到真实表

    src_schema_strategy: ('real', None) 从SQL取真实schema；('fixed', 'fdw') 用固定值

    处理：
    - schema.table alias
    - ${xxx_schema}.table alias
    - fdw.table alias（硬编码 schema）
    - (subquery) alias（子查询，table='(subquery)'，同时保存文本）
    """
    subquery_texts = {}
    # 去注释并建立位置映射（保留换行和空行）
    text_stripped, pos_map = _strip_comments_with_pos(from_text)
    # 找截断位置（在去注释文本中）
    trunc_pos = _find_truncate_pos(text_stripped)
    # 映射截断位置到原始文本，得到截断后的原始文本（含注释）
    raw_trunc_pos = pos_map[trunc_pos] if trunc_pos < len(pos_map) else len(from_text)
    from_text_raw_trunc = from_text[:raw_trunc_pos]
    # 截断后的去注释文本（用于结构解析）
    text = text_stripped[:trunc_pos].strip()

    # 找到所有顶层 JOIN 关键字位置
    join_keywords = [r'left\s+outer\s+join', r'right\s+outer\s+join',
                     r'left\s+join', r'right\s+join', r'inner\s+join',
                     r'full\s+outer\s+join', r'full\s+join', r'cross\s+join',
                     r'\bjoin\b']
    join_positions = []
    for m in re.finditer(r'(?i)(' + '|'.join(join_keywords) + r')', text):
        pos = m.start()
        # 计算到 pos 之前的括号深度
        d = 0
        for ch in text[:pos]:
            if ch == '(': d += 1
            elif ch == ')': d -= 1
        if d == 0:
            jt = re.sub(r'\s+', ' ', m.group(1).upper())
            join_positions.append((pos, jt))

    # 去重（同一位置可能匹配多个模式）
    seen_pos = set()
    unique_positions = []
    for pos, jt in join_positions:
        if pos not in seen_pos:
            seen_pos.add(pos)
            unique_positions.append((pos, jt))
    join_positions = unique_positions

    # 分割
    segments = []
    if join_positions:
        main_text = text[:join_positions[0][0]].strip()
        segments.append(('', main_text))
        for i, (pos, jt) in enumerate(join_positions):
            end = join_positions[i + 1][0] if i + 1 < len(join_positions) else len(text)
            seg_text = text[pos:end].strip()
            # 去除开头的 JOIN 关键字
            seg_text = re.sub(r'(?i)^(left\s+outer\s+join|right\s+outer\s+join|left\s+join|right\s+join|inner\s+join|full\s+outer\s+join|full\s+join|cross\s+join|join)\s+', '', seg_text, count=1)
            segments.append((jt, seg_text))
    else:
        segments.append(('', text))

    # 解析每段
    joins = []
    for jt, seg in segments:
        if not seg:
            continue
        # 按顶层逗号分割（处理逗号分隔的多表，如 "tmp01 t, table(...) a"）
        sub_segs = depth_split(seg)
        for sub_seg in sub_segs:
            sub_seg = sub_seg.strip()
            if not sub_seg:
                continue

            # 分割 table_part 和 on_condition
            on_pos = -1
            depth = 0
            for m in re.finditer(r'(?i)\bon\b', sub_seg):
                d = 0
                for ch in sub_seg[:m.start()]:
                    if ch == '(': d += 1
                    elif ch == ')': d -= 1
                if d == 0:
                    on_pos = m.start()
                    break

            if on_pos >= 0:
                table_part = sub_seg[:on_pos].strip()
                on_condition = sub_seg[on_pos + 2:].strip()
            else:
                table_part = sub_seg.strip()
                on_condition = ''

            # 去除 ON 条件末尾的逗号或分号
            on_condition = on_condition.rstrip(',;').strip()

            # 解析 table_part
            if table_part.startswith('('):
                # 子查询：提取 alias（在 ) 之后）和子查询文本
                paren_end = find_matching_paren(table_part, 0)
                if paren_end >= 0:
                    after_paren = table_part[paren_end + 1:].strip()
                    m = re.match(r'(\w+)', after_paren)
                    alias = m.group(1).lower() if m else ''
                    # 排除 SQL 关键字作为别名（如 from (subquery) where ... 中的 where）
                    sql_keywords = {'where', 'group', 'having', 'order', 'union', 'select',
                                    'and', 'or', 'on', 'join', 'left', 'right', 'inner',
                                    'full', 'cross', 'minus', 'intersect', 'fetch', 'limit'}
                    if alias in sql_keywords:
                        alias = ''
                    # 无别名的子查询：分配默认别名
                    if not alias:
                        alias = f'_subquery_{len(subquery_texts)}'
                    joins.append((UNIFIED_SCHEMA, '(subquery)', alias, jt, on_condition))
                    # 优先从原始文本提取含注释的子查询文本
                    raw_inner = _find_raw_subquery(from_text_raw_trunc, table_part)
                    if raw_inner:
                        subquery_texts[alias] = raw_inner
                    else:
                        # 回退：去注释版本
                        subquery_texts[alias] = table_part[1:paren_end]
                continue

            # 检测函数调用（如 table(...)、xmltable(...) 等），跳过不当作真实表
            func_match = re.match(r'(?i)^\w+\s*\(', table_part)
            if func_match:
                continue

            # 提取真实 schema：${xxx_schema}.table -> xxx；xxx.table（已知schema）-> xxx
            # 根据策略决定：'real' 从SQL取真实schema；'fixed' 用固定值
            strategy_type, fixed_schema = src_schema_strategy
            if strategy_type == 'fixed':
                src_schema = fixed_schema if fixed_schema else UNIFIED_SCHEMA
                # 去除所有 schema 前缀
                table_part_clean = re.sub(r'\$\{(\w+)_schema\}\.', '', table_part)
                table_part_clean = re.sub(r'(?i)^(iol|iml|icl|idl|itl|rdw|fdw)\.', '', table_part_clean)
            else:
                src_schema = UNIFIED_SCHEMA  # 默认 fdw
                schema_match = re.match(r'\$\{(\w+)_schema\}\.\s*', table_part, re.IGNORECASE)
                if schema_match:
                    src_schema = schema_match.group(1).lower()
                    table_part_clean = table_part[schema_match.end():]
                else:
                    schema_match = re.match(r'(?i)^(iol|iml|icl|idl|itl|rdw|fdw)\.\s*', table_part)
                    if schema_match:
                        src_schema = schema_match.group(1).lower()
                        table_part_clean = table_part[schema_match.end():]
                    else:
                        table_part_clean = table_part

            tokens = table_part_clean.split()
            if len(tokens) >= 2:
                table = tokens[0].lower()
                alias = tokens[1].lower()
            elif len(tokens) == 1:
                table = tokens[0].lower()
                alias = ''  # 无别名时置空
            else:
                continue

            # 去除表名可能的逗号
            table = table.rstrip(',')

            # 跳过 partition for (...) 被识别为别名的情况
            # 例如: agt_fft_tran_tot_tab partition for ('icmsf1') -> 别名应为空
            if alias == 'partition':
                alias = ''
            # 处理 "table partition for (...)" 形式：去除 partition for 修饰符
            # 在 table_part_clean 中检查是否有 partition for
            if re.search(r'(?i)partition\s+for\s*\(', table_part_clean):
                # 重新提取表名（partition for 之前的部分）
                pf_match = re.search(r'(?i)\bpartition\s+for\s*\(', table_part_clean)
                if pf_match:
                    before_pf = table_part_clean[:pf_match.start()].strip()
                    bf_tokens = before_pf.split()
                    if bf_tokens:
                        table = bf_tokens[0].lower().rstrip(',')
                    alias = ''

            joins.append((src_schema, table, alias, jt, on_condition))

    return joins, subquery_texts


def extract_clauses(sql):
    """从 SQL 文本中提取 where/groupby/having/orderby 子句。
    返回 (where, groupby, having, orderby)
    """
    # 找各关键字位置（顶层）
    keywords_map = {
        'where': r'(?i)\bwhere\b',
        'groupby': r'(?i)\bgroup\s+by\b',
        'having': r'(?i)\bhaving\b',
        'orderby': r'(?i)\border\s+by\b',
    }
    positions = {}
    for key, pattern in keywords_map.items():
        for m in re.finditer(pattern, sql):
            d = 0
            for ch in sql[:m.start()]:
                if ch == '(': d += 1
                elif ch == ')': d -= 1
            if d == 0:
                positions[key] = m.start()
                break

    # 按位置排序
    sorted_keys = sorted(positions.keys(), key=lambda k: positions[k])

    result = {'where': '', 'groupby': '', 'having': '', 'orderby': ''}
    for i, key in enumerate(sorted_keys):
        kw_len = len(key)
        # 实际关键字长度（group by 是两个词）
        m = re.search(keywords_map[key], sql[positions[key]:])
        actual_len = m.end() - m.start() if m else kw_len
        start = positions[key] + actual_len
        end = positions[sorted_keys[i + 1]] if i + 1 < len(sorted_keys) else len(sql)
        clause_text = sql[start:end].strip()
        # 在顶层分号处截断（去除 ; commit; 等后续语句）
        # 逐字符扫描，找到第一个顶层分号
        d = 0
        for ci, ch in enumerate(clause_text):
            if ch == '(':
                d += 1
            elif ch == ')':
                d -= 1
            elif ch == ';' and d == 0:
                clause_text = clause_text[:ci].strip()
                break
        # 去除末尾分号和注释
        clause_text = re.sub(r'\s*;.*$', '', clause_text, flags=re.DOTALL).strip()
        # 去除行内注释
        clause_text = re.sub(r'\s*--.*$', '', clause_text, flags=re.MULTILINE).strip()
        result[key] = clause_text

    return result['where'], result['groupby'], result['having'], result['orderby']


def split_select_from_rest(branch):
    """将 SQL 分支拆分为 (select_expr, from_text)。
    from_text 是 FROM 之后的所有文本（包含 JOIN/WHERE/GROUP BY 等）。
    """
    # 找到顶层 FROM
    depth = 0
    from_pos = -1
    i = 0
    while i < len(branch):
        if branch[i] == '(':
            depth += 1
        elif branch[i] == ')':
            depth -= 1
        elif depth == 0:
            m = re.match(r'(?i)\bfrom\b', branch[i:])
            if m and (i == 0 or not (branch[i - 1].isalnum() or branch[i - 1] == '_')):
                from_pos = i
                break
        i += 1

    if from_pos == -1:
        return branch, ''

    select_expr = branch[:from_pos].strip()
    # 去除注释后再去除开头的 SELECT/DISTINCT
    select_expr = _strip_sql_comments(select_expr).strip()
    select_expr = re.sub(r'(?i)^select\s+', '', select_expr)
    select_expr = re.sub(r'(?i)^distinct\b\s*', '', select_expr)

    from_text = branch[from_pos + 4:].strip()  # 4 = len('from')

    return select_expr, from_text


def _try_split_from_subquery_union(select_part):
    """当 CTAS 的顶层无 UNION 但 FROM 子查询包含 UNION 时，拆分子查询的 UNION 分支。

    条件：FROM 子句是一个 (select ... union select ...) 形式的子查询。
    外层 select 可以是裸字段或 alias.field 引用（无复杂转换逻辑）。

    返回: (分支列表, 外层选择的字段名集合)；若不满足条件则返回 ([select_part], None)。
    """
    # 找外层 from 位置（depth=0）
    select_expr, from_text = split_select_from_rest(select_part)

    # 解析外层 select 的字段名（用于过滤分支内部字段）
    select_clean = _strip_sql_comments(select_expr)
    parts = depth_split(select_clean)
    outer_fields = set()
    for part in parts:
        part_stripped = part.strip()
        # 外层 select 包含 alias.* 或裸 * 时，outer_fields 无法完整获取，不拆分
        # （如 select t1.*, row_number() over(...) rn from (subquery with union) t1）
        # 这种场景应由 extract_branch_full 的子查询别名展开逻辑处理
        if re.match(r'^\w+\.\*\s*$', part_stripped) or part_stripped == '*':
            return [select_part], None
        # 外层 select 有计算表达式（如 sum(...), case when..., row_number() over(...)）时不拆分，
        # 因为聚合/窗口函数需要完整子查询结果，拆分会丢失字段
        expr_no_alias = strip_as_alias(part)
        if not re.match(r'^\w+(\.\w+)?$', expr_no_alias.strip()):
            return [select_part], None
        # 优先取 as 别名
        name = extract_alias_name(part)
        if name:
            outer_fields.add(name.lower())
        else:
            # 如果是 alias.field 形式，提取 field 部分
            refs = extract_field_refs(part)
            if refs and len(refs) == 1:
                outer_fields.add(refs[0][1])

    # 检查 from_text 是否以 ( 开头（子查询）
    from_text_stripped = from_text.lstrip()
    if not from_text_stripped.startswith('('):
        return [select_part], None

    # 提取第一个括号内的子查询文本
    paren_start = from_text.find('(')
    paren_end = find_matching_paren(from_text, paren_start)
    if paren_end == -1:
        return [select_part], None
    sub_text = from_text[paren_start + 1:paren_end]

    # 检查子查询是否以 select 开头（去除注释和空白后）
    sub_text_clean = _strip_sql_comments(sub_text).lstrip()
    if not sub_text_clean.lower().startswith('select'):
        return [select_part], None

    # 拆分子查询的 UNION 分支
    sub_branches = split_by_union(sub_text)
    if len(sub_branches) > 1:
        return sub_branches, outer_fields
    return [select_part], None


def _expand_subquery_output_fields(subquery_text, src_schema_strategy=('real', None)):
    """展开子查询的输出字段列表，处理 computed field + alias.* 的组合。

    用于 CTAS 'select * from (subquery)' 场景：当外层 select * 导致 columns 为空、
    且 joins 中无真实表（只有子查询）时，展开子查询输出列。

    处理：
    - alias.*  -> 用元数据展开为该真实表的所有字段
    - 裸 *     -> 单表回退，展开为该唯一真实表的所有字段
    - computed field (如 row_number() over(...) as rn) -> 保留并递归解析源

    返回 [{'col', 'expr', 'is_constant', 'sources'}, ...]，失败返回 []。
    """
    sub_select, sub_from = split_select_from_rest(subquery_text)
    sub_select_clean = _strip_sql_comments(sub_select)
    parts = depth_split(sub_select_clean)

    # 解析子查询的 FROM/JOIN
    sub_joins, sub_sq_texts = parse_from_clause(sub_from, src_schema_strategy)
    sub_alias_to_table = {}
    for schema, table, alias, jt, jc in sub_joins:
        if table and table != '(subquery)':
            sub_alias_to_table[alias] = (schema, table)

    columns = []
    for part in parts:
        part_stripped = part.strip()
        # alias.* 模式：展开为该真实表的所有字段
        m_star = re.match(r'^(\w+)\.\*\s*$', part_stripped)
        if m_star:
            star_alias = m_star.group(1).lower()
            if star_alias in sub_alias_to_table:
                schema, table = sub_alias_to_table[star_alias]
                fields = get_table_fields(schema, table)
                if fields:
                    for f in fields:
                        expr = f'{star_alias}.{f}'
                        srcs = resolve_field_to_sources(expr, sub_alias_to_table, sub_sq_texts, 0, src_schema_strategy)
                        columns.append({
                            'col': f,
                            'expr': expr,
                            'is_constant': len(srcs) == 0,
                            'sources': srcs,
                        })
            elif star_alias in sub_sq_texts:
                # 嵌套子查询别名：递归展开子查询输出字段
                expanded = _expand_subquery_output_fields(sub_sq_texts[star_alias], src_schema_strategy)
                if expanded:
                    columns.extend(expanded)
            continue
        # 裸 * (select * from real_table)：单表回退
        if part_stripped == '*':
            if len(sub_alias_to_table) == 1:
                schema, table = list(sub_alias_to_table.values())[0]
                fields = get_table_fields(schema, table)
                if fields:
                    for f in fields:
                        columns.append({
                            'col': f,
                            'expr': f,
                            'is_constant': False,
                            'sources': [(schema, table, f)],
                        })
            continue
        # 普通 computed field (如 row_number() over(...) as rn)
        out_name = extract_alias_name(part)
        if not out_name:
            continue
        expr = strip_as_alias(part)
        srcs = resolve_field_to_sources(expr, sub_alias_to_table, sub_sq_texts, 0, src_schema_strategy)
        columns.append({
            'col': out_name,
            'expr': expr,
            'is_constant': len(srcs) == 0,
            'sources': srcs,
        })
    return columns


def extract_branch_full(branch, tgt_schema, tgt_table, src_schema_strategy=('real', None)):
    """提取分支的完整信息：列定义、表关联、where/groupby/having/orderby。

    参数:
    - tgt_schema: 目标 schema（如 'fdw'/'rdw'）；None 表示从 SQL 匹配
    - tgt_table: 目标表名
    - src_schema_strategy: ('real', None) 从SQL取真实schema；('fixed', 'fdw') 用固定值

    返回 group dict:
    {
        'tgt_schema': 'fdw',
        'tgt_table': '...',
        'columns': [{'col', 'expr', 'is_constant', 'sources': [(schema, table, field), ...]}, ...],
        'joins': [(schema, table, alias, join_type, join_condition), ...],
        'where': '...',
        'groupby': '...',
        'having': '...',
        'orderby': '...',
    }
    """
    select_expr, from_text = split_select_from_rest(branch)

    # 解析 FROM/JOIN（含子查询文本提取），传递源 schema 策略
    joins, subquery_texts = parse_from_clause(from_text, src_schema_strategy)
    # 构建 alias → (schema, 真实表名) 映射（排除子查询）
    alias_to_table = {}
    for schema, table, alias, jt, jc in joins:
        if table and table != '(subquery)':
            alias_to_table[alias] = (schema, table)

    # 解析 SELECT 列（递归解析子查询字段到真实表）
    select_clean = _strip_sql_comments(select_expr)
    parts = depth_split(select_clean)
    columns = []
    for part in parts:
        part_stripped = part.strip()
        # alias.* 模式：展开为该真实表的所有字段（如 select t.*, row_number() over(...) rn from real_table t）
        m_star = re.match(r'^(\w+)\.\*\s*$', part_stripped)
        if m_star:
            star_alias = m_star.group(1).lower()
            if star_alias in alias_to_table:
                schema, table = alias_to_table[star_alias]
                fields = get_table_fields(schema, table)
                if fields:
                    for f in fields:
                        expr = f'{star_alias}.{f}'
                        srcs = resolve_field_to_sources(expr, alias_to_table, subquery_texts, 0, src_schema_strategy)
                        columns.append({
                            'col': f,
                            'expr': expr,
                            'is_constant': len(srcs) == 0,
                            'sources': srcs,
                        })
            elif star_alias in subquery_texts:
                # 子查询别名：展开子查询的输出字段
                # （如 select t1.*, row_number() over(...) rn from (subquery) t1）
                expanded = _expand_subquery_output_fields(subquery_texts[star_alias], src_schema_strategy)
                if expanded:
                    columns.extend(expanded)
            continue
        # 裸 * (select * from real_table)：单表回退
        if part_stripped == '*':
            if len(alias_to_table) == 1:
                schema, table = list(alias_to_table.values())[0]
                fields = get_table_fields(schema, table)
                if fields:
                    for f in fields:
                        columns.append({
                            'col': f,
                            'expr': f,
                            'is_constant': False,
                            'sources': [(schema, table, f)],
                        })
            continue
        col = extract_alias_name(part)
        if not col:
            continue
        expr = strip_as_alias(part)
        # 递归解析字段引用到最终真实表
        sources = resolve_field_to_sources(expr, alias_to_table, subquery_texts, 0, src_schema_strategy)
        is_const = len(sources) == 0
        columns.append({
            'col': col,
            'expr': expr,
            'is_constant': is_const,
            'sources': sources,
        })

    # 提取 where/groupby/having/orderby
    where, groupby, having, orderby = extract_clauses(from_text)

    # 目标 schema：None 时回退到 UNIFIED_SCHEMA
    final_tgt_schema = tgt_schema if tgt_schema else UNIFIED_SCHEMA

    return {
        'tgt_schema': final_tgt_schema,
        'tgt_table': tgt_table.lower(),
        'columns': columns,
        'joins': joins,
        'subquery_texts': subquery_texts,
        'where': where,
        'groupby': groupby,
        'having': having,
        'orderby': orderby,
    }


# ── 提取所有组（完整信息）──
def _strip_block_comments(text):
    """去除 SQL 块注释 /* ... */，用空格替换以保持位置。
    注意：不处理单引号字符串内的 /* （罕见场景）。
    """
    result = []
    i = 0
    n = len(text)
    in_string = False
    while i < n:
        if not in_string and i + 1 < n and text[i] == '/' and text[i + 1] == '*':
            end = text.find('*/', i + 2)
            if end == -1:
                result.append(' ' * (n - i))
                break
            result.append(' ' * (end + 2 - i))
            i = end + 2
        elif text[i] == "'":
            in_string = not in_string
            result.append(text[i])
            i += 1
        else:
            result.append(text[i])
            i += 1
    return ''.join(result)


def extract_all_groups_full(sql_path):
    """提取所有组的完整信息。

    处理：
    - CTAS with UNION ALL: 每个分支 = 1组
    - Simple CTAS: 1组
    - INSERT: 1组
    跳过：CTAS where 1=2（无数据流）

    根据脚本所在目录推断目标 schema 和源 schema 策略：
    - dml_fdw/ -> 目标 fdw；dml_fdw/itl/ 源取真实，其他子目录源固定 fdw
    - dml_rdh/ -> 目标 rdw；dml_rdh/itl/ 源取真实，其他子目录源固定 rdw
    - dml_hdw/ -> 目标从 SQL 匹配；源取真实
    """
    with open(sql_path, 'r') as f:
        sql = f.read()

    # 去除块注释 /* ... */，避免注释内的 create table/insert 被误解析
    sql = _strip_block_comments(sql)

    # 推断 schema 策略
    inferred_tgt_schema, src_schema_strategy = infer_schema_strategy(sql_path)

    # 找所有 DML 起点
    # 注意：INSERT 可能带 hint 注释，如 `insert /*+ append */ into ...`
    dml_starts = []
    for m in re.finditer(r'(?i)create\s+table\s+\$\{(\w+)_schema\}\.(\w+)', sql):
        dml_starts.append(('ctas', m.start(), m.group(1).lower(), m.group(2).lower()))
    for m in re.finditer(r'(?i)insert\s+(?:/\*[\s\S]*?\*/\s*)?into\s+\$\{(\w+)_schema\}\.(\w+)', sql):
        dml_starts.append(('insert', m.start(), m.group(1).lower(), m.group(2).lower()))
    # INSERT ALL 语法：insert /*+ append */ all ... into ${xxx_schema}.table ... select ...
    for m in re.finditer(r'(?i)insert\s+(?:/\*[\s\S]*?\*/\s*)?all\b', sql):
        # 避免与普通 INSERT 重复（如果 all 后面紧跟 into 也会被普通 insert 正则匹配到，但普通 insert 要求紧接 into）
        # INSERT ALL 的特征是 insert ... all 后面跟 when/into
        dml_starts.append(('insert_all', m.start(), '', ''))
    # ALTER TABLE ... EXCHANGE [SUB]PARTITION ... WITH TABLE ${xxx_schema}.table
    for m in re.finditer(r'(?i)alter\s+table\s+\$\{(\w+)_schema\}\.(\w+)\s+exchange\s+(?:sub)?partition\s+\S+\s+with\s+table\s+\$\{(\w+)_schema\}\.(\w+)', sql):
        dml_starts.append(('exchange', m.start(), m.group(1).lower(), m.group(2).lower(), m.group(4).lower()))
    dml_starts.sort(key=lambda x: x[1])

    all_groups = []
    for i, item in enumerate(dml_starts):
        stmt_type = item[0]
        start = item[1]
        end = dml_starts[i + 1][1] if i + 1 < len(dml_starts) else len(sql)
        block = sql[start:end]

        if stmt_type == 'exchange':
            # exchange subpartition: 目标表 = alter table 的主表，源表 = with table 的副表
            tgt_schema_raw = item[2]
            tgt_table = item[3]
            src_table = item[4]
            if inferred_tgt_schema is not None:
                tgt_schema = inferred_tgt_schema
            else:
                tgt_schema = tgt_schema_raw if tgt_schema_raw else UNIFIED_SCHEMA
            # 源 schema 与目标 schema 相同（都是 dml_hdw 同层）
            src_schema = tgt_schema
            # 从元数据获取字段列表：优先源表，源表无元数据则用目标表
            fields = get_table_fields(src_schema, src_table)
            fields_from_tgt = False
            if not fields:
                fields = get_table_fields(tgt_schema, tgt_table)
                fields_from_tgt = True
            columns = []
            for f in fields:
                columns.append({
                    'col': f,
                    'expr': f,
                    'is_constant': False,
                    'sources': [(src_schema, src_table, f)],
                })
            all_groups.append({
                'tgt_schema': tgt_schema,
                'tgt_table': tgt_table.lower(),
                'columns': columns,
                'joins': [(src_schema, src_table, '', '', '')],
                'subquery_texts': {},
                'where': '',
                'groupby': '',
                'having': '',
                'orderby': '',
                'is_exchange': True,
                'src_table': src_table,
            })
            continue

        if stmt_type == 'insert_all':
            # INSERT ALL 语法：解析每个 INTO 子句作为独立分组，共用同一 SELECT
            tgt_schema_raw_all = ''  # 从 INTO 子句中提取
            if inferred_tgt_schema is not None:
                tgt_schema = inferred_tgt_schema
            else:
                tgt_schema = None  # 稍后从 INTO 子句提取

            # 找 SELECT 关键字位置（顶层，在 INSERT ALL 之后）
            # SELECT 是 INSERT ALL 语句的最后一部分，前面是 WHEN/THEN/INTO 子句
            select_pos = -1
            depth = 0
            j = 0
            # 跳过 "insert /*+...*/ all" 部分
            m_all = re.match(r'(?i)insert\s+(?:/\*[\s\S]*?\*/\s*)?all\b', block)
            if not m_all:
                continue
            search_start = m_all.end()
            # 在 INSERT ALL 之后查找顶层 SELECT
            while j < len(block):
                if block[j] == '(':
                    depth += 1
                elif block[j] == ')':
                    depth -= 1
                elif depth == 0 and j >= search_start:
                    m_sel = re.match(r'(?i)select\b', block[j:])
                    if m_sel and (j == 0 or not (block[j - 1].isalnum() or block[j - 1] == '_')):
                        select_pos = j
                        break
                j += 1
            if select_pos == -1:
                continue

            # SELECT 部分
            select_part = block[select_pos:]
            select_part = select_part.rstrip()
            if select_part.endswith(';'):
                select_part = select_part[:-1]

            # INSERT ALL 头部（INTO 子句部分）
            into_section = block[m_all.end():select_pos]

            # 提取所有 INTO 子句：into ${xxx_schema}.table (col1, col2, ...) [when ... then]
            # 每个 INTO 子句作为一个目标表分组
            into_pattern = re.compile(
                r'(?i)(?:when\s+[^t]*?then\s+)?into\s+\$\{(\w+)_schema\}\.(\w+)\s*\(([^)]*)\)',
                re.DOTALL
            )
            into_entries = []
            for m_into in into_pattern.finditer(into_section):
                into_schema = m_into.group(1).lower()
                into_table = m_into.group(2).lower()
                cols_text = m_into.group(3)
                cols = []
                for line in cols_text.split('\n'):
                    # 去除行内 -- 注释（如 'order_no -- 订单号' -> 'order_no'）
                    line = re.sub(r'--.*$', '', line).strip()
                    if line:
                        col = line.rstrip(',').strip().lstrip(',').strip()
                        if col:
                            cols.append(col.lower())
                into_entries.append((into_schema, into_table, cols))

            if not into_entries:
                continue

            # 目标 schema：优先用推断值；否则用第一个 INTO 子句的 schema
            if tgt_schema is None:
                tgt_schema = into_entries[0][0] if into_entries[0][0] else UNIFIED_SCHEMA

            # 解析 SELECT 部分（共用）
            branches = split_by_union(select_part)
            # INSERT ALL 通常只有1个 SELECT，但保留 UNION 拆分逻辑
            for branch in branches:
                select_expr, from_text = split_select_from_rest(branch)
                select_clean = _strip_sql_comments(select_expr)
                parts = depth_split(select_clean)

                # 解析 FROM/JOIN
                joins, subquery_texts = parse_from_clause(from_text, src_schema_strategy)
                alias_to_table = {}
                for schema, table, alias, jt, jc in joins:
                    if table and table != '(subquery)':
                        alias_to_table[alias] = (schema, table)

                # 提取 where/groupby/having/orderby
                where, groupby, having, orderby = extract_clauses(from_text)

                # 每个 INTO 子句作为独立分组
                for into_schema, into_table, cols in into_entries:
                    columns = []
                    for idx, col in enumerate(cols):
                        if idx >= len(parts):
                            break
                        part = parts[idx]
                        expr = strip_as_alias(part)
                        sources = resolve_field_to_sources(expr, alias_to_table, subquery_texts, 0, src_schema_strategy)
                        is_const = len(sources) == 0
                        columns.append({
                            'col': col,
                            'expr': expr,
                            'is_constant': is_const,
                            'sources': sources,
                        })
                    all_groups.append({
                        'tgt_schema': tgt_schema,
                        'tgt_table': into_table.lower(),
                        'columns': columns,
                        'joins': joins,
                        'subquery_texts': subquery_texts,
                        'where': where,
                        'groupby': groupby,
                        'having': having,
                        'orderby': orderby,
                    })
            continue

        # 普通 CTAS / INSERT
        tgt_schema_raw = item[2]
        tgt_table = item[3]

        # 目标 schema：优先用推断值；推断值为 None（dml_hdw）时用 SQL 中匹配的 schema
        if inferred_tgt_schema is not None:
            tgt_schema = inferred_tgt_schema
        else:
            tgt_schema = tgt_schema_raw if tgt_schema_raw else UNIFIED_SCHEMA

        if stmt_type == 'ctas':
            # 跳过无数据流的 CTAS：where 1=2 / where 0=1 / where 1=0
            if re.search(r'(?i)where\s+(?:1\s*=\s*2|0\s*=\s*1|1\s*=\s*0)', block):
                continue

            # 找 as select 位置（支持 as (select ...) 语法）
            as_select_match = re.search(
                r'(?i)\bas\b\s+\(?\s*(?:(?:--[^\n]*\n\s*)|(?:nologging\b\s*)|(?:compress\b\s*\w*\s*)|(?:parallel\b\s*\d*\s*))*\bselect\b',
                block
            )
            if not as_select_match:
                continue

            select_start = block.lower().find('select', as_select_match.start())
            select_part = block[select_start:]
            select_part = select_part.rstrip()
            if select_part.endswith(';'):
                select_part = select_part[:-1]
            # 处理 as (select ...) 语法：去除多余的外层右括号
            while select_part.endswith(')'):
                depth = 0
                for ch in select_part:
                    if ch == '(':
                        depth += 1
                    elif ch == ')':
                        depth -= 1
                if depth < 0:
                    select_part = select_part[:-1].rstrip()
                else:
                    break

            # 按 UNION/UNION ALL 拆分
            branches = split_by_union(select_part)
            outer_fields = None
            if len(branches) == 1:
                # 顶层无 UNION，检查 FROM 子查询是否包含 UNION
                branches, outer_fields = _try_split_from_subquery_union(select_part)
            for branch in branches:
                group = extract_branch_full(branch, tgt_schema, tgt_table, src_schema_strategy)
                # 如果从 FROM 子查询 UNION 拆分，只保留外层 select 选择的字段
                if outer_fields is not None:
                    group['columns'] = [c for c in group['columns'] if c['col'] in outer_fields]
                # select * 导致字段为空时，从源表元数据获取字段列表
                if not group['columns']:
                    # 优先：从 joins 中找到第一个真实表（非子查询）
                    found_real = False
                    for schema, table, alias, jt, jc in group['joins']:
                        if table and table != '(subquery)':
                            fields = get_table_fields(schema, table)
                            if fields:
                                # 生成字段直接映射：源表字段 -> 目标表同名字段
                                cols = []
                                for f in fields:
                                    expr = f'{alias}.{f}' if alias else f
                                    cols.append({
                                        'col': f,
                                        'expr': expr,
                                        'is_constant': False,
                                        'sources': [(schema, table, f)],
                                    })
                                group['columns'] = cols
                            found_real = True
                            break
                    # 回退：joins 中无真实表但有子查询时，展开子查询输出字段
                    # （如 select * from (select row_number() over(...) as rn, t.* from real_table t)）
                    if not found_real and not group['columns']:
                        for sq_alias, sq_text in group['subquery_texts'].items():
                            expanded = _expand_subquery_output_fields(sq_text, src_schema_strategy)
                            if expanded:
                                group['columns'] = expanded
                                break
                all_groups.append(group)

        else:  # INSERT
            # 去除 partition for (...)
            part_match = re.search(r'(?i)partition\s+for\s*\(', block)
            if part_match:
                paren_start = part_match.end() - 1
                paren_end = find_matching_paren(block, paren_start)
                if paren_end != -1:
                    block = block[:part_match.start()] + block[paren_end + 1:]

            # 去除行注释后再提取列列表（注释中可能含半角括号导致匹配失败）
            block_no_comments = re.sub(r'--[^\n]*', '', block)
            open_paren = block_no_comments.find('(')
            if open_paren == -1:
                continue
            close_paren = find_matching_paren(block_no_comments, open_paren)
            if close_paren == -1:
                continue
            cols_text = block_no_comments[open_paren + 1:close_paren]
            cols = []
            for line in cols_text.split('\n'):
                line = line.strip()
                if line:
                    col = line.rstrip(',').strip().lstrip(',').strip()
                    if col:
                        cols.append(col.lower())

            # 提取 SELECT 之后的部分（用去注释后的 block）
            after_cols = block_no_comments[close_paren + 1:]
            select_match = re.search(r'(?i)select\s+', after_cols)
            if not select_match:
                continue

            # 从 SELECT 开始到分号
            select_part = after_cols[select_match.start():]
            select_part = select_part.rstrip()
            if select_part.endswith(';'):
                select_part = select_part[:-1]

            # 按 UNION/UNION ALL 拆分 SELECT（每个分支作为一组，共用 INSERT 列列表）
            branches = split_by_union(select_part)

            for branch in branches:
                # 解析 SELECT 表达式
                select_expr, from_text = split_select_from_rest(branch)
                select_clean = _strip_sql_comments(select_expr)
                parts = depth_split(select_clean)

                # 解析 FROM/JOIN（含子查询文本提取），传递源 schema 策略
                joins, subquery_texts = parse_from_clause(from_text, src_schema_strategy)
                alias_to_table = {}
                for schema, table, alias, jt, jc in joins:
                    if table and table != '(subquery)':
                        alias_to_table[alias] = (schema, table)

                # 用 INSERT 列名作为目标字段（递归解析子查询字段到真实表）
                columns = []
                for idx, col in enumerate(cols):
                    if idx >= len(parts):
                        break
                    part = parts[idx]
                    expr = strip_as_alias(part)
                    # 递归解析字段引用到最终真实表
                    sources = resolve_field_to_sources(expr, alias_to_table, subquery_texts, 0, src_schema_strategy)
                    is_const = len(sources) == 0
                    columns.append({
                        'col': col,
                        'expr': expr,
                        'is_constant': is_const,
                        'sources': sources,
                    })

                # 提取 where/groupby/having/orderby
                where, groupby, having, orderby = extract_clauses(from_text)

                all_groups.append({
                    'tgt_schema': tgt_schema,
                    'tgt_table': tgt_table.lower(),
                    'columns': columns,
                    'joins': joins,
                    'subquery_texts': subquery_texts,
                    'where': where,
                    'groupby': groupby,
                    'having': having,
                    'orderby': orderby,
                })

    return all_groups


# ── Step 1: 提取所有组 ──
def build_all_groups():
    print("=" * 70)
    print("Step 1: 解析脚本 " + TARGET_SCRIPT)
    print("=" * 70)

    sql_path = os.path.join(PROJECT_ROOT, TARGET_SCRIPT)
    all_groups = extract_all_groups_full(sql_path)
    print(f"  提取组数: {len(all_groups)}")
    for i, g in enumerate(all_groups):
        n_cols = len(g['columns'])
        n_const = sum(1 for c in g['columns'] if c['is_constant'])
        n_joins = len(g['joins'])
        print(f"    Group {i + 1}: {g['tgt_table']} | 列数:{n_cols}(常量:{n_const}) | 表关联:{n_joins} | where:{'有' if g['where'] else '无'} | groupby:{'有' if g['groupby'] else '无'} | having:{'有' if g['having'] else '无'}")

    return all_groups


# ── Step 2: 读取手工映射 ──
def read_manual_mapping():
    print("\n" + "=" * 70)
    print("Step 2: 读取手工映射")
    print("=" * 70)
    wb = openpyxl.load_workbook(REF_XLSX, data_only=True)
    ws = wb[REF_SHEET]

    groups = []
    current_group = None
    current_section = None

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
        first = str(row[0]) if row[0] else ''
        if first.startswith('字段映射描述'):
            if current_group: groups.append(current_group)
            current_group = {'label': first, 'mappings': [], 'joins': [],
                             'where': '', 'groupby': '', 'having': '', 'orderby': ''}
            current_section = None; continue
        if first == '目标模式名' and (row[1] == '目标表名' or str(row[1] or '').startswith('目标表名')):
            current_section = 'mapping'; continue
        if first == '表关联描述:':
            current_section = 'join'; continue
        if first.startswith('过滤条件'):
            current_section = 'where'
            if current_group: current_group['where'] = str(row[1] or '').strip()
            continue
        if first.startswith('分组条件'):
            current_section = 'groupby'
            if current_group: current_group['groupby'] = str(row[1] or '').strip()
            continue
        if first.startswith('聚合分组'):
            current_section = 'having'
            if current_group: current_group['having'] = str(row[1] or '').strip()
            continue
        if first.startswith('排序'):
            current_section = 'orderby'
            if current_group: current_group['orderby'] = str(row[1] or '').strip()
            continue
        if current_group and current_section == 'mapping' and row[0]:
            src_schema = str(row[3] or '').strip()
            src_table = str(row[4] or '').strip().lower() if row[4] else ''
            src_field = str(row[5] or '').strip().lower() if row[5] else ''
            mapping_rule = str(row[6] or '').strip()

            # 常量归一化
            if '常量' in src_table or '系统函数' in src_table:
                src_table = '常量'
                src_field = '-'
                src_schema = ''

            current_group['mappings'].append({
                'tgt_schema': str(row[0] or '').strip(),
                'tgt_table': str(row[1] or '').strip().lower() if row[1] else '',
                'tgt_field': str(row[2] or '').strip().lower() if row[2] else '',
                'src_schema': src_schema,
                'src_table': src_table,
                'src_field': src_field,
                'mapping_rule': mapping_rule,
            })
        elif current_group and current_section == 'join' and row[1]:
            current_group['joins'].append({
                'src_schema': str(row[1] or '').strip(),
                'src_table': str(row[2] or '').strip().lower() if row[2] else '',
                'src_alias': str(row[3] or '').strip().lower() if row[3] else '',
                'join_type': str(row[5] or '').strip(),
                'join_condition': str(row[6] or '').strip(),
            })
    if current_group: groups.append(current_group)
    wb.close()
    for i, g in enumerate(groups):
        print(f"  第{i + 1}组: {len(g['mappings'])}条映射, {len(g['joins'])}条表关联")
    return groups


# ── Step 3: 生成映射文档 ──
def generate_mapping_doc(all_groups, output_path):
    print("\n" + "=" * 70)
    print("Step 3: 生成程序解析映射文档（模板格式，含常量/表关联/子句）")
    print("=" * 70)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = REF_SHEET

    row_idx = 1
    N_COLS = 9  # 字段映射9列：目标模式/表/字段/字段中文名 + 源模式/表/字段/字段中文名 + 映射规则
    for gi in range(N_GROUPS):
        group = all_groups[gi] if gi < len(all_groups) else None
        tgt_table = GROUP_TGT_TABLES[gi + 1].lower()

        if gi > 0:
            row_idx += 2

        # 组标签
        ws.cell(row=row_idx, column=1, value=f'字段映射描述：{group_label(gi + 1)}')
        apply_section_style(ws, row_idx, N_COLS); row_idx += 1

        # 字段映射表头（C后增"目标字段中文名"，F后增"源字段中文名"）
        headers = ['目标模式名', '目标表名', '目标字段名', '目标字段中文名',
                   '源模式名', '源表名', '源字段名', '源字段中文名', '映射规则']
        for c, h in enumerate(headers, 1): ws.cell(row=row_idx, column=c, value=h)
        apply_header_style(ws, row_idx, N_COLS); row_idx += 1

        # 字段映射数据
        if group:
            alias_to_table = {}
            for schema, table, alias, jt, jc in group['joins']:
                if table and table != '(subquery)':
                    alias_to_table[alias] = table

            seen_pairs = set()
            for col_info in group['columns']:
                tgt_field = col_info['col']
                expr = col_info['expr']
                tgt_field_cn = get_field_cn(tgt_table, tgt_field)

                if col_info['is_constant']:
                    # 常量：一行
                    src_schema = ''
                    src_table = '常量'
                    src_field = '-'
                    key = (tgt_field, src_table, src_field)
                    if key in seen_pairs:
                        continue
                    seen_pairs.add(key)

                    ws.cell(row=row_idx, column=1, value=UNIFIED_SCHEMA)
                    ws.cell(row=row_idx, column=2, value=tgt_table)
                    ws.cell(row=row_idx, column=3, value=tgt_field)
                    ws.cell(row=row_idx, column=4, value=tgt_field_cn)
                    ws.cell(row=row_idx, column=5, value=src_schema)
                    ws.cell(row=row_idx, column=6, value=src_table)
                    ws.cell(row=row_idx, column=7, value=src_field)
                    ws.cell(row=row_idx, column=8, value='')
                    ws.cell(row=row_idx, column=9, value=expr)
                    apply_data_style(ws, row_idx, N_COLS); row_idx += 1
                else:
                    # 非常量：每个 alias.field 引用一行
                    for alias, field in col_info['sources']:
                        src_table = alias_to_table.get(alias, '')
                        if not src_table:
                            # 别名未在 FROM 中找到，跳过
                            continue
                        key = (tgt_field, src_table, field)
                        if key in seen_pairs:
                            continue
                        seen_pairs.add(key)
                        src_field_cn = get_field_cn(src_table, field)

                        ws.cell(row=row_idx, column=1, value=UNIFIED_SCHEMA)
                        ws.cell(row=row_idx, column=2, value=tgt_table)
                        ws.cell(row=row_idx, column=3, value=tgt_field)
                        ws.cell(row=row_idx, column=4, value=tgt_field_cn)
                        ws.cell(row=row_idx, column=5, value=UNIFIED_SCHEMA)
                        ws.cell(row=row_idx, column=6, value=src_table)
                        ws.cell(row=row_idx, column=7, value=field)
                        ws.cell(row=row_idx, column=8, value=src_field_cn)
                        ws.cell(row=row_idx, column=9, value=expr)
                        apply_data_style(ws, row_idx, N_COLS); row_idx += 1

        # 表关联描述（E列增"表中文名"，对应C列源表名）
        ws.cell(row=row_idx, column=1, value='表关联描述:')
        ws.cell(row=row_idx, column=2, value='源模式名')
        ws.cell(row=row_idx, column=3, value='源表名')
        ws.cell(row=row_idx, column=4, value='源表别名')
        ws.cell(row=row_idx, column=5, value='表中文名')
        ws.cell(row=row_idx, column=6, value='关联类型')
        ws.cell(row=row_idx, column=7, value='关联条件 / 过滤条件')
        apply_header_style(ws, row_idx, N_COLS); row_idx += 1

        if group:
            sq_texts = group.get('subquery_texts', {})
            for schema, table, alias, jt, jc in group['joins']:
                if table == '(subquery)':
                    # 子查询：源表名输出完整子查询文本（含注释）
                    sq_text = sq_texts.get(alias, '(子查询)')
                    ws.cell(row=row_idx, column=1, value='')
                    ws.cell(row=row_idx, column=2, value='')
                    ws.cell(row=row_idx, column=3, value=sq_text)
                    # 无别名子查询（内部分配的 _subquery_N）别名留空
                    display_alias = '' if alias.startswith('_subquery_') else alias
                    ws.cell(row=row_idx, column=4, value=display_alias)
                    ws.cell(row=row_idx, column=5, value='')
                    ws.cell(row=row_idx, column=6, value=jt)
                    ws.cell(row=row_idx, column=7, value=jc)
                else:
                    ws.cell(row=row_idx, column=2, value=schema)
                    ws.cell(row=row_idx, column=3, value=table)
                    ws.cell(row=row_idx, column=4, value=alias)
                    ws.cell(row=row_idx, column=5, value=get_table_cn(table))
                    ws.cell(row=row_idx, column=6, value=jt)
                    ws.cell(row=row_idx, column=7, value=jc)
                apply_data_style(ws, row_idx, N_COLS); row_idx += 1

        # where / groupby / having / orderby
        clauses = [
            ('过滤条件（where）', group['where'] if group else ''),
            ('分组条件（group by）', group['groupby'] if group else ''),
            ('聚合分组（having)', group['having'] if group else ''),
            ('排序(order by)', group['orderby'] if group else ''),
        ]
        for label, value in clauses:
            ws.cell(row=row_idx, column=1, value=label)
            ws.cell(row=row_idx, column=2, value=value)
            apply_data_style(ws, row_idx, N_COLS); row_idx += 1

    set_col_widths(ws, [16, 36, 22, 22, 16, 36, 22, 22, 55])
    wb.save(output_path)
    print(f"  已保存: {output_path}")


# ── Step 4: 逐列对比报告 ──
def compare_and_report(manual_groups, prog_groups, output_path):
    print("\n" + "=" * 70)
    print("Step 4: 生成逐列对比报告")
    print("=" * 70)

    n = max(len(manual_groups), len(prog_groups))

    # ── 1. 字段映射对比 ──
    # 按 (tgt_field, src_table, src_field) 作为 key
    total_matched = 0
    total_only_manual = 0
    total_only_prog = 0
    col_diffs = []  # 每组的差异列表

    for gi in range(n):
        m_maps = manual_groups[gi]['mappings'] if gi < len(manual_groups) else []
        p_group = prog_groups[gi] if gi < len(prog_groups) else None

        # 构建程序映射列表
        p_maps = []
        if p_group:
            alias_to_table = {}
            for schema, table, alias, jt, jc in p_group['joins']:
                if table and table != '(subquery)':
                    alias_to_table[alias] = table
            for col_info in p_group['columns']:
                tgt_field = col_info['col']
                expr = col_info['expr']
                if col_info['is_constant']:
                    p_maps.append({
                        'tgt_schema': UNIFIED_SCHEMA,
                        'tgt_table': p_group['tgt_table'],
                        'tgt_field': tgt_field,
                        'src_schema': '',
                        'src_table': '常量',
                        'src_field': '-',
                        'mapping_rule': expr,
                    })
                else:
                    for alias, field in col_info['sources']:
                        src_table = alias_to_table.get(alias, '')
                        if not src_table:
                            continue
                        p_maps.append({
                            'tgt_schema': UNIFIED_SCHEMA,
                            'tgt_table': p_group['tgt_table'],
                            'tgt_field': tgt_field,
                            'src_schema': UNIFIED_SCHEMA,
                            'src_table': src_table,
                            'src_field': field,
                            'mapping_rule': expr,
                        })

        # 按 key 构建 dict
        m_dict = {}
        for m in m_maps:
            k = (normalize(m['tgt_field']), normalize(m['src_table']), normalize(m['src_field']))
            m_dict[k] = m
        p_dict = {}
        for p in p_maps:
            k = (normalize(p['tgt_field']), normalize(p['src_table']), normalize(p['src_field']))
            p_dict[k] = p

        m_keys = set(m_dict.keys())
        p_keys = set(p_dict.keys())
        matched = m_keys & p_keys
        only_m = m_keys - p_keys
        only_p = p_keys - m_keys

        total_matched += len(matched)
        total_only_manual += len(only_m)
        total_only_prog += len(only_p)

        # 逐列差异（仅对 matched 的条目）
        diffs = []
        for k in matched:
            m = m_dict[k]
            p = p_dict[k]
            row_diffs = []
            for col in ['tgt_schema', 'tgt_table', 'tgt_field',
                        'src_schema', 'src_table', 'src_field', 'mapping_rule']:
                mv = m[col]
                pv = p[col]
                if col in ('tgt_table', 'tgt_field', 'src_table', 'src_field', 'mapping_rule'):
                    if normalize(mv) != normalize(pv):
                        row_diffs.append((col, mv, pv))
                else:
                    if normalize(mv) != normalize(pv):
                        row_diffs.append((col, mv, pv))
            if row_diffs:
                diffs.append((k, row_diffs, m, p))

        col_diffs.append({
            'matched': matched, 'only_manual': only_m, 'only_prog': only_p,
            'diffs': diffs, 'm_dict': m_dict, 'p_dict': p_dict,
        })

    # ── 2. 表关联对比 ──
    join_diffs = []
    total_join_matched = 0
    total_join_only_m = 0
    total_join_only_p = 0
    for gi in range(n):
        m_joins = manual_groups[gi]['joins'] if gi < len(manual_groups) else []
        p_joins = prog_groups[gi]['joins'] if gi < len(prog_groups) else []

        m_join_dict = {}
        for j in m_joins:
            k = (normalize(j['src_table']), normalize(j['src_alias']))
            m_join_dict[k] = j
        p_join_dict = {}
        for j in p_joins:
            schema, table, alias, jt, jc = j
            k = (normalize(table), normalize(alias))
            p_join_dict[k] = {'src_schema': schema, 'src_table': table,
                              'src_alias': alias, 'join_type': jt, 'join_condition': jc}

        m_jkeys = set(m_join_dict.keys())
        p_jkeys = set(p_join_dict.keys())
        j_matched = m_jkeys & p_jkeys
        j_only_m = m_jkeys - p_jkeys
        j_only_p = p_jkeys - m_jkeys

        total_join_matched += len(j_matched)
        total_join_only_m += len(j_only_m)
        total_join_only_p += len(j_only_p)

        join_diffs.append({
            'matched': j_matched, 'only_manual': j_only_m, 'only_prog': j_only_p,
            'm_dict': m_join_dict, 'p_dict': p_join_dict,
        })

    # ── 3. 子句对比 ──
    clause_diffs = []
    for gi in range(n):
        m_g = manual_groups[gi] if gi < len(manual_groups) else {}
        p_g = prog_groups[gi] if gi < len(prog_groups) else {}
        diffs = {}
        for key in ['where', 'groupby', 'having', 'orderby']:
            mv = normalize_text(m_g.get(key, ''))
            pv = normalize_text(p_g.get(key, ''))
            diffs[key] = (mv, pv, mv == pv)
        clause_diffs.append(diffs)

    # ── 统计 ──
    total_manual = sum(len(mg['mappings']) for mg in manual_groups)
    match_rate = (total_matched / total_manual * 100) if total_manual else 0
    precision = (total_matched / (total_matched + total_only_prog) * 100) if (total_matched + total_only_prog) else 0

    # ── 构建工作簿 ──
    wb = openpyxl.Workbook()

    # Sheet1: 总体概览
    ws1 = wb.active
    ws1.title = '总体概览'
    overview = [
        ['对比报告', ''],
        ['脚本', TARGET_SCRIPT],
        ['对比策略', '逐列对比（模式名/表名/字段名/映射规则/表关联/where/groupby/having/orderby）'],
        ['', ''],
        ['【字段映射】', ''],
        ['对比项目', '数值'],
        ['手工映射总条数', total_manual],
        ['程序解析总条数', sum(len(cd['p_dict']) for cd in col_diffs)],
        ['精确匹配数', total_matched],
        ['仅手工有', total_only_manual],
        ['仅程序有', total_only_prog],
        ['匹配率', f'{match_rate:.1f}%'],
        ['有效精确率', f'{precision:.1f}%'],
        ['', ''],
        ['【表关联】', ''],
        ['手工表关联总条数', sum(len(mg['joins']) for mg in manual_groups)],
        ['程序表关联总条数', sum(len(pg['joins']) if gi < len(prog_groups) else 0 for gi, pg in enumerate(prog_groups))],
        ['表关联匹配数', total_join_matched],
        ['表关联仅手工有', total_join_only_m],
        ['表关联仅程序有', total_join_only_p],
        ['', ''],
        ['【子句对比】', ''],
    ]
    for gi in range(n):
        for key in ['where', 'groupby', 'having', 'orderby']:
            mv, pv, same = clause_diffs[gi][key]
            status = '一致' if same else '差异'
            overview.append([f'  第{gi+1}组 {key}', status])

    for r, (k, v) in enumerate(overview, 1):
        ws1.cell(row=r, column=1, value=k).font = Font(name='Arial', bold=True, size=10) if k and not k.startswith(' ') else DATA_FONT
        ws1.cell(row=r, column=2, value=v).font = DATA_FONT
    set_col_widths(ws1, [50, 55])

    # Sheet2: 字段映射逐条对比
    ws2 = wb.create_sheet('字段映射逐条对比')
    detail_headers = ['组号', '目标表', '目标字段', '手工源表', '手工源字段', '手工映射规则',
                      '程序源表', '程序源字段', '程序映射规则', '匹配状态']
    for c, h in enumerate(detail_headers, 1): ws2.cell(row=1, column=c, value=h)
    apply_header_style(ws2, 1, len(detail_headers))

    row_idx = 2
    for gi in range(n):
        cd = col_diffs[gi]
        m_dict = cd['m_dict']
        p_dict = cd['p_dict']
        tgt_table = GROUP_TGT_TABLES[gi + 1].lower()

        all_keys = sorted(set(m_dict.keys()) | set(p_dict.keys()))
        for k in all_keys:
            in_m = k in m_dict
            in_p = k in p_dict
            m = m_dict.get(k, {})
            p = p_dict.get(k, {})
            if in_m and in_p:
                status = '匹配'; fill = MATCH_FILL
            elif in_m:
                status = '仅手工有'; fill = MISS_FILL
            else:
                status = '仅程序有'; fill = MISS_FILL

            ws2.cell(row=row_idx, column=1, value=group_label(gi + 1))
            ws2.cell(row=row_idx, column=2, value=tgt_table)
            ws2.cell(row=row_idx, column=3, value=k[0])
            ws2.cell(row=row_idx, column=4, value=m.get('src_table', ''))
            ws2.cell(row=row_idx, column=5, value=m.get('src_field', ''))
            ws2.cell(row=row_idx, column=6, value=m.get('mapping_rule', ''))
            ws2.cell(row=row_idx, column=7, value=p.get('src_table', ''))
            ws2.cell(row=row_idx, column=8, value=p.get('src_field', ''))
            ws2.cell(row=row_idx, column=9, value=p.get('mapping_rule', ''))
            ws2.cell(row=row_idx, column=10, value=status)
            for c in range(1, len(detail_headers) + 1): ws2.cell(row=row_idx, column=c).fill = fill
            apply_data_style(ws2, row_idx, len(detail_headers))
            row_idx += 1
    set_col_widths(ws2, [8, 36, 22, 28, 22, 45, 28, 22, 45, 12])

    # Sheet3: 表关联对比
    ws3 = wb.create_sheet('表关联对比')
    join_headers = ['组号', '源表名', '源表别名', '手工关联类型', '手工关联条件',
                    '程序关联类型', '程序关联条件', '匹配状态']
    for c, h in enumerate(join_headers, 1): ws3.cell(row=1, column=c, value=h)
    apply_header_style(ws3, 1, len(join_headers))
    row_idx = 2
    for gi in range(n):
        jd = join_diffs[gi]
        m_dict = jd['m_dict']
        p_dict = jd['p_dict']
        all_keys = sorted(set(m_dict.keys()) | set(p_dict.keys()))
        for k in all_keys:
            in_m = k in m_dict
            in_p = k in p_dict
            m = m_dict.get(k, {})
            p = p_dict.get(k, {})
            if in_m and in_p:
                status = '匹配'; fill = MATCH_FILL
            elif in_m:
                status = '仅手工有'; fill = MISS_FILL
            else:
                status = '仅程序有'; fill = MISS_FILL
            ws3.cell(row=row_idx, column=1, value=group_label(gi + 1))
            ws3.cell(row=row_idx, column=2, value=k[0])
            ws3.cell(row=row_idx, column=3, value=k[1])
            ws3.cell(row=row_idx, column=4, value=m.get('join_type', ''))
            ws3.cell(row=row_idx, column=5, value=m.get('join_condition', ''))
            ws3.cell(row=row_idx, column=6, value=p.get('join_type', ''))
            ws3.cell(row=row_idx, column=7, value=p.get('join_condition', ''))
            ws3.cell(row=row_idx, column=8, value=status)
            for c in range(1, len(join_headers) + 1): ws3.cell(row=row_idx, column=c).fill = fill
            apply_data_style(ws3, row_idx, len(join_headers))
            row_idx += 1
    set_col_widths(ws3, [8, 36, 14, 16, 50, 16, 50, 12])

    # Sheet4: 子句对比
    ws4 = wb.create_sheet('子句对比')
    clause_headers = ['组号', '子句类型', '手工内容', '程序内容', '匹配状态']
    for c, h in enumerate(clause_headers, 1): ws4.cell(row=1, column=c, value=h)
    apply_header_style(ws4, 1, len(clause_headers))
    row_idx = 2
    for gi in range(n):
        for key in ['where', 'groupby', 'having', 'orderby']:
            mv, pv, same = clause_diffs[gi][key]
            status = '一致' if same else '差异'
            fill = MATCH_FILL if same else MISS_FILL
            ws4.cell(row=row_idx, column=1, value=group_label(gi + 1))
            ws4.cell(row=row_idx, column=2, value=key)
            ws4.cell(row=row_idx, column=3, value=mv)
            ws4.cell(row=row_idx, column=4, value=pv)
            ws4.cell(row=row_idx, column=5, value=status)
            for c in range(1, len(clause_headers) + 1): ws4.cell(row=row_idx, column=c).fill = fill
            apply_data_style(ws4, row_idx, len(clause_headers))
            row_idx += 1
    set_col_widths(ws4, [8, 14, 55, 55, 12])

    wb.save(output_path)
    print(f"  已保存: {output_path}")
    print(f"\n  对比结果:")
    print(f"    【字段映射】")
    print(f"      精确匹配: {total_matched}")
    print(f"      仅手工有: {total_only_manual}")
    print(f"      仅程序有: {total_only_prog}")
    print(f"      匹配率: {match_rate:.1f}%")
    print(f"      有效精确率: {precision:.1f}%")
    print(f"    【表关联】")
    print(f"      匹配: {total_join_matched} / 仅手工有: {total_join_only_m} / 仅程序有: {total_join_only_p}")
    print(f"    【子句】")
    for gi in range(n):
        for key in ['where', 'groupby', 'having', 'orderby']:
            mv, pv, same = clause_diffs[gi][key]
            if not same:
                print(f"      第{gi+1}组 {key}: 差异")


def main():
    # Step 1: 提取所有组
    all_groups = build_all_groups()

    # Step 2: 读取手工映射
    manual_groups = read_manual_mapping()

    # Step 3: 生成映射文档
    mapping_path = os.path.join(OUTPUT_DIR, 'iml_fml_f03_int_income_expns_info_loan_程序映射文档.xlsx')
    generate_mapping_doc(all_groups, mapping_path)

    # Step 4: 逐列对比报告
    report_path = os.path.join(OUTPUT_DIR, 'iml_fml_f03_int_income_expns_info_loan_对比报告.xlsx')
    compare_and_report(manual_groups, all_groups, report_path)

    print("\n" + "=" * 70)
    print("完成！输出文件：")
    print(f"  1. 映射文档: {mapping_path}")
    print(f"  2. 对比报告: {report_path}")
    print("=" * 70)


if __name__ == '__main__':
    main()
