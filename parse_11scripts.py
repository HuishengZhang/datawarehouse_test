#!/usr/bin/env python3
"""
11个脚本全量字段级血缘解析，输出3个Sheet：
  Sheet1: 含中间表的原始血缘
  Sheet2: 目标表为中间表的过滤掉，源表为中间表的递归追溯
  Sheet3: 追溯路径明细

修复：
  1. SQLLineage目标字段含CASE表达式时，用INSERT列列表补充
  2. 同表名不同schema时，按目标/源角色分别提取schema
  3. exchange partition语法：提取分区交换的源→目标映射
  4. 源字段含SUM()等聚合函数前缀时，清理后匹配递归索引
  5. INSERT ALL语法：正则解析多表插入
"""

import os, sys, re, time
from collections import defaultdict
from sqllineage.runner import LineageRunner
import openpyxl

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'outputs')
os.makedirs(OUTPUT_DIR, exist_ok=True)

sys.path.insert(0, PROJECT_ROOT)
from field_lineage_parser_v2 import (
    preprocess_sql, extract_schema_map, _lookup_schema,
    extract_table_aliases, extract_insert_column_list,
    load_valid_tables_fields
)

valid_tables, valid_fields, table_fields_set = load_valid_tables_fields()

TARGET_SCRIPTS = [
    'dml_rdh/idl/idl_rdl_ifrs9_r02_lc_bond_item_info.sql',
    'dml_fdw/itl/itl_ftl_v_pams_jxbb_ybckftpmx_recal.sql',
    'dml_fdw/iml/iml_fml_f03_int_income_expns_info_loan.sql',
    # 'dml_fdw/idl/idl_fdl_rpt_cap_tran_invest_gold_asses_dtl.sql',  # 无需分析
    'dml_fdw/idl/idl_fdl_rpt_dep_basic_info.sql',
    'dml_hdw/itl/itl_ctms_tbs_v_security_guarantee.sql',
    'dml_hdw/iol/iol_ncbs_tb_voucher_info.sql',
    'dml_hdw/icl/icl_cmm_retl_loan_repay_dtl.sql',
    'dml_hdw/idl/idl_cmm_retl_loan_acct_info.sql',
    'dml_rdh/itl/itl_rtl_agt_cap_asset_bal.sql',
    'dml_rdh/iml/iml_rml_r02_corp_lon_bond_item.sql',
    'dml_rdh/icl/icl_rcl_corp_loan_promis.sql',
]

SQL_KW = {'SELECT', 'FROM', 'WHERE', 'AND', 'OR', 'AS', 'ON', 'INTO', 'INSERT',
          'SET', 'NOT', 'NULL', 'IS', 'IN', 'BY', 'ORDER', 'GROUP', 'HAVING',
          'DISTINCT', 'ALL', 'EXISTS', 'BETWEEN', 'LIKE', 'CASE', 'WHEN', 'THEN',
          'ELSE', 'END', 'JOIN', 'LEFT', 'RIGHT', 'INNER', 'OUTER', 'FULL',
          'CROSS', 'USING', 'UNION', 'INTERSECT', 'EXCEPT', 'MINUS', 'OVER',
          'PARTITION', 'ROWS', 'RANGE', 'PRECEDING', 'FOLLOWING', 'CURRENT', 'ROW'}

SQL_KW_FOR_FROM = SQL_KW | {'DUAL', 'WITH', 'UPDATE', 'DELETE', 'CREATE', 'DROP', 'ALTER', 'LIMIT', 'VALUES'}


def _extract_nvl_sources(expr):
    """从NVL/COALESCE表达式中提取所有 alias.field 源字段"""
    sources = []
    # NVL(a, b) → 提取a和b中的alias.field
    for m in re.finditer(r'(?i)nvl\s*\(\s*([^,]+),\s*([^)]+)\)', expr):
        for group in [m.group(1), m.group(2)]:
            af_match = re.search(r'(\w+)\.(\w+)', group)
            if af_match:
                sources.append((af_match.group(1), af_match.group(2)))
    # COALESCE(a, b, c) → 提取所有参数中的alias.field
    for m in re.finditer(r'(?i)coalesce\s*\(([^)]+)\)', expr):
        parts = []
        d = 0
        cur = ''
        for ch in m.group(1):
            if ch == '(': d += 1; cur += ch
            elif ch == ')': d -= 1; cur += ch
            elif ch == ',' and d == 0: parts.append(cur.strip()); cur = ''
            else: cur += ch
        if cur.strip(): parts.append(cur.strip())
        for part in parts:
            af_match = re.search(r'(\w+)\.(\w+)', part)
            if af_match:
                sources.append((af_match.group(1), af_match.group(2)))
    return sources


def _is_self_ref_expression(expr, tgt_table, src_tables):
    """
    判断表达式是否为自引用累计值加工场景（FULL JOIN + NVL/CASE + 昨日数据join今日数据）
    返回: (is_self_ref, non_self_refs)
    """
    field_refs = re.findall(r'(\w+)\.(\w+)', expr)
    if not field_refs:
        return False, []

    self_ref_aliases = set()
    non_self_refs = []

    for alias, field in field_refs:
        alias_upper = alias.upper()
        src_table = None
        if alias_upper in src_tables:
            src_table = src_tables[alias_upper]
            if isinstance(src_table, list) and src_table:
                src_table = src_table[0][1]
            elif isinstance(src_table, tuple):
                src_table = src_table[1]

        if src_table and src_table.upper() == tgt_table.upper():
            self_ref_aliases.add(alias_upper)
        else:
            non_self_refs.append((alias, field))

    if self_ref_aliases and non_self_refs:
        return True, non_self_refs

    return False, []


def _extract_all_field_refs(expr):
    """从任意SQL表达式中提取所有 alias.field 引用（支持DECODE/CASE/算术表达式等）"""
    sources = []
    seen = set()
    # 1. 提取所有 alias.field 模式
    for m in re.finditer(r'(\w+)\.(\w+)', expr):
        alias = m.group(1)
        field = m.group(2)
        key = (alias.upper(), field.upper())
        if key not in seen:
            seen.add(key)
            sources.append((alias, field))
    return sources


def _split_top_level_commas(text):
    """按顶层逗号分割字符串，忽略括号内和字符串内的逗号"""
    parts = []
    depth = 0
    in_str = False
    i = 0
    start = 0
    while i < len(text):
        ch = text[i]
        if ch == "'":
            # 处理Oracle风格的转义单引号 ''
            if in_str and i + 1 < len(text) and text[i + 1] == "'":
                i += 2
                continue
            in_str = not in_str
        elif not in_str:
            if ch in '([{':
                depth += 1
            elif ch in ')]}':
                depth -= 1
            elif ch == ',' and depth == 0:
                parts.append(text[start:i])
                start = i + 1
        i += 1
    if start < len(text):
        parts.append(text[start:])
    return [p.strip() for p in parts if p.strip()]


def _translate_sql_expr(expr):
    """基于规则将SQL表达式翻译为中文业务描述（简化版）"""
    expr = expr.strip()
    if not expr:
        return ''

    # 空字符串
    if expr == "''":
        return '空字符串'

    # 字符串常量
    m = re.match(r"^'([^']*)'$", expr)
    if m:
        return f"固定值 '{m.group(1)}'"

    # 数字常量
    if re.match(r'^-?\d+(\.\d+)?$', expr):
        return f'固定值 {expr}'

    # NULL
    if re.match(r'(?i)^null$', expr):
        return '空值'

    # 简单 alias.field
    m = re.match(r'^(\w+)\.(\w+)$', expr)
    if m:
        return f'{m.group(1)} 表的 {m.group(2)} 字段'

    # NVL / COALESCE
    m = re.match(r'(?i)^nvl\s*\((.+)\)$', expr)
    if m:
        parts = _split_top_level_commas(m.group(1))
        if len(parts) == 2:
            t1 = _translate_sql_expr(parts[0]) or parts[0]
            t2 = _translate_sql_expr(parts[1]) or parts[1]
            return f'若 {t1} 为空则取 {t2}'

    m = re.match(r'(?i)^coalesce\s*\((.+)\)$', expr)
    if m:
        parts = _split_top_level_commas(m.group(1))
        ts = [_translate_sql_expr(p) or p for p in parts]
        return '依次取非空值：' + '、'.join(ts)

    # DECODE
    m = re.match(r'(?i)^decode\s*\((.+)\)$', expr)
    if m:
        parts = _split_top_level_commas(m.group(1))
        if len(parts) >= 3:
            base = _translate_sql_expr(parts[0]) or parts[0]
            pairs = []
            for i in range(1, len(parts) - 1, 2):
                if i + 1 < len(parts):
                    k = _translate_sql_expr(parts[i]) or parts[i]
                    v = _translate_sql_expr(parts[i + 1]) or parts[i + 1]
                    pairs.append(f'{k}→{v}')
            default = ''
            if len(parts) % 2 == 0:
                default = _translate_sql_expr(parts[-1]) or parts[-1]
            result = f'根据 {base} 解码：' + '，'.join(pairs)
            if default:
                result += f'，其他→{default}'
            return result

    # CASE WHEN
    if re.match(r'(?i)^case\s+when', expr):
        # 提取 WHEN cond THEN val 片段
        when_then = re.findall(r'(?i)when\s+(.+?)\s+then\s+(.+?)(?=\s+when\s+|\s+else\s+|\s+end\s*$)', expr)
        else_match = re.search(r'(?i)\s+else\s+(.+?)\s+end\s*$', expr)
        pieces = []
        for cond, val in when_then:
            tc = _translate_sql_expr(cond) or cond
            tv = _translate_sql_expr(val) or val
            pieces.append(f'当 {tc} 时取 {tv}')
        if else_match:
            tv = _translate_sql_expr(else_match.group(1)) or else_match.group(1)
            pieces.append(f'否则取 {tv}')
        return '，'.join(pieces)

    # TO_DATE / TO_TIMESTAMP
    m = re.match(r"(?i)^to_date\s*\(\s*'([^']+)'\s*,\s*'([^']+)'\s*\)$", expr)
    if m:
        val = m.group(1)
        if '${batch_date}' in val:
            return '取批次日期'
        if '00010101' in val:
            return '取最小日期 00010101'
        if '29991231' in val:
            return '取最大日期 29991231'
        return f'转日期 {val}'

    if re.match(r'(?i)^to_timestamp\s*\(', expr):
        return '取批次时间戳'

    if re.match(r'(?i)^to_char\s*\(', expr):
        return '格式化日期/数字'

    # 单参数常用函数
    single_arg_funcs = {
        'TRIM': '去空格', 'UPPER': '转大写', 'LOWER': '转小写',
        'LENGTH': '取长度', 'ABS': '取绝对值'
    }
    for func, desc in single_arg_funcs.items():
        m = re.match(rf'(?i)^{func}\s*\((.+)\)$', expr)
        if m:
            inner = _translate_sql_expr(m.group(1)) or m.group(1)
            return f'对 {inner} {desc}'

    # 拼接表达式
    if '||' in expr:
        parts = expr.split('||')
        ts = [_translate_sql_expr(p.strip()) or p.strip() for p in parts]
        return '拼接：' + '、'.join(ts)

    # 通用：提取所有 alias.field
    refs = re.findall(r'(\w+)\.(\w+)', expr)
    if refs:
        desc = '、'.join([f'{a} 表的 {f}' for a, f in refs])
        return f'基于 {desc} 计算'

    return expr


def _extract_field_calibers(raw_sql):
    """
    从原始SQL中提取每个目标字段的技术口径和业务口径。

    业务口径：INSERT列列表中字段后的 -- 中文注释
    技术口径：SELECT表达式中对应位置的SQL表达式（去掉注释和AS别名，压缩空白）

    返回：{(tgt_table_upper, tgt_field_upper): {'tech_caliber': str, 'biz_caliber': str}}
    """
    caliber_map = {}
    # 匹配 insert [hint] into schema.table (cols) select ... from
    pattern = re.compile(
        r'(?i)insert\s+(?:/\*.*?\*/\s*)?into\s+'
        r'(?:\$\{(\w+?)_schema\}\.)?(\w+)\s*\((.*?)\)\s*select',
        re.DOTALL
    )

    for m in pattern.finditer(raw_sql):
        tgt_schema = m.group(1).lower() if m.group(1) else ''
        tgt_table = m.group(2).upper()
        col_list_text = m.group(3)

        # 找到SELECT后面的内容：从 select 到顶层 from/where/group/order（取最小的 FROM）
        select_start = m.end()
        rest = raw_sql[select_start:]
        # 找到顶层 FROM（深度=0，不在字符串内）
        from_pos = None
        depth = 0
        in_str = False
        i = 0
        while i < len(rest):
            ch = rest[i]
            if ch == "'":
                if in_str and i + 1 < len(rest) and rest[i + 1] == "'":
                    i += 2
                    continue
                in_str = not in_str
            elif not in_str:
                if ch in '([{':
                    depth += 1
                elif ch in ')]}':
                    depth -= 1
                elif depth == 0:
                    # 匹配 FROM、WHERE、GROUP、ORDER、UNION、INTERSECT、MINUS 等结束位置
                    if re.match(r'\bfrom\b', rest[i:], re.IGNORECASE):
                        from_pos = i
                        break
            i += 1

        if from_pos is None:
            continue
        select_text = rest[:from_pos]

        # 解析 INSERT 列列表
        insert_cols = []
        for item in _split_top_level_commas(col_list_text):
            # 去掉前导逗号
            item = item.lstrip(',').strip()
            if not item:
                continue
            # 提取字段名（第一个标识符）
            col_match = re.match(r'(\w+)', item)
            col_name = col_match.group(1).upper() if col_match else ''
            # 提取 -- 注释
            comment = ''
            cmt_match = re.search(r'--\s*(.*)$', item, re.MULTILINE)
            if cmt_match:
                comment = cmt_match.group(1).strip()
            insert_cols.append({'name': col_name, 'comment': comment})

        # 解析 SELECT 表达式列表
        select_exprs = []
        for item in _split_top_level_commas(select_text):
            item = item.lstrip(',').strip()
            if not item:
                continue
            # 提取注释
            comment = ''
            cmt_match = re.search(r'--\s*(.*)$', item, re.MULTILINE)
            if cmt_match:
                comment = cmt_match.group(1).strip()
                item = item[:cmt_match.start()]
            item = item.strip()
            # 保留 AS alias 别名，与参考配置表格式对齐
            # 压缩空白
            item = re.sub(r'\s+', ' ', item).strip()
            select_exprs.append({'expr': item, 'comment': comment})

        # 按位置一一对应
        for idx, col in enumerate(insert_cols):
            if idx >= len(select_exprs):
                break
            expr_info = select_exprs[idx]
            key = (tgt_table, col['name'])
            # 业务口径优先取 INSERT 列注释，其次取 SELECT 表达式注释
            biz_comment = col['comment'] or expr_info['comment']
            # 同一目标表+字段可能被多个 INSERT 写入，合并不同技术口径
            if key in caliber_map:
                existing = caliber_map[key]
                techs = []
                if existing.get('tech_caliber'):
                    techs.extend([t.strip() for t in existing['tech_caliber'].split(';') if t.strip()])
                if expr_info['expr'] and expr_info['expr'] not in techs:
                    techs.append(expr_info['expr'])
                tech = '; '.join(techs)
                biz_comment = existing.get('biz_caliber_comment') or biz_comment
            else:
                tech = expr_info['expr']

            # 业务口径 = 注释 + 技术口径翻译
            trans_parts = []
            for t in tech.split(';'):
                trans = _translate_sql_expr(t.strip())
                if trans and trans != t.strip():
                    trans_parts.append(trans)
            biz = biz_comment
            if trans_parts:
                biz = f"{biz} | {'；'.join(trans_parts)}" if biz else '；'.join(trans_parts)

            caliber_map[key] = {
                'tgt_schema': tgt_schema,
                'tech_caliber': tech,
                'biz_caliber': biz,
                'biz_caliber_comment': biz_comment,
            }

    return caliber_map


def _find_top_level_keyword(text, keyword, start=0):
    """在 text 中查找顶层关键字位置（不在括号/字符串内），返回 keyword 实际起始位置"""
    pattern = re.compile(rf'(?i)^\s*{keyword}\b')
    depth = 0
    in_str = False
    i = start
    while i < len(text):
        ch = text[i]
        if ch == "'":
            if in_str and i + 1 < len(text) and text[i + 1] == "'":
                i += 2
                continue
            in_str = not in_str
        elif not in_str:
            if ch in '([{':
                depth += 1
            elif ch in ')]}':
                depth -= 1
            elif depth == 0:
                m = pattern.match(text[i:])
                if m:
                    # 跳过前导空白，返回 keyword 实际起始位置
                    leading_ws_len = len(m.group(0)) - len(m.group(0).lstrip())
                    return i + leading_ws_len
        i += 1
    return None


def _find_stmt_end(text, start):
    """找到 SQL 语句结束位置（顶层分号）"""
    depth = 0
    in_str = False
    i = start
    while i < len(text):
        ch = text[i]
        if ch == "'":
            if in_str and i + 1 < len(text) and text[i + 1] == "'":
                i += 2
                continue
            in_str = not in_str
        elif not in_str:
            if ch in '([{':
                depth += 1
            elif ch in ')]}':
                depth -= 1
            elif ch == ';' and depth == 0:
                return i
        i += 1
    return len(text)


def _parse_joins(from_clause):
    """解析 FROM 子句中的主表和 JOIN 条件"""
    joins = []
    from_keyword_end = re.match(r'(?i)\s*from\b', from_clause)
    if not from_keyword_end:
        return joins
    rest = from_clause[from_keyword_end.end():].strip()

    join_pattern = re.compile(r'(?i)\s*(left|right|full|inner|cross)?\s*join\b')

    first_join_match = join_pattern.search(rest)
    if first_join_match:
        main_table_part = rest[:first_join_match.start()].strip()
    else:
        main_table_part = rest.strip()

    if main_table_part:
        main_table_part = re.sub(r'^[,(\s]+', '', main_table_part).strip()
        joins.append({'type': 'FROM', 'table_alias': main_table_part, 'on': ''})

    for m in join_pattern.finditer(rest):
        join_type = m.group(1).upper() if m.group(1) else 'INNER'
        join_start = m.end()
        on_pos = _find_top_level_keyword(rest, 'on', join_start)
        if on_pos is None:
            continue
        table_part = rest[join_start:on_pos].strip()
        next_join = join_pattern.search(rest, on_pos + 2)
        if next_join:
            on_clause = rest[on_pos + 2:next_join.start()].strip()
        else:
            on_clause = rest[on_pos + 2:].strip()
        joins.append({'type': join_type, 'table_alias': table_part, 'on': re.sub(r'\s+', ' ', on_clause)})

    return joins


def _extract_subqueries(text, max_len=500):
    """提取文本中的所有子查询 (SELECT ... FROM ...)"""
    subqueries = []
    i = 0
    while i < len(text):
        m = re.search(r'(?i)\(\s*select\b', text[i:])
        if not m:
            break
        start = i + m.start()
        depth = 1
        j = start + 1
        in_str = False
        while j < len(text) and depth > 0:
            ch = text[j]
            if ch == "'":
                if in_str and j + 1 < len(text) and text[j + 1] == "'":
                    j += 2
                    continue
                in_str = not in_str
            elif not in_str:
                if ch in '([{':
                    depth += 1
                elif ch in ')]}':
                    depth -= 1
            j += 1
        subq = text[start:j].strip()
        subq = re.sub(r'\s+', ' ', subq)
        if len(subq) > max_len:
            subq = subq[:max_len] + '...'
        if subq not in subqueries:
            subqueries.append(subq)
        i = j
    return subqueries


def _extract_query_context(raw_sql):
    """
    从原始SQL中提取每个目标表的查询上下文（关联条件、过滤条件、子查询）。

    返回：{tgt_table_upper: {'joins': [...], 'where': str, 'subqueries': [...]}}
    """
    context_map = {}

    # INSERT 语句：按语句范围提取
    insert_pattern = re.compile(
        r'(?i)insert\s+(?:/\*.*?\*/\s*)?into\s+'
        r'(?:\$\{(\w+?)_schema\}\.)?(\w+)',
        re.DOTALL
    )
    for m in insert_pattern.finditer(raw_sql):
        tgt_schema = m.group(1).lower() if m.group(1) else ''
        tgt_table = m.group(2).upper()

        # 限制在当前语句内查找 SELECT
        stmt_end = _find_stmt_end(raw_sql, m.start())
        stmt_text = raw_sql[m.start():stmt_end]
        select_match = re.search(r'(?i)\bselect\b', stmt_text)
        if not select_match:
            continue
        select_start = m.start() + select_match.start()
        select_text = raw_sql[select_start:stmt_end]

        _update_context_map(context_map, tgt_table, tgt_schema, select_text)

    # CTAS 语句：先定位 create table，再限制语句范围，排除 select * 的空表结构
    ctas_table_pattern = re.compile(
        r'(?i)create\s+table\s+\$\{(\w+?)_schema\}\.(\w+)',
        re.DOTALL
    )
    for m in ctas_table_pattern.finditer(raw_sql):
        tgt_schema = m.group(1).lower()
        tgt_table = m.group(2).upper()

        stmt_end = _find_stmt_end(raw_sql, m.start())
        stmt_text = raw_sql[m.start():stmt_end]
        # 检查该语句内是否有非 * 的 AS SELECT
        if not re.search(r'(?i)as\s+select\s+(?!\*)', stmt_text):
            continue
        select_match = re.search(r'(?i)\bselect\b', stmt_text)
        if not select_match:
            continue
        select_start = m.start() + select_match.start()
        select_text = raw_sql[select_start:stmt_end]

        _update_context_map(context_map, tgt_table, tgt_schema, select_text)

    return context_map


def _update_context_map(context_map, tgt_table, tgt_schema, select_text):
    """根据 SELECT 文本更新上下文映射"""
    from_pos = _find_top_level_keyword(select_text, 'from')
    if from_pos is None:
        return
    end_pos = _find_top_level_keyword(select_text, r'where|group\s+by|order\s+by|union|intersect|minus|having')
    if end_pos is None:
        end_pos = len(select_text)
    from_clause = select_text[from_pos:end_pos]

    where_pos = _find_top_level_keyword(select_text, 'where')
    where_clause = ''
    if where_pos is not None:
        where_end = _find_top_level_keyword(
            select_text,
            r'group\s+by|order\s+by|union|intersect|minus|having',
            start=where_pos + 5
        )
        if where_end is None:
            where_end = len(select_text)
        where_clause = re.sub(r'\s+', ' ', select_text[where_pos + 5:where_end].strip())

    joins = _parse_joins(from_clause)
    subqueries = _extract_subqueries(select_text)

    existing = context_map.get(tgt_table, {})
    all_joins = existing.get('joins', []) + joins
    seen = set()
    unique_joins = []
    for j in all_joins:
        key = (j['type'], j['table_alias'], j['on'])
        if key not in seen:
            seen.add(key)
            unique_joins.append(j)
    all_subqs = existing.get('subqueries', []) + subqueries
    unique_subqs = []
    for s in all_subqs:
        if s not in unique_subqs:
            unique_subqs.append(s)

    context_map[tgt_table] = {
        'tgt_schema': tgt_schema,
        'joins': unique_joins,
        'where': where_clause or existing.get('where', ''),
        'subqueries': unique_subqs,
    }


def _is_invalid_source_field(field):
    """判断清理后的源字段名是否为无效值（纯数字、单字符常量等），应过滤掉
    例如 count(1) as num → clean_field_name后得到 '1'，不是有效字段名
    """
    if not field:
        return True
    # 纯数字（如 count(1) → '1', count(0) → '0'）
    if re.match(r'^\d+(\.\d+)?$', field):
        return True
    # 单字符常量
    if len(field) <= 1 and field != '*':
        return True
    return False


def _is_constant_expr(expr):
    """判断表达式是否为常量（NULL、字符串、数字、SYSDATE、TO_DATE等）"""
    expr_clean = expr.strip()
    if not expr_clean:
        return True
    # NULL
    if re.match(r'(?i)^null\s*$', expr_clean):
        return True
    # 字符串常量
    if re.match(r"^'[^']*'$", expr_clean):
        return True
    # 数字常量
    if re.match(r'^\d+(\.\d+)?$', expr_clean):
        return True
    # SYSDATE
    if re.match(r'(?i)^sysdate\s*$', expr_clean):
        return True
    # TO_DATE/TO_TIMESTAMP 等函数调用（整体作为常量）
    if re.match(r'(?i)^(TO_DATE|TO_TIMESTAMP|TO_CHAR|TO_NUMBER)\s*\(', expr_clean):
        return True
    # ADD_MONTHS/TRUNC 等日期函数（如果参数都是常量或日期关键字）
    if re.match(r'(?i)^(ADD_MONTHS|TRUNC|ROUND)\s*\(', expr_clean):
        return True
    return False


def _is_case_when_constant_result(expr):
    """检测CASE WHEN表达式是否所有THEN/ELSE结果都是常量（条件字段只是控制逻辑走向，不是值来源）
    例如: case when n.voucher_id is null then 'D' else 'I' end -> True
    例如: case when n.voucher_id is null then n.field1 else o.field2 end -> False
    """
    if not re.search(r'(?i)\bCASE\b', expr):
        return False
    # 提取所有THEN和ELSE后的值
    # 匹配 THEN <value> 和 ELSE <value>，直到遇到WHEN/END
    then_else_values = []
    # 简单正则：匹配 THEN ... (WHEN/ELSE/END) 和 ELSE ... (END)
    for m in re.finditer(r'(?i)\bTHEN\b\s+(.*?)(?=\b(?:WHEN|ELSE|END)\b)', expr, re.DOTALL):
        then_else_values.append(m.group(1).strip())
    for m in re.finditer(r'(?i)\bELSE\b\s+(.*?)(?=\bEND\b)', expr, re.DOTALL):
        then_else_values.append(m.group(1).strip())
    if not then_else_values:
        return False
    # 检查所有THEN/ELSE值是否都是常量
    for val in then_else_values:
        if not _is_constant_expr(val):
            return False
    return True


def _extract_case_sources(expr):
    """从CASE WHEN表达式中提取所有 alias.field 源字段"""
    sources = []
    seen = set()
    # CASE WHEN condition THEN result ELSE result END
    # 提取WHEN子句和THEN/ELSE子句中的字段引用
    # 先去掉 CASE 和 END 外壳
    inner = re.sub(r'(?i)^\s*CASE\s+', '', expr)
    inner = re.sub(r'(?i)\s+END\s*$', '', inner)
    # 提取所有 alias.field
    for m in re.finditer(r'(\w+)\.(\w+)', inner):
        alias = m.group(1)
        field = m.group(2)
        key = (alias.upper(), field.upper())
        if key not in seen:
            seen.add(key)
            sources.append((alias, field))
    return sources


def clean_field_name(field):
    """清理字段名中的聚合函数前缀（递归清理嵌套函数）"""
    clean = field.strip()
    # 处理 || 拼接表达式：提取非常量部分（如 '101070'||RECEIPT_NO → RECEIPT_NO）
    if '||' in clean:
        parts = clean.split('||')
        non_const = [p.strip().strip("'\"") for p in parts if p.strip() and not p.strip().startswith("'") and not p.strip().startswith('"')]
        if non_const:
            clean = non_const[0]
    prev = ''
    max_iter = 10
    while clean != prev and max_iter > 0:
        prev = clean
        max_iter -= 1
        # 剥离函数前缀和对应的括号（取第一个参数作为真实字段）
        m = re.match(r'^(SUM|MAX|MIN|AVG|COUNT|NVL|COALESCE|TRIM|TO_CHAR|TO_DATE|TO_NUMBER|TO_TIMESTAMP|ROUND|CAST|GREATEST|LEAST|REPLACE|SUBSTR|SUBSTRING|UPPER|LOWER|INITCAP|LPAD|RPAD|ABS|LENGTH|INSTR|CONCAT|TRANSLATE|DECODE|REGEXP_REPLACE|REGEXP_SUBSTR)\s*\(', clean, re.IGNORECASE)
        if m:
            # 找到匹配的右括号
            depth = 0
            start = m.end() - 1  # 左括号位置
            for i in range(start, len(clean)):
                if clean[i] == '(': depth += 1
                elif clean[i] == ')': depth -= 1
                if depth == 0:
                    # 提取括号内的内容
                    inner = clean[m.end():i].strip()
                    # 按逗号分割（括号深度感知），取第一个参数
                    parts = []
                    d = 0
                    current = ''
                    for ch in inner:
                        if ch == '(': d += 1; current += ch
                        elif ch == ')': d -= 1; current += ch
                        elif ch == ',' and d == 0:
                            parts.append(current.strip())
                            current = ''
                        else: current += ch
                    if current.strip(): parts.append(current.strip())
                    clean = parts[0] if parts else inner
                    break
            else:
                break  # 括号不匹配，停止
        # 清理尾部逗号+数字残留（如 ,0)
        clean = re.sub(r',\s*\d+\s*$', '', clean)
        clean = clean.strip()
    return clean


def _extract_top_level_from_tables(text):
    """从SQL文本中提取最外层FROM/JOIN子句的表（忽略嵌套子查询中的FROM）

    只提取括号深度为0时的FROM/JOIN表，跳过WHERE IN (SELECT ... FROM ...)等嵌套子查询中的表。
    不做UNION ALL拆分，直接提取所有顶层FROM/JOIN表（UNION ALL拆分由调用方处理）。
    不做去重，返回所有找到的表（去重由调用方处理）。
    返回: [(schema, table, alias), ...]  其中alias为表别名（无别名时等于table）
    """
    tables = []
    depth = 0
    i = 0
    text_upper = text.upper()
    while i < len(text):
        if text[i] == '(':
            depth += 1
        elif text[i] == ')':
            depth -= 1
        elif depth == 0:
            # 检测FROM或JOIN关键字
            matched_kw = None
            kw_len = 0
            # 检查LEFT/RIGHT/INNER/FULL/CROSS JOIN
            for kw in ['LEFT JOIN', 'RIGHT JOIN', 'INNER JOIN', 'FULL JOIN', 'CROSS JOIN']:
                if text_upper[i:i+len(kw)] == kw:
                    after_char = text[i+len(kw):i+len(kw)+1] if i+len(kw) < len(text) else ''
                    if after_char in (' ', '\t', '\n', '\r'):
                        matched_kw = kw
                        kw_len = len(kw)
                        break
            if not matched_kw and text_upper[i:i+4] == 'JOIN' and (i == 0 or not text[i-1].isalnum()):
                after_char = text[i+4:i+5] if i+4 < len(text) else ''
                if after_char in (' ', '\t', '\n', '\r'):
                    matched_kw = 'JOIN'
                    kw_len = 4
            if not matched_kw and text_upper[i:i+4] == 'FROM' and (i == 0 or not text[i-1].isalnum()):
                after_char = text[i+4:i+5] if i+4 < len(text) else ''
                if after_char in (' ', '\t', '\n', '\r'):
                    matched_kw = 'FROM'
                    kw_len = 4
            if matched_kw:
                rest = text[i+kw_len:].lstrip()
                # 匹配 schema.table [alias] 或 table [alias]
                m = re.match(r'(?i)(\w+)\.(\w+)(?:\s+(\w+))?', rest)
                if m:
                    schema = m.group(1).lower()
                    table = m.group(2).upper()
                    alias_raw = m.group(3).upper() if m.group(3) else ''
                    alias = alias_raw if alias_raw and alias_raw not in SQL_KW else table
                    tables.append((schema, table, alias))
                else:
                    m2 = re.match(r'(\w+)(?:\s+(\w+))?', rest)
                    if m2:
                        tname = m2.group(1).upper()
                        alias_raw = m2.group(2).upper() if m2.group(2) else ''
                        alias = alias_raw if alias_raw and alias_raw not in SQL_KW else tname
                        if tname not in SQL_KW_FOR_FROM:
                            tables.append(('', tname, alias))
        i += 1
    return tables


def _extract_subquery_tables(stmt_text, close_pos):
    """从子查询中提取最外层FROM表（忽略WHERE IN子查询中的表），使用括号匹配找到完整子查询文本
    支持嵌套子查询：当FROM后跟(select ...)时，递归提取内层子查询的源表
    """
    depth = 1
    open_pos = -1
    for i in range(close_pos - 1, -1, -1):
        if stmt_text[i] == ')': depth += 1
        elif stmt_text[i] == '(':
            depth -= 1
            if depth == 0:
                open_pos = i
                break
    if open_pos < 0:
        return []
    subquery_text = stmt_text[open_pos+1:close_pos]
    # 返回 [(schema, table), ...]，不含alias（子查询别名由外层处理）
    result = _extract_top_level_from_tables(subquery_text)
    tables = [(s, t) for s, t, _ in result]

    # 处理FROM后跟嵌套子查询的情况：如 FROM (SELECT ... FROM t1 UNION ALL SELECT ... FROM t2)
    # _extract_top_level_from_tables 无法匹配 schema.table 模式，返回空
    # 需要找到FROM后的内嵌子查询，递归提取其源表
    if not tables:
        tables = _extract_nested_subquery_tables(subquery_text)

    return tables


def _extract_nested_subquery_tables(subquery_text):
    """递归提取FROM后嵌套子查询的源表
    处理模式: FROM (SELECT ... FROM schema.table ... UNION ALL SELECT ... FROM schema.table ...)
    """
    tables = []
    text_upper = subquery_text.upper()
    i = 0
    depth = 0
    while i < len(subquery_text):
        if subquery_text[i] == '(':
            depth += 1
        elif subquery_text[i] == ')':
            depth -= 1
        elif depth == 0:
            # 检测FROM关键字
            if text_upper[i:i+4] == 'FROM' and (i == 0 or not subquery_text[i-1].isalnum()):
                after_char = subquery_text[i+4:i+5] if i+4 < len(subquery_text) else ''
                # 接受FROM后跟空格/制表符/换行或直接跟(（如FROM(SELECT ...)无空格）
                if after_char in (' ', '\t', '\n', '\r', '('):
                    rest = subquery_text[i+4:].lstrip()
                    # 检查FROM后是否紧跟(，即嵌套子查询
                    if rest and rest[0] == '(':
                        # 找到匹配的右括号
                        inner_depth = 0
                        inner_close = -1
                        for j in range(len(rest)):
                            if rest[j] == '(':
                                inner_depth += 1
                            elif rest[j] == ')':
                                inner_depth -= 1
                                if inner_depth == 0:
                                    inner_close = j
                                    break
                        if inner_close > 0:
                            inner_subquery = rest[1:inner_close]
                            # 递归提取内层子查询的源表
                            inner_tables = _extract_top_level_from_tables(inner_subquery)
                            if inner_tables:
                                tables.extend([(s, t) for s, t, _ in inner_tables])
                            else:
                                # 继续递归
                                tables.extend(_extract_nested_subquery_tables(inner_subquery))
        i += 1
    return tables

def _build_src_tables_with_subquery(stmt, from_text=None):
    """构建源表映射，优先识别子查询别名，支持UNION ALL多表和无别名子查询"""
    src_tables = {}  # alias -> [(schema, table), ...]
    anon_subquery_tables = []  # 无别名子查询的源表列表（UNION ALL场景）

    # 子查询别名：使用括号匹配找到完整子查询文本，收集所有FROM表（含UNION ALL多表）
    for m in re.finditer(r'\)\s*(\w+)\s', stmt):
        alias = m.group(1).upper()
        if alias in SQL_KW or len(alias) > 5:
            tables = _extract_subquery_tables(stmt, m.start())
            if len(tables) > 1:
                anon_subquery_tables = tables
            continue
        tables = _extract_subquery_tables(stmt, m.start())
        if tables:
            src_tables[alias] = tables

    # 检测语句末尾的无别名子查询（如 FROM (subquery) 后无别名）
    stripped = stmt.rstrip().rstrip(';').rstrip()
    if stripped.endswith(')'):
        last_close = len(stripped) - 1
        tables = _extract_subquery_tables(stmt, last_close)
        if len(tables) > 1 and not anon_subquery_tables:
            anon_subquery_tables = tables

    # 直接FROM/JOIN表（仅当别名不在子查询别名中时添加，避免内层别名覆盖外层子查询别名）
    # 使用顶层FROM/JOIN表提取，忽略WHERE IN子查询中的FROM
    search_text = from_text if from_text else stmt
    top_level_tables = _extract_top_level_from_tables(search_text)
    for schema, table, alias in top_level_tables:
        # 检查是否已有子查询别名映射
        if alias not in src_tables:
            src_tables[alias] = [(schema, table)]
        else:
            # 检查是否已有该schema.table组合
            if not any(s == schema and t == table for s, t in src_tables[alias]):
                src_tables[alias].append((schema, table))

    return src_tables, anon_subquery_tables

def clean_sql_expr_field(field):
    """清理SQLLineage输出的字段名中的表达式残留和注释"""
    # 1. 去掉行尾注释: -- xxx
    field = re.sub(r'\s*--\s*.*$', '', field)
    # 2. 去掉CASE表达式残留: ,0) END 或 ,0)
    field = re.sub(r',\d+\)\s*END$', '', field)
    field = re.sub(r',\d+\)$', '', field)
    # 3. 去掉尾部右括号残留: ) END 或 )
    field = re.sub(r'\)\s*END$', '', field)
    field = re.sub(r'\)$', '', field)
    # 4. 去掉COALESCE/NVL前缀
    field = re.sub(r'^(COALESCE|NVL)\s*\(\s*', '', field, flags=re.IGNORECASE)
    # 5. 去掉CASE WHEN ... THEN ... ELSE ... END残留
    # 如果字段包含多行/空格，说明是CASE表达式，取最后AS后的别名
    as_match = re.search(r'\bAS\s+(\w+)\s*$', field, re.IGNORECASE)
    if as_match:
        field = as_match.group(1)
    # 6. 去掉尾部空格
    field = field.strip()
    return field


def extract_stmt_schemas(stmt, raw_sql, script_path):
    """从原始SQL（预处理前）中提取目标表schema和源表schema（区分角色）"""
    schema_map, default_schema = extract_schema_map(raw_sql, script_path)

    # 从原始SQL中按角色提取schema（预处理前，${xxx_schema}还未被替换）
    tgt_schema_override = None
    tgt_m = re.search(r'(?i)insert\s+into\s+\$\{(\w+?)_schema\}\.(\w+)', raw_sql)
    if tgt_m:
        tgt_schema_override = tgt_m.group(1).lower()

    src_schema_overrides = {}
    for m in re.finditer(r'(?i)(?:from|join)\s+\$\{(\w+?)_schema\}\.(\w+)', raw_sql):
        schema = m.group(1).lower()
        table = m.group(2).upper()
        # 同一表名多次出现不同schema时，优先保留第一次出现的（通常是主表）
        # 如果已有记录且与目标schema相同则保留，否则不覆盖
        if table not in src_schema_overrides:
            src_schema_overrides[table] = schema
        elif tgt_schema_override and src_schema_overrides[table] == tgt_schema_override:
            pass  # 已与目标schema一致，保留
        elif schema == tgt_schema_override:
            src_schema_overrides[table] = schema  # 新值与目标schema一致，更新

    # 对于统一schema的目录，覆盖tgt_schema_override和src_schema_overrides
    sp = script_path.replace('\\', '/')
    if sp.startswith('dml_fdw/iml/') or sp.startswith('dml_fdw/idl/') or sp.startswith('dml_fdw/iel/'):
        tgt_schema_override = 'fdw'
        src_schema_overrides = {k: 'fdw' for k in src_schema_overrides}
    elif sp.startswith('dml_rdh/iml/') or sp.startswith('dml_rdh/idl/') or sp.startswith('dml_rdh/icl/') or sp.startswith('dml_rdh/iel/'):
        tgt_schema_override = 'rdw'
        src_schema_overrides = {k: 'rdw' for k in src_schema_overrides}
    elif sp.startswith('dml_fdw/itl/'):
        # dml_fdw/itl/: ${itl_schema} → fdw, 其他保持
        tgt_schema_override = 'fdw' if tgt_schema_override == 'itl' else tgt_schema_override
        for k in list(src_schema_overrides.keys()):
            if src_schema_overrides[k] == 'itl':
                src_schema_overrides[k] = 'fdw'
    elif sp.startswith('dml_rdh/itl/'):
        # dml_rdh/itl/: ${itl_schema} → rdw, 其他保持
        tgt_schema_override = 'rdw' if tgt_schema_override == 'itl' else tgt_schema_override
        for k in list(src_schema_overrides.keys()):
            if src_schema_overrides[k] == 'itl':
                src_schema_overrides[k] = 'rdw'

    return schema_map, default_schema, tgt_schema_override, src_schema_overrides


def parse_script(script_path):
    fpath = os.path.join(PROJECT_ROOT, script_path)
    with open(fpath, 'r', encoding='utf-8', errors='replace') as f:
        raw_sql = f.read()

    schema_map, default_schema = extract_schema_map(raw_sql, script_path)

    # 预处理前提取字段口径信息（业务口径=INSERT列注释，技术口径=SELECT表达式）
    field_caliber_map = _extract_field_calibers(raw_sql)

    # 预处理前提取查询上下文（关联条件、过滤条件、子查询）
    query_context_map = _extract_query_context(raw_sql)

    # 在预处理前标记CTAS语句的目标表
    # 注意：排除注释行中的CTAS（如 -- create table xxx as select）
    ctas_tables = set()
    for m in re.finditer(r'(?i)create\s+table\s+\S+\s+.*?\bas\s+select\b', raw_sql, re.DOTALL):
        # 检查匹配位置是否在注释行中（行前只有空格/制表符，后跟--）
        match_start = m.start()
        line_start = raw_sql.rfind('\n', 0, match_start) + 1
        line_prefix = raw_sql[line_start:match_start]
        if line_prefix.strip().startswith('--'):
            continue  # 跳过注释行中的CTAS
        table_m = re.search(r'(?i)create\s+table\s+(?:\$\{(\w+?)_schema\}\.)?(\w+)', m.group(0))
        if table_m:
            ctas_tables.add(table_m.group(2).upper())

    dml_stmts = preprocess_sql(raw_sql)
    if not dml_stmts:
        return [], []

    all_lineage = []
    exchange_lineage = []  # exchange partition产生的血缘

    # 处理exchange partition语法（在原始SQL中查找）
    # exchange partition: ALTER TABLE A EXCHANGE PARTITION ... WITH TABLE B
    # 业务含义: B是临时中转表，先INSERT数据到B，再交换分区使A获得B的数据
    # 有效血缘方向: ALTER TABLE ← WITH TABLE (A接收B的数据)
    # WITH TABLE ← ALTER TABLE 方向是交换副作用，无业务意义，不生成
    for m in re.finditer(
        r'(?i)alter\s+table\s+\$\{(\w+?)_schema\}\.(\w+)\s+exchange\s+(?:sub)?partition\s+\S+\s+with\s+table\s+\$\{(\w+?)_schema\}\.(\w+)',
        raw_sql
    ):
        alter_schema = m.group(1).lower()
        alter_table = m.group(2).upper()
        with_schema = m.group(3).lower()
        with_table = m.group(4).upper()
        # exchange partition单向血缘: ALTER TABLE ← WITH TABLE
        tgt_schema = alter_schema
        tgt_table = alter_table
        src_schema = with_schema
        src_table = with_table
        fields_to_use = None
        if tgt_table in table_fields_set:
            fields_to_use = sorted(table_fields_set[tgt_table])
        elif src_table in table_fields_set:
            fields_to_use = sorted(table_fields_set[src_table])
        if fields_to_use:
            for field in fields_to_use:
                exchange_lineage.append({
                    'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': field,
                    'src_table': src_table, 'src_schema': src_schema, 'src_field': field,
                    'script': script_path,
                })
        else:
            exchange_lineage.append({
                'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': '*',
                'src_table': src_table, 'src_schema': src_schema, 'src_field': '*',
                'script': script_path,
            })

    # 处理INSERT ALL语法（在原始SQL中提取，预处理会破坏其结构）
    for m in re.finditer(r'(?i)insert\s+(?:/\*.*?\*/\s*)?all\b(.*?;)', raw_sql, re.DOTALL):
        insert_all_sql = m.group(0)
        lineage = parse_insert_all_raw(insert_all_sql, script_path, schema_map, default_schema)
        all_lineage.extend(lineage)

    for stmt in dml_stmts:
        # 按语句提取schema覆盖
        _, _, tgt_schema_override, src_schema_overrides = extract_stmt_schemas(stmt, raw_sql, script_path)

        # 检查是否是INSERT ALL语法
        if re.search(r'(?i)^\s*insert\s+/\*.*\*/\s*all\b', stmt) or re.search(r'(?i)\binsert\s+all\b', stmt):
            lineage = parse_insert_all(stmt, script_path, schema_map, default_schema,
                                       tgt_schema_override, src_schema_overrides)
            all_lineage.extend(lineage)
            continue

        try:
            runner = LineageRunner(stmt, dialect='ansi')
            tgt_tables_raw = runner.target_tables
            col_lineage = runner.get_column_lineage()
            if not tgt_tables_raw or not col_lineage:
                continue

            # 源表映射
            src_table_map = {}
            for t in runner.source_tables:
                full_str = str(t)
                parts = full_str.split('.')
                if len(parts) >= 2 and parts[0].lower() == '<default>':
                    schema, pure_name = '', parts[-1].upper()
                elif len(parts) >= 2:
                    schema, pure_name = parts[0].lower(), parts[-1].upper()
                else:
                    schema, pure_name = '', full_str.upper()
                src_table_map[full_str] = (schema, pure_name)

            # 目标表
            tgt_raw = str(tgt_tables_raw[0])
            tgt_parts = tgt_raw.split('.')
            if len(tgt_parts) >= 2 and tgt_parts[0].lower() == '<default>':
                tgt_schema_from_sql, tgt_table = '', tgt_parts[-1].upper()
            elif len(tgt_parts) >= 2:
                tgt_schema_from_sql, tgt_table = tgt_parts[0].lower(), tgt_parts[-1].upper()
            else:
                tgt_schema_from_sql, tgt_table = '', tgt_raw.upper()

            alias_map = extract_table_aliases(stmt)

            # 使用统一的子查询别名映射函数（括号匹配算法，替代手写的300字符回看）
            from_pos = -1
            upper_stmt = stmt.upper()
            for i in range(len(upper_stmt)):
                if upper_stmt[i:i+4] == 'FROM' and (i == 0 or not upper_stmt[i-1].isalnum()):
                    after = upper_stmt[i+4:i+5] if i+4 < len(upper_stmt) else ''
                    if after in (' ', '\t', '\n', '\r'):
                        from_pos = i
                        break
            from_text = stmt[from_pos:] if from_pos >= 0 else None
            src_tables_enhanced, anon_subquery_tables = _build_src_tables_with_subquery(stmt, from_text)

            # 将 src_tables_enhanced 转换为 subquery_alias_map 格式
            subquery_alias_map = {}
            for alias_key, tables in src_tables_enhanced.items():
                if len(tables) == 1:
                    subquery_alias_map[alias_key] = tables[0]
                else:
                    # 多表映射（UNION ALL场景），取第一个
                    subquery_alias_map[alias_key] = tables[0]

            # INSERT列列表（用于修复问题1：目标字段含CASE表达式）
            insert_cols = extract_insert_column_list(stmt)

            for col_pair in col_lineage:
                tgt_col_raw = str(col_pair[-1]).split('.')[-1].strip('`"[]').upper()
                # 先检查原始目标字段：如果包含空格或以CASE开头，说明SQLLineage将整个表达式作为目标字段名，应跳过
                if ' ' in tgt_col_raw or tgt_col_raw.lower().startswith('case'):
                    continue
                # 清理目标字段中的SQL表达式残留
                tgt_col = clean_sql_expr_field(tgt_col_raw)

                if len(tgt_col) > 50 or ' ' in tgt_col or tgt_col.lower().startswith('case'):
                    # 尝试用INSERT列列表补充（问题1修复）
                    continue

                src_full = str(col_pair[0])
                src_parts = src_full.split('.')
                src_col_raw = src_parts[-1].strip('`"[]')
                src_col = src_col_raw.upper()
                src_col = clean_sql_expr_field(src_col)  # 清理SQL表达式残留
                src_col = clean_field_name(src_col)  # 清理SUM()等前缀
                # 检测源字段是否为常量（字符串字面量、数字、TO_DATE等），常量无源表，直接跳过
                if _is_constant_expr(src_col_raw) or _is_invalid_source_field(src_col):
                    continue
                if len(src_col) > 50 or ' ' in src_col or src_col.lower().startswith('case'):
                    continue
                if src_col == '*' or tgt_col == '*':
                    continue
                # 过滤系统变量（SYSDATE等不属于任何表的字段）
                if src_col in ('SYSDATE', 'CURRENT_DATE', 'CURRENT_TIMESTAMP', 'CURRENT_TIME',
                               'USER', 'UID', 'ROWNUM', 'ROWID', 'LEVEL', 'NEXTVAL', 'CURRVAL'):
                    continue

                src_table = ''
                src_schema_from_sql = ''
                if len(src_parts) == 3:
                    src_schema_from_sql = src_parts[0].lower()
                    src_table = src_parts[1].strip('`"[]').upper()
                    # SUBQUERY_处理：SQLLineage对嵌套子查询生成SUBQUERY_xxx名称，需替换为实际源表
                    if src_table.startswith('SUBQUERY_'):
                        # 优先从anon_subquery_tables（无别名子查询的源表列表）获取
                        if anon_subquery_tables:
                            src_schema_from_sql, src_table = anon_subquery_tables[0]
                        else:
                            # anon为空时，从src_tables_enhanced中查找所有子查询别名映射的源表
                            all_subquery_tables = []
                            for alias_key, tables in src_tables_enhanced.items():
                                all_subquery_tables.extend(tables)
                            if all_subquery_tables:
                                src_schema_from_sql, src_table = all_subquery_tables[0]
                            else:
                                src_table = ''
                elif len(src_parts) == 2:
                    table_or_alias = src_parts[0].strip('`"[]').upper()
                    # SUBQUERY_处理
                    if table_or_alias.startswith('SUBQUERY_'):
                        if anon_subquery_tables:
                            src_schema_from_sql, src_table = anon_subquery_tables[0]
                        else:
                            all_subquery_tables = []
                            for alias_key, tables in src_tables_enhanced.items():
                                all_subquery_tables.extend(tables)
                            if all_subquery_tables:
                                src_schema_from_sql, src_table = all_subquery_tables[0]
                            else:
                                src_table = ''
                    # 优先从 src_tables_enhanced 查找（支持多表映射）
                    elif table_or_alias in src_tables_enhanced:
                        src_schema_from_sql, src_table = src_tables_enhanced[table_or_alias][0]
                    else:
                        for st_full, (st_schema, st_pure) in src_table_map.items():
                            if st_pure == table_or_alias:
                                src_table = st_pure
                                src_schema_from_sql = st_schema
                                break
                    if not src_table and table_or_alias in subquery_alias_map:
                        src_schema_from_sql, src_table = subquery_alias_map[table_or_alias]
                    if not src_table:
                        resolved = alias_map.get(table_or_alias, table_or_alias).upper()
                        src_table = resolved
                elif len(src_parts) == 1:
                    from_m = re.search(r'(?i)\bfrom\s+(\w+)\.(\w+)', stmt)
                    if from_m:
                        src_schema_from_sql = from_m.group(1).lower()
                        src_table = from_m.group(2).upper()

                if not src_table:
                    continue
                # 允许自引用映射（exchange partition等场景需要tgt->src同表名不同schema的映射）
                # 仅当表名和schema都相同时才跳过（纯自引用无意义）
                if src_table == tgt_table and src_schema_from_sql == tgt_schema_from_sql and src_col == tgt_col:
                    continue

                # 过滤WHERE/ON条件中的字段误映射
                def _is_field_in_where_or_on(sql_stmt, tbl, col):
                    """检查字段是否出现在WHERE或ON条件中（而非SELECT列表中）"""
                    upper_sql = sql_stmt.upper()
                    # 提取WHERE子句
                    where_match = re.search(r'\bWHERE\b(.*?)\b(ORDER\s+BY|GROUP\s+BY|HAVING|LIMIT|$)', upper_sql, re.DOTALL)
                    if where_match:
                        where_clause = where_match.group(1)
                        if re.search(rf'\b{re.escape(tbl)}\b.*\b{re.escape(col)}\b', where_clause):
                            return True
                    # 提取ON条件
                    on_matches = re.finditer(r'\bON\b(.*?)(?:\b(?:LEFT|RIGHT|INNER|OUTER|FULL|CROSS|JOIN)\b|$)', upper_sql)
                    for on_m in on_matches:
                        on_clause = on_m.group(1)
                        if re.search(rf'\b{re.escape(tbl)}\b.*\b{re.escape(col)}\b', on_clause):
                            return True
                    return False

                if _is_field_in_where_or_on(stmt, src_table, src_col):
                    continue

                # Schema解析（问题2+4修复：优先使用语句级schema覆盖）
                tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
                if src_table in src_schema_overrides:
                    src_schema = src_schema_overrides[src_table]
                else:
                    src_schema = _lookup_schema(src_table, schema_map, default_schema)

                entry = {
                    'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_col,
                    'src_table': src_table, 'src_schema': src_schema, 'src_field': src_col,
                    'script': script_path,
                }
                all_lineage.append(entry)

            # 问题1补充：用INSERT列列表+SELECT表达式位置匹配来补充SQLLineage未覆盖的目标字段
            # 对于INSERT语句，总是用位置匹配补充SQLLineage遗漏的目标字段（处理复杂表达式场景）
            if insert_cols:
                supplement = parse_insert_select_by_position(stmt, script_path, schema_map, default_schema,
                                                              tgt_schema_override, src_schema_overrides)
                if supplement:
                    # 去重合并：以supplement补充SQLLineage未覆盖的目标字段
                    existing_tgts = set(
                        (e['tgt_table'], e['tgt_field'], e['src_table'], e['src_field'])
                        for e in all_lineage
                        if e.get('tgt_table') == tgt_table and e['script'] == script_path
                    )
                    for sup in supplement:
                        key = (sup['tgt_table'], sup['tgt_field'], sup['src_table'], sup['src_field'])
                        if key not in existing_tgts:
                            all_lineage.append(sup)
                            existing_tgts.add(key)

            # CTAS补充：CREATE TABLE ... AS SELECT ... 语法
            # SQLLineage对CTAS的源字段映射不准确（如nvl(t1.bal,0)-nvl(t2.bal,0)）
            # 策略：用CTAS正则解析结果补充SQLLineage未覆盖的映射（合并而非替换）
            # 仅当该表在SQL中只有CTAS而没有后续INSERT时才补充（避免覆盖INSERT的正确映射）
            if tgt_table in ctas_tables:
                # 检查原始SQL中该表是否有INSERT操作（非CTAS的INSERT）
                has_insert_for_table = bool(re.search(
                    r'(?i)insert\s+into\s+(?:\$\{\w+?_schema\}\.)?' + re.escape(tgt_table) + r'\b',
                    raw_sql
                ))
                # 如果只有CTAS没有INSERT，则用CTAS解析结果补充SQLLineage遗漏的映射
                if not has_insert_for_table:
                    ctas_mapping = parse_select_as_target(stmt, script_path, schema_map, default_schema,
                                                           tgt_schema_override, src_schema_overrides, tgt_table,
                                                           table_fields_set)
                    if ctas_mapping:
                        # 合并：保留SQLLineage已有的映射，补充CTAS解析到的新映射
                        existing_keys = set(
                            (e['tgt_table'], e['tgt_field'], e['src_table'], e['src_field'])
                            for e in all_lineage
                            if e.get('tgt_table') == tgt_table and e['script'] == script_path
                        )
                        for cm in ctas_mapping:
                            key = (cm['tgt_table'], cm['tgt_field'], cm['src_table'], cm['src_field'])
                            if key not in existing_keys:
                                all_lineage.append(cm)
                                existing_keys.add(key)

        except Exception:
            all_lineage.extend(parse_with_regex(stmt, script_path, schema_map, default_schema,
                                                tgt_schema_override, src_schema_overrides))

    # 后处理：为每条血缘记录附加目标字段的技术口径和业务口径及查询上下文
    for entry in all_lineage:
        key = (entry['tgt_table'].upper(), entry['tgt_field'].upper())
        caliber = field_caliber_map.get(key, {})
        entry['tech_caliber'] = caliber.get('tech_caliber', '')
        entry['biz_caliber'] = caliber.get('biz_caliber', '')
        # 新增：附加查询上下文
        ctx = query_context_map.get(entry['tgt_table'].upper(), {})
        joins = ctx.get('joins', [])
        entry['join_conditions'] = '; '.join(
            [f"{j['type']} {j['table_alias']}" if j['type'] == 'FROM' else f"{j['type']} JOIN {j['table_alias']} ON {j['on']}" for j in joins]
        )
        entry['where_conditions'] = ctx.get('where', '')
        entry['subqueries'] = '; '.join(ctx.get('subqueries', []))

    for entry in exchange_lineage:
        key = (entry['tgt_table'].upper(), entry['tgt_field'].upper())
        caliber = field_caliber_map.get(key, {})
        entry['tech_caliber'] = caliber.get('tech_caliber', '')
        entry['biz_caliber'] = caliber.get('biz_caliber', '')
        ctx = query_context_map.get(entry['tgt_table'].upper(), {})
        joins = ctx.get('joins', [])
        entry['join_conditions'] = '; '.join(
            [f"{j['type']} {j['table_alias']}" if j['type'] == 'FROM' else f"{j['type']} JOIN {j['table_alias']} ON {j['on']}" for j in joins]
        )
        entry['where_conditions'] = ctx.get('where', '')
        entry['subqueries'] = '; '.join(ctx.get('subqueries', []))

    return all_lineage, exchange_lineage


def _split_union_branches(sql_text):
    depth = 0
    branches = []
    current_start = 0
    i = 0
    while i < len(sql_text):
        if sql_text[i] == '(':
            depth += 1
        elif sql_text[i] == ')':
            depth -= 1
        elif depth == 0:
            upper_rest = sql_text[i:i+9].upper()
            if upper_rest.startswith('UNION'):
                union_len = 5
                j = i + 5
                while j < len(sql_text) and sql_text[j] in ' \t\n\r':
                    j += 1
                if sql_text[j:j+3].upper() == 'ALL':
                    union_len = 8
                    j += 3
                while j < len(sql_text) and sql_text[j] in ' \t\n\r':
                    j += 1
                branch = sql_text[current_start:i].strip()
                if branch:
                    branches.append(branch)
                current_start = j
                i = j
                continue
        i += 1
    if current_start < len(sql_text):
        branch = sql_text[current_start:].strip()
        if branch:
            branches.append(branch)
    return branches


def _parse_branch_select(branch_text):
    select_match = re.search(r'(?i)\bselect\b\s+(.*?)\s*\bfrom\b', branch_text, re.DOTALL)
    if not select_match:
        return [], {}
    select_text = select_match.group(1)
    select_items = []
    depth = 0
    current = ''
    for ch in select_text:
        if ch == '(': depth += 1; current += ch
        elif ch == ')': depth -= 1; current += ch
        elif ch == ',' and depth == 0:
            select_items.append(current.strip()); current = ''
        else: current += ch
    if current.strip(): select_items.append(current.strip())

    src_tables = {}
    # 提取FROM子句的主表
    from_match = re.search(r'(?i)\bfrom\s+(\{?\w+\}?\.)?(\w+)(?:\s+(?:as\s+)?(\w+))?', branch_text)
    if from_match:
        schema = from_match.group(1).lower().rstrip('.') if from_match.group(1) else ''
        schema = schema.replace('{', '').replace('}', '')
        table = from_match.group(2).upper()
        alias = from_match.group(3).upper() if from_match.group(3) else table
        if table not in SQL_KW_FOR_FROM and alias:
            src_tables[alias] = (schema, table)

    # 提取所有JOIN子句的别名
    for m in re.finditer(r'(?i)\b(?:left|right|inner|outer|full|cross)?\s*join\s+(\{?\w+\}?\.)?(\w+)(?:\s+(?:as\s+)?(\w+))?', branch_text):
        schema = m.group(1).lower().rstrip('.') if m.group(1) else ''
        schema = schema.replace('{', '').replace('}', '')
        table = m.group(2).upper()
        alias = m.group(3).upper() if m.group(3) else table
        if table not in SQL_KW_FOR_FROM and alias and alias not in src_tables:
            src_tables[alias] = (schema, table)

    # 提取子查询别名（FROM (SELECT...) AS alias）
    for m in re.finditer(r'(?i)\bfrom\s+\(.*?\)\s+(?:as\s+)?(\w+)', branch_text, re.DOTALL):
        alias = m.group(1).upper()
        if alias not in src_tables:
            src_tables[alias] = ('', alias)

    return select_items, src_tables


def _analyze_branch_item(item_text, branch_src_tables):
    as_match = re.search(r'(?i)\bas\s+(\w+)\s*$', item_text)
    if as_match:
        tgt_field = as_match.group(1).upper()
        expr = item_text[:as_match.start()].strip()
    else:
        parts = item_text.strip().split('.')
        tgt_field = parts[-1].strip().upper()
        expr = item_text.strip()
    expr_clean = re.sub(r'--.*$', '', expr).strip()
    if _is_constant_expr(expr_clean):
        return tgt_field, True, []
    field_refs = re.findall(r'(\w+)\.(\w+)', expr_clean)
    sources = []
    seen = set()
    for alias, field_name in field_refs:
        alias_upper = alias.upper()
        field_upper = clean_sql_expr_field(clean_field_name(field_name.upper()))
        if alias_upper in branch_src_tables:
            src_schema, src_table = branch_src_tables[alias_upper]
            key = (src_schema, src_table, field_upper)
            if key not in seen and field_upper and len(field_upper) <= 50 and ' ' not in field_upper:
                seen.add(key)
                sources.append((src_schema, src_table, field_upper))
    if sources:
        return tgt_field, False, sources
    simple_field = clean_sql_expr_field(clean_field_name(expr_clean.upper()))
    if simple_field and len(simple_field) <= 50 and ' ' not in simple_field and not simple_field.lower().startswith('case') and not _is_invalid_source_field(simple_field):
        if branch_src_tables:
            first_alias = list(branch_src_tables.keys())[0]
            src_schema, src_table = branch_src_tables[first_alias]
            return tgt_field, False, [(src_schema, src_table, simple_field)]
    return tgt_field, True, []


def _parse_cte_definitions(stmt):
    """解析SQL中的CTE定义，返回(cte_source_map, main_select_start)

    检测WITH子句，提取CTE名称→源表映射，并定位主SELECT的起始位置。
    支持两种CTE模式：
    1. INSERT INTO ... WITH tmp AS (...) SELECT ... FROM tmp ...
    2. SELECT ... FROM (WITH tmp1 AS (...), tmp2 AS (...) SELECT ... FROM tmp1 JOIN tmp2 ...)

    Returns:
        cte_source_map: dict, CTE名称(大写) → [(schema, table), ...] 源表列表
        main_select_start: int or None, 主SELECT的起始位置（跳过所有CTE定义）
        如果没有CTE，返回 ({}, None)
    """
    cte_source_map = {}
    upper_stmt = stmt.upper()

    # 定位WITH关键字：需要在SELECT之前出现
    # 搜索所有WITH关键字位置
    with_positions = []
    i = 0
    while i < len(upper_stmt):
        # 匹配独立的WITH关键字（前后不是字母数字下划线）
        if upper_stmt[i:i+4] == 'WITH':
            before = upper_stmt[i-1] if i > 0 else ' '
            after = upper_stmt[i+4] if i+4 < len(upper_stmt) else ' '
            if (not before.isalnum() and before != '_') and (not after.isalnum() and after != '_'):
                with_positions.append(i)
        i += 1

    if not with_positions:
        return {}, None

    # 找到有效的WITH位置：该WITH后面跟着的是CTE定义（name AS (...)），
    # 而不是其他上下文中的WITH（如INSERT INTO ... WITH ...）
    # 有效的CTE模式: WITH name AS (
    valid_with_pos = None
    for wp in with_positions:
        after_with = stmt[wp+4:].lstrip()
        # 检查WITH后面是否跟着 标识符 AS (
        m = re.match(r'(\w+)\s+as\s*\(', after_with, re.IGNORECASE)
        if m:
            valid_with_pos = wp
            break

    if valid_with_pos is None:
        return {}, None

    # 从WITH位置开始，逐个提取CTE定义
    pos = valid_with_pos + 4  # 跳过WITH关键字
    while pos < len(stmt):
        # 跳过空白
        while pos < len(stmt) and stmt[pos] in ' \t\n\r':
            pos += 1
        if pos >= len(stmt):
            break

        # 提取CTE名称: name AS (
        cte_name_match = re.match(r'(\w+)\s+as\s*\(', stmt[pos:], re.IGNORECASE)
        if not cte_name_match:
            break

        cte_name = cte_name_match.group(1).upper()

        # 跳过 "name AS ("，定位到CTE子查询内容
        paren_start = pos + cte_name_match.end() - 1  # 左括号位置
        # 按括号深度匹配找到对应的右括号
        depth = 0
        j = paren_start
        while j < len(stmt):
            if stmt[j] == '(':
                depth += 1
            elif stmt[j] == ')':
                depth -= 1
                if depth == 0:
                    break
            j += 1

        if depth != 0:
            break

        cte_body = stmt[paren_start+1:j]  # CTE子查询内容（不含外层括号）

        # 从CTE子查询中提取FROM/JOIN源表
        cte_tables = _extract_top_level_from_tables(cte_body)
        cte_source_map[cte_name] = cte_tables

        # 移动到CTE定义结束位置之后
        pos = j + 1

        # 跳过空白和逗号（多个CTE之间用逗号分隔）
        while pos < len(stmt) and stmt[pos] in ' \t\n\r':
            pos += 1
        if pos < len(stmt) and stmt[pos] == ',':
            pos += 1
            continue
        else:
            # 没有逗号，说明CTE定义结束，后面是主SELECT
            break

    # 递归展开CTE引用：如果CTE引用了其他CTE，展开为实际物理源表
    def _expand_cte_refs(cte_name, visited=None):
        if visited is None:
            visited = set()
        if cte_name in visited:
            return []  # 环路检测
        visited.add(cte_name)
        if cte_name not in cte_source_map:
            return []
        expanded = []
        for schema, table in cte_source_map[cte_name]:
            if table.upper() in cte_source_map:
                # 该表是另一个CTE，递归展开
                expanded.extend(_expand_cte_refs(table.upper(), visited))
            else:
                expanded.append((schema, table))
        return expanded

    # 展开所有CTE的源表映射
    final_cte_map = {}
    for cte_name in cte_source_map:
        final_cte_map[cte_name] = _expand_cte_refs(cte_name)
    cte_source_map = final_cte_map

    # 找到主SELECT的位置：在最后一个CTE定义结束之后
    main_select_start = pos

    return cte_source_map, main_select_start


def _parse_single_select_branch(stmt, script_path, schema_map, default_schema,
                                 tgt_schema_override=None, src_schema_overrides=None,
                                 tgt_table=None, table_fields_set=None,
                                 cte_source_map=None):
    """解析单个SELECT分支的字段级血缘（不含外层UNION ALL检测）

    支持CTE(WITH子句)：当语句包含CTE定义时，跳过CTE定义找到主SELECT，
    并将CTE名称展开为实际源表。
    """
    if src_schema_overrides is None:
        src_schema_overrides = {}
    if tgt_table is None:
        return []
    if table_fields_set is None:
        table_fields_set = {}
    if cte_source_map is None:
        cte_source_map = {}

    # CTE检测：如果语句包含WITH子句，解析CTE定义并调整搜索起点
    search_start = 0
    local_cte_map = dict(cte_source_map)  # 复制，避免修改外部传入的映射
    if not local_cte_map:
        parsed_cte_map, main_select_pos = _parse_cte_definitions(stmt)
        if parsed_cte_map:
            local_cte_map = parsed_cte_map
            search_start = main_select_pos if main_select_pos is not None else 0

    branch_lineage = []

    # 提取外层SELECT表达式（如果有CTE，从search_start开始搜索主SELECT）
    select_match = re.search(r'(?i)\bselect\b\s+', stmt[search_start:])
    if not select_match:
        return []

    select_start = search_start + select_match.end()
    # 从select_start开始，找到第一个顶层FROM
    depth = 0
    from_pos = -1
    for i in range(select_start, len(stmt)):
        if stmt[i] == '(':
            depth += 1
        elif stmt[i] == ')':
            depth -= 1
        elif depth == 0 and stmt[i:i+4].upper() == 'FROM' and (i == 0 or not stmt[i-1].isalnum()):
            after = stmt[i+4:i+5] if i+4 < len(stmt) else ''
            if after in (' ', '\t', '\n', '\r'):
                from_pos = i
                break

    if from_pos == -1:
        return []

    select_text = stmt[select_start:from_pos].strip()

    # 分割SELECT项
    select_items = []
    depth = 0
    current = ''
    for ch in select_text:
        if ch == '(': depth += 1; current += ch
        elif ch == ')': depth -= 1; current += ch
        elif ch == ',' and depth == 0:
            select_items.append(current.strip()); current = ''
        else: current += ch
    if current.strip(): select_items.append(current.strip())

    # 提取源表 - 使用统一辅助函数
    from_text = stmt[from_pos:]
    src_tables, anon_subquery_tables = _build_src_tables_with_subquery(stmt, from_text)

    # CTE源表展开：将CTE名称别名映射到CTE定义中的实际源表
    if local_cte_map:
        cte_aliases_to_expand = {}
        for alias_key, table_list in list(src_tables.items()):
            for schema_val, table_name in table_list:
                if table_name.upper() in local_cte_map:
                    # 该别名引用了CTE，记录需要展开
                    cte_aliases_to_expand[alias_key] = table_name.upper()
                    break
        for alias_key, cte_name in cte_aliases_to_expand.items():
            # 移除CTE名称的映射，替换为CTE定义中的实际源表
            old_entries = src_tables.pop(alias_key, [])
            cte_entries = local_cte_map[cte_name]
            if cte_entries:
                src_tables[alias_key] = cte_entries
            else:
                # CTE没有解析到源表，保留原映射
                src_tables[alias_key] = old_entries

    # 初始化UNION ALL per-branch分析结果
    union_branch_sources = None

    # 检测FROM子句中的UNION ALL子查询，进行per-branch源表分析
    subq_start = from_pos + 4
    while subq_start < len(stmt) and stmt[subq_start] in ' \t\n\r':
        subq_start += 1
    if subq_start < len(stmt) and stmt[subq_start] == '(':
        depth2 = 1
        subq_end = subq_start + 1
        while subq_end < len(stmt):
            if stmt[subq_end] == '(':
                depth2 += 1
            elif stmt[subq_end] == ')':
                depth2 -= 1
                if depth2 == 0:
                    break
            subq_end += 1
        subquery_content = stmt[subq_start+1:subq_end]
        if re.search(r'(?i)\bunion\b', subquery_content):
            branches = _split_union_branches(subquery_content)
            if len(branches) > 1:
                union_branch_sources = defaultdict(list)
                for branch in branches:
                    branch_items, branch_src_tables = _parse_branch_select(branch)
                    for bi in branch_items:
                        result = _analyze_branch_item(bi, branch_src_tables)
                        b_tgt_field = result[0]
                        b_is_null = result[1]
                        b_sources = result[2]
                        if not b_is_null and b_sources:
                            for src_s, src_t, src_f in b_sources:
                                if src_t in src_schema_overrides:
                                    src_s = src_schema_overrides[src_t]
                                union_branch_sources[b_tgt_field].append((src_s, src_t, src_f))

    for item in select_items:
        # 解析AS别名作为目标字段
        as_match = re.search(r'(?i)\bas\s+(\w+)\s*$', item)
        if as_match:
            tgt_field = clean_sql_expr_field(as_match.group(1).upper())
            expr = item[:as_match.start()].strip()
        else:
            # 无AS别名，取最后一个.后的部分
            parts = item.strip().split('.')
            tgt_field = clean_sql_expr_field(parts[-1].strip().upper())
            expr = item.strip()

        if not tgt_field or len(tgt_field) > 50 or ' ' in tgt_field:
            continue
        if tgt_field.lower().startswith('case'):
            continue

        # 解析源字段：从表达式中提取所有 alias.field 引用
        expr_clean = re.sub(r'--.*$', '', expr).strip()
        # 常量值
        if _is_constant_expr(expr_clean):
            tgt_schema_val = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
            branch_lineage.append({
                'tgt_table': tgt_table, 'tgt_schema': tgt_schema_val, 'tgt_field': tgt_field,
                'src_table': '常量', 'src_schema': '#N/A', 'src_field': '-',
                'script': script_path,
            })
            continue
        # CASE WHEN常量结果：条件字段只是控制逻辑走向，THEN/ELSE都是常量，整体视为常量
        if _is_case_when_constant_result(expr_clean):
            tgt_schema_val = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
            branch_lineage.append({
                'tgt_table': tgt_table, 'tgt_schema': tgt_schema_val, 'tgt_field': tgt_field,
                'src_table': '常量', 'src_schema': '#N/A', 'src_field': '-',
                'script': script_path,
            })
            continue

        # 提取所有 alias.field 模式
        field_refs = re.findall(r'(\w+)\.(\w+)', expr_clean)
        # 对于CASE WHEN表达式，如果常规提取不到字段，尝试专用提取
        if not field_refs and re.search(r'(?i)\bCASE\b', expr_clean):
            case_sources = _extract_case_sources(expr_clean)
            field_refs = [(alias, field) for alias, field in case_sources]

        # SELECT * 展开
        if expr_clean.strip() == '*' or re.match(r'^\w+\.\*$', expr_clean.strip()):
            star_alias = ''
            m_star = re.match(r'^(\w+)\.\*$', expr_clean.strip())
            if m_star:
                star_alias = m_star.group(1).upper()
            if star_alias and star_alias in src_tables:
                _, star_table = src_tables[star_alias][0]
            elif not star_alias and src_tables:
                first_alias = list(src_tables.keys())[0]
                _, star_table = src_tables[first_alias][0]
            else:
                star_table = ''
            if star_table and star_table in table_fields_set:
                tgt_schema_val = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
                if star_table in src_schema_overrides:
                    src_schema_val = src_schema_overrides[star_table]
                else:
                    src_schema_val = _lookup_schema(star_table, schema_map, default_schema)
                for field in sorted(table_fields_set[star_table]):
                    branch_lineage.append({
                        'tgt_table': tgt_table, 'tgt_schema': tgt_schema_val, 'tgt_field': field,
                        'src_table': star_table, 'src_schema': src_schema_val, 'src_field': field,
                        'script': script_path,
                    })
            continue

        if not field_refs:
            # 无表前缀的字段名
            simple_field = clean_sql_expr_field(clean_field_name(expr_clean.strip().upper()))
            if simple_field and len(simple_field) <= 50 and ' ' not in simple_field and not simple_field.lower().startswith('case') and not _is_invalid_source_field(simple_field):
                tgt_schema_val = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
                # 优先使用UNION ALL per-branch分析结果
                if union_branch_sources and tgt_field in union_branch_sources:
                    for src_s, src_t, src_f in union_branch_sources[tgt_field]:
                        branch_lineage.append({
                            'tgt_table': tgt_table, 'tgt_schema': tgt_schema_val, 'tgt_field': tgt_field,
                            'src_table': src_t, 'src_schema': src_s, 'src_field': src_f,
                            'script': script_path,
                        })
                elif anon_subquery_tables:
                    for src_schema_val, src_table_val in anon_subquery_tables:
                        if src_table_val in src_schema_overrides:
                            src_schema_val = src_schema_overrides[src_table_val]
                        branch_lineage.append({
                            'tgt_table': tgt_table, 'tgt_schema': tgt_schema_val, 'tgt_field': tgt_field,
                            'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': simple_field,
                            'script': script_path,
                        })
                elif src_tables:
                    first_alias = list(src_tables.keys())[0]
                    src_schema_val, src_table_val = src_tables[first_alias][0]
                    if src_table_val in src_schema_overrides:
                        src_schema_val = src_schema_overrides[src_table_val]
                    branch_lineage.append({
                        'tgt_table': tgt_table, 'tgt_schema': tgt_schema_val, 'tgt_field': tgt_field,
                        'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': simple_field,
                        'script': script_path,
                    })
            continue

        # 对每个 alias.field 引用生成血缘记录（子查询别名可能映射多个源表）
        for alias, field_name in field_refs:
            alias_upper = alias.upper()
            field_clean = clean_sql_expr_field(clean_field_name(field_name.upper()))
            if not field_clean or len(field_clean) > 50 or ' ' in field_clean:
                continue
            if field_clean.lower().startswith('case'):
                continue

            # 优先使用UNION ALL per-branch分析结果
            if union_branch_sources and tgt_field in union_branch_sources:
                for src_s, src_t, src_f in union_branch_sources[tgt_field]:
                    if src_f.upper() == field_clean:
                        tgt_schema_val = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
                        branch_lineage.append({
                            'tgt_table': tgt_table, 'tgt_schema': tgt_schema_val, 'tgt_field': tgt_field,
                            'src_table': src_t, 'src_schema': src_s, 'src_field': src_f,
                            'script': script_path,
                        })
                continue

            if alias_upper not in src_tables:
                continue  # 别名未在源表中找到，跳过
            # 子查询别名可能映射到多个源表（UNION ALL场景），对每个源表都生成一条血缘记录
            for src_schema_val, src_table_val in src_tables[alias_upper]:
                if src_table_val in src_schema_overrides:
                    src_schema_val = src_schema_overrides[src_table_val]
                tgt_schema_val = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
                branch_lineage.append({
                    'tgt_table': tgt_table, 'tgt_schema': tgt_schema_val, 'tgt_field': tgt_field,
                    'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': field_clean,
                    'script': script_path,
                })

    return branch_lineage


def parse_select_as_target(stmt, script_path, schema_map, default_schema,
                           tgt_schema_override=None, src_schema_overrides=None, tgt_table=None,
                           table_fields_set=None):
    """从SELECT的AS别名推断目标字段名（CTAS/INSERT无列列表场景）
    SQLLineage对无列列表的INSERT/CTAS，会把源字段名当作目标字段名，
    但实际目标字段名应该是SELECT的AS别名

    支持CTE(WITH子句)：检测WITH子句，解析CTE定义，将CTE映射传入分支解析
    """
    if src_schema_overrides is None:
        src_schema_overrides = {}
    if tgt_table is None:
        return []
    if table_fields_set is None:
        table_fields_set = {}

    all_lineage = []

    # ===== CTE检测：解析WITH子句 =====
    cte_source_map, cte_main_select_pos = _parse_cte_definitions(stmt)
    search_start = cte_main_select_pos if cte_source_map else 0

    # ===== 检测外层UNION ALL（CTAS ... AS SELECT ... UNION ALL SELECT ...） =====
    # 找到第一个SELECT的位置（如果有CTE，从CTE定义之后开始搜索）
    first_select_match = re.search(r'(?i)\bselect\b\s+', stmt[search_start:])
    if not first_select_match:
        return []
    first_select_start = search_start + first_select_match.end()

    # 检测外层UNION ALL（不在括号内的UNION ALL）
    outer_union_positions = []
    depth = 0
    i = first_select_start
    while i < len(stmt):
        if stmt[i] == '(':
            depth += 1
        elif stmt[i] == ')':
            depth -= 1
        elif depth == 0:
            upper_rest = stmt[i:i+9].upper()
            if upper_rest.startswith('UNION'):
                union_len = 5
                j = i + 5
                while j < len(stmt) and stmt[j] in ' \t\n\r':
                    j += 1
                if stmt[j:j+3].upper() == 'ALL':
                    union_len = 8
                    j += 3
                outer_union_positions.append((i, j))
                i = j
                continue
        i += 1

    if outer_union_positions:
        # 有外层UNION ALL，按分支分别解析后合并
        branch_stmts = []
        prev_end = first_select_start
        for union_start, union_end in outer_union_positions:
            branch_sql = 'SELECT ' + stmt[prev_end:union_start].strip()
            branch_stmts.append(branch_sql)
            prev_end = union_end
        last_branch = 'SELECT ' + stmt[prev_end:].strip()
        branch_stmts.append(last_branch)

        for branch_sql in branch_stmts:
            branch_lineage = _parse_single_select_branch(
                branch_sql, script_path, schema_map, default_schema,
                tgt_schema_override, src_schema_overrides, tgt_table, table_fields_set,
                cte_source_map=cte_source_map if cte_source_map else None
            )
            all_lineage.extend(branch_lineage)
        return all_lineage

    # ===== 无外层UNION ALL，直接调用单分支解析 =====
    return _parse_single_select_branch(
        stmt, script_path, schema_map, default_schema,
        tgt_schema_override, src_schema_overrides, tgt_table, table_fields_set,
        cte_source_map=cte_source_map if cte_source_map else None
    )


def parse_insert_select_by_position(stmt, script_path, schema_map, default_schema,
                                     tgt_schema_override=None, src_schema_overrides=None):
    """INSERT列列表 + SELECT表达式位置匹配（问题1修复）"""
    if src_schema_overrides is None:
        src_schema_overrides = {}

    all_lineage = []

    # 目标表
    tgt_match = re.search(r'(?i)insert\s+into\s+(\w+)\.(\w+)', stmt)
    if tgt_match:
        tgt_table = tgt_match.group(2).upper()
    else:
        tgt_match2 = re.search(r'(?i)insert\s+into\s+(\w+)', stmt)
        if tgt_match2:
            tgt_table = tgt_match2.group(1).upper()
        else:
            return []

    # INSERT列列表
    insert_cols = extract_insert_column_list(stmt)
    if not insert_cols:
        return []

    # SELECT表达式
    select_match = re.search(r'(?i)\bselect\b\s+(.*?)\s*\bfrom\b', stmt, re.DOTALL)
    if not select_match:
        return []
    select_text = select_match.group(1)

    select_items = []
    depth = 0
    current = ''
    for ch in select_text:
        if ch == '(': depth += 1; current += ch
        elif ch == ')': depth -= 1; current += ch
        elif ch == ',' and depth == 0:
            select_items.append(current.strip()); current = ''
        else: current += ch
    if current.strip(): select_items.append(current.strip())

    # 源表 - 使用统一辅助函数（传入from_text以正确提取顶层FROM/JOIN表）
    from_match = re.search(r'(?i)\bfrom\b', stmt)
    from_text_val = stmt[from_match.start():] if from_match else None
    src_tables, anon_subquery_tables = _build_src_tables_with_subquery(stmt, from_text_val)

    for idx, item in enumerate(select_items):
        if idx >= len(insert_cols):
            break
        tgt_field = clean_sql_expr_field(insert_cols[idx])

        as_match = re.search(r'(?i)\bas\s+(\w+)\s*$', item)
        if as_match:
            alias = as_match.group(1).upper()
            expr = item[:as_match.start()].strip()
        else:
            parts = item.strip().split('.')
            alias = parts[-1].strip().upper()
            expr = item.strip()

        expr_clean = re.sub(r'--.*$', '', expr).strip()

        # 常量值处理
        if _is_constant_expr(expr_clean):
            if not tgt_field or len(tgt_field) > 50 or ' ' in tgt_field: continue
            tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
            all_lineage.append({
                'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                'src_table': '常量', 'src_schema': '#N/A', 'src_field': '-',
                'script': script_path,
            })
            continue
        # CASE WHEN常量结果：条件字段只是控制逻辑走向，THEN/ELSE都是常量，整体视为常量
        if _is_case_when_constant_result(expr_clean):
            if not tgt_field or len(tgt_field) > 50 or ' ' in tgt_field: continue
            tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
            all_lineage.append({
                'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                'src_table': '常量', 'src_schema': '#N/A', 'src_field': '-',
                'script': script_path,
            })
            continue

        # 提取所有 alias.field 引用（支持复杂表达式如 nvl(t1.bal,0)-nvl(t2.bal,0)、CASE WHEN、DECODE等）
        field_refs = re.findall(r'(\w+)\.(\w+)', expr_clean)
        # 对于CASE WHEN表达式，如果常规提取不到字段，尝试专用提取
        if not field_refs and re.search(r'(?i)\bCASE\b', expr_clean):
            case_sources = _extract_case_sources(expr_clean)
            field_refs = [(alias, field) for alias, field in case_sources]

        if not field_refs:
            # 无表前缀的字段名
            simple_field = clean_sql_expr_field(clean_field_name(expr_clean.strip().upper()))
            if not simple_field or len(simple_field) > 50 or ' ' in simple_field: continue
            if simple_field.lower().startswith('case') or simple_field == '*' or _is_invalid_source_field(simple_field): continue
            if not tgt_field or len(tgt_field) > 50 or ' ' in tgt_field: continue
            tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
            # 优先使用无别名UNION ALL子查询的所有源表
            if anon_subquery_tables:
                for src_schema_val, src_table_val in anon_subquery_tables:
                    if src_table_val in (src_schema_overrides or {}):
                        src_schema_val = src_schema_overrides[src_table_val]
                    else:
                        src_schema_val = _lookup_schema(src_table_val, schema_map, default_schema) if src_table_val else ''
                    all_lineage.append({
                        'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                        'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': simple_field,
                        'script': script_path,
                    })
            else:
                src_schema_val = ''
                src_table_val = ''
                if src_tables:
                    first_alias = list(src_tables.keys())[0]
                    src_schema_val, src_table_val = src_tables[first_alias][0]
                if src_table_val in (src_schema_overrides or {}):
                    src_schema_val = src_schema_overrides[src_table_val]
                else:
                    src_schema_val = _lookup_schema(src_table_val, schema_map, default_schema) if src_table_val else ''
                all_lineage.append({
                    'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                    'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': simple_field,
                    'script': script_path,
                })
            continue

        # 检测自引用累计值加工场景（FULL JOIN + NVL/CASE + 昨日数据join今日数据）
        is_self_ref, non_self_refs = _is_self_ref_expression(expr_clean, tgt_table, src_tables)
        if is_self_ref:
            for ref_alias, field_name in non_self_refs:
                alias_upper = ref_alias.upper()
                field_clean = clean_sql_expr_field(clean_field_name(field_name.upper()))
                if not field_clean or len(field_clean) > 50 or ' ' in field_clean: continue
                if field_clean.lower().startswith('case') or field_clean == '*': continue
                if not tgt_field or len(tgt_field) > 50 or ' ' in tgt_field: continue
                if alias_upper not in src_tables: continue
                for src_schema_val, src_table_val in src_tables[alias_upper]:
                    if src_table_val in (src_schema_overrides or {}):
                        src_schema_val = src_schema_overrides[src_table_val]
                    else:
                        src_schema_val = _lookup_schema(src_table_val, schema_map, default_schema) if src_table_val else ''
                    tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
                    all_lineage.append({
                        'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                        'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': field_clean,
                        'script': script_path,
                    })
            # 输出自引用映射（目标表=源表）
            for ref_alias, field_name in field_refs:
                alias_upper = ref_alias.upper()
                if alias_upper not in src_tables: continue
                for src_schema_val, src_table_val in src_tables[alias_upper]:
                    if src_table_val == tgt_table:
                        field_clean = clean_sql_expr_field(clean_field_name(field_name.upper()))
                        if not field_clean or len(field_clean) > 50 or ' ' in field_clean: continue
                        if field_clean.lower().startswith('case') or field_clean == '*': continue
                        if not tgt_field or len(tgt_field) > 50 or ' ' in tgt_field: continue
                        tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
                        all_lineage.append({
                            'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                            'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': field_clean,
                            'script': script_path,
                        })
            continue

        # 对每个 alias.field 引用生成血缘记录（子查询别名可能映射多个源表）
        for ref_alias, field_name in field_refs:
            alias_upper = ref_alias.upper()
            field_clean = clean_sql_expr_field(clean_field_name(field_name.upper()))
            if not field_clean or len(field_clean) > 50 or ' ' in field_clean: continue
            if field_clean.lower().startswith('case') or field_clean == '*': continue
            if not tgt_field or len(tgt_field) > 50 or ' ' in tgt_field: continue
            if alias_upper not in src_tables: continue
            for src_schema_val, src_table_val in src_tables[alias_upper]:
                if src_table_val in (src_schema_overrides or {}):
                    src_schema_val = src_schema_overrides[src_table_val]
                else:
                    src_schema_val = _lookup_schema(src_table_val, schema_map, default_schema) if src_table_val else ''
                tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
                all_lineage.append({
                    'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                    'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': field_clean,
                    'script': script_path,
                })

    return all_lineage


def parse_insert_all_raw(sql_text, script_path, schema_map, default_schema):
    """从原始SQL（未预处理）解析INSERT ALL语法，支持${xxx_schema}和直接schema前缀"""
    all_lineage = []

    # 提取所有 INTO ${xxx_schema}.table 或 INTO schema.table (col1, col2, ...)
    into_blocks = []
    for m in re.finditer(r'(?i)into\s+(?:\$\{(\w+?)_schema\}|(\w+))\.(\w+)\s*\(([^)]+)\)', sql_text):
        schema = (m.group(1) or m.group(2)).lower()
        table = m.group(3).upper()
        # 清理列名中的注释
        cols_text = re.sub(r'--[^\n]*', '', m.group(4))
        cols = [c.strip().upper() for c in cols_text.split(',') if c.strip().upper() not in SQL_KW and c.strip()]
        into_blocks.append((schema, table, cols))

    if not into_blocks:
        return []

    # SELECT部分（最后一个select...from）
    select_match = re.search(r'(?i)\bselect\b\s+(.*?)\s*\bfrom\b', sql_text, re.DOTALL)
    if not select_match:
        return []
    select_text = select_match.group(1)

    select_items = []
    depth = 0
    current = ''
    for ch in select_text:
        if ch == '(': depth += 1; current += ch
        elif ch == ')': depth -= 1; current += ch
        elif ch == ',' and depth == 0:
            select_items.append(current.strip()); current = ''
        else: current += ch
    if current.strip(): select_items.append(current.strip())

    # 源表（含子查询别名解析），同时支持 ${xxx_schema}.table 和 schema.table 格式
    src_tables = {}
    subquery_alias_map = {}
    # 匹配 ${xxx_schema}.table [alias]
    for m in re.finditer(r'(?i)(?:from|join)\s+\$\{(\w+?)_schema\}\.(\w+)(?:\s+(\w+))?', sql_text):
        schema = m.group(1).lower()
        table = m.group(2).upper()
        alias = m.group(3).upper() if m.group(3) else table
        if alias in SQL_KW:
            alias = table
        src_tables[alias] = (schema, table)
    # 匹配 schema.table [alias]（已替换格式）
    for m in re.finditer(r'(?i)(?:from|join)\s+(\w+)\.(\w+)(?:\s+(\w+))?', sql_text):
        schema = m.group(1).lower()
        table = m.group(2).upper()
        alias = m.group(3).upper() if m.group(3) else table
        if alias in SQL_KW:
            alias = table
        # 不覆盖已有的 ${xxx_schema} 映射
        if alias not in src_tables:
            src_tables[alias] = (schema, table)
    src_pure_names = [v[1] for v in src_tables.values()]
    # 子查询别名映射，同时匹配两种schema格式
    for m in re.finditer(r'\)\s*(\w+)\s', sql_text):
        alias = m.group(1).upper()
        if alias in src_pure_names or alias in SQL_KW or len(alias) > 5:
            continue
        before = sql_text[max(0, m.start()-300):m.start()]
        # 同时匹配 ${xxx_schema}.table 和 schema.table
        from_matches = list(re.finditer(r'(?i)\bfrom\s+(?:\$\{(\w+?)_schema\}|(\w+))\.(\w+)', before))
        if from_matches:
            last_from = from_matches[-1]
            schema_val = last_from.group(1) or last_from.group(2)
            table_val = last_from.group(3)
            subquery_alias_map[alias] = (schema_val.lower(), table_val.upper())

    for schema, table, cols in into_blocks:
        for idx, item in enumerate(select_items):
            tgt_field = clean_sql_expr_field(cols[idx]) if idx < len(cols) else ''
            if not tgt_field:
                continue

            as_match = re.search(r'(?i)\bas\s+(\w+)\s*$', item)
            expr_clean = re.sub(r'--.*$', '', item).strip()
            expr_for_field = expr_clean[:as_match.start()].strip() if as_match else expr_clean

            # 常量值处理
            if _is_constant_expr(expr_for_field):
                all_lineage.append({
                    'tgt_table': table, 'tgt_schema': schema, 'tgt_field': tgt_field,
                    'src_table': '常量', 'src_schema': '#N/A', 'src_field': '-',
                    'script': script_path,
                })
                continue

            # 检测NVL/COALESCE多源表达式并展开
            nvl_sources = _extract_nvl_sources(expr_for_field)
            if nvl_sources:
                seen_sources = set()
                for alias_ref, field_name in nvl_sources:
                    alias_upper = alias_ref.upper()
                    field_clean = clean_sql_expr_field(clean_field_name(field_name.upper()))
                    if not field_clean or field_clean.lower().startswith('case'):
                        continue
                    src_schema_val = ''
                    src_table_val = ''
                    if alias_upper in src_tables:
                        src_schema_val, src_table_val = src_tables[alias_upper]
                    elif alias_upper in subquery_alias_map:
                        src_schema_val, src_table_val = subquery_alias_map[alias_upper]
                    else:
                        continue
                    if src_table_val == table:
                        continue
                    source_key = (src_schema_val, src_table_val, field_clean)
                    if source_key in seen_sources:
                        continue
                    seen_sources.add(source_key)
                    tgt_schema = schema
                    src_schema_final = src_schema_val if src_schema_val else _lookup_schema(src_table_val, schema_map, default_schema)
                    all_lineage.append({
                        'tgt_table': table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                        'src_table': src_table_val, 'src_schema': src_schema_final, 'src_field': field_clean,
                        'script': script_path,
                    })
                continue

            # 检测CASE WHEN表达式
            if re.search(r'(?i)\bCASE\b', expr_for_field):
                case_sources = _extract_case_sources(expr_for_field)
                if case_sources:
                    seen_sources = set()
                    for alias_ref, field_name in case_sources:
                        alias_upper = alias_ref.upper()
                        field_clean = clean_sql_expr_field(clean_field_name(field_name.upper()))
                        if not field_clean or field_clean.lower().startswith('case'):
                            continue
                        src_schema_val = ''
                        src_table_val = ''
                        if alias_upper in src_tables:
                            src_schema_val, src_table_val = src_tables[alias_upper]
                        elif alias_upper in subquery_alias_map:
                            src_schema_val, src_table_val = subquery_alias_map[alias_upper]
                        else:
                            continue
                        if src_table_val == table:
                            continue
                        source_key = (src_schema_val, src_table_val, field_clean)
                        if source_key in seen_sources:
                            continue
                        seen_sources.add(source_key)
                        tgt_schema = schema
                        src_schema_final = src_schema_val if src_schema_val else _lookup_schema(src_table_val, schema_map, default_schema)
                        all_lineage.append({
                            'tgt_table': table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                            'src_table': src_table_val, 'src_schema': src_schema_final, 'src_field': field_clean,
                            'script': script_path,
                        })
                    continue

            field_refs = re.findall(r'(\w+)\.(\w+)', expr_for_field)
            if field_refs:
                seen_sources = set()
                for alias_ref, field_name in field_refs:
                    alias_upper = alias_ref.upper()
                    field_clean = clean_sql_expr_field(clean_field_name(field_name.upper()))
                    if not field_clean or field_clean.lower().startswith('case'):
                        continue
                    src_schema_val = ''
                    src_table_val = ''
                    if alias_upper in src_tables:
                        src_schema_val, src_table_val = src_tables[alias_upper]
                    elif alias_upper in subquery_alias_map:
                        src_schema_val, src_table_val = subquery_alias_map[alias_upper]
                    else:
                        continue
                    if src_table_val == table:
                        continue
                    source_key = (src_schema_val, src_table_val, field_clean)
                    if source_key in seen_sources:
                        continue
                    seen_sources.add(source_key)
                    tgt_schema = schema
                    src_schema_final = src_schema_val if src_schema_val else _lookup_schema(src_table_val, schema_map, default_schema)
                    all_lineage.append({
                        'tgt_table': table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                        'src_table': src_table_val, 'src_schema': src_schema_final, 'src_field': field_clean,
                        'script': script_path,
                    })
                continue

            if as_match:
                src_field = clean_sql_expr_field(clean_field_name(as_match.group(1).upper()))
            else:
                parts = item.strip().split('.')
                src_field = clean_sql_expr_field(clean_field_name(parts[-1].strip().upper()))

            if not src_field or src_field.lower().startswith('case') or src_field == '*': continue
            if not tgt_field or len(tgt_field) > 50: continue

            src_table = ''
            src_schema = ''
            dot_parts = expr_clean.split('.')
            if len(dot_parts) >= 2:
                prefix = dot_parts[-2].strip().upper()
                if prefix in src_tables:
                    src_schema, src_table = src_tables[prefix]
                elif prefix in subquery_alias_map:
                    src_schema, src_table = subquery_alias_map[prefix]
                else:
                    src_table = prefix

            if not src_table and src_tables:
                first_alias = list(src_tables.keys())[0]
                src_schema, src_table = src_tables[first_alias]

            if src_table == table: continue

            tgt_schema = schema
            src_schema_final = src_schema if src_schema else _lookup_schema(src_table, schema_map, default_schema)

            all_lineage.append({
                'tgt_table': table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                'src_table': src_table, 'src_schema': src_schema_final, 'src_field': src_field,
                'script': script_path,
            })

    return all_lineage


def parse_insert_all(stmt, script_path, schema_map, default_schema,
                     tgt_schema_override=None, src_schema_overrides=None):
    """解析INSERT ALL语法（问题6修复）"""
    if src_schema_overrides is None:
        src_schema_overrides = {}

    all_lineage = []

    # 提取所有 INTO ${xxx_schema}.table (col1, col2, ...) 
    into_blocks = []
    for m in re.finditer(r'(?i)(?:when\s+\S+\s+then\s+)?into\s+(\w+)\.(\w+)\s*\(([^)]+)\)', stmt):
        schema = m.group(1).lower()
        table = m.group(2).upper()
        cols = [c.strip().upper() for c in m.group(3).split(',') if c.strip().upper() not in SQL_KW]
        into_blocks.append((schema, table, cols))

    if not into_blocks:
        # 也可能是 INTO schema.table (无列列表)
        for m in re.finditer(r'(?i)into\s+(\w+)\.(\w+)', stmt):
            into_blocks.append((m.group(1).lower(), m.group(2).upper(), []))

    # SELECT部分
    select_match = re.search(r'(?i)\bselect\b\s+(.*?)\s*\bfrom\b', stmt, re.DOTALL)
    if not select_match:
        return []
    select_text = select_match.group(1)

    select_items = []
    depth = 0
    current = ''
    for ch in select_text:
        if ch == '(': depth += 1; current += ch
        elif ch == ')': depth -= 1; current += ch
        elif ch == ',' and depth == 0:
            select_items.append(current.strip()); current = ''
        else: current += ch
    if current.strip(): select_items.append(current.strip())

    # 源表（含子查询别名解析）
    src_tables = {}
    subquery_alias_map = {}
    for m in re.finditer(r'(?i)(?:from|join)\s+\$\{(\w+?)_schema\}\.(\w+)(?:\s+(\w+))?', stmt):
        schema = m.group(1).lower()
        table = m.group(2).upper()
        alias = m.group(3).upper() if m.group(3) else table
        if alias in SQL_KW:
            alias = table
        src_tables[alias] = (schema, table)
    for m in re.finditer(r'(?i)(?:from|join)\s+(\w+)\.(\w+)(?:\s+(\w+))?', stmt):
        schema = m.group(1).lower()
        table = m.group(2).upper()
        alias = m.group(3).upper() if m.group(3) else table
        if alias in SQL_KW:
            alias = table
        if alias not in src_tables:
            src_tables[alias] = (schema, table)
    src_pure_names = [v[1] for v in src_tables.values()]
    for m in re.finditer(r'\)\s*(\w+)\s', stmt):
        alias = m.group(1).upper()
        if alias in src_pure_names or alias in SQL_KW or len(alias) > 5:
            continue
        before = stmt[max(0, m.start()-300):m.start()]
        from_matches = list(re.finditer(r'(?i)\bfrom\s+(\w+)\.(\w+)', before))
        if from_matches:
            last_from = from_matches[-1]
            subquery_alias_map[alias] = (last_from.group(1).lower(), last_from.group(2).upper())

    for schema, table, cols in into_blocks:
        for idx, item in enumerate(select_items):
            tgt_field = clean_sql_expr_field(cols[idx]) if idx < len(cols) else ''
            if not tgt_field:
                continue

            as_match = re.search(r'(?i)\bas\s+(\w+)\s*$', item)
            expr_clean = re.sub(r'--.*$', '', item).strip()
            expr_for_field = expr_clean[:as_match.start()].strip() if as_match else expr_clean

            field_refs = re.findall(r'(\w+)\.(\w+)', expr_for_field)
            if field_refs:
                seen_sources = set()
                for alias_ref, field_name in field_refs:
                    alias_upper = alias_ref.upper()
                    field_clean = clean_sql_expr_field(clean_field_name(field_name.upper()))
                    if not field_clean or field_clean.lower().startswith('case'):
                        continue
                    src_schema_val = ''
                    src_table_val = ''
                    if alias_upper in src_tables:
                        src_schema_val, src_table_val = src_tables[alias_upper]
                    elif alias_upper in subquery_alias_map:
                        src_schema_val, src_table_val = subquery_alias_map[alias_upper]
                    else:
                        continue
                    if src_table_val == table:
                        continue
                    source_key = (src_schema_val, src_table_val, field_clean)
                    if source_key in seen_sources:
                        continue
                    seen_sources.add(source_key)
                    tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(table, schema_map, default_schema)
                    if src_table_val in src_schema_overrides:
                        src_schema_final = src_schema_overrides[src_table_val]
                    else:
                        src_schema_final = src_schema_val if src_schema_val else _lookup_schema(src_table_val, schema_map, default_schema)
                    all_lineage.append({
                        'tgt_table': table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                        'src_table': src_table_val, 'src_schema': src_schema_final, 'src_field': field_clean,
                        'script': script_path,
                    })
                continue

            if as_match:
                src_field = clean_sql_expr_field(clean_field_name(as_match.group(1).upper()))
            else:
                parts = item.strip().split('.')
                src_field = clean_sql_expr_field(clean_field_name(parts[-1].strip().upper()))

            if not src_field or src_field.lower().startswith('case') or src_field == '*': continue
            if not tgt_field or len(tgt_field) > 50: continue

            src_table = ''
            src_schema = ''
            dot_parts = expr_clean.split('.')
            if len(dot_parts) >= 2:
                prefix = dot_parts[-2].strip().upper()
                if prefix in src_tables:
                    src_schema, src_table = src_tables[prefix]
                elif prefix in subquery_alias_map:
                    src_schema, src_table = subquery_alias_map[prefix]
                else:
                    src_table = prefix

            if not src_table and src_tables:
                first_alias = list(src_tables.keys())[0]
                src_schema, src_table = src_tables[first_alias]

            if src_table == table: continue

            tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(table, schema_map, default_schema)
            if src_table in src_schema_overrides:
                src_schema_final = src_schema_overrides[src_table]
            else:
                src_schema_final = _lookup_schema(src_table, schema_map, default_schema) if src_table else ''

            all_lineage.append({
                'tgt_table': table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                'src_table': src_table, 'src_schema': src_schema_final, 'src_field': src_field,
                'script': script_path,
            })

    return all_lineage


def parse_with_regex(stmt, script_path, schema_map, default_schema,
                     tgt_schema_override=None, src_schema_overrides=None):
    """正则方式提取字段级血缘"""
    if src_schema_overrides is None:
        src_schema_overrides = {}

    all_lineage = []

    tgt_match = re.search(r'(?i)insert\s+into\s+(\w+)\.(\w+)', stmt)
    if tgt_match:
        tgt_table = tgt_match.group(2).upper()
    else:
        tgt_match2 = re.search(r'(?i)insert\s+into\s+(\w+)', stmt)
        if tgt_match2:
            tgt_table = tgt_match2.group(1).upper()
        else:
            return []

    stmt_clean = re.sub(r'(?i)\bpartition\s+for\s*\([^)]*\)', '', stmt)

    insert_cols = extract_insert_column_list(stmt) or []
    select_match = re.search(r'(?i)\bselect\b\s+(.*?)\s*\bfrom\b', stmt, re.DOTALL)
    if not select_match:
        return []
    select_text = select_match.group(1)

    select_items = []
    depth = 0
    current = ''
    for ch in select_text:
        if ch == '(': depth += 1; current += ch
        elif ch == ')': depth -= 1; current += ch
        elif ch == ',' and depth == 0:
            select_items.append(current.strip()); current = ''
        else: current += ch
    if current.strip(): select_items.append(current.strip())

    # 源表 - 使用统一辅助函数（传入from_text以正确提取顶层FROM/JOIN表）
    from_match = re.search(r'(?i)\bfrom\b', stmt)
    from_text_val = stmt[from_match.start():] if from_match else None
    src_tables, anon_subquery_tables = _build_src_tables_with_subquery(stmt, from_text_val)

    for idx, item in enumerate(select_items):
        as_match = re.search(r'(?i)\bas\s+(\w+)\s*$', item)
        if as_match:
            alias = as_match.group(1).upper()
            expr = item[:as_match.start()].strip()
        else:
            parts = item.strip().split('.')
            alias = parts[-1].strip().upper()
            expr = item.strip()

        tgt_field = clean_sql_expr_field(insert_cols[idx]) if insert_cols and idx < len(insert_cols) else clean_sql_expr_field(alias)

        expr_clean = re.sub(r'--.*$', '', expr).strip()

        # 提取所有 alias.field 引用（支持复杂表达式如 nvl(t1.bal,0)-nvl(t2.bal,0)）
        field_refs = re.findall(r'(\w+)\.(\w+)', expr_clean)

        if not field_refs:
            # 无表前缀的字段名，取第一个源表
            simple_field = clean_sql_expr_field(clean_field_name(expr_clean.strip().upper()))
            if not simple_field or len(simple_field) > 50 or ' ' in simple_field: continue
            if simple_field.lower().startswith('case') or simple_field == '*' or _is_invalid_source_field(simple_field): continue
            # 常量表达式（字符串字面量、TO_DATE等）无源表，跳过
            if _is_constant_expr(expr_clean.strip()): continue
            if not tgt_field or len(tgt_field) > 50 or ' ' in tgt_field: continue
            src_schema_val = ''
            src_table_val = ''
            if src_tables:
                first_alias = list(src_tables.keys())[0]
                src_schema_val, src_table_val = src_tables[first_alias][0]
            if src_table_val == tgt_table: continue
            if src_table_val in src_schema_overrides:
                src_schema_val = src_schema_overrides[src_table_val]
            else:
                src_schema_val = _lookup_schema(src_table_val, schema_map, default_schema) if src_table_val else ''
            tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
            all_lineage.append({
                'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': simple_field,
                'script': script_path,
            })
            continue

        # 对每个 alias.field 引用生成血缘记录（子查询别名可能映射多个源表）
        for ref_alias, field_name in field_refs:
            alias_upper = ref_alias.upper()
            field_clean = clean_sql_expr_field(clean_field_name(field_name.upper()))
            if not field_clean or len(field_clean) > 50 or ' ' in field_clean: continue
            if field_clean.lower().startswith('case') or field_clean == '*': continue
            if not tgt_field or len(tgt_field) > 50 or ' ' in tgt_field: continue
            if alias_upper not in src_tables: continue
            for src_schema_val, src_table_val in src_tables[alias_upper]:
                if src_table_val == tgt_table: continue
                if src_table_val in src_schema_overrides:
                    src_schema_val = src_schema_overrides[src_table_val]
                else:
                    src_schema_val = _lookup_schema(src_table_val, schema_map, default_schema) if src_table_val else ''
                tgt_schema = tgt_schema_override if tgt_schema_override else _lookup_schema(tgt_table, schema_map, default_schema)
                all_lineage.append({
                    'tgt_table': tgt_table, 'tgt_schema': tgt_schema, 'tgt_field': tgt_field,
                    'src_table': src_table_val, 'src_schema': src_schema_val, 'src_field': field_clean,
                    'script': script_path,
                })

    return all_lineage


# ================================================================
# 源有效性判断 & 递归穿透（模块级函数，供外部导入）
# ================================================================
def is_valid_source(table, field):
    """判断源表.源字段是否为合法终端源（在valid_tables/valid_fields中）"""
    clean_field = clean_field_name(field)
    if table in valid_tables and clean_field in valid_fields:
        return True
    if table in valid_tables and clean_field in table_fields_set.get(table, set()):
        return True
    return False


def resolve_source(entry, tgt_index, max_depth=15, visited=None):
    """递归追溯源字段，返回所有可能的路径（一对多展开）"""
    if visited is None:
        visited = set()

    src_table = entry.get('src_table', '')
    src_field = entry.get('src_field', '')

    # 已是合法源，直接返回
    if is_valid_source(src_table, src_field):
        return [[dict(entry)]]

    # 深度限制或环路检测
    clean_src_key = f"{src_table}.{clean_field_name(src_field)}"
    if max_depth <= 0 or clean_src_key in visited:
        return [[dict(entry)]]

    visited = visited | {clean_src_key}  # 每个分支独立visited，避免跨分支干扰

    # 查找上游
    clean_src_field = clean_field_name(src_field)
    src_key = f"{src_table}.{clean_src_field}"
    if src_key not in tgt_index:
        src_key = f"{src_table}.{src_field}"

    if src_key not in tgt_index:
        # 自引用映射：如果源表=目标表，直接保留该映射（不穿透）
        tgt_table = entry.get('tgt_table', '')
        if src_table == tgt_table and src_table in valid_tables:
            return [[dict(entry)]]
        return [[dict(entry)]]

    # 收集所有有效上游条目（不再break，一对多展开）
    next_entries = []
    for up_entry in tgt_index[src_key]:
        new_src_table = up_entry['src_table']
        new_src_field = up_entry['src_field']
        if new_src_table == src_table and clean_field_name(new_src_field) == clean_src_field:
            continue
        # 保留自引用映射（目标表=源表），这是FULL JOIN累计值加工场景
        if new_src_table == entry.get('tgt_table', '') and new_src_field == entry.get('tgt_field', ''):
            next_entries.append(up_entry)
            continue
        # 防止日字段(_D)穿透到月/季/年字段(_M/_Q/_Y)的自引用映射
        entry_tgt_table = entry.get('tgt_table', '')
        entry_tgt_field = entry.get('tgt_field', '')
        if (new_src_table == entry_tgt_table and
            entry_tgt_field.endswith('_D') and
            (new_src_field.endswith('_M') or new_src_field.endswith('_Q') or new_src_field.endswith('_Y'))):
            continue
        next_entries.append(up_entry)

    if not next_entries:
        return [[dict(entry)]]

    # 对每个上游条目递归追溯，展开所有路径
    all_chains = []
    for up_entry in next_entries:
        next_entry = dict(entry)
        next_entry['src_table'] = up_entry['src_table']
        next_entry['src_field'] = up_entry['src_field']
        next_entry['src_schema'] = up_entry.get('src_schema', '')

        sub_chains = resolve_source(next_entry, tgt_index, max_depth - 1, visited)
        for sub_chain in sub_chains:
            all_chains.append([dict(entry)] + sub_chain)

    return all_chains if all_chains else [[dict(entry)]]


# ================================================================
# 执行解析
# ================================================================
def main():
    print("=" * 60)
    print("11个脚本字段级血缘解析")
    print("=" * 60)

    all_lineage = []
    for sp in TARGET_SCRIPTS:
        lineage, exchange_lin = parse_script(sp)
        all_lineage.extend(lineage)
        all_lineage.extend(exchange_lin)
        print(f"  {os.path.basename(sp)}: {len(lineage)}条 + exchange {len(exchange_lin)}条")

    # 去重
    unique_entries = set()
    deduped_raw = []
    for entry in all_lineage:
        key = (entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
               entry['src_table'], entry['src_schema'], entry['src_field'],
               entry['script'])
        if key not in unique_entries:
            unique_entries.add(key)
            deduped_raw.append(entry)

    print(f"\n  原始血缘: {len(all_lineage)}, 去重后: {len(deduped_raw)}")

    # 过滤常量映射（SYSDATE等系统变量和字面常量不属于任何表的字段，不应出现在血缘中）
    deduped_raw = [e for e in deduped_raw if e['src_table'] != '常量']
    print(f"  过滤常量映射后: {len(deduped_raw)}")

    # ================================================================
    # Sheet2: 目标过滤 + 源递归
    # ================================================================
    print(f"\n{'=' * 60}")
    print("Sheet2: 目标过滤 + 源递归")
    print("=" * 60)

    target_filtered = []
    for entry in deduped_raw:
        if entry['tgt_table'] in valid_tables and entry['tgt_field'] in valid_fields:
            target_filtered.append(entry)

    print(f"  目标过滤: {len(deduped_raw)} -> {len(target_filtered)}")

    # 构建索引（问题5修复：源字段清理SUM()后匹配）
    tgt_index = defaultdict(list)
    for entry in deduped_raw:
        key = f"{entry['tgt_table']}.{entry['tgt_field']}"
        tgt_index[key].append(entry)

    # 执行递归
    resolved_lineage = []
    trace_records = []
    unresolved_count = 0
    resolve_depth_dist = defaultdict(int)

    for entry in target_filtered:
        src_table = entry['src_table']
        src_field = entry['src_field']

        if is_valid_source(src_table, src_field):
            resolved_lineage.append(entry)
            resolve_depth_dist[0] += 1
            trace_records.append({
                'tgt_table': entry['tgt_table'], 'tgt_field': entry['tgt_field'],
                'src_table_orig': src_table, 'src_field_orig': src_field,
                'src_table_final': src_table, 'src_field_final': clean_field_name(src_field),
                'depth': 0, 'script': entry['script']
            })
        else:
            chains = resolve_source(entry, tgt_index)
            for chain in chains:
                final = chain[-1]
                final_src_table = final['src_table']
                final_src_field = final['src_field']

                result = dict(entry)
                result['src_table'] = final_src_table
                result['src_field'] = clean_field_name(final_src_field)
                result['src_schema'] = final['src_schema']
                resolved_lineage.append(result)

                depth = len(chain) - 1
                resolve_depth_dist[depth] += 1

                if not is_valid_source(final_src_table, final_src_field):
                    unresolved_count += 1

                path_parts = [f"{step['src_table']}.{step['src_field']}" for step in chain]
                trace_path = ' -> '.join(path_parts)

                trace_records.append({
                    'tgt_table': entry['tgt_table'], 'tgt_field': entry['tgt_field'],
                    'src_table_orig': src_table, 'src_field_orig': src_field,
                    'src_table_final': final_src_table, 'src_field_final': clean_field_name(final_src_field),
                    'depth': depth, 'script': entry['script'],
                    'trace_path': trace_path
                })

    # 去重
    unique2 = set()
    deduped_resolved = []
    for entry in resolved_lineage:
        key = (entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
               entry['src_table'], entry['src_schema'], entry['src_field'],
               entry['script'])
        if key not in unique2:
            unique2.add(key)
            deduped_resolved.append(entry)

    print(f"  递归解析: {len(target_filtered)} -> {len(deduped_resolved)}")
    print(f"  递归深度分布: {dict(sorted(resolve_depth_dist.items()))}")
    print(f"  源仍不在合法清单: {unresolved_count}")

    # ================================================================
    # 输出Excel（3个Sheet）
    # ================================================================
    print(f"\n{'=' * 60}")
    print("输出Excel")
    print("=" * 60)

    xlsx_path = os.path.join(OUTPUT_DIR, '指定脚本字段级血缘_全量_v4.xlsx')
    wb = openpyxl.Workbook()

    # Sheet1
    ws1 = wb.active
    ws1.title = 'Sheet1-含中间表'
    headers = ['目标表', '目标模式名', '目标字段', '源表', '源模式名', '源字段',
               '目标字段技术口径', '目标字段业务口径', '关联条件', '过滤条件', '子查询',
               '来源脚本路径', '目标表分组']
    ws1.append(headers)
    for entry in deduped_raw:
        ws1.append([entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
                    entry['src_table'], entry['src_schema'], entry['src_field'],
                    entry.get('tech_caliber', ''), entry.get('biz_caliber', ''),
                    entry.get('join_conditions', ''), entry.get('where_conditions', ''), entry.get('subqueries', ''),
                    entry['script'], entry['tgt_table']])
    for i, w in enumerate([35, 10, 25, 35, 10, 25, 60, 25, 60, 60, 60, 55, 20], 1):
        ws1.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    # Sheet2
    ws2 = wb.create_sheet(title='Sheet2-过滤递归后')
    headers2 = ['目标表', '目标模式名', '目标字段', '源表', '源模式名', '源字段', '来源脚本路径']
    ws2.append(headers2)
    for entry in deduped_resolved:
        ws2.append([entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
                    entry['src_table'], entry['src_schema'], entry['src_field'],
                    entry['script']])
    for i, w in enumerate([35, 10, 25, 35, 10, 25, 55], 1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    # Sheet3
    ws3 = wb.create_sheet(title='Sheet3-追溯路径')
    trace_headers = ['目标表', '目标字段', '源表(原始)', '源字段(原始)', '源表(最终)', '源字段(最终)', '追溯深度', '追溯路径', '来源脚本']
    ws3.append(trace_headers)
    for tr in trace_records:
        ws3.append([
            tr['tgt_table'], tr['tgt_field'],
            tr['src_table_orig'], tr['src_field_orig'],
            tr['src_table_final'], tr['src_field_final'],
            tr['depth'], tr.get('trace_path', ''), tr['script']
        ])
    for i, w in enumerate([25, 20, 30, 20, 30, 20, 10, 60, 50], 1):
        ws3.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save(xlsx_path)
    print(f"  已保存: {xlsx_path}")
    print(f"  Sheet1: {len(deduped_raw)}行 (含中间表)")
    print(f"  Sheet2: {len(deduped_resolved)}行 (过滤递归后)")
    print(f"  Sheet3: {len(trace_records)}行 (追溯路径)")


if __name__ == '__main__':
    main()
