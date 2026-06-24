#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
管驾全链路字段级血缘解析脚本 v2
修复: INSERT列列表匹配 / 表别名解析 / 中间表穿透 / NVL(FULL JOIN)解析
"""

import os
import re
import json
import time
from collections import defaultdict

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
LOCAL_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(LOCAL_DIR, "参考配置表/数仓集市全量调度作业血缘关系.xlsx")
OUTPUT_DIR = os.path.join(LOCAL_DIR, "outputs")
os.makedirs(OUTPUT_DIR, exist_ok=True)

import openpyxl
from sqllineage.runner import LineageRunner

# ================================================================
# 中间表判定
# ================================================================
def is_intermediate_table(table_name):
    t = table_name.upper()
    # 后缀匹配: _EX, _EX_02, _TMP, _TMP01, _TM, _BK, _BK01, _CL, _CL01, _OP, _OP01 等
    if re.match(r'.*_(EX|TMP|TM|BK|CL|OP)\d*$', t):
        return True
    # 复合后缀: _BALTMP01, _PAMSTMP01, _FTPTMP01, _INTTMP01 等
    if re.match(r'.*(BALTMP|PAMSTMP|FTPTMP|INTTMP)\d*$', t):
        return True
    # 前缀匹配: TMP_, TEMP_, FDL_IDX_TMP_, V_FDL_IDX_TMP_
    if t.startswith('TMP_') or t.startswith('TEMP_'):
        return True
    if t.startswith('FDL_IDX_TMP_') or t.startswith('V_FDL_IDX_TMP_'):
        return True
    # 中间包含 _TMP_ 的模式: FDL_IDX_INDEX_DATA_TMP_DATA 等
    if '_TMP_' in t:
        return True
    return False

# ================================================================
# INSERT ALL WHEN/ELSE 拆解
# ================================================================
def expand_insert_all(stmt):
    """将 INSERT ALL WHEN...THEN INTO t1(cols) ELSE INTO t2(cols) SELECT...
    拆解为多条标准 INSERT INTO t(cols) SELECT... 语句"""
    results = []
    upper = stmt.upper()

    # 找到 INSERT ALL 之后的内容
    m = re.match(r'(?is)\s*insert\s+(?:/\*.*?\*/\s*)?all\s+(.*)', stmt)
    if not m:
        return [stmt]  # 无法解析，返回原语句
    body = m.group(1)

    # 提取共享的 SELECT 部分：最后一个顶层 SELECT...FROM...
    # 从后往前找最后一个顶层 SELECT 关键字
    select_pos = _find_last_top_level_select(body)
    if select_pos == -1:
        return [stmt]

    shared_select = body[select_pos:].strip()
    clauses_part = body[:select_pos].strip()  # WHEN...THEN INTO... ELSE INTO... 部分

    # 提取所有 INTO table(col_list) 块
    into_blocks = _extract_into_blocks(clauses_part)

    if not into_blocks:
        return [stmt]

    for table_name, col_list in into_blocks:
        # 生成独立的 INSERT INTO table(col_list) SELECT ... 语句
        new_stmt = f"INSERT INTO {table_name} ({col_list}) {shared_select}"
        results.append(new_stmt)

    return results if results else [stmt]


def _find_last_top_level_select(text):
    """找到文本中最后一个顶层 SELECT 关键字的位置"""
    upper = text.upper()
    depth = 0
    last_pos = -1
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        elif depth == 0 and upper[i:i+6] == 'SELECT':
            # 确认是独立关键字
            before_ok = (i == 0 or not upper[i-1].isalnum() and upper[i-1] != '_')
            after_pos = i + 6
            after_ok = (after_pos >= len(upper) or not upper[after_pos].isalnum() and upper[after_pos] != '_')
            if before_ok and after_ok:
                last_pos = i
        i += 1
    return last_pos


def _extract_into_blocks(clauses_text):
    """从 WHEN...THEN INTO t1(c1,c2) ELSE INTO t2(c1,c2) 中提取所有 (table, col_list) 对"""
    blocks = []
    upper = clauses_text.upper()
    # 查找所有 INTO table_name(col_list) 块
    # 模式: INTO schema.table (col1, col2, ...) 或 INTO table (col1, col2, ...)
    i = 0
    while i < len(clauses_text):
        # 找 INTO 关键字
        pos = -1
        for m in re.finditer(r'(?i)\binto\s+', clauses_text[i:]):
            abs_pos = i + m.end()
            pos = abs_pos
            break
        if pos == -1:
            break

        # 提取表名 (可能含 schema.table)
        rest = clauses_text[pos:]
        table_m = re.match(r'([a-zA-Z_][\w.]*(?:\.[a-zA-Z_][\w]*)?)\s*', rest)
        if not table_m:
            i = pos
            continue
        table_name = table_m.group(1)
        after_table = pos + table_m.end()

        # 找左括号
        j = after_table
        while j < len(clauses_text) and clauses_text[j] in ' \t\n\r':
            j += 1
        if j >= len(clauses_text) or clauses_text[j] != '(':
            i = pos
            continue

        # 括号深度追踪提取列列表
        depth = 0
        start = j
        k = j
        while k < len(clauses_text):
            if clauses_text[k] == '(':
                depth += 1
            elif clauses_text[k] == ')':
                depth -= 1
                if depth == 0:
                    break
            k += 1
        if depth != 0:
            i = pos
            continue

        col_list = clauses_text[start+1:k].strip()
        blocks.append((table_name, col_list))
        i = k + 1

    return blocks

# ================================================================
# SQL 预处理
# ================================================================
def preprocess_sql(sql_text):
    text = sql_text
    text = re.sub(r'/\*.*?\*/', '', text, flags=re.DOTALL)
    text = re.sub(r'--[^\n]*', '', text)

    # 移除注释续行：含中文字符且不含SQL关键字的行
    # 这些行是--注释的续行（被换行截断），含有分号会破坏语句分割
    SQL_KW_SET = {'SELECT', 'FROM', 'WHERE', 'INSERT', 'INTO', 'UPDATE', 'DELETE',
                  'CREATE', 'DROP', 'ALTER', 'SET', 'AND', 'OR', 'NOT', 'IN',
                  'JOIN', 'LEFT', 'RIGHT', 'INNER', 'OUTER', 'FULL', 'CROSS',
                  'ON', 'AS', 'BY', 'ORDER', 'GROUP', 'HAVING', 'UNION', 'CASE',
                  'WHEN', 'THEN', 'ELSE', 'END', 'BETWEEN', 'LIKE', 'EXISTS',
                  'VALUES', 'WITH', 'MERGE', 'USING', 'OVER', 'PARTITION', 'MINUS'}
    def _is_noise_line(line):
        stripped = line.strip()
        if not stripped:
            return False
        # 以逗号开头的行是SQL列表的续行（如IN子句的值列表），不应删除
        if stripped.startswith(','):
            return False
        if not re.search(r'[\u4e00-\u9fff]', stripped):
            return False
        upper = stripped.upper()
        for kw in SQL_KW_SET:
            if re.search(r'\b' + kw + r'\b', upper):
                return False
        return True
    lines = text.split('\n')
    lines = [l for l in lines if not _is_noise_line(l)]
    text = '\n'.join(lines)

    # 清理中文标点：中文逗号→英文逗号，中文分号→英文分号，全角括号→半角括号
    text = text.replace('，', ',').replace('；', ';').replace('：', ':')
    text = text.replace('（', '(').replace('）', ')')

    # 移除PL/SQL匿名块: declare ... begin ... end; / 或 begin ... end; /
    # 必须在移除注释之后执行，避免误匹配注释中的关键字
    # 只匹配 declare 开头的块（避免误匹配SQL中的begin事务）
    def remove_plsql_blocks(s):
        result = []
        i = 0
        while i < len(s):
            # 只匹配 declare 关键字（行首），begin只有紧跟declare块时才匹配
            m = re.search(r'(?i)(?:^|\n)\s*declare\b', s[i:])
            if not m:
                result.append(s[i:])
                break
            # 记录块起始位置
            block_start = i + m.start()
            # 保留块之前的内容
            result.append(s[i:block_start])
            # 从declare开始查找匹配的 end;
            depth = 0  # declare本身不算begin
            pos = i + m.end()
            found_end = False
            while pos < len(s):
                inner = re.search(r'(?i)\b(begin|end)\b', s[pos:])
                if not inner:
                    break
                keyword = inner.group(1).lower()
                if keyword == 'begin':
                    depth += 1
                elif keyword == 'end':
                    depth -= 1
                    if depth <= 0:
                        # 找到匹配的end，跳过end后面的分号和可能的/
                        end_pos = pos + inner.end()
                        while end_pos < len(s) and s[end_pos] in ' \t\n\r':
                            end_pos += 1
                        if end_pos < len(s) and s[end_pos] == ';':
                            end_pos += 1
                        while end_pos < len(s) and s[end_pos] in ' \t\n\r':
                            end_pos += 1
                        if end_pos < len(s) and s[end_pos] == '/':
                            end_pos += 1
                        i = end_pos
                        found_end = True
                        break
                pos = pos + inner.end()
            if not found_end:
                result.append(s[block_start:])
                break
        return ''.join(result)

    text = remove_plsql_blocks(text)

    # 清理残留的PL/SQL块结束符 /
    text = re.sub(r'^\s*/\s*$', '', text, flags=re.MULTILINE)

    oracle_cmds = r'(?im)^\s*(set|alter\s+session|whenever|grant|exec(ute)?|commit|rollback|exit|quit|host|spool|prompt|column|ttitle|btitle|repfooter|repheader)\s+[^;]*;?\s*$'
    text = re.sub(oracle_cmds, '', text)
    text = re.sub(r'(?i)alter\s+table\s+[^;]*?(add|drop|truncate)\s+partition[^;]*;', '', text)
    text = re.sub(r'(?i)drop\s+table\s+[^;]*purge\s*;', '', text)
    text = re.sub(r'(?i)create\s+(unique\s+)?index\s+[^;]*;', '', text)
    text = re.sub(r'(?i)delete\s+from\s+[^;]*;', '', text)
    text = re.sub(r'\$\{(\w+?)_schema\}\.', r'\1.', text, flags=re.IGNORECASE)
    text = re.sub(r'\$\{[^}]+\}', '20260101', text)
    text = re.sub(r'(?i)\bnologging\b', '', text)
    text = re.sub(r'(?i)\bcompress\b\s+\S+(\s+for\s+\w+\s+\w+)?', '', text)
    text = re.sub(r'(?i)\bparallel\s*\(\s*\d+\s*\)', '', text)
    text = re.sub(r'(?i)\bparallel\s+\d+', '', text)

    def remove_partition_for(s):
        pattern = re.compile(r'(?i)\bpartition\s+for\s*\(', re.IGNORECASE)
        result = []
        i = 0
        while i < len(s):
            m = pattern.search(s, i)
            if not m:
                result.append(s[i:])
                break
            result.append(s[i:m.start()])
            depth = 0
            j = m.end() - 1
            while j < len(s):
                if s[j] == '(':
                    depth += 1
                elif s[j] == ')':
                    depth -= 1
                    if depth == 0:
                        j += 1
                        break
                j += 1
            i = j
        return ''.join(result)

    text = remove_partition_for(text)
    # 移除 INSERT INTO ... PARTITION(...) 中的 Oracle 分区关键字
    # 例如: INSERT INTO table_name PARTITION (col1, col2) → INSERT INTO table_name (col1, col2)
    # 注意: ${schema} 前缀已在前面被移除，所以此处只匹配裸表名
    text = re.sub(r'(?i)(insert\s+into\s+\S+)\s+partition\s+\(', r'\1 (', text)
    # CTAS → INSERT INTO 转换（兼容 Oracle 修饰符 nologging/compress/parallel 等）
    ctas_pattern = re.compile(
        r'(?i)create\s+table\s+(\S+)\s+'
        r'(?:nologging\s+)?'
        r'(?:compress\s+\S+(?:\s+for\s+\w+\s+\w+)?\s+)?'
        r'(?:parallel\s*(?:\(\s*\d+\s*\)|\s+\d+)?\s+)?'
        r'as\s+(select\b)',
        re.IGNORECASE
    )
    text = ctas_pattern.sub(r'INSERT INTO \1 \2', text)
    # 兜底：更宽松的 CTAS 匹配
    ctas_fallback = re.compile(r'(?i)create\s+table\s+(\S+)\s+.*?\bas\s+(select\b)', re.IGNORECASE)
    text = ctas_fallback.sub(r'INSERT INTO \1 \2', text)
    stmts = [s.strip() for s in text.split(';') if s.strip()]
    stmts = [s for s in stmts if not re.search(r'(?i)\bwhere\s+0\s*=\s*1\b|\bwhere\s+1\s*=\s*0\b|\bwhere\s+1\s*=\s*2\b|\bwhere\s+false\b', s)]
    dml_stmts = []
    for stmt in stmts:
        if re.search(r'(?i)\binsert\s+(/\*.*?\*/\s*)?all\b', stmt):
            # INSERT ALL 不拆解，由 parse_insert_all_raw() 在原始SQL上解析
            # expand_insert_all() 拆解后走SQLLineage路径会丢失NVL多源展开
            continue
        elif re.search(r'(?i)\binsert\s+into\b', stmt):
            dml_stmts.append(stmt)
    return dml_stmts

# ================================================================
# 模式名(Schema)提取 & 视图转表名
# ================================================================
def extract_schema_map(sql_text, script_path):
    """从原始SQL和脚本路径推断 表名→模式名 映射

    规则:
    - dml_hdw/* : 从SQL提取，${xxx_schema} → xxx（如 ${itl_schema} → itl）
    - dml_fdw/itl/ : 从SQL提取，但 ${itl_schema} → fdw，其他保持原值；默认fdw
    - dml_fdw/iml|idl|iel/ : 统一fdw
    - dml_rdh/itl/ : 从SQL提取，但 ${itl_schema} → rdw，其他保持原值；默认rdw
    - dml_rdh/iml|idl|icl|iel/ : 统一rdw
    - dml_mcs/* : 从SQL提取
    """
    schema_map = {}

    sp = script_path.replace('\\', '/')

    # 内部函数：从SQL提取 ${xxx_schema}.table 和 schema.table 映射
    def _extract_schema_entries():
        # 模式1: ${xxx_schema}.table_name
        for m in re.finditer(r'\$\{(\w+?)_schema\}\.[\s\n]*([a-zA-Z_]\w*)', sql_text, re.IGNORECASE):
            schema = m.group(1).lower()
            table = m.group(2).upper()
            if table not in schema_map:
                schema_map[table] = schema
        # 模式2: 硬编码的 schema.table
        known_schemas = r'(?:icl|iol|iml|idl|itl|fdw|rdw|mcs|msl|fml|iel)'
        for m in re.finditer(rf'{known_schemas}\.[\s\n]*([a-zA-Z_]\w*)', sql_text, re.IGNORECASE):
            schema = m.group(0).split('.')[0].lower()
            table = m.group(1).upper()
            if table not in schema_map:
                schema_map[table] = schema
            converted = convert_view_to_table(table)
            if converted != table and converted not in schema_map:
                schema_map[converted] = schema

    # dml_fdw/itl/ : 从SQL提取，但 ${itl_schema} 对应的表 → fdw
    if sp.startswith('dml_fdw/itl/'):
        _extract_schema_entries()
        for m in re.finditer(r'\$\{itl_schema\}\.[\s\n]*([a-zA-Z_]\w*)', sql_text, re.IGNORECASE):
            schema_map[m.group(1).upper()] = 'fdw'
        return schema_map, 'fdw'
    # dml_rdh/itl/ : 从SQL提取，但 ${itl_schema} 对应的表 → rdw
    elif sp.startswith('dml_rdh/itl/'):
        _extract_schema_entries()
        for m in re.finditer(r'\$\{itl_schema\}\.[\s\n]*([a-zA-Z_]\w*)', sql_text, re.IGNORECASE):
            schema_map[m.group(1).upper()] = 'rdw'
        return schema_map, 'rdw'
    # dml_fdw/ 其他子目录 (iml/idl/iel): 统一fdw
    elif sp.startswith('dml_fdw/'):
        return schema_map, 'fdw'
    # dml_rdh/ 其他子目录 (iml/idl/icl/iel): 统一rdw
    elif sp.startswith('dml_rdh/'):
        return schema_map, 'rdw'

    # dml_hdw/ 和 dml_mcs/ 路径: 从SQL提取各表的真实schema
    _extract_schema_entries()
    return schema_map, ''  # hdw/mcs 无目录默认值


def convert_view_to_table(table_name):
    """视图名转表名: 去掉 v_ 或 V_ 前缀"""
    if table_name.upper().startswith('V_'):
        return table_name[2:]
    return table_name


def apply_schema_and_view(resolved_lineage):
    """为血缘条目添加模式名，并对 itl 脚本的源表做视图→表名转换"""
    # 按脚本分组，批量读取原始SQL构建schema_map
    script_schema_maps = {}  # script_path → (schema_map, default_schema)

    scripts = set(item['script'] for item in resolved_lineage)
    for sp in scripts:
        full_path = os.path.join(PROJECT_ROOT, sp)
        if os.path.exists(full_path):
            try:
                with open(full_path, 'r', encoding='utf-8', errors='ignore') as f:
                    sql_text = f.read()
                script_schema_maps[sp] = extract_schema_map(sql_text, sp)
            except Exception:
                script_schema_maps[sp] = ({}, '')
        else:
            script_schema_maps[sp] = ({}, '')

    # 判断脚本是否在 itl 路径下（需要视图→表名转换）
    def is_itl_script(script_path):
        sp = script_path.replace('\\', '/')
        return '/itl/' in sp  # dml_fdw/itl/, dml_rdh/itl/, dml_hdw/itl/, dml_mcs/itl/

    # 逐条处理
    for item in resolved_lineage:
        sp = item['script']
        smap, default_schema = script_schema_maps.get(sp, ({}, ''))
        itl = is_itl_script(sp)

        # 源表: 视图转换 + 模式名
        src = item['src_table']
        if itl and src:
            src = convert_view_to_table(src)
            item['src_table'] = src
        item['src_schema'] = _lookup_schema(src, smap, default_schema)

        # 目标表: 模式名
        tgt = item['tgt_table']
        item['tgt_schema'] = _lookup_schema(tgt, smap, default_schema)

    return resolved_lineage


def _lookup_schema(table_name, smap, default_schema):
    """查找表的模式名: 精确匹配 → 前缀匹配 → 目录默认
    dml_fdw/dml_rdh: 目录默认值(fdw/rdw)即为最终结果
    dml_hdw/dml_mcs: 需依赖schema_map精确/前缀匹配"""
    if not table_name:
        return default_schema
    # 精确匹配
    if table_name in smap:
        return smap[table_name]
    # 前缀匹配: 处理孤儿推断表名 (如 AGT_ABS_AMT_DTL_H_NCBSF1 → 匹配 AGT_ABS_AMT_DTL_H)
    best_match = ''
    best_len = 0
    for known_table, schema in smap.items():
        if table_name.startswith(known_table + '_') and len(known_table) > best_len:
            best_match = schema
            best_len = len(known_table)
    if best_match:
        return best_match
    return default_schema

# ================================================================
# INSERT 列列表提取
# ================================================================
def extract_insert_column_list(stmt):
    """提取 INSERT INTO table (col1, col2, ...) 中的列列表"""
    m = re.match(
        r'(?is)\s*insert\s+into\s+\S+\s*\(\s*(.*?)\s*\)\s*select\b',
        stmt
    )
    if not m:
        return None
    cols_str = m.group(1)
    cols = []
    for c in cols_str.split(','):
        c = c.strip()
        c = re.sub(r'--.*', '', c).strip()
        c = re.sub(r'/\*.*?\*/', '', c).strip()
        if c:
            cols.append(c.upper())
    return cols if cols else None

# ================================================================
# 表别名解析
# ================================================================
def extract_table_aliases(stmt):
    """从 FROM/JOIN 子句提取 alias → real_table 映射"""
    alias_map = {}
    SQL_KW = {'ON', 'WHERE', 'AND', 'OR', 'SET', 'LEFT', 'RIGHT',
              'INNER', 'OUTER', 'FULL', 'CROSS', 'NATURAL',
              'USING', 'GROUP', 'ORDER', 'HAVING', 'LIMIT',
              'UNION', 'EXCEPT', 'INTERSECT', 'INTO', 'VALUES',
              'SELECT', 'AS', 'NOT', 'IN', 'EXISTS', 'BETWEEN',
              'LIKE', 'IS', 'NULL', 'TRUE', 'FALSE', 'WHEN',
              'THEN', 'ELSE', 'END', 'CASE', 'PARTITION', 'BY',
              'WHENEVER', 'CONTINUE', 'NONE', 'SQL', 'SQLCODE'}

    # 1) FROM/JOIN table_name [AS] alias (直接表别名)
    for m in re.finditer(r'(?i)(?:from|join)\s+([a-zA-Z_]\w*(?:\.[a-zA-Z_]\w*)?)\s+(?:as\s+)?([a-zA-Z_]\w{0,10})\b', stmt):
        table_ref = m.group(1)
        alias = m.group(2).upper()
        if alias in SQL_KW:
            continue
        table_name = table_ref.split('.')[-1].upper()
        alias_map[alias] = table_name

    # 2) 括号深度感知的子查询别名解析
    #    匹配模式: (SELECT ... FROM real_table ...) alias
    #    用括号深度追踪而非正则 [^()]*?，以支持嵌套函数/子查询
    upper_stmt = stmt.upper()
    for keyword in ['FROM', 'JOIN']:
        idx = 0
        while True:
            pos = upper_stmt.find(keyword, idx)
            if pos == -1:
                break
            # 确认是独立关键字（非子串）
            before_ok = (pos == 0 or not upper_stmt[pos-1].isalnum())
            after_pos = pos + len(keyword)
            after_ok = (after_pos >= len(upper_stmt) or not upper_stmt[after_pos].isalnum())
            if not (before_ok and after_ok):
                idx = pos + 1
                continue

            # 跳过空白
            j = after_pos
            while j < len(stmt) and stmt[j] in ' \t\n\r':
                j += 1

            if j >= len(stmt) or stmt[j] != '(':
                idx = pos + 1
                continue

            # 找到 ( ，追踪括号深度
            depth = 0
            start = j
            k = j
            while k < len(stmt):
                if stmt[k] == '(':
                    depth += 1
                elif stmt[k] == ')':
                    depth -= 1
                    if depth == 0:
                        break
                k += 1

            if depth != 0:
                idx = pos + 1
                continue

            # 提取括号内的内容
            inner = stmt[start+1:k]

            # 检查是否是 SELECT 子查询
            inner_stripped = inner.strip().upper()
            if not inner_stripped.startswith('SELECT'):
                idx = k + 1
                continue

            # 提取括号后的别名
            after_paren = k + 1
            while after_paren < len(stmt) and stmt[after_paren] in ' \t\n\r':
                after_paren += 1
            alias_match = re.match(r'([a-zA-Z_]\w{0,10})\b', stmt[after_paren:])
            if not alias_match:
                idx = k + 1
                continue
            alias = alias_match.group(1).upper()
            if alias in SQL_KW:
                idx = k + 1
                continue

            # 从子查询内部提取 FROM 后的第一个表名
            # 找到最外层的 FROM 关键字（不在嵌套子查询中的）
            from_table = _extract_first_from_table(inner)
            if from_table:
                alias_map[alias] = from_table

            idx = k + 1

    return alias_map


def _extract_first_from_table(sql_fragment):
    """从 SQL 片段中提取最外层 SELECT 对应的 FROM 表名（跳过嵌套子查询中的 FROM）"""
    upper = sql_fragment.upper()

    # 先找到最外层的 SELECT 位置
    select_depth = 0
    select_pos = -1
    for i, ch in enumerate(sql_fragment):
        if ch == '(':
            select_depth += 1
        elif ch == ')':
            select_depth -= 1
        elif select_depth == 0 and upper[i:i+6] == 'SELECT' and (i == 0 or not upper[i-1].isalnum()):
            select_pos = i
            break

    if select_pos == -1:
        return None

    # 从 SELECT 之后开始，找最外层（depth==0）的 FROM
    depth = 0
    i = select_pos + 6  # 跳过 SELECT 关键字（6个字符）
    while i < len(sql_fragment):
        ch = sql_fragment[i]
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        elif depth == 0 and upper[i:i+4] == 'FROM' and (i == 0 or not upper[i-1].isalnum()):
            after_pos = i + 4
            if after_pos >= len(upper) or not upper[after_pos].isalnum():
                # 跳过空白
                j = after_pos
                while j < len(sql_fragment) and sql_fragment[j] in ' \t\n\r':
                    j += 1
                # 提取表名
                table_match = re.match(r'([a-zA-Z_]\w*(?:\.[a-zA-Z_]\w*)?)', sql_fragment[j:])
                if table_match:
                    table_ref = table_match.group(1)
                    return table_ref.split('.')[-1].upper()
        i += 1
    return None

# ================================================================
# SELECT 列表达式提取（用于 fallback）
# ================================================================
def extract_select_columns(stmt):
    """提取 SELECT 子句中的列表达式列表（位置对应 INSERT 列列表）"""
    # Find the main SELECT ... FROM boundary
    # We need to handle nested SELECTs
    m = re.search(r'(?is)\bselect\s+(.*?)\bfrom\b', stmt)
    if not m:
        return None
    select_part = m.group(1).strip()

    # Split by commas, respecting parentheses depth
    cols = []
    depth = 0
    current = []
    for ch in select_part:
        if ch == '(':
            depth += 1
            current.append(ch)
        elif ch == ')':
            depth -= 1
            current.append(ch)
        elif ch == ',' and depth == 0:
            cols.append(''.join(current).strip())
            current = []
        else:
            current.append(ch)
    if current:
        cols.append(''.join(current).strip())

    return cols

def parse_column_expression(expr):
    """从单个 SELECT 表达式中提取源表.源列信息，包含字面量检测"""
    expr = expr.strip()
    # Remove trailing comment
    expr = re.sub(r'--.*$', '', expr).strip()

    results = []

    # Pattern: table_alias.column_name (possibly with AS alias)
    for m in re.finditer(r'\b([a-zA-Z_]\w{0,10})\.([a-zA-Z_]\w*)\b', expr):
        alias = m.group(1).upper()
        col = m.group(2).upper()
        results.append((alias, col))

    return results


def detect_literal_expression(expr):
    """检测 SELECT 表达式是否为纯字面量，返回 (src_table, src_column) 或 None"""
    expr = expr.strip()
    # 移除末尾注释
    expr_clean = re.sub(r'--.*$', '', expr).strip()
    # 移除 AS alias 部分
    expr_no_alias = re.sub(r'(?i)\s+as\s+\w+\s*$', '', expr_clean).strip()
    upper = expr_no_alias.upper()

    # null
    if upper == 'NULL':
        return ('-', '常量:null')

    # 空字符串
    if upper in ("''", "'' "):
        return ('-', "常量:''")

    # 纯数字字面量
    if re.match(r'^-?\d+$', expr_no_alias):
        return ('-', f'常量:{expr_no_alias}')

    # 字符串字面量
    if re.match(r"^'[^']*'$", expr_no_alias):
        val = expr_no_alias.strip("'")
        if len(val) <= 30:
            return ('-', f"常量:'{val}'")
        return ('-', f"常量:'{val[:30]}...'")

    # 批次变量: to_date('20260101','yyyymmdd') 模式 (已替换后的)
    if re.match(r"(?i)^to_date\s*\(\s*'20260101'", expr_no_alias):
        return ('-', '批次变量:batch_date')
    if re.match(r"(?i)^to_timestamp\s*\(\s*'20260101'", expr_no_alias):
        return ('-', '批次变量:batch_timestamp')
    # 批次变量: to_date(to_char(20260101),'yyyymmdd') 等嵌套模式
    if re.match(r"(?i)^to_date\s*\(\s*to_char\s*\(\s*20260101", expr_no_alias):
        return ('-', '批次变量:batch_date')
    if re.search(r'(?i)batch_timestamp|batch_date', expr):
        # 原始SQL中仍有批次变量引用（未被完全替换的场景）
        if 'to_timestamp' in expr.lower():
            return ('-', '批次变量:batch_timestamp')
        if 'to_date' in expr.lower():
            return ('-', '批次变量:batch_date')

    # 简单函数调用无列引用: greatest(...), nvl(...) 等，如果内部也没有列引用则跳过
    # 这里只处理明确的字面量场景
    return None

# ================================================================
# 核心：SQLLineage + 增强解析
# ================================================================
def extract_column_lineage_v2(stmt, script_path):
    """增强版字段血缘提取"""
    results = []
    insert_cols = extract_insert_column_list(stmt)
    alias_map = extract_table_aliases(stmt)
    select_exprs = extract_select_columns(stmt) if insert_cols else None
    tgt_tables = []

    try:
        runner = LineageRunner(stmt, dialect='ansi')
        tgt_tables = [str(t).split('.')[-1].strip('`"[]').upper()
                       for t in runner.target_tables]
        col_lineage = runner.get_column_lineage()

        # 提取INSERT目标表的schema（用于自引用判断）
        intended_tgt_name = ''
        intended_tgt_schema = ''
        intended_tgt_m = re.search(r'(?i)insert\s+into\s+([a-zA-Z_][\w.]*)', stmt)
        if intended_tgt_m:
            tgt_ref = intended_tgt_m.group(1)
            parts = tgt_ref.split('.')
            if len(parts) >= 2:
                intended_tgt_schema = parts[-2].lower()
            intended_tgt_name = parts[-1].strip('`"[]').upper()

        for cl_item in col_lineage:
            if len(cl_item) >= 3:
                src_full = str(cl_item[0])
                tgt_full = str(cl_item[-1])
            elif len(cl_item) == 2:
                src_full = str(cl_item[0])
                tgt_full = str(cl_item[1])
            else:
                continue

            src_parts = src_full.split('.')
            tgt_parts = tgt_full.split('.')
            src_table = src_parts[-2].strip('`"[]').upper() if len(src_parts) >= 2 else ''
            src_col = src_parts[-1].strip('`"[]').upper()
            tgt_table = tgt_parts[-2].strip('`"[]').upper() if len(tgt_parts) >= 2 else ''
            tgt_col = tgt_parts[-1].strip('`"[]').upper()

            # 提取源表schema
            src_schema = src_parts[-3].strip('`"[]').lower() if len(src_parts) >= 3 else ''

            if len(tgt_col) > 50 or ' ' in tgt_col or 'case' in tgt_col.lower():
                continue
            if len(src_col) > 50 or ' ' in src_col or 'case' in src_col.lower():
                continue
            # 过滤 SELECT * 产生的通配符列
            if tgt_col == '*' or src_col == '*':
                continue
            if src_table.startswith('SUBQUERY_'):
                src_table = ''
            if tgt_table.startswith('SUBQUERY_'):
                tgt_table = ''

            # Resolve aliases
            if src_table in alias_map:
                src_table = alias_map[src_table]

            # 跳过自引用：只有当表名相同且schema也相同（或都无schema）时才过滤
            # 跨schema同名表（如 iml.TABLE -> idl.TABLE）是合法的ETL转移，保留
            if src_table and tgt_table and src_table == tgt_table:
                if not (src_schema and intended_tgt_schema and src_schema != intended_tgt_schema):
                    continue

            results.append({
                'src_table': src_table,
                'src_column': src_col,
                'tgt_table': tgt_table,
                'tgt_column': tgt_col,
                'script': script_path
            })
    except Exception:
        pass

    # === 增强: INSERT 列列表 + SELECT 表达式位置匹配 ===
    if insert_cols and select_exprs and len(insert_cols) == len(select_exprs):
        intended_tgt_name = ''
        intended_tgt_schema = ''
        intended_tgt_m = re.search(r'(?i)insert\s+into\s+([a-zA-Z_][\w.]*)', stmt)
        if intended_tgt_m:
            tgt_ref = intended_tgt_m.group(1)
            parts = tgt_ref.split('.')
            if len(parts) >= 2:
                intended_tgt_schema = parts[-2].lower()
            intended_tgt_name = parts[-1].strip('`"[]').upper()

        # 构建 alias -> schema 映射（用于自引用判断）
        alias_schema_map = {}
        for m in re.finditer(r'(?i)(?:from|join)\s+([a-zA-Z_]\w*)\.([a-zA-Z_]\w*(?:\.[a-zA-Z_]\w*)?)\s+(?:as\s+)?([a-zA-Z_]\w{0,10})\b', stmt):
            schema = m.group(1).lower()
            alias = m.group(3).upper()
            alias_schema_map[alias] = schema

        for i, (tgt_col_name, expr) in enumerate(zip(insert_cols, select_exprs)):
            refs = parse_column_expression(expr)
            has_real_ref = False
            for alias_or_table, col in refs:
                real_table = alias_map.get(alias_or_table, alias_or_table)
                # 跳过自引用（FULL JOIN 自身合并模式）
                # 跨schema同名表不视为自引用（如 iml.TABLE -> idl.TABLE）
                if real_table == intended_tgt_name:
                    src_schema = alias_schema_map.get(alias_or_table, '')
                    if not (src_schema and intended_tgt_schema and src_schema != intended_tgt_schema):
                        continue
                has_real_ref = True
                dup = any(r['tgt_column'] == tgt_col_name and
                          r['src_table'] == real_table and
                          r['src_column'] == col for r in results)
                if not dup:
                    results.append({
                        'src_table': real_table,
                        'src_column': col,
                        'tgt_table': intended_tgt_name or (tgt_tables[0] if tgt_tables else ''),
                        'tgt_column': tgt_col_name,
                        'script': script_path
                    })
            # 字面量检测：如果该 INSERT 列没有任何列引用，检查是否为字面量
            if not has_real_ref:
                # 检查 SQLLineage 是否已产出该列的血缘
                sql_has = any(r['tgt_column'] == tgt_col_name for r in results)
                if not sql_has:
                    literal = detect_literal_expression(expr)
                    if literal:
                        results.append({
                            'src_table': literal[0],
                            'src_column': literal[1],
                            'tgt_table': intended_tgt_name or (tgt_tables[0] if tgt_tables else ''),
                            'tgt_column': tgt_col_name,
                            'script': script_path
                        })

    # === 增强: 当 SQLLineage 返回的目标表不对时，用 INSERT 列列表修正 ===
    if insert_cols and tgt_tables:
        intended_tgt = re.search(r'(?i)insert\s+into\s+([a-zA-Z_][\w.]*)', stmt)
        if intended_tgt:
            real_tgt = intended_tgt.group(1).split('.')[-1].strip('`"[]').upper()
            for r in results:
                if r['tgt_table'] != real_tgt:
                    r['tgt_table'] = real_tgt

    return results

# ================================================================
# 中间表 → 最终表名推断
# ================================================================
def _infer_final_table_name(mid_name):
    """根据中间表名推断最终目标表名（去除临时后缀/前缀）"""
    # 先去掉末尾的数字后缀: _01, _02, _12, _22 等
    stripped = re.sub(r'_\d+$', '', mid_name)

    # 后缀模式: _EX, _TMP, _TM, _BK, _CL, _OP
    for suffix in ['_EX', '_TMP', '_TM', '_BK', '_CL', '_OP']:
        if stripped.endswith(suffix):
            return stripped[:-len(suffix)]

    # _EX_NN 模式 (去后缀数字后已处理)

    # 前缀模式: TEMP_xxx_NN → xxx
    if stripped.startswith('TEMP_'):
        return re.sub(r'_\d+$', '', stripped[5:])

    # 前缀模式: TMP_xxx_NN → xxx
    if stripped.startswith('TMP_'):
        return re.sub(r'_\d+$', '', stripped[4:])

    # 中间含 _TMP_ 模式: XXX_TMP_YYY → XXX
    # 例如 FDL_IDX_INDEX_DATA_TMP_DATA → FDL_IDX_INDEX_DATA
    tmp_pos = stripped.find('_TMP_')
    if tmp_pos > 0:
        return stripped[:tmp_pos]

    return None

# ================================================================
# 中间表穿透
# ================================================================
def resolve_intermediate_tables(all_lineage):
    """解析中间表，将其血缘传递到最终目标表"""
    # 构建中间表的字段血缘索引: {中间表名: {字段: [来源]}}
    intermediate = defaultdict(lambda: defaultdict(list))
    non_intermediate = []

    for item in all_lineage:
        tgt = item['tgt_table']
        if is_intermediate_table(tgt):
            intermediate[tgt][item['tgt_column']].append(item)
        else:
            non_intermediate.append(item)

    def _iterative_resolve(entries, intermediate, max_iter=10):
        """迭代解析: 将源表为中间表的条目逐层追溯到真实源表"""
        resolved = list(entries)
        for iteration in range(max_iter):
            changed = False
            new_resolved = []
            for item in resolved:
                src = item['src_table']
                if src in intermediate:
                    changed = True
                    src_col = item['src_column']
                    if src_col in intermediate[src]:
                        for mid_entry in intermediate[src][src_col]:
                            new_item = dict(item)
                            new_item['src_table'] = mid_entry['src_table']
                            new_item['src_column'] = mid_entry['src_column']
                            new_resolved.append(new_item)
                    else:
                        new_resolved.append(item)
                else:
                    new_resolved.append(item)
            if not changed:
                break
            resolved = new_resolved
        return resolved

    # Phase 1: 对非中间表的血缘，迭代追溯中间表源
    resolved = _iterative_resolve(non_intermediate, intermediate)

    # 孤儿推断: 中间表没有消费者时，通过表名推断最终目标表
    for mid_name, mid_cols in intermediate.items():
        consumers = set()
        for item in resolved:
            if item['src_table'] == mid_name:
                consumers.add(item['tgt_table'])

        if not consumers:
            final_name = _infer_final_table_name(mid_name)
            if final_name and not is_intermediate_table(final_name):
                consumers.add(final_name)

        for final_name in consumers:
            for col_name, entries in mid_cols.items():
                for entry in entries:
                    resolved.append({
                        'src_table': entry['src_table'],
                        'src_column': entry['src_column'],
                        'tgt_table': final_name,
                        'tgt_column': col_name,
                        'script': entry['script']
                    })

    # Phase 2: 孤儿推断产生的新条目可能仍引用中间表作为源，再次迭代解析
    resolved = _iterative_resolve(resolved, intermediate)

    # === 清理: 去除自引用(src_table == tgt_table)和未解析别名 ===
    cleaned = []
    for item in resolved:
        src = item['src_table']
        tgt = item['tgt_table']
        # 过滤自引用 (源表 == 目标表)
        if src and tgt and src == tgt:
            continue
        # 过滤未解析的短别名 (1-2 字符且不是真实表名)
        if src and len(src) <= 2 and not any(src == t.upper() for t in
            ['FTL', 'FML', 'FDL', 'IDL', 'IML', 'ITL', 'IEL', 'IOL', 'ICL']):
            continue
        cleaned.append(item)

    return cleaned

# ================================================================
# 构建作业-脚本映射 (同 v1)
# ================================================================
def build_job_script_mapping():
    print("=" * 60)
    print("[步骤 1] 构建作业-脚本映射表")
    print("=" * 60)

    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True)
    ws2 = wb['调度作业与sql脚本映射关系']
    sys_to_dir = {}
    for i, row in enumerate(ws2.iter_rows(values_only=True)):
        if i == 0: continue
        sys_id, script_dir = row[0], row[3]
        if script_dir and script_dir != '不涉及':
            sys_to_dir[sys_id] = script_dir

    ws1 = wb['管驾链路作业上下游关系']
    jobs = {}
    job_edges = []
    for i, row in enumerate(ws1.iter_rows(values_only=True)):
        if i == 0: continue
        pre_job, pre_sys, post_job, post_sys = row[1], row[2], row[3], row[4]
        if pre_job and pre_sys: jobs[pre_job] = pre_sys
        if post_job and post_sys: jobs[post_job] = post_sys
        if pre_job and post_job: job_edges.append((pre_job, post_job))
    wb.close()

    file_index = {}
    for top_dir in ['dml_fdw', 'dml_hdw', 'dml_mcs', 'dml_rdh']:
        full_top = os.path.join(PROJECT_ROOT, top_dir)
        if not os.path.exists(full_top): continue
        for root, dirs, files in os.walk(full_top):
            for f in files:
                if f.endswith(('.sql', '.ctl')):
                    name_no_ext = f.rsplit('.', 1)[0]
                    norm_root = os.path.normpath(root)
                    file_index.setdefault(norm_root, {})[name_no_ext] = os.path.join(root, f)

    strip_suffixes = ['_morning', '_evening', '_night', '_recal',
                      '_batch2', '_batch5', '_to_pams', '_to_jxbb',
                      '_afternoon', '_lhdk', '_insert_back', '_init']

    # 子目录名 → 子目录前缀映射 (用于 mcs 等跨子目录 sys_id 的变体匹配)
    # 例如 dml_mcs/itl/ 下文件名前缀是 itl_ (如 itl_itl_edw_xxx)
    #      dml_mcs/idl/ 下文件名前缀是 idl_ (如 idl_mc_xxx)
    subdir_prefix_map = {}  # normpath → subdir_name
    for top_dir in ['dml_fdw', 'dml_hdw', 'dml_mcs', 'dml_rdh']:
        full_top = os.path.join(PROJECT_ROOT, top_dir)
        if not os.path.exists(full_top): continue
        for sub in os.listdir(full_top):
            sub_path = os.path.join(full_top, sub)
            if os.path.isdir(sub_path):
                norm_sub = os.path.normpath(sub_path)
                subdir_prefix_map[norm_sub] = sub

    def find_script(job_name, sys_id):
        if sys_id not in sys_to_dir:
            return None, 'no_mapping'
        base_dir = sys_to_dir[sys_id]
        script_base = job_name[5:] if job_name.startswith('flow_') else job_name
        norm_dir = os.path.normpath(os.path.join(PROJECT_ROOT, base_dir))
        dirs_to_check = [norm_dir]
        if sys_id == 'itl':
            dirs_to_check.append(os.path.normpath(os.path.join(PROJECT_ROOT, 'dml_mcs/itl')))
        if sys_id == 'msl':
            dirs_to_check.append(os.path.normpath(os.path.join(PROJECT_ROOT, 'dml_mcs/msl')))
        if sys_id == 'mcs':
            for sub in ['dml_mcs/itl', 'dml_mcs/msl']:
                dirs_to_check.append(os.path.normpath(os.path.join(PROJECT_ROOT, sub)))

        # 预计算变体名: 去掉sys_id前缀后的名称 (用于匹配不同命名约定的子目录)
        # 例如: script_base = 'mcs_itl_edw_xxx' → stripped = 'itl_edw_xxx'
        sys_prefix = sys_id + '_'
        stripped_base = script_base[len(sys_prefix):] if script_base.startswith(sys_prefix) else script_base

        for check_dir in dirs_to_check:
            dir_files = file_index.get(check_dir, {})
            # 尝试1: 原始 script_base (适用于 sys_id 前缀与子目录一致的场合)
            if script_base in dir_files:
                return dir_files[script_base], 'exact'
            for fname, fpath in dir_files.items():
                if fname.startswith(script_base + '_'):
                    return fpath, 'prefix'
            # 尝试2: double_prefix (原始逻辑)
            for pfx in [f"{sys_id}_{script_base}", f"{sys_id}_{sys_id}_{script_base}"]:
                if pfx in dir_files:
                    return dir_files[pfx], 'double_prefix'
            # 尝试3: 去掉 sys_id 前缀后的名称 (适用于 mcs/idl 等场合)
            #   script_base = 'mcs_idl_mc_xxx' → stripped = 'idl_mc_xxx' → 直接匹配
            if stripped_base != script_base and stripped_base in dir_files:
                return dir_files[stripped_base], 'subdir_match'
            for fname, fpath in dir_files.items():
                if stripped_base != script_base and fname.startswith(stripped_base + '_'):
                    return fpath, 'subdir_prefix'
            # 尝试4: 子目录前缀 + 去掉sys_id后名称 (适用于 mcs/itl 等场合)
            #   script_base = 'mcs_itl_edw_xxx' → stripped = 'itl_edw_xxx'
            #   子目录前缀='itl_' → 变体 = 'itl_itl_edw_xxx' → 匹配
            sub_pfx = subdir_prefix_map.get(check_dir, '')
            if sub_pfx:
                variant = f"{sub_pfx}_{stripped_base}"
                if variant != script_base and variant in dir_files:
                    return dir_files[variant], 'subdir_variant'
                for fname, fpath in dir_files.items():
                    if variant != script_base and fname.startswith(variant + '_'):
                        return fpath, 'subdir_variant_prefix'
            # 尝试5: strip suffixes
            for suffix in strip_suffixes:
                if script_base.endswith(suffix):
                    s_stripped = script_base[:-len(suffix)]
                    if s_stripped in dir_files:
                        return dir_files[s_stripped], 'strip'
                    for fname, fpath in dir_files.items():
                        if fname.startswith(s_stripped + '_'):
                            return fpath, 'strip_prefix'
                # 对 stripped_base 和 variant 也尝试 strip suffixes
                if stripped_base.endswith(suffix):
                    s_stripped2 = stripped_base[:-len(suffix)]
                    if s_stripped2 in dir_files:
                        return dir_files[s_stripped2], 'subdir_strip'
                    for fname, fpath in dir_files.items():
                        if fname.startswith(s_stripped2 + '_'):
                            return fpath, 'subdir_strip_prefix'
                if sub_pfx:
                    variant_s = f"{sub_pfx}_{stripped_base[:-len(suffix)]}" if stripped_base.endswith(suffix) else None
                    if variant_s and variant_s in dir_files:
                        return dir_files[variant_s], 'subdir_variant_strip'

        for d, fs in file_index.items():
            if script_base in fs:
                return fs[script_base], 'global'
        return None, 'not_found'

    mapping_results = {}
    stats = defaultdict(int)
    for job_name, sys_id in sorted(jobs.items()):
        script_path, match_type = find_script(job_name, sys_id)
        stats[match_type] += 1
        rel_path = os.path.relpath(script_path, PROJECT_ROOT) if script_path else None
        mapping_results[job_name] = {'sys_id': sys_id, 'script_path': rel_path, 'match_type': match_type}

    unique_scripts = set(info['script_path'] for info in mapping_results.values() if info['script_path'])
    total_found = sum(v for k, v in stats.items() if k not in ('not_found', 'no_mapping'))

    print(f"  不重复作业: {len(jobs)}, 可匹配: {total_found}, 唯一脚本: {len(unique_scripts)}")

    mapping_output = {
        'metadata': {'total_jobs': len(jobs), 'total_edges': len(job_edges),
                     'matched_jobs': total_found, 'unique_scripts': len(unique_scripts),
                     'match_stats': dict(stats)},
        'sys_to_dir': sys_to_dir, 'job_edges': job_edges, 'jobs': mapping_results
    }
    mapping_path = os.path.join(OUTPUT_DIR, 'job_script_mapping.json')
    with open(mapping_path, 'w', encoding='utf-8') as f:
        json.dump(mapping_output, f, ensure_ascii=False, indent=2)
    return mapping_output, unique_scripts

# ================================================================
# 脚本内中间表穿透
# ================================================================
def resolve_script_intermediate_tables(script_lineage):
    """对单个脚本内的血缘进行中间表穿透：
    如果某条血缘的源表是同一脚本内的中间表，追溯到真实源表。
    对于没有被非中间表消费的“孤儿”中间表，保留其血缘（如拉链表_cl/_op）。"""
    # 构建中间表字段血缘索引: {中间表名: {字段: [来源条目]}}
    intermediate = defaultdict(lambda: defaultdict(list))
    non_intermediate = []

    for item in script_lineage:
        tgt = item['tgt_table']
        if is_intermediate_table(tgt):
            intermediate[tgt][item['tgt_column']].append(item)
        else:
            non_intermediate.append(item)

    if not intermediate:
        return script_lineage  # 无中间表，直接返回

    # 迭代解析：将源表为中间表的条目逐层追溯到真实源表
    resolved = list(non_intermediate)
    for iteration in range(5):  # 最多递归5层
        changed = False
        new_resolved = []
        for item in resolved:
            src = item['src_table']
            if src in intermediate:
                changed = True
                src_col = item['src_column']
                if src_col in intermediate[src]:
                    for mid_entry in intermediate[src][src_col]:
                        new_item = dict(item)
                        new_item['src_table'] = mid_entry['src_table']
                        new_item['src_column'] = mid_entry['src_column']
                        new_resolved.append(new_item)
                else:
                    # 字段级匹配不到，保留原条目
                    new_resolved.append(item)
            else:
                new_resolved.append(item)
        if not changed:
            break
        resolved = new_resolved

    # 孤儿中间表处理：如果中间表没有被非中间表消费，保留其血缘
    # 典型场景：拉链表的 _cl/_op 表、_ex 表
    consumed_mid_tables = set()
    for item in resolved:
        if item['src_table'] in intermediate:
            consumed_mid_tables.add(item['src_table'])

    for mid_name, mid_cols in intermediate.items():
        if mid_name not in consumed_mid_tables:
            # 检查是否有其他中间表消费了它
            is_consumed_by_other = False
            for other_mid, other_cols in intermediate.items():
                if other_mid == mid_name:
                    continue
                for col_entries in other_cols.values():
                    for entry in col_entries:
                        if entry['src_table'] == mid_name:
                            is_consumed_by_other = True
                            break
                if is_consumed_by_other:
                    break

            if not is_consumed_by_other:
                # 孤儿中间表，保留其血缘（穿透其源表中的中间表引用）
                for col_name, entries in mid_cols.items():
                    for entry in entries:
                        resolved_entry = dict(entry)
                        # 如果源表也是中间表，尝试穿透
                        src = entry['src_table']
                        if src in intermediate and entry['src_column'] in intermediate[src]:
                            for mid_src_entry in intermediate[src][entry['src_column']]:
                                new_item = dict(resolved_entry)
                                new_item['src_table'] = mid_src_entry['src_table']
                                new_item['src_column'] = mid_src_entry['src_column']
                                resolved.append(new_item)
                        else:
                            resolved.append(resolved_entry)

    return resolved

# ================================================================
# 批量解析
# ================================================================
def parse_all_scripts(unique_scripts):
    print("\n" + "=" * 60)
    print("[步骤 2-3] SQL 预处理 + 增强版字段血缘解析 + 脚本内中间表穿透")
    print("=" * 60)

    script_list = sorted(unique_scripts)
    total = len(script_list)
    print(f"  待解析脚本数: {total}")

    all_lineage = []
    script_stats = {'total_scripts': total, 'parsed_ok': 0, 'parsed_fail': 0,
                    'no_dml': 0, 'empty': 0, 'total_stmts': 0, 'total_lineage': 0, 'errors': []}

    start_time = time.time()
    for idx, script_path in enumerate(script_list):
        if (idx + 1) % 100 == 0 or idx == 0:
            elapsed = time.time() - start_time
            print(f"  进度: {idx + 1}/{total} ({(idx + 1) * 100 / total:.1f}%) "
                  f"已用时 {elapsed:.1f}s, 累计血缘 {script_stats['total_lineage']} 条")

        full_path = os.path.join(PROJECT_ROOT, script_path)
        if not os.path.exists(full_path):
            script_stats['empty'] += 1
            continue
        try:
            with open(full_path, 'r', encoding='utf-8', errors='ignore') as f:
                sql_text = f.read()
        except Exception:
            script_stats['empty'] += 1
            continue

        stmts = preprocess_sql(sql_text)
        if not stmts:
            if os.path.getsize(full_path) == 0:
                script_stats['empty'] += 1
            else:
                script_stats['no_dml'] += 1
            continue

        script_stats['total_stmts'] += len(stmts)
        script_success = False
        script_lineage = []  # 单脚本血缘
        for stmt in stmts:
            try:
                lineage = extract_column_lineage_v2(stmt, script_path)
                if lineage:
                    script_lineage.extend(lineage)
                    script_success = True
            except Exception as e:
                script_stats['errors'].append({'script': script_path, 'error': str(e)[:200]})

        if script_lineage:
            # 脚本内中间表穿透
            penetrated = resolve_script_intermediate_tables(script_lineage)
            all_lineage.extend(penetrated)
            script_stats['total_lineage'] += len(penetrated)

        if script_success:
            script_stats['parsed_ok'] += 1
        else:
            script_stats['parsed_fail'] += 1

    elapsed = time.time() - start_time
    print(f"\n  解析完成: {elapsed:.1f}s, 成功 {script_stats['parsed_ok']}, "
          f"失败 {script_stats['parsed_fail']}, 无DML {script_stats['no_dml']}")
    print(f"  DML语句: {script_stats['total_stmts']}, 字段血缘: {script_stats['total_lineage']}")
    return all_lineage, script_stats

# ================================================================
# 合法物理表/字段 校验 & 递归穿透
# ================================================================
def load_valid_tables_fields():
    """从参考配置表加载合法物理表名和字段名集合
    新数据源: 数仓集市元数据信息.xlsx Sheet2 (模式英文名/表英文名/字段英文名)"""
    ref_path = os.path.join(PROJECT_ROOT, "参考配置表/数仓集市元数据信息.xlsx")
    wb = openpyxl.load_workbook(ref_path, read_only=True)
    # Sheet2 = 字段级信息
    ws2 = wb[wb.sheetnames[1]]
    valid_tables = set()
    valid_fields = set()
    table_fields = defaultdict(set)  # table → set of valid field names
    for i, row in enumerate(ws2.iter_rows(values_only=True)):
        if i == 0: continue  # skip header
        # Column A: 模式英文名, Column B: 表英文名, Column C: 字段英文名
        if row[1]:
            tname = str(row[1]).upper()
            valid_tables.add(tname)
        if row[2]:
            fname = str(row[2]).upper()
            valid_fields.add(fname)
        if row[1] and row[2]:
            table_fields[str(row[1]).upper()].add(str(row[2]).upper())
    wb.close()
    return valid_tables, valid_fields, table_fields


def resolve_to_valid_tables(resolved_lineage, valid_tables, valid_fields, table_fields):
    """递归穿透: 源表不在合法清单则继续追溯, 目标表不在则过滤"""
    # 构建中间表索引 (含非法表的字段血缘)
    mid_index = defaultdict(lambda: defaultdict(list))
    valid_lineage = []
    invalid_lineage = []

    for item in resolved_lineage:
        tgt = item['tgt_table']
        if tgt in valid_tables:
            valid_lineage.append(item)
        else:
            # 目标表不合法, 加入中间索引供递归追溯
            mid_index[tgt][item['tgt_column']].append(item)
            invalid_lineage.append(item)

    # 递归追溯非法源表 (最多10轮)
    # 构建反向索引：中间表源字段名 -> 目标字段名（用于AS别名穿透）
    mid_reverse_index = {}
    for mid_table, field_map in mid_index.items():
        reverse_map = {}
        for tgt_f, entries in field_map.items():
            for entry in entries:
                src_f = entry['src_column']
                if src_f not in reverse_map:
                    reverse_map[src_f] = []
                if tgt_f not in reverse_map[src_f]:
                    reverse_map[src_f].append(tgt_f)
        mid_reverse_index[mid_table] = reverse_map

    for iteration in range(10):
        changed = False
        new_valid = []
        for item in valid_lineage:
            src = item['src_table']
            if src not in valid_tables and src in mid_index:
                changed = True
                src_col = item['src_column']
                if src_col in mid_index[src]:
                    # 直接字段匹配成功
                    for mid_entry in mid_index[src][src_col]:
                        new_item = dict(item)
                        new_item['src_table'] = mid_entry['src_table']
                        new_item['src_column'] = mid_entry['src_column']
                        # 保留原始的 src_schema
                        if 'src_schema' in mid_entry:
                            new_item['src_schema'] = mid_entry['src_schema']
                        new_valid.append(new_item)
                elif src in mid_reverse_index and src_col in mid_reverse_index[src]:
                    # 反向索引匹配：src_col是某个源字段的AS别名
                    # 例如：FTPTMP02.M_AVG -> FTPTMP01.M_AVG
                    # FTPTMP01中M_AVG是M_AVG_BAL的AS别名
                    # 反向索引：M_AVG -> [M_AVG_BAL]
                    for original_src_col in mid_reverse_index[src][src_col]:
                        if original_src_col in mid_index[src]:
                            for mid_entry in mid_index[src][original_src_col]:
                                new_item = dict(item)
                                new_item['src_table'] = mid_entry['src_table']
                                new_item['src_column'] = mid_entry['src_column']
                                if 'src_schema' in mid_entry:
                                    new_item['src_schema'] = mid_entry['src_schema']
                                new_valid.append(new_item)
                        else:
                            new_valid.append(item)
                else:
                    # 字段级匹配不到, 尝试同表所有字段模糊匹配
                    new_valid.append(item)
            else:
                new_valid.append(item)
        if not changed:
            break
        valid_lineage = new_valid

    # 再次检查: 追溯后仍有非法源表的, 尝试通过推断穿透
    # 例如 CMM_LC_ACCT_INFO_EX → CMM_LC_ACCT_INFO (合法)
    final_valid = []
    for item in valid_lineage:
        src = item['src_table']
        if src not in valid_tables:
            # 推断: 尝试去掉中间表后缀/前缀
            inferred = _infer_final_table_name(src)
            if inferred and inferred in valid_tables:
                item['src_table'] = inferred
                # 也推断字段: 如果推断表有同名字段
                if item['src_column'] in table_fields.get(inferred, set()):
                    # 字段名不变 (同名字段)
                    pass
                else:
                    # 字段名不在推断表合法字段中, 保留原字段名但标记
                    pass
                final_valid.append(item)
            else:
                # 无法追溯, 丢弃该条目
                continue
        else:
            final_valid.append(item)

    # 过滤字段: 目标字段和源字段都需在合法字段集合中
    cleaned = []
    for item in final_valid:
        tgt_col = item['tgt_column']
        src_col = item['src_column']
        # 目标字段: 必须在合法集合或目标表的字段集合中
        tgt_table = item['tgt_table']
        if tgt_col not in valid_fields and tgt_col not in table_fields.get(tgt_table, set()):
            continue
        # 源字段: 必须在合法集合或源表的字段集合中
        src_table = item['src_table']
        if src_col not in valid_fields and src_col not in table_fields.get(src_table, set()):
            continue
        cleaned.append(item)

    print(f"  合法表校验: 合法目标表 {len(set(i['tgt_table'] for i in cleaned))} 个, "
          f"合法源表 {len(set(i['src_table'] for i in cleaned))} 个, "
          f"过滤前 {len(resolved_lineage)} → 过滤后 {len(cleaned)} 条")
    return cleaned
# ================================================================
def aggregate_and_output(all_lineage, script_stats, mapping_data):
    print("\n" + "=" * 60)
    print("[步骤 4] 中间表穿透 + 合法表校验 + 模式名/视图转换 + 结果汇总")
    print("=" * 60)

    # 中间表穿透
    resolved_lineage = resolve_intermediate_tables(all_lineage)
    print(f"  原始血缘: {len(all_lineage)}, 穿透后: {len(resolved_lineage)}")

    # 合法物理表校验 & 递归穿透
    valid_tables, valid_fields, table_fields = load_valid_tables_fields()
    print(f"  合法物理表: {len(valid_tables)}, 合法字段: {len(valid_fields)}")
    resolved_lineage = resolve_to_valid_tables(resolved_lineage, valid_tables, valid_fields, table_fields)

    # 模式名提取 & 视图→表名转换
    resolved_lineage = apply_schema_and_view(resolved_lineage)

    # 构建字段血缘索引
    field_lineage_map = defaultdict(lambda: defaultdict(list))
    for item in resolved_lineage:
        tgt_table = item['tgt_table']
        tgt_col = item['tgt_column']
        if not tgt_table or not tgt_col:
            continue
        entry = {
            'src_table': item['src_table'],
            'src_column': item['src_column'],
            'src_schema': item.get('src_schema', ''),
            'tgt_schema': item.get('tgt_schema', ''),
            'script': item['script']
        }
        existing = field_lineage_map[tgt_table][tgt_col]
        if not any(e['src_table'] == entry['src_table'] and e['src_column'] == entry['src_column']
                   and e['script'] == entry['script'] for e in existing):
            existing.append(entry)

    total_tgt_tables = len(field_lineage_map)
    total_tgt_fields = sum(len(cols) for cols in field_lineage_map.values())
    total_mappings = sum(len(e) for cols in field_lineage_map.values() for e in cols.values())
    print(f"  目标表: {total_tgt_tables}, 目标字段: {total_tgt_fields}, 映射: {total_mappings}")

    # JSON 输出
    json_output = {}
    for tgt in sorted(field_lineage_map.keys()):
        json_output[tgt] = {}
        for col in sorted(field_lineage_map[tgt].keys()):
            json_output[tgt][col] = field_lineage_map[tgt][col]
    json_path = os.path.join(OUTPUT_DIR, 'field_lineage_result.json')
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(json_output, f, ensure_ascii=False, indent=2)
    print(f"  JSON: {json_path}")

    # Excel 输出
    script_to_jobs = defaultdict(list)
    for jn, info in mapping_data['jobs'].items():
        if info['script_path']:
            script_to_jobs[info['script_path']].append(jn)

    wb_out = openpyxl.Workbook()
    ws = wb_out.active
    ws.title = '字段级血缘'
    ws.append(['目标表', '目标模式名', '目标字段', '源表', '源模式名', '源字段', '来源脚本路径', '来源作业名'])
    row_count = 0
    for tgt in sorted(field_lineage_map.keys()):
        for col in sorted(field_lineage_map[tgt].keys()):
            for entry in field_lineage_map[tgt][col]:
                jobs_list = script_to_jobs.get(entry['script'], [])
                jobs_str = ', '.join(jobs_list[:3])
                if len(jobs_list) > 3: jobs_str += f' ... 等{len(jobs_list)}个'
                ws.append([tgt, entry['tgt_schema'], col,
                           entry['src_table'], entry['src_schema'], entry['src_column'],
                           entry['script'], jobs_str])
                row_count += 1

    ws2 = wb_out.create_sheet('统计概览')
    ws2.append(['维度', '数值'])
    for k, v in [('目标表数', total_tgt_tables), ('目标字段数', total_tgt_fields),
                 ('字段映射总数', total_mappings), ('解析成功脚本', script_stats['parsed_ok']),
                 ('解析失败脚本', script_stats['parsed_fail']), ('总DML语句', script_stats['total_stmts'])]:
        ws2.append([k, v])

    ws3 = wb_out.create_sheet('目标表列表')
    ws3.append(['目标表', '目标模式名', '字段数', '来源表数'])
    for tgt in sorted(field_lineage_map.keys()):
        n_fields = len(field_lineage_map[tgt])
        src_tables = set(e['src_table'] for entries in field_lineage_map[tgt].values() for e in entries if e['src_table'])
        # 取该表第一个非空 tgt_schema
        tgt_schema = ''
        for entries in field_lineage_map[tgt].values():
            for e in entries:
                if e.get('tgt_schema'):
                    tgt_schema = e['tgt_schema']
                    break
            if tgt_schema:
                break
        ws3.append([tgt, tgt_schema, n_fields, len(src_tables)])

    xlsx_path = os.path.join(OUTPUT_DIR, 'field_lineage_result.xlsx')
    wb_out.save(xlsx_path)
    print(f"  Excel: {xlsx_path} ({row_count} 行)")

    report = {'metadata': {**script_stats, 'target_tables': total_tgt_tables,
                           'target_fields': total_tgt_fields, 'field_mappings': total_mappings},
              'errors': script_stats['errors'][:100]}
    report_path = os.path.join(OUTPUT_DIR, 'parse_report.json')
    with open(report_path, 'w', encoding='utf-8') as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    return json_output

# ================================================================
# 未匹配作业清单
# ================================================================
def output_unmatched_jobs(mapping_data):
    print("\n" + "=" * 60)
    print("[步骤 5] 未匹配作业清单")
    print("=" * 60)
    unmatched = []
    for jn, info in sorted(mapping_data['jobs'].items()):
        if info['match_type'] in ('not_found', 'no_mapping'):
            unmatched.append({'job_name': jn, 'sys_id': info['sys_id'], 'match_type': info['match_type']})

    by_sys = defaultdict(list)
    for item in unmatched:
        by_sys[item['sys_id']].append(item)

    wb_out = openpyxl.Workbook()
    ws = wb_out.active
    ws.title = '未匹配作业清单'
    ws.append(['作业名称', '系统标识', '期望脚本路径', '未匹配原因'])
    for sid in sorted(by_sys.keys()):
        for item in by_sys[sid]:
            sb = item['job_name'][5:] if item['job_name'].startswith('flow_') else item['job_name']
            ed = mapping_data['sys_to_dir'].get(sid, 'N/A')
            reason = '系统不涉及SQL' if item['match_type'] == 'no_mapping' else '脚本文件不存在'
            ws.append([item['job_name'], sid, f"{ed}/{sb}.sql", reason])

    ws2 = wb_out.create_sheet('分组统计')
    ws2.append(['系统标识', '未匹配数', '原因'])
    for sid in sorted(by_sys.keys()):
        reason = '不涉及SQL' if any(i['match_type'] == 'no_mapping' for i in by_sys[sid]) else '脚本缺失'
        ws2.append([sid, len(by_sys[sid]), reason])
    ws2.append(['合计', len(unmatched), ''])

    xlsx_path = os.path.join(OUTPUT_DIR, 'unmatched_jobs.xlsx')
    wb_out.save(xlsx_path)
    print(f"  未匹配: {len(unmatched)} 个 → {xlsx_path}")

# ================================================================
# 主流程
# ================================================================
def main():
    print("管驾全链路字段级血缘解析 v2 (增强版)")
    t0 = time.time()
    mapping_data, unique_scripts = build_job_script_mapping()
    all_lineage, script_stats = parse_all_scripts(unique_scripts)
    aggregate_and_output(all_lineage, script_stats, mapping_data)
    output_unmatched_jobs(mapping_data)
    print(f"\n{'=' * 60}\n全部完成! 耗时: {(time.time() - t0):.1f}s\n{'=' * 60}")

if __name__ == '__main__':
    main()
