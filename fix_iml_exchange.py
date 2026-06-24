#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
增量修复脚本：仅对 dml_hdw/iml/ 目录的脚本重新解析，
将结果合并到全量字段级血缘映射Excel中。
"""

import os
import sys
import time
import openpyxl
from collections import defaultdict

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "outputs")

sys.path.insert(0, PROJECT_ROOT)
from parse_11scripts import (
    parse_script, clean_field_name, resolve_source, is_valid_source
)
from field_lineage_parser_v2 import load_valid_tables_fields

valid_tables, valid_fields, table_fields_set = load_valid_tables_fields()

# ================================================================
# 1. 获取 dml_hdw/iml/ 目录下所有脚本
# ================================================================
iml_dir = os.path.join(PROJECT_ROOT, "dml_hdw", "iml")
iml_scripts = []
for f in sorted(os.listdir(iml_dir)):
    if f.endswith('.sql'):
        iml_scripts.append(f"dml_hdw/iml/{f}")

print(f"dml_hdw/iml/ 脚本数: {len(iml_scripts)}")

# ================================================================
# 2. 重新解析 dml_hdw/iml/ 脚本
# ================================================================
print("重新解析 dml_hdw/iml/ 脚本...")
iml_lineage = []
iml_exchange = []
iml_stats = {'ok': 0, 'fail': 0, 'errors': []}

start = time.time()
for idx, sp in enumerate(iml_scripts):
    if (idx + 1) % 100 == 0:
        print(f"  进度: {idx + 1}/{len(iml_scripts)}", flush=True)
    try:
        lineage, exchange_lin = parse_script(sp)
        iml_lineage.extend(lineage)
        iml_exchange.extend(exchange_lin)
        iml_stats['ok'] += 1
    except Exception as e:
        iml_stats['fail'] += 1
        iml_stats['errors'].append({'script': sp, 'error': str(e)[:200]})

elapsed = time.time() - start
print(f"解析完成: {elapsed:.1f}s, 成功: {iml_stats['ok']}, 失败: {iml_stats['fail']}")
print(f"  血缘: {len(iml_lineage)}条, exchange: {len(iml_exchange)}条")

# 合并
iml_lineage.extend(iml_exchange)

# ================================================================
# 3. 读取现有全量结果，移除旧的 dml_hdw/iml/ 数据，合并新数据
# ================================================================
print("\n读取现有全量结果...")
xlsx_path = os.path.join(OUTPUT_DIR, '全量字段级血缘映射.xlsx')
wb = openpyxl.load_workbook(xlsx_path)

# 读取Sheet1（含中间表）
ws1 = wb['Sheet1-含中间表']
headers = None
all_lineage = []
for i, row in enumerate(ws1.iter_rows(values_only=True)):
    if i == 0:
        headers = list(row)
        continue
    entry = {
        'tgt_table': row[0], 'tgt_schema': row[1], 'tgt_field': row[2],
        'src_table': row[3], 'src_schema': row[4], 'src_field': row[5],
        'script': row[6],
    }
    all_lineage.append(entry)

print(f"  现有Sheet1行数: {len(all_lineage)}")

# 移除旧的 dml_hdw/iml/ 数据
old_count = len(all_lineage)
all_lineage = [e for e in all_lineage if not (e['script'] and e['script'].startswith('dml_hdw/iml/'))]
removed = old_count - len(all_lineage)
print(f"  移除旧 dml_hdw/iml/ 数据: {removed}条")

# 添加新数据
all_lineage.extend(iml_lineage)
print(f"  添加新 dml_hdw/iml/ 数据: {len(iml_lineage)}条")
print(f"  合并后总数: {len(all_lineage)}条")

# ================================================================
# 4. 去重 + 过滤常量映射
# ================================================================
print("\n去重 + 过滤...")
unique_entries = set()
deduped_raw = []
for entry in all_lineage:
    key = (entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
           entry['src_table'], entry['src_schema'], entry['src_field'],
           entry['script'])
    if key not in unique_entries:
        unique_entries.add(key)
        deduped_raw.append(entry)

print(f"  去重后: {len(deduped_raw)}")

deduped_raw = [e for e in deduped_raw if e['src_table'] != '常量']
print(f"  过滤常量映射后: {len(deduped_raw)}")

# ================================================================
# 5. 目标过滤 + 源递归
# ================================================================
print("\n目标过滤 + 源递归...")
target_filtered = []
for entry in deduped_raw:
    if entry['tgt_table'] in valid_tables and entry['tgt_field'] in valid_fields:
        target_filtered.append(entry)

print(f"  目标过滤: {len(deduped_raw)} -> {len(target_filtered)}")

tgt_index = defaultdict(list)
for entry in deduped_raw:
    key = f"{entry['tgt_table']}.{entry['tgt_field']}"
    tgt_index[key].append(entry)

resolved_lineage = []
trace_records = []
unresolved_count = 0
resolve_depth_dist = defaultdict(int)

for idx, entry in enumerate(target_filtered):
    if (idx + 1) % 50000 == 0:
        print(f"  递归进度: {idx + 1}/{len(target_filtered)}", flush=True)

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
        chains = resolve_source(entry, tgt_index, max_depth=15)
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
# 6. 输出Excel
# ================================================================
print("\n输出Excel...")
wb_out = openpyxl.Workbook()

# Sheet1
ws1 = wb_out.active
ws1.title = 'Sheet1-含中间表'
h = ['目标表', '目标模式名', '目标字段', '源表', '源模式名', '源字段', '来源脚本路径']
ws1.append(h)
for entry in deduped_raw:
    ws1.append([entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
                entry['src_table'], entry['src_schema'], entry['src_field'],
                entry['script']])
for i, w in enumerate([35, 10, 25, 35, 10, 25, 55], 1):
    ws1.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

# Sheet2
ws2 = wb_out.create_sheet(title='Sheet2-过滤递归后')
ws2.append(h)
for entry in deduped_resolved:
    ws2.append([entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
                entry['src_table'], entry['src_schema'], entry['src_field'],
                entry['script']])
for i, w in enumerate([35, 10, 25, 35, 10, 25, 55], 1):
    ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

# Sheet3
ws3 = wb_out.create_sheet(title='Sheet3-追溯路径')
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

wb_out.save(xlsx_path)

total_elapsed = time.time() - start
print(f"\n已保存: {xlsx_path}")
print(f"  Sheet1: {len(deduped_raw)}行 (含中间表)")
print(f"  Sheet2: {len(deduped_resolved)}行 (过滤递归后)")
print(f"  Sheet3: {len(trace_records)}行 (追溯路径)")
print(f"总耗时: {total_elapsed:.1f}s ({total_elapsed/60:.1f}分钟)")
