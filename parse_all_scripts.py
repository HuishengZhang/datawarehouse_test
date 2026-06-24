#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全量脚本字段级血缘解析
从全量作业脚本映射报告中读取匹配成功的脚本清单，
使用增强版 parse_script() 进行字段级血缘解析，
输出3+1个Sheet的Excel报告。
"""

import os
import sys
import time
import signal
import openpyxl
from collections import defaultdict

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "outputs")
os.makedirs(OUTPUT_DIR, exist_ok=True)

sys.path.insert(0, PROJECT_ROOT)

from parse_11scripts import (
    parse_script, clean_field_name, clean_sql_expr_field,
    resolve_source, is_valid_source
)
from field_lineage_parser_v2 import load_valid_tables_fields

# 加载合法表/字段信息
valid_tables, valid_fields, table_fields_set = load_valid_tables_fields()

# ================================================================
# 1. 从映射报告中读取匹配成功的脚本清单
# ================================================================
print("=" * 60)
print("[步骤 1] 读取匹配脚本清单")
print("=" * 60)

report_path = os.path.join(OUTPUT_DIR, '全量作业脚本映射报告.xlsx')
wb_report = openpyxl.load_workbook(report_path, read_only=True)
ws_detail = wb_report['全量映射明细']

# 读取表头，确定列位置
header = None
col_idx = {}
for i, row in enumerate(ws_detail.iter_rows(values_only=True)):
    if i == 0:
        header = [str(c).strip() if c else '' for c in row]
        for j, h in enumerate(header):
            col_idx[h] = j
        continue
    break

# 收集唯一脚本路径
script_paths = set()
for i, row in enumerate(ws_detail.iter_rows(values_only=True)):
    if i == 0:
        continue
    match_type = str(row[col_idx.get('匹配方式', 4)]).strip() if row[col_idx.get('匹配方式', 4)] else ''
    script_path = str(row[col_idx.get('脚本路径', 3)]).strip() if row[col_idx.get('脚本路径', 3)] else ''
    if match_type not in ('no_sql', 'not_found', 'no_dir') and script_path:
        script_paths.add(script_path)

wb_report.close()

script_list = sorted(script_paths)
print(f"  匹配成功的唯一脚本数: {len(script_list)}")

# ================================================================
# 2. 批量解析
# ================================================================
print(f"\n{'=' * 60}")
print("[步骤 2] 批量字段级血缘解析")
print("=" * 60)

all_lineage = []
exchange_lineage_all = []
script_stats = {
    'total': len(script_list),
    'parsed_ok': 0,
    'parsed_fail': 0,
    'no_lineage': 0,
    'errors': [],
}
per_script_stats = []  # 每个脚本的统计

# 支持Ctrl+C优雅退出
interrupted = False
def signal_handler(sig, frame):
    global interrupted
    print(f"\n\n收到中断信号，正在保存已解析的结果...")
    interrupted = True
signal.signal(signal.SIGINT, signal_handler)

start_time = time.time()
for idx, sp in enumerate(script_list):
    if interrupted:
        break

    # 进度输出
    if (idx + 1) % 100 == 0 or idx == 0:
        elapsed = time.time() - start_time
        rate = (idx + 1) / elapsed if elapsed > 0 else 0
        remaining = (len(script_list) - idx - 1) / rate if rate > 0 else 0
        print(f"  进度: {idx + 1}/{len(script_list)} ({(idx + 1) * 100 / len(script_list):.1f}%) "
              f"已用时 {elapsed:.0f}s, 预估剩余 {remaining:.0f}s, "
              f"累计血缘 {len(all_lineage)} 条", flush=True)

    t0 = time.time()
    try:
        lineage, exchange_lin = parse_script(sp)
        elapsed_script = time.time() - t0

        lineage_count = len(lineage)
        exchange_count = len(exchange_lin)

        if lineage_count > 0 or exchange_count > 0:
            all_lineage.extend(lineage)
            exchange_lineage_all.extend(exchange_lin)
            script_stats['parsed_ok'] += 1
        else:
            script_stats['no_lineage'] += 1
            script_stats['parsed_ok'] += 1  # 解析成功但无血缘

        per_script_stats.append({
            'script': sp,
            'lineage_count': lineage_count,
            'exchange_count': exchange_count,
            'elapsed': elapsed_script,
            'status': 'ok',
        })

    except Exception as e:
        elapsed_script = time.time() - t0
        script_stats['parsed_fail'] += 1
        script_stats['errors'].append({'script': sp, 'error': str(e)[:200]})
        per_script_stats.append({
            'script': sp,
            'lineage_count': 0,
            'exchange_count': 0,
            'elapsed': elapsed_script,
            'status': 'error',
        })

elapsed_total = time.time() - start_time
print(f"\n  解析完成: {elapsed_total:.1f}s")
print(f"  成功: {script_stats['parsed_ok']}, 无血缘: {script_stats['no_lineage']}, "
      f"失败: {script_stats['parsed_fail']}")
print(f"  原始血缘: {len(all_lineage)} + exchange: {len(exchange_lineage_all)}")

# 合并exchange血缘
all_lineage.extend(exchange_lineage_all)

# ================================================================
# 3. 去重 + 过滤常量映射
# ================================================================
print(f"\n{'=' * 60}")
print("[步骤 3] 去重 + 过滤")
print("=" * 60)

unique_entries = set()
deduped_raw = []
for entry in all_lineage:
    key = (entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
           entry['src_table'], entry['src_schema'], entry['src_field'],
           entry['script'])
    if key not in unique_entries:
        unique_entries.add(key)
        deduped_raw.append(entry)

print(f"  原始血缘: {len(all_lineage)}, 去重后: {len(deduped_raw)}")

# 过滤常量映射
deduped_raw = [e for e in deduped_raw if e['src_table'] != '常量']
print(f"  过滤常量映射后: {len(deduped_raw)}")

# ================================================================
# 4. 目标过滤 + 源递归
# ================================================================
print(f"\n{'=' * 60}")
print("[步骤 4] 目标过滤 + 源递归")
print("=" * 60)

target_filtered = []
for entry in deduped_raw:
    if entry['tgt_table'] in valid_tables and entry['tgt_field'] in valid_fields:
        target_filtered.append(entry)

print(f"  目标过滤: {len(deduped_raw)} -> {len(target_filtered)}")

# 构建索引
tgt_index = defaultdict(list)
for entry in deduped_raw:
    key = f"{entry['tgt_table']}.{entry['tgt_field']}"
    tgt_index[key].append(entry)

# 执行递归
resolved_lineage = []
trace_records = []
unresolved_count = 0
resolve_depth_dist = defaultdict(int)

for idx, entry in enumerate(target_filtered):
    if (idx + 1) % 50000 == 0:
        print(f"  递归进度: {idx + 1}/{len(target_filtered)}")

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
# 5. 输出Excel
# ================================================================
print(f"\n{'=' * 60}")
print("[步骤 5] 输出Excel")
print("=" * 60)

xlsx_path = os.path.join(OUTPUT_DIR, '全量字段级血缘映射.xlsx')
wb = openpyxl.Workbook()

# Sheet1: 含中间表
ws1 = wb.active
ws1.title = 'Sheet1-含中间表'
headers = ['目标表', '目标模式名', '目标字段', '源表', '源模式名', '源字段', '来源脚本路径']
ws1.append(headers)
for entry in deduped_raw:
    ws1.append([entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
                entry['src_table'], entry['src_schema'], entry['src_field'],
                entry['script']])
for i, w in enumerate([35, 10, 25, 35, 10, 25, 55], 1):
    ws1.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

# Sheet2: 过滤递归后
ws2 = wb.create_sheet(title='Sheet2-过滤递归后')
ws2.append(headers)
for entry in deduped_resolved:
    ws2.append([entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
                entry['src_table'], entry['src_schema'], entry['src_field'],
                entry['script']])
for i, w in enumerate([35, 10, 25, 35, 10, 25, 55], 1):
    ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

# Sheet3: 追溯路径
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

# Sheet4: 解析统计
ws4 = wb.create_sheet(title='Sheet4-解析统计')
ws4.append(['脚本路径', '血缘条数', 'exchange条数', '耗时(秒)', '状态'])
for s in per_script_stats:
    ws4.append([s['script'], s['lineage_count'], s['exchange_count'],
                f"{s['elapsed']:.2f}", s['status']])
for i, w in enumerate([55, 12, 12, 12, 10], 1):
    ws4.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

# 汇总行
ws4.append([])
ws4.append(['汇总统计', '', '', '', ''])
ws4.append(['总脚本数', script_stats['total']])
ws4.append(['解析成功', script_stats['parsed_ok']])
ws4.append(['无血缘输出', script_stats['no_lineage']])
ws4.append(['解析失败', script_stats['parsed_fail']])
ws4.append(['总耗时(秒)', f"{elapsed_total:.1f}"])
ws4.append(['Sheet1行数', len(deduped_raw)])
ws4.append(['Sheet2行数', len(deduped_resolved)])
ws4.append(['Sheet3行数', len(trace_records)])

# 错误列表
if script_stats['errors']:
    ws4.append([])
    ws4.append(['解析错误列表', '', '', '', ''])
    ws4.append(['脚本路径', '错误信息', '', '', ''])
    for err in script_stats['errors'][:200]:
        ws4.append([err['script'], err['error'], '', '', ''])

wb.save(xlsx_path)

print(f"  已保存: {xlsx_path}")
print(f"  Sheet1: {len(deduped_raw)}行 (含中间表)")
print(f"  Sheet2: {len(deduped_resolved)}行 (过滤递归后)")
print(f"  Sheet3: {len(trace_records)}行 (追溯路径)")
print(f"  Sheet4: {len(per_script_stats)}行 (解析统计)")
print(f"\n{'=' * 60}")
print(f"全部完成! 总耗时: {elapsed_total:.1f}s ({elapsed_total/60:.1f}分钟)")
print(f"{'=' * 60}")
