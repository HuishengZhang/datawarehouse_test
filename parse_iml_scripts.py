#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
IML系统域脚本字段级血缘解析
- 从"outputs/全量调度作业字段级血缘.xlsx"Sheet1中筛选B列系统域为"iml"的脚本
- 使用最新解析逻辑（含CTE、REPLACE、子查询、常量过滤、嵌套子查询、FROM(无空格修复）重新解析
- 输出3个Sheet的Excel映射文档
"""

import os, sys, time
from collections import defaultdict
import openpyxl

sys.stdout.reconfigure(line_buffering=True)

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'outputs')
os.makedirs(OUTPUT_DIR, exist_ok=True)

sys.path.insert(0, PROJECT_ROOT)
from parse_11scripts import (
    parse_script, is_valid_source, resolve_source, clean_field_name
)


def collect_iml_scripts():
    """从全量调度作业Excel中读取B列系统域为iml的脚本路径"""
    xlsx_path = os.path.join(OUTPUT_DIR, '全量调度作业字段级血缘.xlsx')
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)

    # Sheet1名称带尾部空格
    ws = wb[wb.sheetnames[0]]

    iml_scripts = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        domain = row[1] if len(row) > 1 else None
        script_path = row[4] if len(row) > 4 else None
        if domain == 'iml' and script_path:
            iml_scripts.add(script_path)

    wb.close()
    return sorted(iml_scripts)


def main():
    start_time = time.time()
    print("=" * 60)
    print("IML系统域脚本字段级血缘解析")
    print("=" * 60)

    # 1. 收集iml脚本
    scripts = collect_iml_scripts()
    print(f"\n[1/4] 从Excel中筛选到 {len(scripts)} 个iml脚本")

    # 2. 解析每个脚本
    print(f"\n[2/4] 开始解析...")
    all_lineage = []
    success_count = 0
    fail_count = 0
    fail_scripts = []

    for idx, sp in enumerate(scripts, 1):
        try:
            lineage, exchange_lin = parse_script(sp)
            all_lineage.extend(lineage)
            all_lineage.extend(exchange_lin)
            success_count += 1
            if idx % 50 == 0 or idx == len(scripts):
                elapsed = time.time() - start_time
                print(f"  进度: {idx}/{len(scripts)} ({idx*100//len(scripts)}%) "
                      f"成功:{success_count} 失败:{fail_count} 耗时:{elapsed:.0f}s")
        except Exception as e:
            fail_count += 1
            fail_scripts.append((sp, str(e)[:200]))
            print(f"  [FAIL] {sp}: {str(e)[:100]}")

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

    # 过滤常量映射
    deduped_raw = [e for e in deduped_raw if e['src_table'] != '常量']
    print(f"  过滤常量映射后: {len(deduped_raw)}")

    # 3. Sheet2: 目标过滤 + 源递归
    print(f"\n[3/4] 目标过滤 + 源递归...")
    from parse_11scripts import valid_tables, valid_fields, table_fields_set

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

    # 4. 输出Excel
    print(f"\n[4/4] 输出Excel...")
    xlsx_path = os.path.join(OUTPUT_DIR, 'IML系统域脚本字段级血缘.xlsx')
    wb = openpyxl.Workbook()

    # Sheet1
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

    # Sheet2
    ws2 = wb.create_sheet(title='Sheet2-过滤递归后')
    ws2.append(headers)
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
    elapsed = time.time() - start_time
    print(f"\n  已保存: {xlsx_path}")
    print(f"  Sheet1: {len(deduped_raw)}行 (含中间表)")
    print(f"  Sheet2: {len(deduped_resolved)}行 (过滤递归后)")
    print(f"  Sheet3: {len(trace_records)}行 (追溯路径)")
    print(f"  解析成功: {success_count}, 失败: {fail_count}")
    if fail_scripts:
        print(f"  失败脚本:")
        for sp, err in fail_scripts:
            print(f"    {sp}: {err}")
    print(f"\n  耗时: {elapsed:.1f}秒 ({elapsed/60:.1f}分钟)")
    print("=" * 60)


if __name__ == '__main__':
    main()
