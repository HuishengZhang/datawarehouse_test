#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
增量追加血缘解析脚本
- 读取"outputs/待补充解析作业.xlsx"中的作业和脚本路径
- 跳过已解析的脚本，只解析新增脚本
- 将结果追加到"outputs/全量调度作业字段级血缘.xlsx"
"""

import os, sys, time
from collections import defaultdict, Counter
import openpyxl

sys.stdout.reconfigure(line_buffering=True)

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'outputs')
OUTPUT_XLSX = os.path.join(OUTPUT_DIR, '全量调度作业字段级血缘.xlsx')
PENDING_XLSX = os.path.join(OUTPUT_DIR, '待补充解析作业.xlsx')

sys.path.insert(0, PROJECT_ROOT)
from parse_11scripts import parse_script


def load_pending_jobs():
    """读取待补充解析作业Excel"""
    wb = openpyxl.load_workbook(PENDING_XLSX, read_only=True)
    ws = wb[wb.sheetnames[0]]
    job_script_map = {}  # job_name -> script_path
    for row in ws.iter_rows(min_row=2, values_only=True):
        job_name = str(row[1]).strip() if row[1] else ''
        script_path = str(row[2]).strip() if row[2] else ''
        if job_name and script_path:
            job_script_map[job_name] = script_path
    wb.close()
    return job_script_map


def load_already_parsed_scripts():
    """从现有输出文件中读取已解析的脚本路径集合"""
    if not os.path.isfile(OUTPUT_XLSX):
        return set()
    wb = openpyxl.load_workbook(OUTPUT_XLSX, read_only=True)
    ws = wb['字段级血缘']
    parsed_scripts = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        script = str(row[6]).strip() if row[6] else ''
        if script:
            parsed_scripts.add(script)
    wb.close()
    return parsed_scripts


def main():
    start_time = time.time()
    print("=" * 60)
    print("增量追加血缘解析")
    print("=" * 60)

    # 1. 加载待补充作业
    print("\n[1/4] 加载待补充作业...")
    pending_job_script = load_pending_jobs()
    print(f"  待补充作业数: {len(pending_job_script)}")

    # 2. 确定需要新增解析的脚本
    print("\n[2/4] 确定需新增解析的脚本...")
    already_parsed = load_already_parsed_scripts()
    all_pending_scripts = set(pending_job_script.values())

    # 过滤掉不存在的脚本
    existing_scripts = set()
    missing_scripts = []
    for sp in all_pending_scripts:
        if os.path.isfile(os.path.join(PROJECT_ROOT, sp)):
            existing_scripts.add(sp)
        else:
            missing_scripts.append(sp)

    new_scripts = existing_scripts - already_parsed
    skip_scripts = existing_scripts & already_parsed

    print(f"  待补充唯一脚本数: {len(all_pending_scripts)}")
    print(f"  磁盘存在: {len(existing_scripts)}")
    print(f"  磁盘不存在: {len(missing_scripts)}")
    print(f"  已解析(跳过): {len(skip_scripts)}")
    print(f"  需新增解析: {len(new_scripts)}")

    if missing_scripts:
        print(f"  缺失脚本示例(前5):")
        for sp in missing_scripts[:5]:
            print(f"    {sp}")

    if not new_scripts:
        print("\n无需新增解析，直接追加作业名映射...")
    else:
        # 3. 解析新增脚本
        print(f"\n[3/4] 解析新增脚本 ({len(new_scripts)}个)...")
        new_field_lineage = []
        script_job_reverse = defaultdict(list)
        for job, sp in pending_job_script.items():
            if sp in new_scripts:
                script_job_reverse[sp].append(job)

        success_count = 0
        fail_count = 0
        fail_scripts = []
        total = len(new_scripts)
        sorted_new = sorted(new_scripts)

        for idx, sp in enumerate(sorted_new, 1):
            try:
                lineage, exchange_lin = parse_script(sp)
                lineage = [e for e in lineage if e['src_table'] != '常量']
                exchange_lin = [e for e in exchange_lin if e['src_table'] != '常量']
                combined = lineage + exchange_lin
                jobs_for_script = script_job_reverse[sp]
                job_names_str = ','.join(sorted(jobs_for_script))
                for entry in combined:
                    entry['job_name'] = job_names_str
                new_field_lineage.extend(combined)
                success_count += 1
            except Exception as e:
                fail_count += 1
                fail_scripts.append((sp, str(e)[:200]))
                if fail_count <= 10:
                    print(f"  [FAIL] {sp}: {str(e)[:100]}")

            if idx % 100 == 0 or idx == total:
                elapsed = time.time() - start_time
                rate = idx / elapsed if elapsed > 0 else 0
                eta = (total - idx) / rate if rate > 0 else 0
                print(f"  进度: {idx}/{total} ({idx*100//total}%) "
                      f"成功:{success_count} 失败:{fail_count} "
                      f"耗时:{elapsed:.0f}s ETA:{eta:.0f}s")

        # 去重
        unique_entries = set()
        deduped_new = []
        for entry in new_field_lineage:
            key = (entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
                   entry['src_table'], entry['src_schema'], entry['src_field'],
                   entry['script'], entry.get('job_name', ''))
            if key not in unique_entries:
                unique_entries.add(key)
                deduped_new.append(entry)

        print(f"\n  新增字段级血缘: 原始{len(new_field_lineage)}条, 去重后{len(deduped_new)}条")
        print(f"  解析成功: {success_count}, 失败: {fail_count}")

    # 4. 追加到现有输出文件
    print(f"\n[4/4] 追加结果到输出文件...")

    if not os.path.isfile(OUTPUT_XLSX):
        print(f"  输出文件不存在: {OUTPUT_XLSX}")
        print(f"  请先运行 parse_all_jobs.py 生成基础文件")
        return

    # 读取现有数据
    wb = openpyxl.load_workbook(OUTPUT_XLSX)

    # Sheet1: 追加字段级血缘
    ws1 = wb['字段级血缘']
    existing_keys = set()
    for row in ws1.iter_rows(min_row=2, values_only=True):
        key = (str(row[0] or ''), str(row[1] or ''), str(row[2] or ''),
               str(row[3] or ''), str(row[4] or ''), str(row[5] or ''),
               str(row[6] or ''), str(row[7] or ''))
        existing_keys.add(key)

    added_count = 0
    for entry in deduped_new:
        key = (entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
               entry['src_table'], entry['src_schema'], entry['src_field'],
               entry['script'], entry.get('job_name', ''))
        if key not in existing_keys:
            ws1.append([
                entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
                entry['src_table'], entry['src_schema'], entry['src_field'],
                entry['script'], entry.get('job_name', '')
            ])
            existing_keys.add(key)
            added_count += 1

    # Sheet2: 追加作业级血缘（待补充作业与已有作业之间的血缘关系）
    ws2 = wb['作业级血缘']
    existing_job_keys = set()
    for row in ws2.iter_rows(min_row=2, values_only=True):
        key = (str(row[0] or ''), str(row[2] or ''))
        existing_job_keys.add(key)

    # 从原调度作业血缘关系中找到涉及待补充作业的血缘
    orig_xlsx = os.path.join(PROJECT_ROOT, '参考配置表', '数仓集市全量调度作业血缘关系.xlsx')
    if os.path.isfile(orig_xlsx):
        wb_orig = openpyxl.load_workbook(orig_xlsx, read_only=True)
        ws_orig = wb_orig['数仓集市依赖关系']
        pending_jobs_set = set(pending_job_script.keys())
        # 合并已有作业脚本映射
        all_job_script = dict(pending_job_script)
        for row in ws2.iter_rows(min_row=2, values_only=True):
            pre_job = str(row[0] or '')
            post_job = str(row[2] or '')
            pre_script = str(row[4] or '')
            post_script = str(row[5] or '')
            if pre_job and pre_script:
                all_job_script[pre_job] = pre_script
            if post_job and post_script:
                all_job_script[post_job] = post_script

        added_job_count = 0
        for row in ws_orig.iter_rows(min_row=2, values_only=True):
            pre_system = str(row[1]).strip() if row[1] else ''
            pre_job = str(row[2]).strip() if row[2] else ''
            post_system = str(row[3]).strip() if row[3] else ''
            post_job = str(row[4]).strip() if row[4] else ''
            # 只追加涉及待补充作业的血缘
            if pre_job in pending_jobs_set or post_job in pending_jobs_set:
                key = (pre_job, post_job)
                if key not in existing_job_keys:
                    pre_script = all_job_script.get(pre_job, '')
                    post_script = all_job_script.get(post_job, '')
                    ws2.append([pre_job, pre_system, post_job, post_system, pre_script, post_script])
                    existing_job_keys.add(key)
                    added_job_count += 1
        wb_orig.close()
        print(f"  作业级血缘追加: {added_job_count}条")
    else:
        print(f"  原始调度作业血缘文件不存在，跳过作业级血缘追加")

    # Sheet3: 更新解析统计
    ws3 = wb['解析统计']
    # 在统计末尾追加增量信息
    ws3.append([])
    ws3.append(['=== 增量追加统计 ==='])
    ws3.append(['新增解析脚本数', len(new_scripts)])
    ws3.append(['新增字段级血缘条数', added_count])
    ws3.append(['跳过已解析脚本数', len(skip_scripts)])
    ws3.append(['脚本不存在数', len(missing_scripts)])
    ws3.append(['解析失败数', fail_count if new_scripts else 0])
    ws3.append(['追加耗时(秒)', f'{time.time() - start_time:.1f}'])
    if fail_scripts:
        ws3.append([])
        ws3.append(['=== 增量解析失败脚本 ==='])
        ws3.append(['脚本路径', '错误信息'])
        for sp, err in fail_scripts:
            ws3.append([sp, err])

    wb.save(OUTPUT_XLSX)
    elapsed = time.time() - start_time
    print(f"\n  已保存: {OUTPUT_XLSX}")
    print(f"  字段级血缘追加: {added_count}条")
    print(f"  总耗时: {elapsed:.1f}秒 ({elapsed/60:.1f}分钟)")


if __name__ == '__main__':
    main()
