#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全量调度作业血缘解析脚本
- 读取"数仓集市全量调度作业血缘关系.xlsx"Sheet1中C列和E列去重后的调度作业
- 按Sheet2的映射规则将作业名映射为SQL脚本路径
- 复用parse_11scripts.py中的parse_script函数进行字段级血缘解析
- 同时生成作业级血缘映射
- 输出Excel包含3个Sheet：字段级血缘、作业级血缘、解析统计
"""

import os, sys, time
from collections import defaultdict, Counter
import openpyxl

# 强制刷新标准输出，避免缓冲导致看不到进度
sys.stdout.reconfigure(line_buffering=True)

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'outputs')
os.makedirs(OUTPUT_DIR, exist_ok=True)

sys.path.insert(0, PROJECT_ROOT)
from parse_11scripts import parse_script


def load_job_script_mapping():
    """读取调度作业血缘关系Excel，构建作业→脚本路径映射"""
    xlsx_path = os.path.join(PROJECT_ROOT, '参考配置表', '数仓集市全量调度作业血缘关系.xlsx')
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)

    # Sheet2: 系统标识→脚本路径映射
    ws2 = wb['调度作业与SQL脚本映射关系']
    system_map = {}  # 系统标识 -> 脚本目录
    for row in ws2.iter_rows(min_row=2, values_only=True):
        if row[0] and row[2] and str(row[2]) != '不涉及':
            system_map[str(row[0]).strip()] = str(row[2]).strip()

    # Sheet1: 提取C列和E列所有作业名去重，以及作业级血缘关系
    ws1 = wb['数仓集市依赖关系']
    all_jobs = set()
    job_lineage = []  # 作业级血缘: (前置作业, 前置系统, 后置作业, 后置系统)
    for row in ws1.iter_rows(min_row=2, values_only=True):
        pre_system = str(row[1]).strip() if row[1] else ''
        pre_job = str(row[2]).strip() if row[2] else ''
        post_system = str(row[3]).strip() if row[3] else ''
        post_job = str(row[4]).strip() if row[4] else ''
        if pre_job:
            all_jobs.add(pre_job)
        if post_job:
            all_jobs.add(post_job)
        if pre_job and post_job:
            job_lineage.append((pre_job, pre_system, post_job, post_system))

    wb.close()
    return system_map, all_jobs, job_lineage


def job_to_script_path(job_name, system_map):
    """将作业名映射为SQL脚本相对路径，返回 (script_path, system) 或 (None, system)"""
    parts = job_name.split('_', 2)  # ['flow', 'xxx', 'yyy']
    if len(parts) < 3:
        return None, ''
    system = parts[1]
    script_name = system + '_' + parts[2] + '.sql'

    if system in system_map:
        rel_path = os.path.join(system_map[system], script_name)
        return rel_path.replace('\\', '/'), system
    return None, system


def main():
    start_time = time.time()
    print("=" * 60)
    print("全量调度作业血缘解析")
    print("=" * 60)

    # 1. 加载映射关系
    print("\n[1/4] 加载调度作业映射关系...")
    system_map, all_jobs, job_lineage = load_job_script_mapping()
    print(f"  去重后作业总数: {len(all_jobs)}")
    print(f"  作业级血缘关系数: {len(job_lineage)}")

    # 2. 映射作业到脚本路径
    print("\n[2/4] 映射作业到SQL脚本...")
    job_script_map = {}  # job_name -> script_rel_path
    missing_scripts = []  # (job_name, expected_path)
    no_system_jobs = []  # 无系统映射的作业
    system_counter = Counter()

    for job in all_jobs:
        script_path, system = job_to_script_path(job, system_map)
        if script_path is None:
            no_system_jobs.append((job, system))
            continue
        full_path = os.path.join(PROJECT_ROOT, script_path)
        if os.path.isfile(full_path):
            job_script_map[job] = script_path
            system_counter[system] += 1
        else:
            missing_scripts.append((job, script_path))

    # 去重脚本路径（多个作业可能映射到同一脚本）
    unique_scripts = set(job_script_map.values())
    print(f"  可映射到脚本的作业: {len(job_script_map)}")
    print(f"  唯一脚本数: {len(unique_scripts)}")
    print(f"  脚本不存在: {len(missing_scripts)}")
    print(f"  无系统映射: {len(no_system_jobs)}")
    print(f"  按系统分布:")
    for sys_name, cnt in system_counter.most_common():
        print(f"    {sys_name}: {cnt}个作业 -> {system_map.get(sys_name, '?')}")

    # 3. 解析字段级血缘
    print(f"\n[3/4] 解析字段级血缘 ({len(unique_scripts)}个脚本)...")
    all_field_lineage = []
    script_job_reverse = defaultdict(list)  # script_path -> [job_names]
    for job, sp in job_script_map.items():
        script_job_reverse[sp].append(job)

    success_count = 0
    fail_count = 0
    fail_scripts = []
    total = len(unique_scripts)
    sorted_scripts = sorted(unique_scripts)

    for idx, sp in enumerate(sorted_scripts, 1):
        try:
            lineage, exchange_lin = parse_script(sp)
            # 过滤常量映射
            lineage = [e for e in lineage if e['src_table'] != '常量']
            exchange_lin = [e for e in exchange_lin if e['src_table'] != '常量']
            combined = lineage + exchange_lin
            # 为每条记录添加调度作业名
            jobs_for_script = script_job_reverse[sp]
            job_names_str = ','.join(sorted(jobs_for_script))
            for entry in combined:
                entry['job_name'] = job_names_str
            all_field_lineage.extend(combined)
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
    deduped_lineage = []
    for entry in all_field_lineage:
        key = (entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
               entry['src_table'], entry['src_schema'], entry['src_field'],
               entry['script'], entry.get('job_name', ''))
        if key not in unique_entries:
            unique_entries.add(key)
            deduped_lineage.append(entry)

    print(f"\n  字段级血缘: 原始{len(all_field_lineage)}条, 去重后{len(deduped_lineage)}条")
    print(f"  解析成功: {success_count}, 失败: {fail_count}")

    # 4. 构建作业级血缘（添加脚本路径信息）
    print(f"\n[4/4] 构建作业级血缘...")
    job_lineage_with_script = []
    for pre_job, pre_sys, post_job, post_sys in job_lineage:
        pre_script = job_script_map.get(pre_job, '')
        post_script = job_script_map.get(post_job, '')
        job_lineage_with_script.append({
            'pre_job': pre_job,
            'pre_system': pre_sys,
            'post_job': post_job,
            'post_system': post_sys,
            'pre_script': pre_script,
            'post_script': post_script,
        })

    # 作业级血缘去重
    job_lin_unique = set()
    job_lin_deduped = []
    for item in job_lineage_with_script:
        key = (item['pre_job'], item['post_job'])
        if key not in job_lin_unique:
            job_lin_unique.add(key)
            job_lin_deduped.append(item)

    print(f"  作业级血缘: 原始{len(job_lineage_with_script)}条, 去重后{len(job_lin_deduped)}条")

    # 5. 输出Excel
    print(f"\n{'=' * 60}")
    print("输出Excel")
    print("=" * 60)

    xlsx_path = os.path.join(OUTPUT_DIR, '全量调度作业字段级血缘.xlsx')
    wb = openpyxl.Workbook()

    # Sheet1: 字段级血缘
    ws1 = wb.active
    ws1.title = '字段级血缘'
    headers1 = ['目标表', '目标模式名', '目标字段', '源表', '源模式名', '源字段', '来源脚本路径', '调度作业名']
    ws1.append(headers1)
    for entry in deduped_lineage:
        ws1.append([
            entry['tgt_table'], entry['tgt_schema'], entry['tgt_field'],
            entry['src_table'], entry['src_schema'], entry['src_field'],
            entry['script'], entry.get('job_name', '')
        ])
    for i, w in enumerate([35, 10, 25, 35, 10, 25, 55, 50], 1):
        ws1.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    # Sheet2: 作业级血缘
    ws2 = wb.create_sheet(title='作业级血缘')
    headers2 = ['前置作业名称', '前置系统', '后置作业名称', '后置系统', '前置脚本路径', '后置脚本路径']
    ws2.append(headers2)
    for item in job_lin_deduped:
        ws2.append([
            item['pre_job'], item['pre_system'],
            item['post_job'], item['post_system'],
            item['pre_script'], item['post_script']
        ])
    for i, w in enumerate([45, 12, 45, 12, 55, 55], 1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    # Sheet3: 解析统计
    ws3 = wb.create_sheet(title='解析统计')

    # 统计概览
    ws3.append(['=== 解析统计概览 ==='])
    ws3.append(['指标', '值'])
    ws3.append(['去重后作业总数', len(all_jobs)])
    ws3.append(['可映射到脚本的作业数', len(job_script_map)])
    ws3.append(['唯一脚本数', len(unique_scripts)])
    ws3.append(['脚本实际存在数', success_count + fail_count])
    ws3.append(['解析成功数', success_count])
    ws3.append(['解析失败数', fail_count])
    ws3.append(['脚本不存在数', len(missing_scripts)])
    ws3.append(['无系统映射作业数', len(no_system_jobs)])
    ws3.append(['字段级血缘总条数', len(deduped_lineage)])
    ws3.append(['作业级血缘总条数', len(job_lin_deduped)])
    ws3.append(['总耗时(秒)', f'{time.time() - start_time:.1f}'])
    ws3.append([])

    # 按系统分布
    ws3.append(['=== 按系统分布 ==='])
    ws3.append(['系统标识', '脚本目录', '作业数'])
    for sys_name, cnt in system_counter.most_common():
        ws3.append([sys_name, system_map.get(sys_name, '?'), cnt])
    ws3.append([])

    # 解析失败脚本
    if fail_scripts:
        ws3.append(['=== 解析失败脚本 ==='])
        ws3.append(['脚本路径', '错误信息'])
        for sp, err in fail_scripts:
            ws3.append([sp, err])
        ws3.append([])

    # 脚本不存在的作业
    if missing_scripts:
        ws3.append(['=== 脚本不存在的作业（前500条）==='])
        ws3.append(['作业名', '预期脚本路径'])
        for job, sp in missing_scripts[:500]:
            ws3.append([job, sp])
        ws3.append([])

    # 无系统映射的作业
    if no_system_jobs:
        ws3.append(['=== 无系统映射的作业 ==='])
        ws3.append(['作业名', '系统标识'])
        for job, sys_name in no_system_jobs:
            ws3.append([job, sys_name])

    for i, w in enumerate([50, 55], 1):
        ws3.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save(xlsx_path)
    elapsed = time.time() - start_time
    print(f"  已保存: {xlsx_path}")
    print(f"  Sheet1 字段级血缘: {len(deduped_lineage)}行")
    print(f"  Sheet2 作业级血缘: {len(job_lin_deduped)}行")
    print(f"  Sheet3 解析统计: 已写入")
    print(f"\n总耗时: {elapsed:.1f}秒 ({elapsed/60:.1f}分钟)")


if __name__ == '__main__':
    main()
