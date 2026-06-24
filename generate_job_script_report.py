#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
全量调度作业-脚本映射报告生成器
根据"数仓集市全量调度作业血缘关系.xlsx"中的作业清单，
在 dml_fdw/dml_rdh/dml_hdw 目录中查找对应SQL脚本，
生成映射结果Excel报告（含匹配统计、未匹配原因分析）。
"""

import os
import re
import openpyxl
from collections import defaultdict, Counter

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(PROJECT_ROOT, "参考配置表", "数仓集市全量调度作业血缘关系.xlsx")
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "outputs")
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ================================================================
# 1. 读取 Sheet2: 系统标识 → 脚本目录映射
# ================================================================
wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True)
ws2 = wb['调度作业与SQL脚本映射关系']

# 系统标识 → 脚本目录（可能有多个目录）
sys_to_dirs = defaultdict(list)
# 系统标识 → 是否不涉及SQL
sys_no_sql = set()

for i, row in enumerate(ws2.iter_rows(values_only=True)):
    if i == 0:
        continue
    sys_id = str(row[0]).strip().lower() if row[0] else ''
    script_dir = str(row[2]).strip() if row[2] else ''
    script_name = str(row[3]).strip() if row[3] else ''
    if not sys_id:
        continue
    if '不涉及' in script_dir or '不涉及' in script_name:
        sys_no_sql.add(sys_id)
    elif script_dir and script_dir != '不涉及':
        sys_to_dirs[sys_id].append(script_dir)

# 手动补充映射规则（根据Sheet2的命名规律推导）
# 规律：作业名 flow_{子标识}_{实际脚本名}，子标识决定目录
# 例如: flow_itl_xxx → dml_hdw/itl, flow_iml_rml_xxx → dml_rdh/iml
# Sheet2中部分标识映射到其他系统标识的子目录：
#   rtl → dml_rdh/itl, rml → dml_rdh/iml, rdl → dml_rdh/idl, rcl → dml_rdh/icl
#   ftl → dml_fdw/itl, fml → dml_fdw/iml, fdl → dml_fdw/idl
#   fel → 不涉及, rel → 不涉及, ris → 不涉及, fds → 不涉及
#   ret → dml_hdw/iol, ext → 不涉及

# 确保所有标识都有映射
if 'rtl' not in sys_to_dirs:
    sys_to_dirs['rtl'] = ['dml_rdh/itl']
if 'rml' not in sys_to_dirs:
    sys_to_dirs['rml'] = ['dml_rdh/iml']
if 'rdl' not in sys_to_dirs:
    sys_to_dirs['rdl'] = ['dml_rdh/idl']
if 'rcl' not in sys_to_dirs:
    sys_to_dirs['rcl'] = ['dml_rdh/icl']
if 'ftl' not in sys_to_dirs:
    sys_to_dirs['ftl'] = ['dml_fdw/itl']
if 'fml' not in sys_to_dirs:
    sys_to_dirs['fml'] = ['dml_fdw/iml']
if 'fdl' not in sys_to_dirs:
    sys_to_dirs['fdl'] = ['dml_fdw/idl']
if 'ret' not in sys_to_dirs:
    sys_to_dirs['ret'] = ['dml_hdw/iol']
if 'ext' not in sys_to_dirs:
    sys_no_sql.add('ext')

# iel/fel/rel/ris/fds 标记为不涉及SQL
for sid in ['fel', 'rel', 'ris', 'fds']:
    if sid not in sys_to_dirs:
        sys_no_sql.add(sid)

# ================================================================
# 2. 构建文件索引：目录 → {文件名(无扩展名): 完整路径}
# ================================================================
file_index = {}  # normpath(dir) → {name_no_ext: full_path}
for top_dir in ['dml_fdw', 'dml_rdh', 'dml_hdw']:
    full_top = os.path.join(PROJECT_ROOT, top_dir)
    if not os.path.exists(full_top):
        continue
    for root, dirs, files in os.walk(full_top):
        for f in files:
            if f.endswith(('.sql', '.ctl')):
                name_no_ext = f.rsplit('.', 1)[0]
                norm_root = os.path.normpath(root)
                file_index.setdefault(norm_root, {})[name_no_ext] = os.path.join(root, f)

# 也构建全局名称索引（跨目录查找用）
global_name_index = defaultdict(list)  # name_no_ext → [full_path, ...]
for dir_path, files in file_index.items():
    for name, fpath in files.items():
        global_name_index[name].append(fpath)

# ================================================================
# 3. 读取 Sheet1: 全量调度作业
# ================================================================
ws1 = wb['数仓集市全量调度作业']
jobs = []
for i, row in enumerate(ws1.iter_rows(values_only=True)):
    if i == 0:
        continue
    sys_id = str(row[0]).strip().lower() if row[0] else ''
    job_name = str(row[1]).strip() if row[1] else ''
    if sys_id and job_name:
        jobs.append((sys_id, job_name))
wb.close()

print(f"总作业数: {len(jobs)}")

# ================================================================
# 4. 匹配逻辑
# ================================================================
# 去除作业名后缀（表示不同调度时段的变体）
STRIP_SUFFIXES = ['_morning', '_evening', '_night', '_recal',
                  '_batch2', '_batch5', '_to_pams', '_to_jxbb',
                  '_afternoon', '_lhdk', '_insert_back', '_init']

def find_script(sys_id, job_name):
    """
    根据系统标识和作业名查找对应SQL脚本
    返回: (script_path, match_type, detail)
      match_type: exact/prefix/fuzzy_strip/no_dir/no_sql/not_found
    """
    # 不涉及SQL的系统标识
    if sys_id in sys_no_sql:
        return None, 'no_sql', '该系统标识不涉及SQL脚本'

    # 获取候选目录
    candidate_dirs = sys_to_dirs.get(sys_id, [])
    if not candidate_dirs:
        return None, 'no_dir', f'系统标识{sys_id}无对应脚本目录配置'

    # 从作业名提取脚本名: flow_xxx_yyy → xxx_yyy 或 yyy
    if job_name.startswith('flow_'):
        script_base = job_name[5:]  # 去掉 flow_ 前缀
    else:
        script_base = job_name

    # 在候选目录中查找
    for dir_rel in candidate_dirs:
        norm_dir = os.path.normpath(os.path.join(PROJECT_ROOT, dir_rel))
        dir_files = file_index.get(norm_dir, {})

        # 尝试1: 精确匹配
        if script_base in dir_files:
            rel_path = os.path.relpath(dir_files[script_base], PROJECT_ROOT)
            return rel_path, 'exact', '精确匹配'

        # 尝试2: 前缀匹配（脚本名以作业脚本名开头）
        for fname, fpath in sorted(dir_files.items()):
            if fname.startswith(script_base + '_'):
                rel_path = os.path.relpath(fpath, PROJECT_ROOT)
                return rel_path, 'prefix', f'前缀匹配: {fname}.sql'

    # 尝试3: 去掉后缀再匹配（_morning, _evening等）
    for suffix in STRIP_SUFFIXES:
        if script_base.endswith(suffix):
            stripped = script_base[:-len(suffix)]
            for dir_rel in candidate_dirs:
                norm_dir = os.path.normpath(os.path.join(PROJECT_ROOT, dir_rel))
                dir_files = file_index.get(norm_dir, {})
                if stripped in dir_files:
                    rel_path = os.path.relpath(dir_files[stripped], PROJECT_ROOT)
                    return rel_path, 'strip_suffix', f'去除后缀{suffix}后匹配: {stripped}.sql'
                for fname, fpath in sorted(dir_files.items()):
                    if fname.startswith(stripped + '_'):
                        rel_path = os.path.relpath(fpath, PROJECT_ROOT)
                        return rel_path, 'strip_suffix_prefix', f'去除后缀{suffix}后前缀匹配: {fname}.sql'

    # 尝试4: 作业名中含子标识前缀，去掉后匹配
    # 例如: flow_iml_rml_r01_xxx → rml_r01_xxx → 在dml_rdh/iml下找
    # 作业名格式: flow_{子标识}_{实际名}，子标识可能不同于sys_id
    # 提取 flow_ 后的第一段作为子标识
    parts = script_base.split('_', 1)
    if len(parts) >= 2:
        sub_id = parts[0]  # 如 itl, iml, idl, iol, icl, iel
        rest_name = parts[1]  # 如 rml_r01_xxx

        # 子标识可能对应不同目录
        sub_dir_map = {
            'itl': ['dml_hdw/itl', 'dml_rdh/itl', 'dml_fdw/itl'],
            'iol': ['dml_hdw/iol'],
            'iml': ['dml_hdw/iml', 'dml_rdh/iml', 'dml_fdw/iml'],
            'idl': ['dml_hdw/idl', 'dml_rdh/idl', 'dml_fdw/idl'],
            'icl': ['dml_hdw/icl', 'dml_rdh/icl'],
            'iel': ['dml_hdw/iel', 'dml_rdh/iel', 'dml_fdw/iel'],
            'msl': ['dml_hdw/msl'],
        }

        # 优先在sys_id对应的目录中查找rest_name
        for dir_rel in candidate_dirs:
            norm_dir = os.path.normpath(os.path.join(PROJECT_ROOT, dir_rel))
            dir_files = file_index.get(norm_dir, {})
            if rest_name in dir_files:
                rel_path = os.path.relpath(dir_files[rest_name], PROJECT_ROOT)
                return rel_path, 'sub_id_match', f'子标识{sub_id}提取后匹配: {rest_name}.sql'
            for fname, fpath in sorted(dir_files.items()):
                if fname.startswith(rest_name + '_'):
                    rel_path = os.path.relpath(fpath, PROJECT_ROOT)
                    return rel_path, 'sub_id_prefix', f'子标识{sub_id}提取后前缀匹配: {fname}.sql'

        # 在子标识对应的目录中查找
        if sub_id in sub_dir_map:
            for dir_rel in sub_dir_map[sub_id]:
                norm_dir = os.path.normpath(os.path.join(PROJECT_ROOT, dir_rel))
                dir_files = file_index.get(norm_dir, {})
                if rest_name in dir_files:
                    rel_path = os.path.relpath(dir_files[rest_name], PROJECT_ROOT)
                    return rel_path, 'sub_id_dir_match', f'子标识{sub_id}目录{dir_rel}中匹配: {rest_name}.sql'
                for fname, fpath in sorted(dir_files.items()):
                    if fname.startswith(rest_name + '_'):
                        rel_path = os.path.relpath(fpath, PROJECT_ROOT)
                        return rel_path, 'sub_id_dir_prefix', f'子标识{sub_id}目录{dir_rel}中前缀匹配: {fname}.sql'

    # 尝试5: 全局名称查找（跨所有目录）
    if script_base in global_name_index:
        paths = global_name_index[script_base]
        rel_path = os.path.relpath(paths[0], PROJECT_ROOT)
        return rel_path, 'global_match', f'全局匹配: {script_base}.sql'

    # 尝试6: 去掉后缀后全局查找
    for suffix in STRIP_SUFFIXES:
        if script_base.endswith(suffix):
            stripped = script_base[:-len(suffix)]
            if stripped in global_name_index:
                paths = global_name_index[stripped]
                rel_path = os.path.relpath(paths[0], PROJECT_ROOT)
                return rel_path, 'global_strip', f'去除后缀{suffix}后全局匹配: {stripped}.sql'

    return None, 'not_found', f'在候选目录{candidate_dirs}中未找到匹配脚本'


# ================================================================
# 5. 执行匹配
# ================================================================
print("开始匹配...")
results = []
match_stats = Counter()
sys_match_stats = defaultdict(lambda: {'total': 0, 'found': 0, 'no_sql': 0, 'not_found': 0})

for sys_id, job_name in jobs:
    script_path, match_type, detail = find_script(sys_id, job_name)
    results.append({
        'sys_id': sys_id,
        'job_name': job_name,
        'script_path': script_path if script_path else '',
        'match_type': match_type,
        'detail': detail,
    })
    match_stats[match_type] += 1
    sys_match_stats[sys_id]['total'] += 1
    if match_type in ('no_sql',):
        sys_match_stats[sys_id]['no_sql'] += 1
    elif match_type == 'not_found' or match_type == 'no_dir':
        sys_match_stats[sys_id]['not_found'] += 1
    else:
        sys_match_stats[sys_id]['found'] += 1

print(f"匹配完成: {len(results)}条")

# ================================================================
# 6. 输出Excel报告
# ================================================================
wb_out = openpyxl.Workbook()

# Sheet1: 总体概览
ws1 = wb_out.active
ws1.title = '总体概览'
total = len(results)
found = sum(v for k, v in match_stats.items() if k not in ('not_found', 'no_sql', 'no_dir'))
no_sql = match_stats.get('no_sql', 0)
not_found = match_stats.get('not_found', 0) + match_stats.get('no_dir', 0)

ws1.append(['指标', '值'])
ws1.append(['总作业数', total])
ws1.append(['匹配成功数', found])
ws1.append(['不涉及SQL数', no_sql])
ws1.append(['未匹配数', not_found])
ws1.append(['匹配率(含不涉及SQL)', f'{(found + no_sql) / total * 100:.1f}%'])
ws1.append(['匹配率(仅涉及SQL)', f'{found / (total - no_sql) * 100:.1f}%' if (total - no_sql) > 0 else 'N/A'])
ws1.append(['', ''])

ws1.append(['匹配方式统计', '数量', '占比'])
for mt, cnt in sorted(match_stats.items(), key=lambda x: -x[1]):
    ws1.append([mt, cnt, f'{cnt / total * 100:.1f}%'])
ws1.append(['合计', total, '100%'])
ws1.append(['', ''])

ws1.append(['系统标识', '总作业数', '匹配成功', '不涉及SQL', '未匹配', '匹配率(仅涉及SQL)'])
for sid in sorted(sys_match_stats.keys()):
    s = sys_match_stats[sid]
    rate = f'{s["found"] / (s["total"] - s["no_sql"]) * 100:.1f}%' if (s["total"] - s["no_sql"]) > 0 else 'N/A'
    ws1.append([sid, s['total'], s['found'], s['no_sql'], s['not_found'], rate])

# Sheet2: 全量映射明细
ws2 = wb_out.create_sheet('全量映射明细')
ws2.append(['序号', '作业系统标识', '作业名称', '脚本路径', '匹配方式', '匹配详情'])
for idx, r in enumerate(results, 1):
    ws2.append([idx, r['sys_id'], r['job_name'], r['script_path'], r['match_type'], r['detail']])
for i, w in enumerate([8, 12, 50, 55, 20, 45], 1):
    ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

# Sheet3: 未匹配作业清单
ws3 = wb_out.create_sheet('未匹配作业清单')
ws3.append(['序号', '作业系统标识', '作业名称', '期望脚本路径', '未匹配原因', '原因分析'])
not_found_idx = 0
for r in results:
    if r['match_type'] in ('not_found', 'no_dir'):
        not_found_idx += 1
        sys_id = r['sys_id']
        job_name = r['job_name']
        # 推断期望路径
        dirs = sys_to_dirs.get(sys_id, [])
        if job_name.startswith('flow_'):
            script_name = job_name[5:] + '.sql'
        else:
            script_name = job_name + '.sql'
        expected_path = f'{dirs[0]}/{script_name}' if dirs else '无对应目录'

        # 原因分析
        if not dirs:
            reason = f'系统标识{sys_id}无对应脚本目录配置'
        else:
            # 检查是否是后缀变体
            is_variant = any(job_name.endswith(s) for s in STRIP_SUFFIXES)
            # 检查全局是否存在
            base_name = job_name[5:] if job_name.startswith('flow_') else job_name
            global_exists = base_name in global_name_index
            if is_variant:
                reason = '作业名为时段变体(如_morning/_evening)，对应基础脚本可能不存在'
            elif global_exists:
                reason = f'脚本名{base_name}在其他目录存在，但不在期望目录{dirs}中'
            else:
                reason = f'脚本文件{script_name}在所有目录中均不存在'

        ws3.append([not_found_idx, sys_id, job_name, expected_path, r['detail'], reason])

for i, w in enumerate([8, 12, 50, 55, 30, 50], 1):
    ws3.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

# Sheet4: 各系统标识匹配统计
ws4 = wb_out.create_sheet('各系统标识匹配统计')
ws4.append(['系统标识', '总作业数', '匹配成功', '不涉及SQL', '未匹配',
            '匹配率(仅涉及SQL)', '精确匹配', '前缀匹配', '其他匹配方式'])

# 按系统标识细分匹配方式
sys_match_type_detail = defaultdict(Counter)
for r in results:
    sys_match_type_detail[r['sys_id']][r['match_type']] += 1

for sid in sorted(sys_match_stats.keys()):
    s = sys_match_stats[sid]
    rate = f'{s["found"] / (s["total"] - s["no_sql"]) * 100:.1f}%' if (s["total"] - s["no_sql"]) > 0 else 'N/A'
    mt = sys_match_type_detail[sid]
    exact = mt.get('exact', 0) + mt.get('sub_id_match', 0) + mt.get('sub_id_dir_match', 0) + mt.get('global_match', 0)
    prefix = mt.get('prefix', 0) + mt.get('sub_id_prefix', 0) + mt.get('sub_id_dir_prefix', 0) + mt.get('strip_suffix_prefix', 0) + mt.get('strip_suffix', 0) + mt.get('global_strip', 0)
    other = s['found'] - exact - prefix
    ws4.append([sid, s['total'], s['found'], s['no_sql'], s['not_found'], rate, exact, prefix, other])

# 保存
out_path = os.path.join(OUTPUT_DIR, '全量作业脚本映射报告.xlsx')
wb_out.save(out_path)

print(f"\n报告已保存: {out_path}")
print(f"  总作业数: {total}")
print(f"  匹配成功: {found} ({found/total*100:.1f}%)")
print(f"  不涉及SQL: {no_sql} ({no_sql/total*100:.1f}%)")
print(f"  未匹配: {not_found} ({not_found/total*100:.1f}%)")
print(f"  匹配率(仅涉及SQL): {found/(total-no_sql)*100:.1f}%" if (total-no_sql) > 0 else "")
print(f"\n匹配方式分布:")
for mt, cnt in sorted(match_stats.items(), key=lambda x: -x[1]):
    print(f"  {mt}: {cnt}")
