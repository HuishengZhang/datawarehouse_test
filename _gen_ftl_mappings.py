#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
批量解析财务集市贴源层(ftl)所有脚本，生成一个 Excel 映射文档。

输入：
  参考配置表\财务集市贴源层和应用层待解析清单.xlsx
    - Sheet1：系统域、作业名称、脚本路径、字段级血缘映射
    （仅解析 A列系统域='ftl' 的行）

输出：
  outputs\财务集市贴源层_血缘映射文档.xlsx
    - Sheet1 "目录"：保留原清单内容，D 列添加超链接
    - Sheet2+：每个 ftl 脚本的程序解析映射文档（用脚本名命名）

复用 _gen_mapping_f03_int_income.py 中的通用 SQL 解析函数。
"""

import os, sys, shutil, re
import openpyxl
from openpyxl.styles import Font, Alignment
from openpyxl.worksheet.hyperlink import Hyperlink

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, PROJECT_ROOT)

from _gen_mapping_f03_int_income import (
    UNIFIED_SCHEMA,
    extract_all_groups_full,
    apply_header_style, apply_data_style, apply_section_style,
    set_col_widths,
)
from _gen_all_mappings import (
    build_group_labels,
    generate_one_sheet,
    make_sheet_name as _make_sheet_name_iml,
    set_internal_hyperlink,
)

INPUT_XLSX = os.path.join(PROJECT_ROOT, '参考配置表', '财务集市贴源层和应用层待解析清单.xlsx')
INPUT_SHEET = 'Sheet1'
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'outputs')
OUTPUT_XLSX = os.path.join(OUTPUT_DIR, '财务集市贴源层_血缘映射文档.xlsx')


def make_sheet_name(script_path, used_names):
    """从脚本路径生成 sheet 名（贴源层专用）。
    规则：去除 itl_ 前缀和 .sql 后缀。
    超过31字符时：去掉 ftl_v_ 前缀，去除冗余后缀词。
    """
    basename = os.path.basename(script_path)
    name = basename
    if name.startswith('itl_'):
        name = name[4:]
    if name.endswith('.sql'):
        name = name[:-4]

    if len(name) > 31:
        short = name
        # 去掉 ftl_v_ 前缀
        if short.startswith('ftl_v_'):
            short = short[6:]
        elif short.startswith('ftl_'):
            short = short[4:]
        # 去除常见冗余后缀
        short = re.sub(r'_h$', '', short)
        if len(short) > 31:
            short = short[:31]
        final = short
    else:
        final = name

    # 去重
    if final.lower() in used_names:
        base = final
        n = 2
        while True:
            cand = f'{base[:28]}_{n}' if len(base) > 28 else f'{base}_{n}'
            if cand.lower() not in used_names:
                final = cand
                break
            n += 1
    used_names.add(final.lower())
    return final


def main():
    print("=" * 70)
    print("批量解析财务集市贴源层(ftl)所有脚本")
    print("=" * 70)

    if not os.path.exists(INPUT_XLSX):
        print(f"ERROR: 输入文件不存在: {INPUT_XLSX}")
        return
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # 复制清单文件作为输出基础
    print(f"  复制清单文件作为输出基础...")
    shutil.copy2(INPUT_XLSX, OUTPUT_XLSX)
    print(f"  -> {OUTPUT_XLSX}")

    print(f"\n  打开输出文件，开始批量解析...")
    wb = openpyxl.load_workbook(OUTPUT_XLSX)
    ws_dir = wb[INPUT_SHEET]

    # 读取目录中所有 ftl 行
    scripts = []
    for r in range(2, ws_dir.max_row + 1):
        system = ws_dir.cell(row=r, column=1).value
        job = ws_dir.cell(row=r, column=2).value
        path = ws_dir.cell(row=r, column=3).value
        if system and str(system).strip().lower() == 'ftl' and path and str(path).strip():
            scripts.append({
                'row': r,
                'system': str(system).strip(),
                'job': str(job or '').strip(),
                'path': str(path).strip(),
            })
    print(f"  共 {len(scripts)} 个 ftl 脚本待解析")

    # 逐个解析脚本并创建sheet
    success = 0
    failed = []
    used_sheet_names = set()
    used_sheet_names.add(INPUT_SHEET.lower())

    for i, script in enumerate(scripts):
        sql_path = os.path.join(PROJECT_ROOT, script['path'])
        sheet_name = make_sheet_name(script['path'], used_sheet_names)
        progress = f'[{i+1}/{len(scripts)}]'
        print(f"  {progress} {script['path']} -> {sheet_name}", end='')

        if not os.path.exists(sql_path):
            print(f' FAILED: SQL文件不存在')
            failed.append((script['path'], 'SQL文件不存在'))
            continue

        try:
            all_groups = extract_all_groups_full(sql_path)
            if not all_groups:
                print(f' WARN: 未提取到任何映射组')
                failed.append((script['path'], '未提取到映射组'))
                continue

            ws = wb.create_sheet(sheet_name)
            generate_one_sheet(ws, all_groups)

            # 设置目录D列超链接
            r = script['row']
            cell = ws_dir.cell(row=r, column=4)
            existing_link = cell.value
            if existing_link and '!' in str(existing_link):
                # 已有手工映射超链接
                link_target = str(existing_link)
                if "'" not in link_target:
                    sheet_part, cell_part = link_target.split('!', 1)
                    tgt_sheet = sheet_part
                    tgt_cell = cell_part
                else:
                    tgt_sheet = link_target.strip("'").split("'!")[0]
                    tgt_cell = link_target.split('!')[-1]
                set_internal_hyperlink(cell, tgt_sheet, tgt_cell)
            else:
                set_internal_hyperlink(cell, sheet_name, 'A1')

            success += 1
            print(f' OK ({len(all_groups)}组)')
        except Exception as e:
            print(f' FAILED: {e}')
            failed.append((script['path'], str(e)))

    # 设置目录sheet列宽
    set_col_widths(ws_dir, [10, 50, 60, 20])

    # 保存
    print(f"\n  保存输出文件...")
    wb.save(OUTPUT_XLSX)
    wb.close()

    print(f"\n  完成!")
    print(f"    成功: {success}")
    print(f"    失败: {len(failed)}")
    print(f"    输出: {OUTPUT_XLSX}")
    if failed:
        print(f"\n  失败列表:")
        for p, e in failed:
            print(f"    {p}: {e}")


if __name__ == '__main__':
    main()
