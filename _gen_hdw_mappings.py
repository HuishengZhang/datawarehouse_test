#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
批量解析数仓各层脚本，生成对应的 Excel 映射文档。

用法：
  py -3 _gen_hdw_mappings.py itl   # 贴源层
  py -3 _gen_hdw_mappings.py iol   # 贴源模型层
  py -3 _gen_hdw_mappings.py iml   # 模型层
  py -3 _gen_hdw_mappings.py icl   # 共性加工层
  py -3 _gen_hdw_mappings.py idl   # 应用层
  py -3 _gen_hdw_mappings.py all   # 全部5层

输入：
  参考配置表\数仓待解析清单.xlsx
    - Sheet "目录"：系统域、作业名称、脚本路径、字段级血缘映射

输出：
  outputs\数仓贴源层_血缘映射文档.xlsx       (itl)
  outputs\数仓贴源模型层_血缘映射文档.xlsx   (iol)
  outputs\数仓模型层_血缘映射文档.xlsx       (iml)
  outputs\数仓共性加工层_血缘映射文档.xlsx   (icl)
  outputs\数仓应用层_血缘映射文档.xlsx       (idl)

每层文档：
  - Sheet "目录"：仅包含该层系统域的作业和脚本，D 列添加超链接
  - Sheet2+：每个脚本的程序解析映射文档（用脚本名命名）

Schema 策略（由 infer_schema_strategy 根据脚本路径推断）：
  - dml_hdw/* -> 目标 schema 从 SQL 匹配，源 schema 取真实模式名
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
    HEADER_FILL, HEADER_FONT, SECTION_FILL, SECTION_FONT,
    DATA_FONT, THIN_BORDER,
    CN_NUMS_IDX, CN_NUMS_TOTAL,
)
from _gen_all_mappings import (
    build_group_labels,
    generate_one_sheet,
    set_internal_hyperlink,
)

INPUT_XLSX = os.path.join(PROJECT_ROOT, '参考配置表', '数仓待解析清单.xlsx')
INPUT_SHEET = '目录'
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'outputs')

# 系统域 -> (层名称, 文件前缀去除规则)
LAYER_CONFIG = {
    'itl': ('贴源层', 'itl_'),
    'iol': ('贴源模型层', 'iol_'),
    'iml': ('模型层', 'iml_'),
    'icl': ('共性加工层', 'icl_'),
    'idl': ('应用层', 'idl_'),
}


def make_sheet_name(script_path, used_names, prefix):
    """从脚本路径生成 sheet 名（数仓专用）。
    规则：去除指定前缀和 .sql 后缀。
    超过31字符时：去掉层前缀，去除冗余后缀词。
    处理重名：末尾加序号。
    """
    basename = os.path.basename(script_path)
    name = basename
    if name.endswith('.sql'):
        name = name[:-4]
    # 去除前缀
    if name.startswith(prefix):
        name = name[len(prefix):]

    if len(name) > 31:
        short = name
        # 去掉层前缀
        for pfx in ('itl_', 'iol_', 'iml_', 'icl_', 'idl_'):
            if short.startswith(pfx):
                short = short[len(pfx):]
                break
        # 去除常见冗余后缀
        short = re.sub(r'_init_\d{8}$', '_init', short)
        short = re.sub(r'_\d{8}$', '', short)
        short = re.sub(r'_run$', '', short)
        short = re.sub(r'_tmp$', '', short)
        if len(short) > 31:
            short = short[:31]
        final = short
    else:
        final = name

    # 去重：若重名则末尾加序号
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


def build_directory_sheet(wb, src_ws, target_system):
    """构建只包含目标系统域的目录 sheet。
    src_ws: 原目录 sheet
    target_system: 目标系统域（如 'itl'）
    返回: (新目录sheet, 脚本列表[{row(新行), job, path}])
    """
    new_ws = wb.create_sheet('目录_tmp')
    # 写表头
    headers = ['系统域', '作业名称', '脚本路径', '字段级血缘映射']
    for c, h in enumerate(headers, 1):
        new_ws.cell(row=1, column=c, value=h)

    scripts = []
    new_row = 2
    for r in range(2, src_ws.max_row + 1):
        sys = src_ws.cell(row=r, column=1).value
        if sys and str(sys).strip().lower() == target_system:
            job = src_ws.cell(row=r, column=2).value
            path = src_ws.cell(row=r, column=3).value
            d = src_ws.cell(row=r, column=4).value
            if path and str(path).strip():
                new_ws.cell(row=new_row, column=1, value=str(sys).strip())
                new_ws.cell(row=new_row, column=2, value=str(job or '').strip())
                new_ws.cell(row=new_row, column=3, value=str(path).strip())
                if d:
                    new_ws.cell(row=new_row, column=4, value=str(d).strip())
                scripts.append({
                    'row': new_row,
                    'job': str(job or '').strip(),
                    'path': str(path).strip(),
                })
                new_row += 1

    return new_ws, scripts


def gen_one_layer(target_system):
    """生成单层的映射文档。"""
    layer_name, prefix = LAYER_CONFIG[target_system]
    out_name = f'数仓{layer_name}_血缘映射文档.xlsx'
    OUTPUT_XLSX = os.path.join(OUTPUT_DIR, out_name)

    print("=" * 70)
    print(f"批量解析数仓{layer_name}({target_system})所有脚本")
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
    src_ws = wb[INPUT_SHEET]

    # 构建只含目标系统域的目录 sheet
    new_ws, scripts = build_directory_sheet(wb, src_ws, target_system)
    # 删除原目录sheet，重命名临时sheet为"目录"
    del wb[INPUT_SHEET]
    new_ws.title = '目录'
    ws_dir = new_ws

    print(f"  共 {len(scripts)} 个 {target_system} 脚本待解析")

    success = 0
    failed = []
    skipped = []
    used_sheet_names = set()
    used_sheet_names.add('目录')

    for i, script in enumerate(scripts):
        sql_path = os.path.join(PROJECT_ROOT, script['path'])
        sheet_name = make_sheet_name(script['path'], used_sheet_names, prefix)
        progress = f'[{i+1}/{len(scripts)}]'
        print(f"  {progress} {script['path']} -> {sheet_name}", end='')

        if not os.path.exists(sql_path):
            print(f' FAILED: SQL文件不存在')
            failed.append((script['path'], 'SQL文件不存在'))
            continue

        try:
            all_groups = extract_all_groups_full(sql_path)
            if not all_groups:
                print(f' SKIP: 未提取到任何映射组(非标准SQL)')
                skipped.append((script['path'], '未提取到映射组'))
                continue

            ws = wb.create_sheet(sheet_name)
            generate_one_sheet(ws, all_groups)

            # 设置目录D列超链接
            r = script['row']
            cell = ws_dir.cell(row=r, column=4)
            existing_link = cell.value
            if existing_link and '!' in str(existing_link):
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
    print(f"    跳过(非标准SQL): {len(skipped)}")
    print(f"    失败: {len(failed)}")
    print(f"    输出: {OUTPUT_XLSX}")
    if skipped:
        print(f"\n  跳过列表:")
        for p, e in skipped:
            print(f"    {p}: {e}")
    if failed:
        print(f"\n  失败列表:")
        for p, e in failed:
            print(f"    {p}: {e}")


def main():
    if len(sys.argv) < 2:
        print("用法: py -3 _gen_hdw_mappings.py <itl|iol|iml|icl|idl|all>")
        sys.exit(1)

    target = sys.argv[1].lower()
    if target == 'all':
        for sys_code in ['itl', 'iol', 'iml', 'icl', 'idl']:
            gen_one_layer(sys_code)
            print()
    elif target in LAYER_CONFIG:
        gen_one_layer(target)
    else:
        print(f"无效参数: {target}")
        print(f"可选: itl/iol/iml/icl/idl/all")
        sys.exit(1)


if __name__ == '__main__':
    main()
