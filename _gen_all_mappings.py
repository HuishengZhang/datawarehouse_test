#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
批量解析财务集市模型层所有脚本，生成一个 Excel 映射文档。

输入：
  参考配置表\财务集市模型层待解析清单.xlsx
    - Sheet "目录"：系统域、作业名称、脚本路径、字段级血缘映射
    - Sheet "iml_fml_f03_int_income_expns_in"：f03 脚本的手工映射样本（保留）

输出：
  outputs\财务集市模型层_血缘映射文档.xlsx
    - Sheet1 "目录"：保留原清单内容，D 列添加超链接
    - Sheet2 "iml_fml_f03_int_income_expns_in"：保留手工映射
    - Sheet3+ "S001"-"S156"：每个脚本的程序解析映射文档

复用 _gen_mapping_f03_int_income.py 中的通用 SQL 解析函数：
  - extract_all_groups_full(sql_path) -> list of group dicts
  - generate_one_sheet(ws, all_groups) -> 填充单个 sheet
"""

import os, sys, shutil, re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, PROJECT_ROOT)

# 复用通用解析函数和样式
from _gen_mapping_f03_int_income import (
    UNIFIED_SCHEMA,
    extract_all_groups_full,
    apply_header_style, apply_data_style, apply_section_style,
    set_col_widths,
    get_field_cn, get_table_cn,
    HEADER_FILL, HEADER_FONT, SECTION_FILL, SECTION_FONT,
    DATA_FONT, THIN_BORDER,
    CN_NUMS_IDX, CN_NUMS_TOTAL,
)

INPUT_XLSX = os.path.join(PROJECT_ROOT, '参考配置表', '财务集市模型层待解析清单.xlsx')
INPUT_SHEET_DIR = '目录'
INPUT_SHEET_MANUAL = 'iml_fml_f03_int_income_expns_in'  # 已有手工映射sheet（保留）
OUTPUT_DIR = os.path.join(PROJECT_ROOT, 'outputs')
OUTPUT_XLSX = os.path.join(OUTPUT_DIR, '财务集市模型层_血缘映射文档.xlsx')


def group_label_dynamic(sub_idx, total):
    """动态生成组标签：第X组（共Y组）
    sub_idx: 当前目标表的第几次插入（从1开始）
    total: 当前目标表的总插入次数
    """
    if total == 1:
        return '第一组（共一组）'
    cn_idx = CN_NUMS_IDX[sub_idx - 1] if sub_idx <= len(CN_NUMS_IDX) else str(sub_idx)
    cn_total = CN_NUMS_TOTAL[total - 1] if total <= len(CN_NUMS_TOTAL) else str(total)
    return f'第{cn_idx}组（共{cn_total}组）'


def build_group_labels(all_groups):
    """按目标表分组，构建每个 group 的标签。
    返回 labels 列表，与 all_groups 一一对应。
    同一目标表的多次插入按出现顺序编号。
    """
    # 统计每个目标表的总次数和每次出现的位置
    table_total = {}
    for g in all_groups:
        t = g['tgt_table']
        table_total[t] = table_total.get(t, 0) + 1
    # 分配标签
    table_seen = {}
    labels = []
    for g in all_groups:
        t = g['tgt_table']
        table_seen[t] = table_seen.get(t, 0) + 1
        labels.append(group_label_dynamic(table_seen[t], table_total[t]))
    return labels


def make_sheet_name(script_path, used_names):
    """从脚本路径生成 sheet 名。
    规则：去除 iml_ 前缀和 .sql 后缀。
    超过31字符时：去掉 fml_ 前缀保留模块号(如 f03)，去除冗余后缀词。
    处理重名：末尾加序号。
    """
    basename = os.path.basename(script_path)
    name = basename
    if name.startswith('iml_'):
        name = name[4:]
    if name.endswith('.sql'):
        name = name[:-4]
    # 特殊：update_ 开头的去掉 update_ 前缀
    if name.startswith('update_fml_'):
        name = name[7:]

    if len(name) > 31:
        # 超长：去掉 fml_ 前缀，保留模块号 (f01, f03, rpts_m_d 等)
        short = name
        if short.startswith('fml_'):
            short = short[4:]
        # 去除常见冗余后缀
        short = re.sub(r'_init_\d{8}$', '_init', short)  # _init_20251124 -> _init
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


def set_internal_hyperlink(cell, sheet_name, cell_ref='A1'):
    """设置工作簿内部超链接（跳转到指定 sheet 的单元格）。
    使用 Hyperlink 对象并仅设置 location（不设 target），确保是内部跳转。
    """
    cell.value = '查看映射'
    cell.hyperlink = Hyperlink(
        ref=cell.coordinate,
        location=f"'{sheet_name}'!{cell_ref}",
        display='查看映射',
    )
    cell.font = Font(name='Arial', size=10, color='0000FF', underline='single')
    cell.alignment = Alignment(horizontal='center', vertical='center')


def generate_one_sheet(ws, all_groups):
    """为单个脚本生成一个 sheet 的内容（字段映射+表关联+子句）。

    复用 _gen_mapping_f03_int_income.generate_mapping_doc 的逻辑，
    但去掉硬编码的 GROUP_TGT_TABLES，全部动态从 all_groups 取。
    """
    row_idx = 1
    n_groups = len(all_groups)
    labels = build_group_labels(all_groups)
    N_COLS = 9  # 字段映射9列：目标模式/表/字段/字段中文名 + 源模式/表/字段/字段中文名 + 映射规则
    for gi, group in enumerate(all_groups):
        if gi > 0:
            row_idx += 2  # 组间空一行

        # 组标签
        ws.cell(row=row_idx, column=1,
                value=f'字段映射描述：{labels[gi]}')
        apply_section_style(ws, row_idx, N_COLS); row_idx += 1

        # 字段映射表头（C后增"目标字段中文名"，F后增"源字段中文名"）
        headers = ['目标模式名', '目标表名', '目标字段名', '目标字段中文名',
                   '源模式名', '源表名', '源字段名', '源字段中文名', '映射规则']
        for c, h in enumerate(headers, 1):
            ws.cell(row=row_idx, column=c, value=h)
        apply_header_style(ws, row_idx, N_COLS); row_idx += 1

        tgt_table = group['tgt_table']
        tgt_schema = group.get('tgt_schema', UNIFIED_SCHEMA)

        # exchange subpartition 特殊处理：源表字段直接映射到目标表同名字段
        if group.get('is_exchange'):
            src_table = group.get('src_table', '')
            # exchange 分组无字段列表，输出一行说明性映射
            ws.cell(row=row_idx, column=1, value=tgt_schema)
            ws.cell(row=row_idx, column=2, value=tgt_table)
            ws.cell(row=row_idx, column=3, value='*')
            ws.cell(row=row_idx, column=4, value='')
            ws.cell(row=row_idx, column=5, value=tgt_schema)
            ws.cell(row=row_idx, column=6, value=src_table)
            ws.cell(row=row_idx, column=7, value='*')
            ws.cell(row=row_idx, column=8, value='')
            ws.cell(row=row_idx, column=9, value=f'exchange subpartition: {src_table} 全表字段直接映射到 {tgt_table}')
            apply_data_style(ws, row_idx, N_COLS); row_idx += 1
        else:
            seen_pairs = set()
            for col_info in group['columns']:
                tgt_field = col_info['col']
                expr = col_info['expr']
                tgt_field_cn = get_field_cn(tgt_table, tgt_field)

                if col_info['is_constant']:
                    key = (tgt_field, '常量', '-')
                    if key in seen_pairs:
                        continue
                    seen_pairs.add(key)
                    ws.cell(row=row_idx, column=1, value=tgt_schema)
                    ws.cell(row=row_idx, column=2, value=tgt_table)
                    ws.cell(row=row_idx, column=3, value=tgt_field)
                    ws.cell(row=row_idx, column=4, value=tgt_field_cn)
                    ws.cell(row=row_idx, column=5, value='')
                    ws.cell(row=row_idx, column=6, value='常量')
                    ws.cell(row=row_idx, column=7, value='-')
                    ws.cell(row=row_idx, column=8, value='')
                    ws.cell(row=row_idx, column=9, value=expr)
                    apply_data_style(ws, row_idx, N_COLS); row_idx += 1
                else:
                    # sources 已是 [(schema, table, field), ...] 格式（递归解析后直接是真实表名和schema）
                    for src_schema, src_table, field in col_info['sources']:
                        key = (tgt_field, src_table, field)
                        if key in seen_pairs:
                            continue
                        seen_pairs.add(key)
                        src_field_cn = get_field_cn(src_table, field)
                        ws.cell(row=row_idx, column=1, value=tgt_schema)
                        ws.cell(row=row_idx, column=2, value=tgt_table)
                        ws.cell(row=row_idx, column=3, value=tgt_field)
                        ws.cell(row=row_idx, column=4, value=tgt_field_cn)
                        ws.cell(row=row_idx, column=5, value=src_schema)
                        ws.cell(row=row_idx, column=6, value=src_table)
                        ws.cell(row=row_idx, column=7, value=field)
                        ws.cell(row=row_idx, column=8, value=src_field_cn)
                        ws.cell(row=row_idx, column=9, value=expr)
                        apply_data_style(ws, row_idx, N_COLS); row_idx += 1

        # 表关联描述（E列增"表中文名"，对应C列源表名）
        ws.cell(row=row_idx, column=1, value='表关联描述:')
        ws.cell(row=row_idx, column=2, value='源模式名')
        ws.cell(row=row_idx, column=3, value='源表名')
        ws.cell(row=row_idx, column=4, value='源表别名')
        ws.cell(row=row_idx, column=5, value='表中文名')
        ws.cell(row=row_idx, column=6, value='关联类型')
        ws.cell(row=row_idx, column=7, value='关联条件 / 过滤条件')
        apply_header_style(ws, row_idx, N_COLS); row_idx += 1

        sq_texts = group.get('subquery_texts', {})
        for schema, table, alias, jt, jc in group['joins']:
            if table == '(subquery)':
                # 子查询：源表名输出完整子查询文本（含注释）
                sq_text = sq_texts.get(alias, '(子查询)')
                ws.cell(row=row_idx, column=1, value='')
                ws.cell(row=row_idx, column=2, value='')
                ws.cell(row=row_idx, column=3, value=sq_text)
                # 无别名子查询（内部分配的 _subquery_N）别名留空
                display_alias = '' if alias.startswith('_subquery_') else alias
                ws.cell(row=row_idx, column=4, value=display_alias)
                ws.cell(row=row_idx, column=5, value='')
                ws.cell(row=row_idx, column=6, value=jt)
                ws.cell(row=row_idx, column=7, value=jc)
            else:
                ws.cell(row=row_idx, column=2, value=schema)
                ws.cell(row=row_idx, column=3, value=table)
                ws.cell(row=row_idx, column=4, value=alias)
                ws.cell(row=row_idx, column=5, value=get_table_cn(table))
                ws.cell(row=row_idx, column=6, value=jt)
                ws.cell(row=row_idx, column=7, value=jc)
            apply_data_style(ws, row_idx, N_COLS); row_idx += 1

        # where / groupby / having / orderby
        clauses = [
            ('过滤条件（where）', group['where']),
            ('分组条件（group by）', group['groupby']),
            ('聚合分组（having)', group['having']),
            ('排序(order by)', group['orderby']),
        ]
        for label, value in clauses:
            ws.cell(row=row_idx, column=1, value=label)
            ws.cell(row=row_idx, column=2, value=value)
            apply_data_style(ws, row_idx, N_COLS); row_idx += 1

    set_col_widths(ws, [16, 36, 22, 22, 16, 36, 22, 22, 55])


def main():
    print("=" * 70)
    print("批量解析财务集市模型层所有脚本")
    print("=" * 70)

    # 1. 检查输入文件
    if not os.path.exists(INPUT_XLSX):
        print(f"ERROR: 输入文件不存在: {INPUT_XLSX}")
        return
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # 2. 复制清单文件作为输出基础（保留目录 + 手工映射两个sheet）
    print(f"  复制清单文件作为输出基础...")
    shutil.copy2(INPUT_XLSX, OUTPUT_XLSX)
    print(f"  -> {OUTPUT_XLSX}")

    # 3. 打开输出文件，添加每个脚本的映射sheet
    print(f"\n  打开输出文件，开始批量解析...")
    wb = openpyxl.load_workbook(OUTPUT_XLSX)
    ws_dir = wb[INPUT_SHEET_DIR]

    # 读取目录中所有脚本路径（C列，从第2行开始）
    scripts = []
    for r in range(2, ws_dir.max_row + 1):
        system = ws_dir.cell(row=r, column=1).value
        job = ws_dir.cell(row=r, column=2).value
        path = ws_dir.cell(row=r, column=3).value
        if path and str(path).strip():
            scripts.append({
                'row': r,
                'system': str(system or '').strip(),
                'job': str(job or '').strip(),
                'path': str(path).strip(),
                'idx': len(scripts) + 1,
            })
    print(f"  共 {len(scripts)} 个脚本待解析")

    # 4. 逐个解析脚本并创建sheet
    success = 0
    failed = []
    used_sheet_names = set()
    # 保留手工映射sheet名，避免冲突
    used_sheet_names.add(INPUT_SHEET_MANUAL.lower())
    used_sheet_names.add(INPUT_SHEET_DIR.lower())

    for i, script in enumerate(scripts):
        sql_path = os.path.join(PROJECT_ROOT, script['path'])
        sheet_name = make_sheet_name(script['path'], used_sheet_names)
        progress = f'[{i+1}/{len(scripts)}]'
        print(f"  {progress} {script['path']} -> {sheet_name}", end='')

        # 检查SQL文件是否存在
        if not os.path.exists(sql_path):
            print(f' FAILED: SQL文件不存在')
            failed.append((script['path'], 'SQL文件不存在'))
            continue

        try:
            # 解析SQL
            all_groups = extract_all_groups_full(sql_path)
            if not all_groups:
                print(f' WARN: 未提取到任何映射组')
                failed.append((script['path'], '未提取到映射组'))
                continue

            # 创建新sheet并填充
            ws = wb.create_sheet(sheet_name)
            generate_one_sheet(ws, all_groups)

            # 在目录中添加内部超链接到D列
            r = script['row']
            cell = ws_dir.cell(row=r, column=4)
            # 对于已有手工映射的脚本（如f03，原D列值为"xxx!A1"形式），
            # 指向手工映射sheet；其他脚本指向新生成的sheet
            existing_link = cell.value
            if existing_link and '!' in str(existing_link):
                # 已有手工映射超链接（如 "iml_fml_f03_int_income_expns_in!A1"）
                link_target = str(existing_link)
                if "'" not in link_target:
                    sheet_part, cell_part = link_target.split('!', 1)
                    tgt_sheet = sheet_part
                    tgt_cell = cell_part
                else:
                    # 去掉首尾引号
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

    # 5. 设置目录sheet列宽
    set_col_widths(ws_dir, [10, 50, 60, 20])

    # 6. 保存
    print(f"\n  保存输出文件...")
    wb.save(OUTPUT_XLSX)
    wb.close()

    # 7. 汇总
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
