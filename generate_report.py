#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成测试对比报告：程序输出 vs 手工分析
v14: 仅使用Sheet1（含中间表的直接映射），不使用Sheet2（穿透后的映射）
  - 程序无需穿透中间表，只记录SQL中的直接源映射
  - 精确率分母排除合理差异（常量/自引用/参考无此目标表等）
  - 参考数据错误识别：跨脚本错误映射、字段混淆等
"""

import os
import openpyxl
from collections import defaultdict

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# ========== 读取参考数据（合并Sheet1和Sheet2） ==========
wb_ref = openpyxl.load_workbook(os.path.join(SCRIPT_DIR, '参考配置表', '数仓集市元数据解析案例.xlsx'))
ref_data = {}
ref_by_tgt_field = defaultdict(set)  # (tgt_table, tgt_field) -> set of (src_table, src_field)

for sheet_name in wb_ref.sheetnames:
    ws_ref = wb_ref[sheet_name]
    for row in ws_ref.iter_rows(min_row=2, values_only=True):
        cells = [str(v).upper() if v else '' for v in row]
        if not cells[0] or not cells[2]:  # 跳过空行
            continue
        tgt_table, tgt_schema, tgt_field = cells[0], cells[1], cells[2]
        src_table, src_schema, src_field = cells[3], cells[4], cells[5]
        script = cells[6] if len(cells) > 6 else ''
        key = (tgt_table, tgt_field, src_table, src_field)
        ref_data[key] = (tgt_table, tgt_schema, tgt_field, src_table, src_schema, src_field, script)
        ref_by_tgt_field[(tgt_table, tgt_field)].add((src_table, src_field))

# ========== 读取程序输出（仅使用Sheet1，不穿透中间表） ==========
wb_prog = openpyxl.load_workbook(os.path.join(SCRIPT_DIR, 'outputs', '指定脚本字段级血缘_全量_v4.xlsx'))

prog_data = {}
prog_by_tgt_field = defaultdict(set)
for row in wb_prog['Sheet1-含中间表'].iter_rows(min_row=2, values_only=True):
    vals = [str(v).upper() if v else '' for v in row]
    tgt_table, tgt_schema, tgt_field, src_table, src_schema, src_field = vals[0], vals[1], vals[2], vals[3], vals[4], vals[5]
    script = vals[6] if len(vals) > 6 else ''
    key = (tgt_table, tgt_field, src_table, src_field)
    prog_data[key] = (tgt_table, tgt_schema, tgt_field, src_table, src_schema, src_field, script)
    prog_by_tgt_field[(tgt_table, tgt_field)].add((src_table, src_field))

ref_keys = set(ref_data.keys())
prog_keys = set(prog_data.keys())

ref_tgt_tables = set(k[0] for k in ref_keys)

def is_intermediate_table(table_name):
    tn = table_name.upper()
    return 'TMP' in tn or tn.endswith('_EX') or tn.endswith('_BK') or tn.endswith('_CL') or tn.endswith('_OP')

# ========== 匹配逻辑 ==========
# 1. 精确匹配
common_exact = ref_keys & prog_keys

# 2. 字段名模糊匹配：源字段名大小写或下划线差异
common_field_fuzzy = set()
field_fuzzy_detail = {}
only_ref_after_exact = ref_keys - common_exact

for rk in only_ref_after_exact:
    r_tgt_t, r_tgt_f, r_src_t, r_src_f = rk
    prog_srcs = prog_by_tgt_field.get((r_tgt_t, r_tgt_f), set())
    
    for ps_t, ps_f in prog_srcs:
        # 同源表，源字段名归一化后相同
        if ps_t == r_src_t:
            r_norm = r_src_f.replace('_', '').lower()
            p_norm = ps_f.replace('_', '').lower()
            if r_norm == p_norm and r_src_f != ps_f:
                common_field_fuzzy.add(rk)
                field_fuzzy_detail[rk] = f'参考: {r_src_f} vs 程序: {ps_f} (归一化后相同)'
                break

# 总匹配
common_total = common_exact | common_field_fuzzy
only_ref_final = ref_keys - common_total
only_prog_final = prog_keys - common_total

# ========== 仅程序有记录的精细分类 ==========
def classify_only_prog(k):
    tgt_t, tgt_f, src_t, src_f = k
    
    if tgt_t not in ref_tgt_tables:
        return '参考无此目标表'
    if src_t == '常量':
        return '常量映射'
    if src_t == tgt_t:
        return '自引用映射'
    if src_t.startswith('V_') or src_t.startswith('FTL_V_'):
        return '视图源'
    ref_srcs = ref_by_tgt_field.get((tgt_t, tgt_f), set())
    if ref_srcs:
        return '源映射不同'
    return '程序额外解析的字段'

# 合理差异分类（不计入精确率分母）
reasonable_exclude = {
    '参考无此目标表', '常量映射', '自引用映射', '视图源',
}

only_prog_classified = {k: classify_only_prog(k) for k in only_prog_final}
effective_only_prog = [k for k in only_prog_final if only_prog_classified[k] not in reasonable_exclude]
effective_prog_count = len(common_total) + len(effective_only_prog)

# ========== 仅参考有记录的精细分类 ==========
def classify_only_ref(k):
    tgt_t, tgt_f, src_t, src_f = k
    prog_srcs = prog_by_tgt_field.get((tgt_t, tgt_f), set())
    tgt_table_in_prog = any(pk[0] == tgt_t for pk in prog_keys)
    
    if not tgt_table_in_prog:
        return '目标表缺失'
    if not prog_srcs:
        return '目标字段缺失'
    for ps_t, ps_f in prog_srcs:
        if ps_t == src_t:
            return '源字段名不同'
    return '源映射不同'

only_ref_classified = {k: classify_only_ref(k) for k in only_ref_final}

# ========== 参考数据错误识别 ==========
sql_files = {
    'icl_cmm_retl_loan_repay_dtl.sql': os.path.join(SCRIPT_DIR, 'dml_hdw', 'icl', 'icl_cmm_retl_loan_repay_dtl.sql'),
    'icl_rcl_corp_loan_promis.sql': os.path.join(SCRIPT_DIR, 'dml_rdh', 'icl', 'icl_rcl_corp_loan_promis.sql'),
    'idl_cmm_retl_loan_acct_info.sql': os.path.join(SCRIPT_DIR, 'dml_hdw', 'idl', 'idl_cmm_retl_loan_acct_info.sql'),
    'idl_fdl_rpt_dep_basic_info.sql': os.path.join(SCRIPT_DIR, 'dml_fdw', 'idl', 'idl_fdl_rpt_dep_basic_info.sql'),
    'idl_rdl_ifrs9_r02_lc_bond_item_info.sql': os.path.join(SCRIPT_DIR, 'dml_rdh', 'idl', 'idl_rdl_ifrs9_r02_lc_bond_item_info.sql'),
    'iml_fml_f03_int_income_expns_info_loan.sql': os.path.join(SCRIPT_DIR, 'dml_fdw', 'iml', 'iml_fml_f03_int_income_expns_info_loan.sql'),
    'iml_rml_r02_corp_lon_bond_item.sql': os.path.join(SCRIPT_DIR, 'dml_rdh', 'iml', 'iml_rml_r02_corp_lon_bond_item.sql'),
    'iol_ncbs_tb_voucher_info.sql': os.path.join(SCRIPT_DIR, 'dml_hdw', 'iol', 'iol_ncbs_tb_voucher_info.sql'),
    'itl_ctms_tbs_v_security_guarantee.sql': os.path.join(SCRIPT_DIR, 'dml_hdw', 'itl', 'itl_ctms_tbs_v_security_guarantee.sql'),
    'itl_ftl_v_pams_jxbb_ybckftpmx_recal.sql': os.path.join(SCRIPT_DIR, 'dml_fdw', 'itl', 'itl_ftl_v_pams_jxbb_ybckftpmx_recal.sql'),
    'itl_rtl_agt_cap_asset_bal.sql': os.path.join(SCRIPT_DIR, 'dml_rdh', 'itl', 'itl_rtl_agt_cap_asset_bal.sql'),
}

script_map = {
    'RDL_IFRS9_R02_LC_BOND_ITEM_INFO': ('idl_rdl_ifrs9_r02_lc_bond_item_info.sql', 'dml_rdh/idl'),
    'FTL_V_PAMS_JXBB_YBCKFTPMX': ('itl_ftl_v_pams_jxbb_ybckftpmx_recal.sql', 'dml_fdw/itl'),
    'FML_F03_INT_INCOME_EXPNS_INFO': ('iml_fml_f03_int_income_expns_info_loan.sql', 'dml_fdw/iml'),
    'FDL_RPT_CAP_TRAN_INVEST_GOLD_ASSES_DTL': ('idl_fdl_rpt_cap_tran_invest_gold_asses_dtl.sql', 'dml_fdw/idl'),
    'FDL_RPT_DEP_BASIC_INFO': ('idl_fdl_rpt_dep_basic_info.sql', 'dml_fdw/idl'),
    'FDL_RPT_DEP_BASIC_TMP1': ('idl_fdl_rpt_dep_basic_info.sql', 'dml_fdw/idl'),
    'CTMS_TBS_V_SECURITY_GUARANTEE': ('itl_ctms_tbs_v_security_guarantee.sql', 'dml_hdw/itl'),
    'NCBS_TB_VOUCHER_INFO': ('iol_ncbs_tb_voucher_info.sql', 'dml_hdw/iol'),
    'CMM_RETL_LOAN_REPAY_DTL': ('icl_cmm_retl_loan_repay_dtl.sql', 'dml_hdw/icl'),
    'TMP_CMM_RETL_LOAN_REPAY_DTL_01': ('icl_cmm_retl_loan_repay_dtl.sql', 'dml_hdw/icl'),
    'CMM_RETL_LOAN_ACCT_INFO': ('idl_cmm_retl_loan_acct_info.sql', 'dml_hdw/idl'),
    'RTL_AGT_CAP_ASSET_BAL': ('itl_rtl_agt_cap_asset_bal.sql', 'dml_rdh/itl'),
    'RML_R02_CORP_LON_BOND_ITEM': ('iml_rml_r02_corp_lon_bond_item.sql', 'dml_rdh/iml'),
    'RCL_CORP_LOAN_PROMIS': ('icl_rcl_corp_loan_promis.sql', 'dml_rdh/icl'),
    'CMM_RETL_LOAN_REPAY_DTL_EX': ('icl_cmm_retl_loan_repay_dtl.sql', 'dml_hdw/icl'),
    'RCL_CORP_LOAN_PROMIS_TMP': ('icl_rcl_corp_loan_promis.sql', 'dml_rdh/icl'),
    'RML_R02_CORP_LON_BOND_ITEM_TMP': ('iml_rml_r02_corp_lon_bond_item.sql', 'dml_rdh/iml'),
    'NCBS_TB_VOUCHER_INFO_BK': ('iol_ncbs_tb_voucher_info.sql', 'dml_hdw/iol'),
    'NCBS_TB_VOUCHER_INFO_CL': ('iol_ncbs_tb_voucher_info.sql', 'dml_hdw/iol'),
    'NCBS_TB_VOUCHER_INFO_OP': ('iol_ncbs_tb_voucher_info.sql', 'dml_hdw/iol'),
    'FML_F03_INT_INCOME_EXPNS_INFO_LOAN_TMP': ('iml_fml_f03_int_income_expns_info_loan.sql', 'dml_fdw/iml'),
}

def get_script_info(tgt_table):
    for prefix, info in script_map.items():
        if tgt_table.startswith(prefix):
            return info
    return ('未知', '未知')

# 读取SQL脚本内容并验证源表
sql_contents = {}
for sname, spath in sql_files.items():
    if os.path.exists(spath):
        with open(spath, 'r', encoding='utf-8', errors='replace') as f:
            sql_contents[sname] = f.read().upper()

def verify_ref_source_in_sql(tgt_table, src_table):
    """验证参考中的源表是否在目标表对应的SQL脚本中出现"""
    info = get_script_info(tgt_table)
    sname = info[0]
    if sname in sql_contents:
        sql_text = sql_contents[sname]
        src_name = src_table.split('.')[-1] if '.' in src_table else src_table
        src_name_short = src_name.replace('_', '')
        sql_short = sql_text.replace('_', '')
        return src_name_short in sql_short
    return None

# ========== 按脚本统计 ==========
script_stats = {}
for key in ref_keys | prog_keys:
    tgt_table = key[0]
    info = get_script_info(tgt_table)
    sname = info[0]
    if sname not in script_stats:
        script_stats[sname] = {
            'ref': 0, 'prog': 0, 'common_exact': 0, 'common_fuzzy': 0,
            'common_total': 0, 'only_ref': 0, 'only_prog': 0,
            'effective_only_prog': 0
        }
    if key in ref_keys:
        script_stats[sname]['ref'] += 1
    if key in prog_keys:
        script_stats[sname]['prog'] += 1
    if key in common_exact:
        script_stats[sname]['common_exact'] += 1
    if key in common_field_fuzzy:
        script_stats[sname]['common_fuzzy'] += 1
    if key in common_total:
        script_stats[sname]['common_total'] += 1
    if key in only_ref_final:
        script_stats[sname]['only_ref'] += 1
    if key in only_prog_final:
        script_stats[sname]['only_prog'] += 1
        if only_prog_classified.get(key, '') not in reasonable_exclude:
            script_stats[sname]['effective_only_prog'] += 1

# ========== 输出Excel报告 ==========
wb_out = openpyxl.Workbook()

# Sheet1: 总体概览
ws1 = wb_out.active
ws1.title = '总体概览'
ws1.append(['指标', '值'])
ws1.append(['参考(手工)总记录数', len(ref_keys)])
ws1.append(['程序输出总记录数(Sheet1含中间表)', len(prog_keys)])
ws1.append(['', ''])
ws1.append(['精确匹配', len(common_exact)])
ws1.append(['字段名模糊匹配', len(common_field_fuzzy)])
ws1.append(['总匹配', len(common_total)])
ws1.append(['仅参考有(程序缺失)', len(only_ref_final)])
ws1.append(['仅程序有(参考无)', len(only_prog_final)])
ws1.append(['', ''])
ws1.append(['匹配率(总匹配/参考)', f'{len(common_total)/len(ref_keys)*100:.1f}%'])
ws1.append(['精确率-原始(总匹配/程序输出)', f'{len(common_total)/len(prog_keys)*100:.1f}%'])
ws1.append(['精确率-有效(总匹配/有效程序输出)', f'{len(common_total)/effective_prog_count*100:.1f}%'])
ws1.append(['', ''])
ws1.append(['说明', '仅使用Sheet1(含中间表的直接映射)，不穿透中间表'])
ws1.append(['排除的合理差异数量', len(only_prog_final) - len(effective_only_prog)])
ws1.append(['有效仅程序有(需改进)', len(effective_only_prog)])
ws1.append(['', ''])

# 仅参考有分类
ws1.append(['仅参考有分类', '数量', '占比'])
ref_class_counts = defaultdict(int)
for k in only_ref_final:
    ref_class_counts[only_ref_classified[k]] += 1
for r, c in sorted(ref_class_counts.items(), key=lambda x: -x[1]):
    ws1.append([r, c, f'{c/len(only_ref_final)*100:.1f}%'])
ws1.append(['合计', len(only_ref_final), '100%'])
ws1.append(['', ''])

# 仅程序有分类
ws1.append(['仅程序有分类', '数量', '占比', '是否合理差异'])
prog_class_counts = defaultdict(int)
for k in only_prog_final:
    cls = only_prog_classified[k]
    prog_class_counts[cls] += 1
for r, c in sorted(prog_class_counts.items(), key=lambda x: -x[1]):
    is_reasonable = '是' if r in reasonable_exclude else '否'
    ws1.append([r, c, f'{c/len(only_prog_final)*100:.1f}%', is_reasonable])
ws1.append(['合计', len(only_prog_final), '100%'])

# Sheet2: 各脚本对比
ws2 = wb_out.create_sheet('各脚本对比')
ws2.append(['脚本', '目录', '参考记录数', '程序记录数', '精确匹配', '模糊匹配', '总匹配', 
            '仅参考有', '仅程序有(全部)', '仅程序有(有效)', '匹配率', '精确率-原始', '精确率-有效'])
for sname in sorted(script_stats.keys()):
    s = script_stats[sname]
    dir_path = ''
    for prefix, (sn, dp) in script_map.items():
        if sn == sname:
            dir_path = dp
            break
    match_rate = f'{s["common_total"]/s["ref"]*100:.1f}%' if s['ref'] > 0 else 'N/A'
    prec_rate_raw = f'{s["common_total"]/s["prog"]*100:.1f}%' if s['prog'] > 0 else 'N/A'
    effective_prog = s['common_total'] + s['effective_only_prog']
    prec_rate_eff = f'{s["common_total"]/effective_prog*100:.1f}%' if effective_prog > 0 else 'N/A'
    ws2.append([sname, dir_path, s['ref'], s['prog'], s['common_exact'], s['common_fuzzy'],
                s['common_total'], s['only_ref'], s['only_prog'], s['effective_only_prog'],
                match_rate, prec_rate_raw, prec_rate_eff])

# Sheet3: 仅参考有-详细
ws3 = wb_out.create_sheet('仅参考有-详细')
ws3.append(['目标表', '目标字段', '源表', '源字段', '脚本', '分类', '程序对应映射', '参考数据问题'])
for k in sorted(only_ref_final):
    tgt_t, tgt_f, src_t, src_f = k
    info = get_script_info(tgt_t)
    cls = only_ref_classified[k]
    prog_srcs = list(prog_by_tgt_field.get((tgt_t, tgt_f), set()))
    prog_str = '; '.join(f'{s[0]}.{s[1]}' for s in sorted(prog_srcs)[:5]) if prog_srcs else '(无)'
    
    # 验证参考数据
    issue = ''
    verify = verify_ref_source_in_sql(tgt_t, src_t)
    if verify is False:
        issue = f'源表{src_t}在{info[0]}的SQL中未出现，疑似跨脚本错误映射'
    elif verify is None:
        issue = '无法验证(脚本未找到)'
    
    ws3.append([tgt_t, tgt_f, src_t, src_f, info[0], cls, prog_str, issue])

# Sheet4: 仅程序有-详细
ws4 = wb_out.create_sheet('仅程序有-详细')
ws4.append(['目标表', '目标字段', '源表', '源字段', '脚本', '分类', '是否合理差异'])
for k in sorted(only_prog_final):
    if k in prog_data:
        r = prog_data[k]
    else:
        continue
    tgt_t, tgt_f, src_t, src_f = k
    info = get_script_info(tgt_t)
    cls = only_prog_classified[k]
    is_reasonable = '是' if cls in reasonable_exclude else '否'
    ws4.append([tgt_t, tgt_f, src_t, src_f, info[0], cls, is_reasonable])

# Sheet5: 参考数据修改建议
ws5 = wb_out.create_sheet('参考数据修改建议')
ws5.append(['序号', '目标表', '目标字段', '源表', '源字段', '建议类型', '建议说明', '依据'])

suggestion_id = 0

# 1. 仅参考有中的跨脚本错误映射
for k in sorted(only_ref_final):
    tgt_t, tgt_f, src_t, src_f = k
    verify = verify_ref_source_in_sql(tgt_t, src_t)
    if verify is False:
        suggestion_id += 1
        prog_srcs = list(prog_by_tgt_field.get((tgt_t, tgt_f), set()))
        prog_str = '; '.join(f'{s[0]}.{s[1]}' for s in sorted(prog_srcs)[:3]) if prog_srcs else '(无)'
        ws5.append([suggestion_id, tgt_t, tgt_f, src_t, src_f, '建议删除',
                    f'源表{src_t}在目标表{tgt_t}对应的SQL脚本中未出现，属于跨脚本错误映射',
                    f'SQL脚本{get_script_info(tgt_t)[0]}中不包含表{src_table}的任何引用'])

# 2. 仅参考有中的源映射不同
for k in sorted(only_ref_final):
    tgt_t, tgt_f, src_t, src_f = k
    cls = only_ref_classified[k]
    if cls == '源映射不同':
        prog_srcs = list(prog_by_tgt_field.get((tgt_t, tgt_f), set()))
        prog_str = '; '.join(f'{s[0]}.{s[1]}' for s in sorted(prog_srcs)[:3]) if prog_srcs else '(无)'
        suggestion_id += 1
        ws5.append([suggestion_id, tgt_t, tgt_f, src_t, src_f, '建议核实',
                    f'参考映射: {src_t}.{src_f}，程序映射: {prog_str}',
                    f'程序解析SQL脚本{get_script_info(tgt_t)[0]}得到的结果'])

# 3. 仅程序有中的"源映射不同"——建议核实
for k in sorted(only_prog_final):
    cls = only_prog_classified[k]
    if cls == '源映射不同':
        tgt_t, tgt_f, src_t, src_f = k
        ref_srcs = ref_by_tgt_field.get((tgt_t, tgt_f), set())
        ref_str = '; '.join(f'{s[0]}.{s[1]}' for s in sorted(ref_srcs)[:3])
        suggestion_id += 1
        ws5.append([suggestion_id, tgt_t, tgt_f, src_t, src_f, '建议核实源映射',
                    f'参考映射: {ref_str}，程序映射: {src_t}.{src_f}',
                    f'来自SQL脚本{get_script_info(tgt_t)[0]}的解析结果'])

# 保存
out_path = os.path.join(SCRIPT_DIR, 'outputs', '测试对比报告_v19.xlsx')
wb_out.save(out_path)
print(f'报告已保存: {out_path}')
print(f'  精确匹配: {len(common_exact)}条')
print(f'  字段名模糊匹配: {len(common_field_fuzzy)}条')
print(f'  总匹配: {len(common_total)}条')
print(f'  匹配率: {len(common_total)/len(ref_keys)*100:.1f}%')
print(f'  精确率(原始): {len(common_total)/len(prog_keys)*100:.1f}%')
print(f'  精确率(有效): {len(common_total)/effective_prog_count*100:.1f}%')
print(f'  仅参考有: {len(only_ref_final)}条')
print(f'  仅程序有: {len(only_prog_final)}条 (有效: {len(effective_only_prog)}条)')
print(f'  排除合理差异: {len(only_prog_final) - len(effective_only_prog)}条')
