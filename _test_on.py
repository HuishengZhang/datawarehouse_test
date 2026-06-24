import sys
sys.path.insert(0, '/Users/yolandalu/Desktop/数仓集市元数据解析_0614')
from parse_11scripts import _extract_query_context

with open('dml_hdw/icl/icl_cmm_corp_cust_basic_info.sql', 'r', encoding='utf-8', errors='replace') as f:
    raw_sql = f.read()

ctx = _extract_query_context(raw_sql)
info = ctx['CMM_CORP_CUST_BASIC_INFO_EX01']
print(info['joins'][1])
