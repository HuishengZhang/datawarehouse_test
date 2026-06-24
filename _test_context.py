import sys
sys.path.insert(0, '/Users/yolandalu/Desktop/数仓集市元数据解析_0614')
from parse_11scripts import _extract_query_context

with open('dml_hdw/icl/icl_cmm_corp_cust_basic_info.sql', 'r', encoding='utf-8', errors='replace') as f:
    raw_sql = f.read()

ctx = _extract_query_context(raw_sql)
print('目标表:', list(ctx.keys()))
for tgt, info in ctx.items():
    print('---')
    print(tgt)
    print('JOIN数量:', len(info['joins']))
    for j in info['joins'][:5]:
        print(' ', j)
    print('WHERE长度:', len(info['where']))
    print('WHERE前200:', info['where'][:200])
    print('子查询数量:', len(info['subqueries']))
