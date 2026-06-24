import re

with open('dml_hdw/icl/icl_cmm_corp_cust_basic_info.sql', 'r', encoding='utf-8', errors='replace') as f:
    raw_sql = f.read()

ctas_pattern = re.compile(
    r'(?i)create\s+table\s+'
    r'(?:\$\{(\w+?)_schema\}\.)?(\w+).*?as\s+select',
    re.DOTALL
)

for m in ctas_pattern.finditer(raw_sql):
    print('MATCH:', m.group(2))
    print('START:', m.start())
    print('TEXT:', raw_sql[m.start():m.start()+200])
    print('---')
