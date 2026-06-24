import re
import sys
sys.path.insert(0, '/Users/yolandalu/Desktop/数仓集市元数据解析_0614')
from parse_11scripts import _extract_query_context

with open('dml_hdw/icl/icl_cmm_corp_cust_basic_info.sql', 'r', encoding='utf-8', errors='replace') as f:
    raw_sql = f.read()

# 直接测试 CTAS 模式
ctas_pattern = re.compile(
    r'(?i)create\s+table\s+'
    r'\$\{(\w+?)_schema\}\.(\w+).*?as\s+select\s+(?!\*)',
    re.DOTALL
)
print('Pattern:', ctas_pattern.pattern)
for m in ctas_pattern.finditer(raw_sql):
    print('MATCH:', m.group(2))
