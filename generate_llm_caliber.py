#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""根据 complex_fields_compact.json 中每个字段的 SQL 逻辑生成自然中文业务口径。"""

import json
import re

INPUT_PATH = "/Users/yolandalu/Desktop/数仓集市元数据解析_0614/complex_fields_compact.json"
OUTPUT_PATH = "/Users/yolandalu/Desktop/数仓集市元数据解析_0614/llm_caliber_cache.json"

TERM = {
    # 目标字段
    "CUST_NAME": "客户名称",
    "CUST_EN_NAME": "客户英文名称",
    "CUST_KIND_CD": "客户种类代码",
    "BELONG_ORG_ID": "所属机构编号",
    "OPEN_ACCT_ORG_ID": "开户机构编号",
    "CREATE_CHN_CD": "创建渠道代码",
    "CUST_MGR_ID": "客户经理编号",
    "CORP_SIZE_CD": "企业规模代码",
    "INDUS_CATEGY_CD": "行业门类代码",
    "INDUS_TYPE_CD": "行业类型代码",
    "INDUS_TYPE_CD_CRDTC": "信贷行业类型代码",
    "RG_CD": "行政区划代码",
    "CTY_RG_CD": "国家及行政区划代码",
    "ECON_CHAR_CD": "经济性质代码",
    "ECON_TYPE_CD": "经济类型代码",
    "NATNAL_ECON_DEPT_TYPE_CD": "国民经济部门类型代码",
    "BUS_LICS_EXP_DT": "营业执照到期日期",
    "GROUP_CUST_FLG": "集团客户标志",
    "CBRC_SB_FLG": "银监小企业标志",
    "OFF_SHORE_CUST_FLG": "离岸客户标志",
    "STRATE_NEW_INDUS_CLS_CD": "战略性新兴产业分类代码",
    "LIST_CORP_FLG": "上市公司标志",
    "STAMENT_FLG": "自证声明标志",
    "TAX_RESDNT_CTY_CD": "税收居民国家代码",
    "BASIC_ACCT_OPEN_BANK_NAME": "基本账户开户行名称",
    "BEL_THI_FLG": "两高行业标志",
    "TRAST_TAX_REGI_CERT_FLG": "办理税务登记证标志",
    "CTY_KEY_ENTERP_FLG": "国家重点企业标志",
    "GROUP_CORP_FLG": "集团客户标志",
    "GROUP_PARENT_CORP_ID": "集团母公司编号",
    "LMT_OR_ENCRGE_INDUS_CD": "限制或鼓励行业代码",
    "GREEN_CRDT_CUST_FLG": "绿色信贷客户标志",
    "ESCP_DEBT_CORP_FLG": "逃废债企业标志",
    "IS_MX_OPER_ITEM_FLG": "有进出口经营项标志",
    "RESDNT_FLG": "居民标志",
    "WORK_ADDR": "办公地址",
    "WORK_ADDR_ZIP_CD": "办公地址邮政编码",
    "POSTA_ADDR": "通讯地址",
    "POSTA_ADDR_ZIP_CD": "通讯地址邮政编码",
    "PROD_MANG_ADDR": "生产经营地址",
    "PROD_MANG_ADDR_ZIP_CD": "生产经营地址邮政编码",
    "MANG_SITE_CD": "经营所在地行政区划代码",
    "DEP_CLASS_CUST_FLG": "存款类客户标志",
    "LOAN_CLASS_CUST_FLG": "信贷客户标志",
    "GUAR_CLASS_CUST_FLG": "担保客户标志",
    "CORP_CLOSE_FLG": "企业关停标志",
    "CUST_ID": "客户编号",
    "CUST_TYPE_CD": "客户类型代码",
    "CRDT_CUST_TYPE_CD": "信贷客户类型代码",
    "CORP_TYPE_CD": "企业类型代码",
    "NATION_TAX_RGST_CERT_NUM": "国税登记证号码",
    "MANG_FIELD_AREA": "经营场地面积",
    "RELA_GROUP_TYPE_CD": "关联集团类型代码",
    "LABOR_INTE_FLG": "劳动密集型标志",
    "PRIT_ETP_FLG": "民营企业标志",
    "CTYSD_CORP_FLG": "农村企业标志",
    "CORP_GROW_STAGE_CD": "企业成长阶段代码",
    "CRDT_CUST_FLG": "授信客户标志",
    "GROUP_CUST_ID": "集团客户编号",
    "GREEN_CRDT_CLS_CD": "绿色信贷分类代码",
    "OPEN_ACCT_TELLER_ID": "开户柜员编号",
    "OPEN_ACCT_CHN_CD": "开户渠道代码",
    "DEPOSITR_CATE_CD": "存款人类别代码",
    "CUST_STATUS_CD": "客户状态代码",
    "CORP_YEAR_BUS_LMT": "企业年营业额",
    "ORGNZ_CD": "组织机构代码",
    "ORGNZ_TYPE_CD": "组织机构类型代码",
    "SOCI_CRDT_CD": "社会信用代码",
    "ECON_ORGNZ_FORM_CD": "经济组织形式代码",
    "CURR_CD": "币种代码",
    "CORP_RGSTION_TYPE": "企业登记注册类型",
    "PAID_IN_CAPITAL_CURR_CD": "实收资本币种代码",
    "INVTOR_CTY_CD": "投资方国家代码",
    "SINGLE_LP_FLG": "独立法人标志",
    "HIGH_NEW_TECH_CORP_FLG": "高新技术企业标志",
    "RELA_PARTY_FLG": "关联方标志",
    "HOLD_TYPE_CD": "控股类型代码",
    "OPEN_CAP": "开办资金",
    "BASIC_ACCT_ACCT_NUM": "基本账户账号",
    "GREEN_CRDT_CLS_NEW": "绿色信贷分类新代码",
    "SCI_TECH_CORP_CLS_CD": "科技型企业分类代码",
    "DOM_OVERS_FLG": "境内外标志",
    "GREEN_BOND_PROJ_FLG": "绿色债券项目标志",
    "OWNSP_TYPE_CD": "所有制类型代码",
    "GOVER_FIN_PLAT_FLG": "政府融资平台标志",
    "SHORT_CHECK_BLKLIST_FLG": "空头支票黑名单标志",
    "FIR_LON_DT": "首贷日期",
    "ORGNZ_SURVIV_STATUS_CD": "组织机构存续状态代码",
    "CORP_IDTI_IDF_TYPE_CD": "企业身份标识类型代码",
    "MAJOR_CONTRIOR_CNT": "主要出资人个数",
    "ACTL_CTRLER_CNT": "实际控制人个数",
    "FIN_DEPT_PHONE": "财务部门联系电话",
    "HAVE_BOD_FLG": "是否设立董事会标志",
    # 源字段（表达式中出现）
    "corp_name": "企业名称",
    "group_name": "集团名称",
    "corp_en_name": "企业英文名称",
    "group_en_name": "集团英文名称",
    "corp_party_type_cd": "客户派对类型代码",
    "org_subj": "机构主体编号",
    "init_system_id": "初始化系统编号",
    "rela_party_id": "关联方编号",
    "corp_size_cd": "企业规模代码",
    "belong_indus_acct": "所属行业核算代码",
    "indus_type_cd_crdtc": "信贷行业类型代码",
    "indus_type_cd_nat_stan": "国标行业类型代码",
    "work_land_dist_cd": "工作用地分布代码",
    "cert_invalid_dt": "证件失效日期",
    "party_id": "客户编号",
    "new_str_eme": "新兴产业分类代码",
    "tax_stament_flg": "税务自证声明标志",
    "tax_org_cate_cd": "税务组织类别代码",
    "basic_open_bank_name": "基本账户开户行名称",
    "tax_resdnt_idti_cd": "税收居民身份代码",
    "group_cust_type_cd": "集团客户类型代码",
    "parent_corp_cust_id": "母公司客户编号",
    "attr_val": "属性值",
    "phys_addr": "物理地址",
    "cont_addr": "联系地址",
    "zip_cd": "邮政编码",
    "dom_work_addr": "境内工作地址",
    "mang_site_dist_cd": "经营场地行政区划代码",
    "aml_dep_flag": "反洗钱存款标志",
    "aml_loan_flag": "反洗钱贷款标志",
    "aml_guar_flag": "反洗钱担保标志",
    "org_status_cd": "企业状态代码",
    "customerid": "客户编号",
    "mfcustomerid": "主客户编号",
    "customertype": "客户类型",
    "groupname": "集团名称",
    "groupabbname": "集团简称",
    "belongorgid": "所属机构编号",
    "belonguserid": "所属用户编号",
    "corp_cust_type_cd": "企业客户类型代码",
    "industrytype": "行业类型",
    "groupcredittype": "集团信用类型",
    "countrycode": "国家代码",
    "registerregioncode": "注册地区代码",
    "orgtype": "组织机构类型",
    "licensematurity": "营业执照到期日",
    "grouptype": "集团类型",
    "depositr_cate_cd": "存款人类别代码",
    "cust_status_cd": "客户状态代码",
    "corp_year_bus_lmt": "企业年营业额",
    "orgnz_cd": "组织机构代码",
    "orgnz_type_cd": "组织机构类型代码",
    "soci_crdt_cd": "社会信用代码",
    "econ_orgnz_form_cd": "经济组织形式代码",
    "corp_rgstion_type": "企业登记注册类型",
    "paid_in_capital_curr_cd": "实收资本币种代码",
    "invtor_cty_cd": "投资方国家代码",
    "strate_new_indus_cls_cd": "战略性新兴产业分类代码",
    "open_cap": "开办资金",
    "stament_flg": "自证声明标志",
    "basic_acct_acct_num": "基本账户账号",
    "group_corp_flg": "集团客户标志",
    "have_bod_flg": "是否设立董事会标志",
    "green_crdt_cust_flg": "绿色信贷客户标志",
    "green_crdt_cls_cd": "绿色信贷分类代码",
    "green_crdt_cls_new": "绿色信贷分类新代码",
    "sci_tech_corp_cls_cd": "科技型企业分类代码",
    "dom_overs_flg": "境内外标志",
    "green_bond_proj_flg": "绿色债券项目标志",
    "mang_site_cd": "经营所在地行政区划代码",
    "ownsp_type_cd": "所有制类型代码",
    "corp_close_flg": "企业关停标志",
    "gover_fin_plat_flg": "政府融资平台标志",
    "short_check_blklist_flg": "空头支票黑名单标志",
    "fir_lon_dt": "首贷日期",
    "orgnz_surviv_status_cd": "组织机构存续状态代码",
    "major_contrior_cnt": "主要出资人个数",
    "actl_ctrler_cnt": "实际控制人个数",
    "fin_dept_phone": "财务部门联系电话",
    "isfreshzqproj": "是否新债权项目标志",
    "groupstatus": "集团状态",
    "corpidetitytype": "企业身份类型",
    "crdtc_subm_corp_idti_idf_type_cd": "信贷提交企业身份标识类型代码",
    "investmencounts": "主要出资人数量",
    "actualcontrollercounts": "实际控制人数量",
    "bad_check_black": "空头支票黑名单标识",
    "firstloandate": "首次贷款日期",
    "party_name": "参与方名称",
    "itemname": "项目名称",
    "certid": "证件编号",
    "cust_num": "客户编号",
    "mem_type_cd": "成员类型代码",
    "is_mx_mgmt_righ_flg": "是否行使管理权标志",
    "org_type_cd": "组织机构类型代码",
    "open_acct_org_id": "开户机构编号",
}

# 将目标字段的大写映射自动复用到同名小写源字段
for _k, _v in list(TERM.items()):
    if _k.isupper():
        TERM.setdefault(_k.lower(), _v)


def field_term(field):
    return TERM.get(field, field)


def strip_alias(expr):
    """去掉末尾的 ` as alias` 以及外层括号。"""
    expr = expr.strip()
    expr = re.sub(r"\s+as\s+[a-zA-Z_][a-zA-Z0-9_]*\s*$", "", expr, flags=re.IGNORECASE)
    while len(expr) >= 2 and expr[0] == "(" and expr[-1] == ")":
        expr = expr[1:-1].strip()
    return expr


def split_top_level(s, sep=","):
    parts = []
    depth = 0
    cur = ""
    for ch in s:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == sep and depth == 0:
            parts.append(cur.strip())
            cur = ""
        else:
            cur += ch
    if cur.strip():
        parts.append(cur.strip())
    return parts


def parse_simple_field(expr):
    m = re.fullmatch(r"([a-zA-Z_][a-zA-Z0-9_]*)\.([a-zA-Z_][a-zA-Z0-9_]*)", expr.strip())
    if m:
        return m.group(1), m.group(2)
    return None


def is_simple_field(expr):
    return parse_simple_field(expr) is not None


def literal_phrase(s):
    s = s.strip()
    if s.lower() == "null":
        return "空值"
    if s in ("''", '""'):
        return "空字符串"
    if re.fullmatch(r"to_date\s*\('00010101','yyyymmdd'\)", s, re.IGNORECASE):
        return "系统最早日期"
    if re.fullmatch(r"to_date\s*\('29991231','yyyymmdd'\)", s, re.IGNORECASE):
        return "远期最大日期"
    m = re.fullmatch(r"to_date\s*\('(\d{8})','yyyymmdd'\)", s, re.IGNORECASE)
    if m:
        return f"日期{m.group(1)}"
    return f"固定值{s}"


def field_phrase(table, field):
    return f"来源表 {table} 的{field_term(field)}"


def humanize_expr(expr):
    """将单个 SQL 表达式转换为一个不带句号的描述短语（无句首动词）。"""
    expr = strip_alias(expr).strip()

    # 空字符串 / null
    if expr in ("''", '""'):
        return "空字符串"
    if expr.lower() == "null":
        return "空值"

    # 纯数字字面量
    if re.fullmatch(r"\d+", expr):
        return f"固定值'{expr}'"

    # 字符串字面量 / to_date 等日期字面量
    if re.fullmatch(r"'[^']*'", expr) or re.fullmatch(r"to_date\s*\('.*','yyyymmdd'\)", expr, re.IGNORECASE):
        return literal_phrase(expr)

    # nvl
    m = re.fullmatch(r"nvl\s*\((.*)\)", expr, re.IGNORECASE | re.DOTALL)
    if m:
        args = split_top_level(m.group(1), ",")
        if len(args) >= 2:
            inner = humanize_expr(args[0])
            default = humanize_expr(",".join(args[1:]))
            return f"{inner}，若为空则取{default}"

    # coalesce
    m = re.fullmatch(r"coalesce\s*\((.*)\)", expr, re.IGNORECASE | re.DOTALL)
    if m:
        args = split_top_level(m.group(1), ",")
        phrases = [humanize_expr(a) for a in args]
        return f"依次取{'、'.join(phrases)}中的第一个非空值"

    # decode
    m = re.fullmatch(r"decode\s*\((.*)\)", expr, re.IGNORECASE | re.DOTALL)
    if m:
        args = split_top_level(m.group(1), ",")
        if args:
            source = humanize_expr(args[0])
            return f"根据{source}映射转换得到的值"

    # case when ... then ... [when ... then ...] else ... end
    m = re.fullmatch(r"case\s+(.+?)\s+end", expr, re.IGNORECASE | re.DOTALL)
    if m:
        inner = m.group(1).strip()
        when_iter = re.finditer(
            r"when\s+(.+?)\s+then\s+(.+?)(?=\s+(?:when|else)\b)",
            inner,
            re.IGNORECASE | re.DOTALL,
        )
        pairs = [(w.group(1).strip(), w.group(2).strip()) for w in when_iter]
        else_m = re.search(r"else\s+(.+)$", inner, re.IGNORECASE | re.DOTALL)
        if pairs:
            clauses = []
            for cond, then_v in pairs:
                clauses.append(f"当{humanize_condition(cond)}时取{humanize_expr(then_v)}")
            if else_m:
                clauses.append(f"否则取{humanize_expr(else_m.group(1).strip())}")
            return "，".join(clauses)

    # trim
    m = re.fullmatch(r"trim\s*\((.*)\)", expr, re.IGNORECASE | re.DOTALL)
    if m:
        inner = humanize_expr(m.group(1))
        return f"{inner}（去除空格）"

    # replace
    m = re.fullmatch(r"replace\s*\((.*),(.*),(.*)\)", expr, re.IGNORECASE | re.DOTALL)
    if m:
        src = humanize_expr(m.group(1))
        from_v = m.group(2).strip()
        to_v = m.group(3).strip()
        return f"将{src}中的{from_v}替换为{to_v}后得到的值"

    # 简单字段引用
    sf = parse_simple_field(expr)
    if sf:
        return field_phrase(sf[0], sf[1])

    return expr


def humanize_condition(cond):
    cond = cond.strip()

    # trim(x) is [not] null
    m = re.fullmatch(r"trim\s*\(([^)]+)\)\s+is\s+not\s+null", cond, re.IGNORECASE)
    if m:
        sf = parse_simple_field(m.group(1))
        if sf:
            return f"{field_phrase(sf[0], sf[1])}（去除空格）不为空"
        return f"{m.group(1)}（去除空格）不为空"
    m = re.fullmatch(r"trim\s*\(([^)]+)\)\s+is\s+null", cond, re.IGNORECASE)
    if m:
        sf = parse_simple_field(m.group(1))
        if sf:
            return f"{field_phrase(sf[0], sf[1])}（去除空格）为空"
        return f"{m.group(1)}（去除空格）为空"

    # x is [not] null
    m = re.fullmatch(r"([a-zA-Z_][a-zA-Z0-9_]*\.[a-zA-Z_][a-zA-Z0-9_]*)\s+is\s+not\s+null", cond, re.IGNORECASE)
    if m:
        sf = parse_simple_field(m.group(1))
        if sf:
            return f"{field_phrase(sf[0], sf[1])}不为空"
        return f"{m.group(1)}不为空"
    m = re.fullmatch(r"([a-zA-Z_][a-zA-Z0-9_]*\.[a-zA-Z_][a-zA-Z0-9_]*)\s+is\s+null", cond, re.IGNORECASE)
    if m:
        sf = parse_simple_field(m.group(1))
        if sf:
            return f"{field_phrase(sf[0], sf[1])}为空"
        return f"{m.group(1)}为空"

    # x in (...)
    m = re.fullmatch(r"(.+?)\s+in\s*\((.+)\)", cond, re.IGNORECASE)
    if m:
        left = m.group(1).strip()
        vals = m.group(2).strip()
        sf = parse_simple_field(left)
        if sf:
            return f"{field_phrase(sf[0], sf[1])}在{vals}范围内"
        left_h = humanize_expr(left)
        return f"{left_h}在{vals}范围内"

    # trim(x) = value
    m = re.fullmatch(r"trim\s*\(([^)]+)\)\s*=\s*(.+)", cond, re.IGNORECASE)
    if m:
        sf = parse_simple_field(m.group(1))
        right = m.group(2).strip()
        right_h = literal_phrase(right)
        if sf:
            return f"{field_phrase(sf[0], sf[1])}（去除空格）等于{right_h}"
        return f"{m.group(1)}（去除空格）等于{right_h}"

    # x = value
    m = re.fullmatch(r"(.+?)\s*=\s*(.+)", cond, re.IGNORECASE)
    if m:
        left = m.group(1).strip()
        right = m.group(2).strip()
        right_h = literal_phrase(right)
        sf = parse_simple_field(left)
        if sf:
            return f"{field_phrase(sf[0], sf[1])}等于{right_h}"
        return f"{left}等于{right_h}"

    return cond


def is_literal_phrase(phrase):
    return (
        phrase.startswith("固定值")
        or phrase == "空字符串"
        or phrase == "空值"
        or phrase == "系统最早日期"
        or phrase == "远期最大日期"
        or phrase.startswith("日期")
    )


def generate_desc(item):
    field = item["tgt_field"]
    tech = item["tech_caliber"]
    field_cn = field_term(field)

    parts = [strip_alias(p).strip() for p in tech.split(";") if p.strip()]
    if not parts:
        return f"该字段为{field_cn}。"

    primary = humanize_expr(parts[0])

    # 句首连接处理
    if primary.startswith("根据") or primary.startswith("依次取") or primary.startswith("当") or primary.startswith("将"):
        body = primary
    else:
        body = f"取{primary}"

    # 处理第二部分（多为备选来源），若与主表达式重复则忽略
    if len(parts) > 1:
        secondary = humanize_expr(parts[1])
        if not is_literal_phrase(secondary) and secondary not in primary:
            if secondary.startswith("根据") or secondary.startswith("依次取") or secondary.startswith("当") or secondary.startswith("将"):
                body += f"；否则{secondary}"
            else:
                body += f"；否则取{secondary}"

    if field.endswith("_FLG"):
        topic = field_cn.replace("标志", "")
        desc = f"用于标识{topic}，{body}。"
    else:
        desc = f"该字段为{field_cn}，{body}。"

    return desc


def main():
    with open(INPUT_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)

    result = {}
    for item in data:
        key = f"{item['tgt_table']}.{item['tgt_field']}".upper()
        result[key] = generate_desc(item)

    with open(OUTPUT_PATH, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print(f"已生成 {len(result)} 条业务口径描述，保存至 {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
