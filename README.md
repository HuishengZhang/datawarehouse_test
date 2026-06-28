# 数仓集市元数据血缘解析项目

对数仓集市的SQL脚本进行**字段级血缘解析**，自动提取"目标表.目标字段 ← 源表.源字段"的映射关系，生成结构化的Excel血缘映射文档。

## 项目特性

- **复杂SQL语法支持**：CTAS、INSERT ALL、exchange partition/subpartition、子查询嵌套、UNION ALL 等
- **字段级血缘映射**：解析到子查询内的最终真实表和字段，支持递归解析
- **字段/表中文名**：从元数据自动匹配字段中文名和表中文名，提升文档可读性
- **12层映射文档全量生成**：数仓5层 + 财务集市3层 + 风险集市4层
- **Schema 策略推断**：根据脚本目录自动推断目标 schema 和源 schema 提取规则

## 解析结果

对 3 个集市共 12 层映射文档进行全量生成，总计 **10835 成功 / 23 跳过 / 0 失败**：

| 集市 | 层级 | 脚本目录 | 成功 | 跳过 | 失败 |
|------|------|----------|------|------|------|
| 数仓 | 贴源层 | dml_hdw/itl | 3454 | 1 | 0 |
| 数仓 | 贴源模型层 | dml_hdw/iol | 3467 | 0 | 0 |
| 数仓 | 模型层 | dml_hdw/iml | 2110 | 0 | 0 |
| 数仓 | 共性加工层 | dml_hdw/icl | 137 | 1 | 0 |
| 数仓 | 应用层 | dml_hdw/idl | 266 | 13 | 0 |
| 财务集市 | 模型层 | dml_fdw/iml | 156 | 0 | 0 |
| 财务集市 | 贴源层 | dml_fdw/itl | 293 | 0 | 0 |
| 财务集市 | 应用层 | dml_fdw/idl | 112 | 6 | 0 |
| 风险集市 | 贴源层 | dml_rdh/itl | 408 | 0 | 0 |
| 风险集市 | 模型层 | dml_rdh/iml | 336 | 1 | 0 |
| 风险集市 | 计量层 | dml_rdh/icl | 27 | 1 | 0 |
| 风险集市 | 应用层 | dml_rdh/idl | 69 | 0 | 0 |

跳过的脚本均为非标准 SQL（drop partition、动态建表等），未提取到映射组。

## 文件结构

### 核心脚本

| 文件 | 用途 | 运行方式 |
|------|------|----------|
| `_gen_mapping_f03_int_income.py` | **通用SQL解析函数库**：SQL预处理、字段级血缘解析、表元数据加载、Schema策略推断、子查询递归解析、字段/表中文名加载 | 被其他脚本 import |
| `_gen_all_mappings.py` | 财务集市模型层映射文档生成 | `python _gen_all_mappings.py` |
| `_gen_ftl_mappings.py` | 财务集市贴源层映射文档生成 | `python _gen_ftl_mappings.py` |
| `_gen_fdl_mappings.py` | 财务集市应用层映射文档生成 | `python _gen_fdl_mappings.py` |
| `_gen_risk_mappings.py` | 风险集市4层映射文档生成（rtl/rml/rcl/rdl） | `python _gen_risk_mappings.py <rtl\|rml\|rcl\|rdl\|all>` |
| `_gen_hdw_mappings.py` | 数仓5层映射文档生成（itl/iol/iml/icl/idl） | `python _gen_hdw_mappings.py <itl\|iol\|iml\|icl\|idl\|all>` |
| `parse_11scripts.py` | 依赖模块，提供 `OUTPUT_DIR` 等常量定义 | 被其他脚本 import |
| `项目技术文档.md` | 完整技术文档（含15章，覆盖解析逻辑、匹配规则、生成结果等） | 参考文档 |

### 输出文档格式

每个映射文档（xlsx）包含：
- **目录 sheet**：列出所有脚本（序号、作业名、脚本路径、sheet 名），含内部超链接
- **各脚本 sheet**：按脚本名命名（去除前缀和 `.sql` 后缀，超过31字符截断）

每个脚本 sheet 的内容结构（按目标表分组）：

**字段映射描述**（9列）：

| A | B | C | D | E | F | G | H | I |
|---|---|---|---|---|---|---|---|---|
| 目标模式名 | 目标表名 | 目标字段名 | 目标字段中文名 | 源模式名 | 源表名 | 源字段名 | 源字段中文名 | 映射规则 |

**表关联描述**（7列）：

| A | B | C | D | E | F | G |
|---|---|---|---|---|---|---|
| 表关联描述: | 源模式名 | 源表名 | 源表别名 | 表中文名 | 关联类型 | 关联条件 / 过滤条件 |

**SQL子句**：过滤条件（where）、分组条件（group by）、聚合分组（having）、排序（order by）

### 中文名匹配规则

- **字段中文名**：优先 `(表英文名, 字段英文名)` 精确匹配；表名匹配不到时仅按字段英文名匹配，中文名不唯一时取出现次数最多的一个
- **表中文名**：按表英文名匹配，同名表多模式时取第一个
- 大小写不敏感（内部统一转大写匹配）
- 派生字段（如 `row_number() over(...)` 生成的 `rn`）元数据中不存在，中文名列为空

## 快速开始

### 环境要求

- Python 3.8+
- 依赖：`openpyxl`

### 目录结构

项目运行需要以下目录（不纳入版本控制，需自行准备）：

```
数仓集市元数据解析_0626/
├── 参考配置表/                    # 元数据文件目录
│   ├── 数仓集市元数据信息.xlsx     # 表级信息+字段级信息（45万行）
│   ├── 数仓待解析清单.xlsx         # 数仓5层脚本清单
│   ├── 财务集市模型层待解析清单.xlsx
│   ├── 财务集市贴源层待解析清单.xlsx
│   ├── 财务集市应用层待解析清单.xlsx
│   ├── 风险集市4层待解析清单.xlsx
│   └── 数仓集市元数据解析案例_技术口径.xlsx  # 手工映射模板
├── dml_fdw/                       # 财务集市SQL脚本
├── dml_hdw/                       # 数仓SQL脚本
├── dml_rdh/                       # 风险集市SQL脚本
├── outputs/                       # 生成输出目录（自动创建）
└── *.py                           # Python脚本
```

### 运行示例

```bash
# 财务集市3层
python _gen_all_mappings.py          # 财务模型层
python _gen_ftl_mappings.py          # 财务贴源层
python _gen_fdl_mappings.py          # 财务应用层

# 风险集市4层
python _gen_risk_mappings.py rtl     # 风险贴源层
python _gen_risk_mappings.py rml     # 风险模型层
python _gen_risk_mappings.py rcl     # 风险计量层
python _gen_risk_mappings.py rdl     # 风险应用层
python _gen_risk_mappings.py all     # 风险全部4层

# 数仓5层
python _gen_hdw_mappings.py itl      # 数仓贴源层
python _gen_hdw_mappings.py iol      # 数仓贴源模型层
python _gen_hdw_mappings.py iml      # 数仓模型层
python _gen_hdw_mappings.py icl      # 数仓共性加工层
python _gen_hdw_mappings.py idl      # 数仓应用层
python _gen_hdw_mappings.py all      # 数仓全部5层
```

输出：`outputs/{集市}{层级}_血缘映射文档.xlsx`

## 技术亮点

### SQL解析能力

- **CTAS 语法**：支持 `create table ... as select`、`create table ... as (select ...)` Oracle 带括号语法
- **INSERT ALL**：每个 INTO 子句独立分组，共享同一 SELECT
- **exchange partition/subpartition**：生成全表字段直接映射
- **子查询递归解析**：alias.field 引用穿透到子查询内的真实表，支持 `select * from real_table`、`alias.*` 展开、UNION 多分支解析
- **块注释处理**：去除 `/* ... */` 注释，避免注释内的 CTAS/INSERT 被误解析
- **Oracle 语法**：`distinct(field)`、`partition for (...)` 分区修饰符等

### Schema 策略推断

- `dml_fdw/itl/`、`dml_rdh/itl/`：源 schema 从 SQL 直接提取（如 `icl.xxx` → `icl`）
- `dml_fdw/` 其他子目录：源 schema 固定为 `fdw`
- `dml_rdh/` 其他子目录：源 schema 固定为 `rdw`
- `dml_hdw/`：源 schema 从 SQL 直接提取

### 性能优化

- 元数据全局缓存：45万行字段级信息首次加载约2秒，后续查询毫秒级
- 12层全量生成约25分钟（并行运行5个生成脚本）

## 详细文档

完整的解析逻辑、匹配规则、问题修复历史等内容请参见 [项目技术文档.md](项目技术文档.md)。

## 分支说明

- `dev_20260628`：开发分支（2026-06-28 版本，含字段/表中文名列功能）
