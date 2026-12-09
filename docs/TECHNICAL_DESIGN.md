# GDR 3.0 企业贷款数据校验原型技术设计文档

本文档完整描述当前 PostgreSQL 数据校验原型的系统架构、数据库模型、规则编译机制、并发执行引擎、测试数据构造和扩展方式。工程师只读本文档即可理解全部实现细节并接手开发。

## 1. 系统范围与实测基线

本原型面向香港金管局 GDR 3.0 企业贷款（Corporate Loans，简称 CL）报送规范，直接解析工作目录下的两份官方 Excel 规范文件：

- `GDR 3.0 Reporting instructions _ Data Dictionary - Corporate Loans v1.1.xlsx`（199 个数据字典字段，分布于 13 个 Category）
- `GDR 3.0 Data Validation Rules - Corporate Loans v1.1_Y.xlsx`（201 行校验对象，含末尾 2 行虚拟复合键）

当前版本实现范围如下：

- 完整支持 `R0001` 到 `R0008` 全部 8 个基础规则模板，在 CL 规范中对应 **532 条规则实例**（`R0002` 与 `R0006` 在 CL 中为 0 条，但引擎保留完整模板实现）。
- 支持通过 `validation_rule.custom_sql` 注入任意自定义 SQL 规则（原型内置 1 条 `CL_CUSTOM_001` 示例规则，总计 533 条）。
- 支持多线程并发执行、PostgreSQL 明细落表、以及双页签 Excel 报告导出。

当前版本不包含以下内容：

- `R0009` 到 `R0016` 中依赖外部 Annex 码表或跨数据域（`GDR RML`、`Debt Securities Held`）的规则。
- 前端界面与生产级 CSV 批量导入工具。

实测运行环境与基线（Run #3）：PostgreSQL 16（Docker 容器）与 Python 3.12，5 并发跑完 533 条规则耗时 **159 ms**，`errors = 0`，准确检出 16 条预埋违规。

## 2. 仓库目录与模块职责

```text
GDR_validation_demo/
├── docker-compose.yml              # 本地 PostgreSQL 16 容器编排
├── requirements.txt                # Python 依赖：psycopg[binary]、psycopg-pool、openpyxl
├── sql/
│   └── 01_framework.sql            # 5 个 PG 16 校验函数 + 5 张框架表 + 索引
├── compiler.py                     # 离线编译器：读取两份 Excel 生成 DDL、规则配置和清单
├── generated/                      # compiler.py 自动产物（可随时重新生成）
│   ├── 02_raw_tables.sql           # 11 张全 TEXT 业务落地表 DDL
│   ├── 03_rules_seed.sql           # 532 条规则配置 UPSERT 语句
│   └── schema_manifest.json        # 11 张表的字段与业务主键元数据
├── seed_mock_data.py               # 灌入 11 张表正常基线数据 + 预埋脏数据 + 1 条 CUSTOM 规则
├── validator.py                    # 并发校验执行器（8 模板 + custom_sql）与 Excel 报告导出
├── output/
│   └── validation_report.xlsx      # 导出的双页签校验报告（Summary + Violations）
└── docs/
    └── TECHNICAL_DESIGN.md         # 本文档
```

## 3. 整体架构与数据流

系统采用“离线编译配置 + 运行时模板拼装 + 数据库内执行”的三段式流水线，数据单向流动，各模块职责分离。

```mermaid
flowchart TD
    A["Data Dictionary Excel + CL Rules Excel"] --> B["compiler.py 离线编译"]
    B --> C["generated/02_raw_tables.sql (11 张 raw_* 表)"]
    B --> D["generated/03_rules_seed.sql (532 条配置)"]
    B --> E["generated/schema_manifest.json (表与主键清单)"]

    F["sql/01_framework.sql (校验函数 + 框架表)"] --> G[("PostgreSQL 16")]
    C --> G
    D --> G

    H["seed_mock_data.py (测试数据 / 外部导数)"] --> G
    E --> I["validator.py 并发执行器"]
    G <-->|"ThreadPoolExecutor + psycopg_pool"| I
    I --> J["validation_violation / validation_rule_run / validation_run"]
    J -->|"--export-xlsx"| K["output/validation_report.xlsx"]
```

## 4. 关键工程设计决策

### 4.1 业务落地表全部使用 TEXT 字段

11 张 `raw_*` 表除自增行号 `row_num BIGSERIAL PRIMARY KEY` 外，199 个业务字段全部定义为 `TEXT`。原因如下：

- `R0003`（数据类型）、`R0004`（格式与小数位）和 `R0005`（禁止换行符）必须作用于原始上报文本。
- 如果直接用 `DATE` 或 `NUMERIC` 建表，PostgreSQL 在导数阶段遇到第一条脏值（如 `'NOT_A_NUM'`、`'2026-02-30'`）就会直接中止整批写入，校验引擎无法收集全量违规明细。
- 数值比较（如 `R0006`、`R0007` 和条件表达式）统一通过 `safe_numeric()` 安全转型，非法字符串返回 `NULL` 并跳过，不会导致数值规则报错崩溃。

### 4.2 配置驱动加 8 个模板，并保留 custom_sql 扩展口

`validation_rule` 表不存储 532 段重复的 SQL，而是存储结构化配置（表名、列名、模板编号、数据类型、格式、条件片段）。运行时由 `validator.py` 的 `build_violation_sql()` 套入对应模板动态拼装 SQL。

- 修改某类基础规则的判定逻辑时，只需改动 1 处模板代码，无需重刷 532 条 SQL。
- 当 `validation_rule.custom_sql` 非空时，执行器跳过模板拼装，直接执行 `custom_sql`。后续接入 `R0014` 跨表不等式或 `R0015` 层级汇总勾稽时，无需改动任何表结构或执行器代码。

### 4.3 类型校验采用“正则 + PostgreSQL 16 pg_input_is_valid()”

5 个类型与格式辅助函数全部写成纯 `LANGUAGE sql IMMUTABLE`（定义于 `sql/01_framework.sql`），不使用 `PL/pgSQL` 的 `BEGIN ... EXCEPTION` 块：

- 消除子事务开销。PL/pgSQL 每进入一次 `EXCEPTION` 块会创建一个内部子事务（savepoint），大表逐行调用会产生严重性能退化。PostgreSQL 16 原生提供的 `pg_input_is_valid()` 在不抛异常、无子事务开销的前提下完成真实类型解析。
- 弥补原生解析过于宽松的问题。PostgreSQL 的 `pg_input_is_valid('NaN', 'numeric')`、`pg_input_is_valid('1e5', 'numeric')` 和 `pg_input_is_valid('today', 'date')` 均返回 `TRUE`，不符合监管报送要求。因此先用正则锁定报送语法，再用 `pg_input_is_valid()` 校验真实日历闰年和整数溢出边界。

### 4.4 并发写入隔离

多条规则并发执行时，所有 worker 线程只向 `validation_violation` 和 `validation_rule_run` 做纯 `INSERT`（互不争抢行锁，不会死锁）。worker 不直接更新 `validation_run` 汇总行，所有规则跑完后由主线程统一聚合更新 `validation_run`。

## 5. 数据库设计参考

### 5.1 校验辅助函数（sql/01_framework.sql）

所有校验函数对 `NULL` 或空字符串（`btrim(val) = ''`）均返回 `TRUE`，把“是否必填”的职责严格留给 `R0001`，避免同一空值在 `R0001` 和 `R0003` 中重复报错。

| 函数签名 | 实现逻辑 | 设计目的 |
|---|---|---|
| `is_valid_integer(val TEXT) -> BOOLEAN` | `val ~ '^-?[0-9]+$' AND pg_input_is_valid(val, 'bigint')` | 拦截小数、空格、科学计数法和 `bigint` 范围溢出 |
| `is_valid_decimal(val TEXT) -> BOOLEAN` | `val ~ '^-?[0-9]+(\.[0-9]+)?$'` | 拦截 `NaN`、`Infinity`、`1e5` 和非数字字符 |
| `is_valid_date(val TEXT) -> BOOLEAN` | `val ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}$' AND pg_input_is_valid(val, 'date')` | 锁定 `YYYY-MM-DD` 格式，同时拦截 `2026-02-29`、`2026-02-30` 等非法日历日期 |
| `is_valid_year_month(val TEXT) -> BOOLEAN` | `val ~ '^[0-9]{4}-(0[1-9]|1[0-2])$'` | 锁定 `YYYY-MM` 格式，拦截 `2026-13` |
| `safe_numeric(val TEXT) -> NUMERIC` | 正则匹配合法小数时返回 `val::NUMERIC`，否则返回 `NULL` | 供 `R0006`、`R0007` 和条件表达式安全转型 |

### 5.2 框架表结构（5 张）

1. **`submission_context`**（单行表，`context_id = 1`）：存本次报送的批次上下文（`reporting_bank_ai_code`、`reporting_position_date`、`is_local_ai`），供依赖机构画像的条件规则查询。
2. **`validation_rule`**（规则注册表）：
   - 主键：`rule_instance_id TEXT`（格式为 `CL_F<三位字段号>_<模板号>`，例如 `CL_F059_R0001`；自定义规则如 `CL_CUSTOM_001`）。
   - 核心字段：`rule_template_id`（约束值域为 `R0001` 到 `R0008` 及 `CUSTOM`）、`field_no`、`category`、`field_name`、`target_table`、`target_column`（复合键用逗号分隔，如 `transaction_id,customer_id`）、`technical_data_type`、`length_format`、`condition_sql`、`custom_sql`、`error_message`、`enabled`。
3. **`validation_run`**（批次汇总表）：记录 `run_id`、`started_at`、`finished_at`、`concurrency`、`status`（`running` / `completed` / `completed_with_errors` / `failed`）、`total_rules`、`passed_rules`、`violated_rules`、`error_rules`、`total_violations`。
4. **`validation_rule_run`**（单规则执行明细表）：联合主键 `(run_id, rule_instance_id)`，记录每条规则的 `status`（`passed` / `violated` / `error`）、`violation_count`、`duration_ms`、`error_message`。
5. **`validation_violation`**（最终违规明细输出表）：
   - 字段：`violation_id BIGSERIAL PK`、`run_id`、`rule_instance_id`、`rule_template_id`、`target_table`、`row_num`、`record_pk`、`target_column`、`actual_value JSONB`（问题字段的原始值快照）、`error_message`、`detected_at`。
   - 索引：`idx_validation_violation_run_table_row (run_id, target_table, row_num)` 与 `idx_validation_violation_run_template (run_id, rule_template_id)`。

### 5.3 11 张业务落地表映射

Data Dictionary 的 13 个 Category 中，`Static Loan Information` 与 `Static Loan Information (CL)` 共用 `Transaction ID`，`Entity Information (General)` 与 `Entity Information (Corporate)` 共用 `Customer ID`，合并后对应 11 张 `raw_*` 表：

| PostgreSQL 表名 | 来源 Excel Category | 业务列数 | 业务主键列（`TABLE_PK_COLS`） |
|---|---|---:|---|
| `raw_reporting_block` | Reporting block | 25 | `reporting_bank_ai_code`, `reporting_position_date` |
| `raw_consolidated_mega_corporate` | Consolidated Reporting - Mega corporate | 12 | `name_of_mega_corporate_customers` |
| `raw_consolidated_economic_sector` | Consolidated Reporting - Economic Sector | 13 | `economic_sector_consolidated` |
| `raw_static_loan` | Static Loan Information + Static Loan Information (CL) | 34 | `transaction_id` |
| `raw_dynamic_loan` | Dynamic Loan Information | 39 | `transaction_id` |
| `raw_interest_rate` | Interest Rate Information | 12 | `transaction_id`, `interest_rate_period_starting_month`, `interest_rate_period_ending_month` |
| `raw_protection_static` | Protection Static | 8 | `collateral_id` |
| `raw_protection_dynamic` | Protection Dynamic | 5 | `collateral_id` |
| `raw_entity_corporate` | Entity Information (General) + Entity Information (Corporate) | 40 | `customer_id` |
| `raw_counterparty_loan_linking` | Counterparty-Loan Linking | 6 | `customer_id`, `transaction_id` |
| `raw_loan_protection_linking` | Loan-Protection Linking | 5 | `transaction_id`, `collateral_id` |

列名生成规则（`make_col_name()`）：将字段名转小写并把非字母数字字符替换为下划线；若长度超过 54 字符（PostgreSQL 标识符上限为 63 字符），截断至前 48 字符并拼接 `_f<field_no>` 后缀，防止截断碰撞（例如 `raw_reporting_block` 的 `#16`、`#17`、`#18` 字段）。

## 6. 离线规则编译器实现（compiler.py）

`compiler.py` 仅使用 Python 标准库（`zipfile` + `xml.etree.ElementTree`）解析 `.xlsx`，不依赖第三方包。编译流程分为 4 步：

1. **解析数据字典**：读取 `Data Dictionary` 页的 199 行字段元数据，校验每张表内无重复列名，生成 `generated/02_raw_tables.sql` 和 `generated/schema_manifest.json`。
2. **修正两份 Excel 的已知差异**：
   - 字段别名映射（`CL_TO_DD_FIELD_ALIAS`）：将 CL 中的 `Bank internal credit score` 映射到 Data Dictionary 中的 `Bank internal credit score (Counterparty)`。
   - 复合键虚拟行映射（`COMPOSITE_KEY_ROWS`）：将 CL 末尾的 `#200`（`Concatenation of [Transaction ID] and [Customer ID]*`）和 `#201`（`Concatenation of [Transaction ID] and [Collateral ID]*`）分别映射为 `raw_counterparty_loan_linking` 的 `transaction_id,customer_id` 和 `raw_loan_protection_linking` 的 `transaction_id,collateral_id`。
3. **翻译 29 条条件必填规则（`translate_r0001_condition()`）**：CL 表中 `R0001` 有 29 条带 `Condition` 的规则，编译器不使用脆弱的自然语言正则解析，而是显式映射到经过核对的 SQL 条件：
   - 10 条（`#28` 到 `#37`）：查询 `EXISTS (SELECT 1 FROM submission_context WHERE context_id = 1 AND is_local_ai = TRUE)`。
   - 18 条（`#58`、`#59`、`#69`、`#79`、`#81`、`#90`、`#131`、`#134`、`#135`、`#153`、`#154`、`#156`、`#158`、`#161`、`#167`、`#168`、`#169`、`#173`）：同表行级谓词（同时修正了 `#168` 原文中的引号手误 `'Other"`）。
   - 1 条（`#171`）：跨表 `EXISTS` 关联 `raw_counterparty_loan_linking` 与 `raw_dynamic_loan`，判断客户名下是否存在额度或余额大于 0 的贷款。
4. **输出幂等种子脚本**：生成 `generated/03_rules_seed.sql`，使用 `ON CONFLICT (rule_instance_id) DO UPDATE`，可反复执行更新规则配置且不覆盖手工维护的 `custom_sql`。

## 7. 并发校验执行器实现（validator.py）

### 7.1 统一 SQL 输出契约

无论走内置 8 模板还是 `custom_sql`，每条规则的查询语句都必须返回固定三列：

```sql
(row_num BIGINT, record_pk TEXT, actual_value JSONB)
```

执行器在 `execute_rule()` 中为其统一包裹写入语句：

```sql
INSERT INTO validation_violation (
	run_id, rule_instance_id, rule_template_id, target_table,
	row_num, record_pk, target_column, actual_value, error_message
)
SELECT %s, %s, %s, %s, v.row_num, v.record_pk, %s, v.actual_value, %s
FROM (<violation_sql>) v
```

### 7.2 8 个内置模板的判定逻辑（build_violation_sql）

| 模板 | CL 实例数 | 违规判定谓词（命中即写入 `validation_violation`） |
|---|---:|---|
| `R0001` | 129 | `(t.<col> IS NULL OR btrim(t.<col>) = '')`，存在 `condition_sql` 时组合为 `(<condition_sql>) AND (...)` |
| `R0002` | 0 | `(t.<col> IS NOT NULL AND btrim(t.<col>) <> '')` |
| `R0003` | 97 | 按 `technical_data_type` 分发：`Decimal` 调 `NOT is_valid_decimal`，`Integers` 调 `NOT is_valid_integer`，`Date` 调 `NOT is_valid_date`，`Year month` 调 `NOT is_valid_year_month`，其余检查控制字符 |
| `R0004` | 72 | 非空前提下按 `length_format` 分发：`X,2` 匹配 `^-?[0-9]+(\.[0-9]{1,2})?$`、`X,4` 匹配 `^-?[0-9]+(\.[0-9]{1,4})?$`、`YYYY-MM-DD` 调 `is_valid_date`、`YYYY-MM` 调 `is_valid_year_month`、纯数字长度（如 `6`）查 `char_length <> N`、`Integers` + `X` 调 `is_valid_integer` |
| `R0005` | 169 | `t.<col> IS NOT NULL AND t.<col> ~ E'[\r\n]'` |
| `R0006` | 0 | `safe_numeric(t.<col>) IS NOT NULL AND safe_numeric(t.<col>) <= 0` |
| `R0007` | 59 | `safe_numeric(t.<col>) IS NOT NULL AND safe_numeric(t.<col>) < 0` |
| `R0008` | 6 | 排除全空行后执行 `COUNT(*) OVER (PARTITION BY <cols>) > 1`，将全部重复行标出并在 `actual_value` 中附带 `dup_count` |

### 7.3 并发控制、超时与容错

- **连接与线程池**：主进程创建 `psycopg_pool.ConnectionPool(min_size=1, max_size=max(2, concurrency + 1))`，配合 `ThreadPoolExecutor(max_workers=concurrency)` 分发规则，每个 worker 从连接池租借独立连接，绝不在线程间共享连接。
- **单规则事务隔离**：每条规则在独立事务中执行，进入查询前先执行 `SET LOCAL statement_timeout = <timeout_ms>`。若单条 SQL 报错或超时，仅回滚该条规则，并另起短事务向 `validation_rule_run` 写入 `status = 'error'` 与 `error_message`，同批其他规则不受影响。
- **占位符转义**：`execute_rule()` 在拼装 `insert_sql` 前对 `violation_sql` 执行 `.replace("%", "%%")`，避免规则 SQL 中的 `ILIKE '%HIBOR%'` 被 `psycopg` 误解析为 `%H` 参数占位符。
- **退出码语义**：全部规则无执行异常时返回 `0`（即使存在业务违规）；只要有任意规则出现 SQL 执行报错（`error_rules > 0`），返回 `1`。

### 7.4 Excel 报告导出与 CLI 参数

传入 `--export-xlsx <path>` 后，`export_excel_report()` 从 PostgreSQL 读取本次 `run_id` 的结果，使用 `openpyxl` 生成两页签报告：

- **`Summary`**：批次总览（`run_id`、状态、并发度、规则通过/违规/报错计数、总违规数、起止时间）以及按 `rule_template_id` 分组的统计表。
- **`Violations`**：冻结首行的全量违规明细，包含 `violation_id`、`target_table`、`row_num`、`record_pk`、`field_no`、`field_name`、`target_column`、`rule_instance_id`、`rule_template_id`、`actual_value`、`error_message`、`detected_at`。

支持的全部 CLI 参数：

| 参数 | 默认值 | 说明 |
|---|---|---|
| `--dsn` | `postgresql://demo:demo@localhost:5432/validation_demo` | 数据库连接串，也可通过 `DATABASE_URL` 环境变量设置 |
| `--concurrency` | `5` | 并发 worker 数，必须大于等于 1 |
| `--timeout` | `30` | 单条规则的 `statement_timeout`（秒） |
| `--init-db` | `False` | 依次执行 `01_framework.sql`、`02_raw_tables.sql`、`03_rules_seed.sql` |
| `--tables` | 无 | 逗号分隔的表名过滤，如 `raw_static_loan,raw_dynamic_loan` |
| `--templates` | 无 | 逗号分隔的模板过滤，如 `R0001,R0008,CUSTOM` |
| `--export-xlsx` | 无 | 导出 Excel 报告的目标路径 |

## 8. 测试数据构造与运行命令

`seed_mock_data.py` 读取 `generated/schema_manifest.json`，自动为 11 张表各生成合规基线行（0 违规），再精准注入覆盖所有活跃模板的脏数据：

- `raw_static_loan` 第 3 行：5 位 AI Code（触发 `R0004`）、含 `\n` 的 `transaction_id`（触发 `R0005`）、`type_of_facility = 'TF010'` 且 `maturity_date` 为空（触发同表条件 `R0001` `#59`）。
- `raw_dynamic_loan` 第 3、4、5 行：负数余额 `-500.00`（触发 `R0007`）、非数字 `'NOT_A_NUM'`（触发 `R0003` 与 `R0004`，同时验证 `R0007` 安全跳过不崩溃）、余额 `2500.00` 大于额度 `1000.00`（触发 `CL_CUSTOM_001`）。
- `raw_consolidated_mega_corporate` 第 3 行：`is_local_ai = TRUE` 条件下 `facility_limit` 为空（触发机构画像条件 `R0001` `#36`）。
- `raw_interest_rate` 第 3 行：非法年月 `'2026-13'`（触发 `R0004` `#127`）。
- `raw_entity_corporate` 第 3 行：重复 `customer_id = 'CUST-0001'`（触发单列 `R0008` `#151`），且 `facility_limit_original_denominated_currency` 为空（触发跨表条件 `R0001` `#171`）。
- `raw_counterparty_loan_linking` 第 3 行：重复 `(CUST-0001, TXN-0001)`（同时触发单列 `R0008` `#192` 与复合键 `R0008` `#200`）。

从零复现完整流程的命令序列：

```bash
docker compose up -d --wait
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python compiler.py
python validator.py --init-db --templates NONE
python seed_mock_data.py
python validator.py --concurrency 5 --export-xlsx output/validation_report.xlsx
```

## 9. 后续扩展指南

### 9.1 新增自定义 SQL 规则（custom_sql）

直接向 `validation_rule` 插入一行，将 `rule_template_id` 设为 `'CUSTOM'`，并在 `custom_sql` 中返回 `(row_num, record_pk, actual_value)` 三列即可。`validator.py` 无需任何代码改动即可自动并发调度并纳入 Excel 导出：

```sql
INSERT INTO validation_rule (
	rule_instance_id, rule_template_id, category, field_name,
	target_table, target_column, custom_sql, error_message, enabled
) VALUES (
	'CL_CUSTOM_002',
	'CUSTOM',
	'Dynamic Loan Information',
	'Maturity date after origination date',
	'raw_static_loan',
	'maturity_date',
	$$
	SELECT t.row_num,
	       COALESCE(NULLIF(t.transaction_id, ''), 'row:' || t.row_num::text) AS record_pk,
	       jsonb_build_object('origination', t.loan_origination_date, 'maturity', t.maturity_date) AS actual_value
	FROM raw_static_loan t
	WHERE is_valid_date(t.loan_origination_date)
	  AND is_valid_date(t.maturity_date)
	  AND t.loan_origination_date <> ''
	  AND t.maturity_date <> ''
	  AND t.maturity_date::date < t.loan_origination_date::date
	$$,
	'Maturity date cannot precede loan origination date.',
	TRUE
);
```

### 9.2 扩展至完整 GDR 3.0 规则集（R0009 到 R0016）

- **`R0010`（文件名核对）**：直接复用 `submission_context.reporting_bank_ai_code` 和 `reporting_position_date`，新增 1 个模板分支即可覆盖全部 22 条实例。
- **`R0012` 与 `R0016`（Annex 码表与全覆盖检查）**：新增 `ref_annex_code(annex_name TEXT, code_value TEXT, is_obsolete BOOLEAN)` 码表，在 `validation_rule` 中新增 `annex_name` 列后即可模板化执行 28 条规则。
- **`R0014` 与 `R0015`（46 条复杂跨表与层级勾稽）**：直接以 `custom_sql` 逐条审核入库，避免解析 Excel 自然语言带来的脆弱性。

### 9.3 千万级数据量性能优化路径

当前每条规则独立扫描一次目标表，在万级数据下只需数百毫秒且排查粒度最细。如果未来单表达到千万行级且百条单行规则反复全表扫描成为瓶颈，只需在 `validator.py` 中把同一张表的 `R0001` 到 `R0007` 规则动态合并为一条 `CROSS JOIN LATERAL` 查询（单表一次顺序扫描产出所有字段违规）。`validation_rule` 配置表和 `validation_violation` 输出契约保持完全不变。
