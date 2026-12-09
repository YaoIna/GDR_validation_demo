# GDR 3.0 Corporate Loans Data Validation Prototype

Metadata-driven PostgreSQL 16 + Python data validation prototype for HKMA Granular Data Reporting (GDR) 3.0 Corporate Loans (CL).

It compiles the official GDR 3.0 Data Dictionary and Validation Rules workbooks into 11 all-`TEXT` raw landing tables and 532 rule configurations (`R0001` through `R0008`), runs rules concurrently against PostgreSQL, writes all offending rows to `validation_violation`, and optionally exports a two-sheet Excel report.

For the full engineering design, schema reference, and extension guide, read [docs/TECHNICAL_DESIGN.md](docs/TECHNICAL_DESIGN.md).

## Key features

- **Excel-to-PostgreSQL compiler (`compiler.py`)**: Reads the two GDR 3.0 Excel files with Python standard library only (`zipfile` + `xml.etree.ElementTree`) and generates 11 `raw_*` table DDLs, 532 idempotent rule configuration rows, and `schema_manifest.json`.
- **All-`TEXT` landing layer**: Stores raw submission rows as `TEXT` with `row_num BIGSERIAL PRIMARY KEY` so malformed dates, decimals, and line breaks are captured by validation rather than rejected during ingestion.
- **PostgreSQL 16 native type checks**: Uses pure `LANGUAGE sql IMMUTABLE` functions combining strict regex with PostgreSQL 16 `pg_input_is_valid()` for zero-subtransaction calendar and range validation.
- **8 built-in templates + `custom_sql` hook**: `validator.py` renders `R0001` through `R0008` dynamically from metadata and executes `validation_rule.custom_sql` directly whenever populated (demonstrated by `CL_CUSTOM_001`).
- **Bounded parallel execution**: Uses `ThreadPoolExecutor` and `psycopg_pool.ConnectionPool` with per-rule transactions, configurable `statement_timeout`, and lock-free per-rule logging in `validation_rule_run`.
- **Excel report export**: `--export-xlsx` outputs `Summary` (run metrics and template breakdown) and `Violations` (full offending row details).

## Repository structure

```text
.
├── docker-compose.yml              # Local PostgreSQL 16 container
├── requirements.txt                # psycopg[binary], psycopg-pool, openpyxl
├── sql/
│   └── 01_framework.sql            # PG 16 type check functions + 5 framework tables
├── compiler.py                     # Compiles GDR 3.0 Excel specs into SQL and manifest
├── generated/
│   ├── 02_raw_tables.sql           # 11 all-TEXT raw_* landing tables
│   ├── 03_rules_seed.sql           # 532 R0001-R0008 rule configurations
│   └── schema_manifest.json        # Table and business primary key metadata
├── seed_mock_data.py               # Seeds baseline clean rows + planted defects + 1 CUSTOM rule
├── validator.py                    # Parallel validation runner and Excel exporter
└── docs/
    └── TECHNICAL_DESIGN.md         # Full architecture and implementation reference
```

## Quick start

Prerequisites: Docker and Python 3.12+.

```bash
# 1. Start PostgreSQL 16
docker compose up -d --wait

# 2. Create virtual environment and install dependencies
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

# 3. Compile the two GDR 3.0 Excel specs into generated/
python compiler.py

# 4. Initialize framework tables, 11 raw tables, and 532 rules
python validator.py --init-db --templates NONE

# 5. Seed mock baseline data, planted defects, and 1 sample CUSTOM rule
python seed_mock_data.py

# 6. Run validation with 5 parallel workers and export Excel report
python validator.py --concurrency 5 --export-xlsx output/validation_report.xlsx
```

Expected output: 533 rules run in ~150 ms with 0 SQL errors, 16 planted violations written to `validation_violation`, and `output/validation_report.xlsx` generated.

## CLI options (`validator.py`)

| Flag | Default | Description |
|---|---|---|
| `--dsn` | `postgresql://demo:demo@localhost:5432/validation_demo` | PostgreSQL DSN (also reads `DATABASE_URL`) |
| `--concurrency` | `5` | Number of parallel worker threads |
| `--timeout` | `30` | Per-rule `statement_timeout` in seconds |
| `--init-db` | `false` | Apply `01_framework.sql`, `02_raw_tables.sql`, and `03_rules_seed.sql` |
| `--tables` | none | Comma-separated `target_table` filter |
| `--templates` | none | Comma-separated `rule_template_id` filter (e.g. `R0001,R0008,CUSTOM`) |
| `--export-xlsx` | none | Output path for the two-sheet Excel report |

## Inspect results in PostgreSQL

Connect with `docker compose exec postgres psql -U demo -d validation_demo` or DBeaver (`localhost:5432`, database `validation_demo`, user `demo`, password `demo`):

```sql
-- Batch summary
SELECT run_id, status, total_rules, passed_rules, violated_rules, error_rules, total_violations
FROM validation_run
ORDER BY run_id DESC
LIMIT 5;

-- Latest violation details
SELECT target_table, row_num, record_pk, target_column, rule_instance_id, actual_value, error_message
FROM validation_violation
WHERE run_id = (SELECT MAX(run_id) FROM validation_run)
ORDER BY target_table, row_num, rule_instance_id;
```
