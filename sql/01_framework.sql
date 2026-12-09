-- GDR 3.0 Corporate Loans Data Validation Framework (R0001-R0008 + custom_sql)

-- Safe type and format helper functions operating on raw TEXT columns (PostgreSQL 16+).
-- Uses regex for strict reporting syntax + pg_input_is_valid() for calendar/range checks
-- with zero EXCEPTION subtransaction overhead.

CREATE OR REPLACE FUNCTION is_valid_integer(val TEXT)
RETURNS BOOLEAN
LANGUAGE sql
IMMUTABLE
AS $$
    SELECT val IS NULL
        OR btrim(val) = ''
        OR (val ~ '^-?[0-9]+$' AND pg_input_is_valid(val, 'bigint'));
$$;

CREATE OR REPLACE FUNCTION is_valid_decimal(val TEXT)
RETURNS BOOLEAN
LANGUAGE sql
IMMUTABLE
AS $$
    SELECT val IS NULL
        OR btrim(val) = ''
        OR val ~ '^-?[0-9]+(\.[0-9]+)?$';
$$;

CREATE OR REPLACE FUNCTION is_valid_date(val TEXT)
RETURNS BOOLEAN
LANGUAGE sql
IMMUTABLE
AS $$
    SELECT val IS NULL
        OR btrim(val) = ''
        OR (val ~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}$' AND pg_input_is_valid(val, 'date'));
$$;

CREATE OR REPLACE FUNCTION is_valid_year_month(val TEXT)
RETURNS BOOLEAN
LANGUAGE sql
IMMUTABLE
AS $$
    SELECT val IS NULL
        OR btrim(val) = ''
        OR val ~ '^[0-9]{4}-(0[1-9]|1[0-2])$';
$$;

CREATE OR REPLACE FUNCTION safe_numeric(val TEXT)
RETURNS NUMERIC
LANGUAGE sql
IMMUTABLE
AS $$
    SELECT CASE
        WHEN val IS NULL OR btrim(val) = '' THEN NULL
        WHEN val ~ '^-?[0-9]+(\.[0-9]+)?$' THEN val::NUMERIC
        ELSE NULL
    END;
$$;

-- Submission-level metadata used by context-dependent rules (e.g. local AI rules).
CREATE TABLE IF NOT EXISTS submission_context (
    context_id              INT PRIMARY KEY DEFAULT 1 CHECK (context_id = 1),
    reporting_bank_ai_code  TEXT NOT NULL,
    reporting_position_date DATE NOT NULL,
    is_local_ai             BOOLEAN NOT NULL DEFAULT TRUE,
    updated_at              TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

-- Metadata-driven rule registry.
-- Built-in templates (R0001-R0008) leave custom_sql NULL and execute via validator.py templates.
-- Complex or ad-hoc rules populate custom_sql returning (row_num, record_pk, actual_value).
CREATE TABLE IF NOT EXISTS validation_rule (
    rule_instance_id    TEXT PRIMARY KEY,
    rule_template_id    TEXT NOT NULL CHECK (
        rule_template_id IN (
            'R0001', 'R0002', 'R0003', 'R0004',
            'R0005', 'R0006', 'R0007', 'R0008',
            'CUSTOM'
        )
    ),
    field_no            INT,
    category            TEXT NOT NULL,
    field_name          TEXT NOT NULL,
    target_table        TEXT NOT NULL,
    target_column       TEXT NOT NULL,
    technical_data_type TEXT,
    length_format       TEXT,
    condition_sql       TEXT,
    custom_sql          TEXT,
    error_message       TEXT NOT NULL,
    enabled             BOOLEAN NOT NULL DEFAULT TRUE,
    created_at          TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS validation_run (
    run_id           BIGSERIAL PRIMARY KEY,
    started_at       TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    finished_at      TIMESTAMPTZ,
    concurrency      INT NOT NULL,
    status           TEXT NOT NULL CHECK (status IN ('running', 'completed', 'completed_with_errors', 'failed')),
    total_rules      INT NOT NULL DEFAULT 0,
    passed_rules     INT NOT NULL DEFAULT 0,
    violated_rules   INT NOT NULL DEFAULT 0,
    error_rules      INT NOT NULL DEFAULT 0,
    total_violations BIGINT NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS validation_rule_run (
    run_id           BIGINT NOT NULL REFERENCES validation_run(run_id),
    rule_instance_id TEXT NOT NULL REFERENCES validation_rule(rule_instance_id),
    rule_template_id TEXT NOT NULL,
    target_table     TEXT NOT NULL,
    status           TEXT NOT NULL CHECK (status IN ('passed', 'violated', 'error')),
    violation_count  BIGINT NOT NULL DEFAULT 0,
    duration_ms      INT NOT NULL DEFAULT 0,
    error_message    TEXT,
    finished_at      TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    PRIMARY KEY (run_id, rule_instance_id)
);

CREATE TABLE IF NOT EXISTS validation_violation (
    violation_id     BIGSERIAL PRIMARY KEY,
    run_id           BIGINT NOT NULL REFERENCES validation_run(run_id),
    rule_instance_id TEXT NOT NULL REFERENCES validation_rule(rule_instance_id),
    rule_template_id TEXT NOT NULL,
    target_table     TEXT NOT NULL,
    row_num          BIGINT NOT NULL,
    record_pk        TEXT NOT NULL,
    target_column    TEXT NOT NULL,
    actual_value     JSONB,
    error_message    TEXT NOT NULL,
    detected_at      TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_validation_violation_run_table_row
    ON validation_violation (run_id, target_table, row_num);

CREATE INDEX IF NOT EXISTS idx_validation_violation_run_template
    ON validation_violation (run_id, rule_template_id);
