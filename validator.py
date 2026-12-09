#!/usr/bin/env python3
"""Parallel PostgreSQL data validation runner for GDR 3.0 Corporate Loans.

Executes metadata-driven rules from `validation_rule` in parallel batches using
8 built-in SQL templates (R0001-R0008) plus optional `custom_sql`, writes all
offending rows to `validation_violation`, and optionally exports an Excel report.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from psycopg.rows import dict_row
from psycopg_pool import ConnectionPool

BASE_DIR = Path(__file__).resolve().parent
SQL_DIR = BASE_DIR / "sql"
GEN_DIR = BASE_DIR / "generated"
MANIFEST_PATH = GEN_DIR / "schema_manifest.json"
DEFAULT_DSN = "postgresql://demo:demo@localhost:5432/validation_demo"


@dataclass(frozen=True)
class Rule:
    rule_instance_id: str
    rule_template_id: str
    field_no: int | None
    category: str
    field_name: str
    target_table: str
    target_column: str
    technical_data_type: str | None
    length_format: str | None
    condition_sql: str | None
    custom_sql: str | None
    error_message: str


@dataclass(frozen=True)
class RuleResult:
    rule_instance_id: str
    rule_template_id: str
    target_table: str
    status: str  # passed | violated | error
    violation_count: int
    duration_ms: int
    error_message: str | None = None


def load_pk_map() -> dict[str, list[str]]:
    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    return {tname: list(tinfo["pk_cols"]) for tname, tinfo in manifest["tables"].items()}


def pk_expression(pk_cols: list[str], alias: str = "t") -> str:
    parts = [f"COALESCE(NULLIF({alias}.{c}, ''), '<null>')" for c in pk_cols]
    joined = " || '|' || ".join(parts)
    return f"COALESCE(NULLIF({joined}, ''), 'row:' || {alias}.row_num::text)"


def build_violation_sql(rule: Rule, pk_cols: list[str]) -> str:
    """Render a uniform SELECT (row_num, record_pk, actual_value) query from 8 templates or custom_sql."""
    if rule.custom_sql and rule.custom_sql.strip():
        return rule.custom_sql.strip().rstrip(";")

    table = rule.target_table
    col = rule.target_column
    tid = rule.rule_template_id
    pk_expr = pk_expression(pk_cols, "t")

    # R0008: Uniqueness (supports single column or comma-separated composite key).
    if tid == "R0008":
        cols = [c.strip() for c in col.split(",")]
        part_cols = ", ".join(f"t.{c}" for c in cols)
        not_all_null = " AND ".join(f"(t.{c} IS NOT NULL AND btrim(t.{c}) <> '')" for c in cols)
        kv_pairs = ", ".join(f"'{c}', t.{c}" for c in cols)
        cond_clause = f"AND ({rule.condition_sql})" if rule.condition_sql else ""
        return f"""
        SELECT row_num, record_pk, actual_value
        FROM (
            SELECT t.row_num,
                   {pk_expr} AS record_pk,
                   jsonb_build_object(
                       'values', jsonb_build_object({kv_pairs}),
                       'dup_count', COUNT(*) OVER (PARTITION BY {part_cols})
                   ) AS actual_value,
                   COUNT(*) OVER (PARTITION BY {part_cols}) AS _dup_cnt
            FROM {table} t
            WHERE {not_all_null} {cond_clause}
        ) sub
        WHERE _dup_cnt > 1
        """

    # Row-level templates R0001-R0007.
    if tid == "R0001":
        predicate = f"(t.{col} IS NULL OR btrim(t.{col}) = '')"
    elif tid == "R0002":
        predicate = f"(t.{col} IS NOT NULL AND btrim(t.{col}) <> '')"
    elif tid == "R0003":
        ttype = (rule.technical_data_type or "").strip()
        if ttype == "Decimal":
            predicate = f"NOT is_valid_decimal(t.{col})"
        elif ttype in ("Integers", "Integers (amount in HKD)"):
            predicate = f"NOT is_valid_integer(t.{col})"
        elif ttype == "Date":
            predicate = f"NOT is_valid_date(t.{col})"
        elif ttype == "Year month":
            predicate = f"NOT is_valid_year_month(t.{col})"
        else:
            predicate = f"(t.{col} IS NOT NULL AND t.{col} ~ E'[\\\\x00-\\\\x08\\\\x0B\\\\x0C\\\\x0E-\\\\x1F]')"
    elif tid == "R0004":
        fmt = (rule.length_format or "").strip()
        ttype = (rule.technical_data_type or "").strip()
        non_empty = f"(t.{col} IS NOT NULL AND btrim(t.{col}) <> '')"
        if fmt == "X,2":
            predicate = f"({non_empty} AND t.{col} !~ '^-?[0-9]+(\\.[0-9]{{1,2}})?$')"
        elif fmt == "X,4":
            predicate = f"({non_empty} AND t.{col} !~ '^-?[0-9]+(\\.[0-9]{{1,4}})?$')"
        elif fmt == "YYYY-MM-DD":
            predicate = f"({non_empty} AND NOT is_valid_date(t.{col}))"
        elif fmt == "YYYY-MM":
            predicate = f"({non_empty} AND NOT is_valid_year_month(t.{col}))"
        elif fmt.isdigit():
            predicate = f"({non_empty} AND char_length(t.{col}) <> {int(fmt)})"
        elif fmt == "X" and ttype in ("Integers", "Integers (amount in HKD)"):
            predicate = f"({non_empty} AND NOT is_valid_integer(t.{col}))"
        else:
            predicate = "FALSE"
    elif tid == "R0005":
        predicate = f"(t.{col} IS NOT NULL AND t.{col} ~ E'[\\\\r\\\\n]')"
    elif tid == "R0006":
        predicate = f"(safe_numeric(t.{col}) IS NOT NULL AND safe_numeric(t.{col}) <= 0)"
    elif tid == "R0007":
        predicate = f"(safe_numeric(t.{col}) IS NOT NULL AND safe_numeric(t.{col}) < 0)"
    else:
        raise ValueError(f"Unsupported rule_template_id without custom_sql: {tid}")

    if rule.condition_sql:
        where_sql = f"({rule.condition_sql}) AND ({predicate})"
    else:
        where_sql = predicate

    return f"""
    SELECT t.row_num,
           {pk_expr} AS record_pk,
           jsonb_build_object('{col}', t.{col}) AS actual_value
    FROM {table} t
    WHERE {where_sql}
    """


def init_database(pool: ConnectionPool) -> None:
    sql_files = [
        SQL_DIR / "01_framework.sql",
        GEN_DIR / "02_raw_tables.sql",
        GEN_DIR / "03_rules_seed.sql",
    ]
    with pool.connection() as conn:
        for path in sql_files:
            if not path.exists():
                raise FileNotFoundError(f"Missing SQL file: {path} (run compiler.py first)")
            conn.execute(path.read_text(encoding="utf-8"))
        conn.commit()
    print(f"Initialized database from {len(sql_files)} SQL files.")


def fetch_rules(
    pool: ConnectionPool, tables: list[str] | None, templates: list[str] | None
) -> list[Rule]:
    query = """
        SELECT rule_instance_id, rule_template_id, field_no, category, field_name,
               target_table, target_column, technical_data_type, length_format,
               condition_sql, custom_sql, error_message
        FROM validation_rule
        WHERE enabled = TRUE
    """
    params: list[object] = []
    if tables:
        query += " AND target_table = ANY(%s)"
        params.append(tables)
    if templates:
        query += " AND rule_template_id = ANY(%s)"
        params.append(templates)
    query += " ORDER BY target_table, field_no NULLS LAST, rule_template_id"

    with pool.connection() as conn:
        with conn.cursor(row_factory=dict_row) as cur:
            cur.execute(query, params)
            rows = cur.fetchall()
    return [Rule(**r) for r in rows]


def create_run(pool: ConnectionPool, concurrency: int, total_rules: int) -> int:
    with pool.connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO validation_run (concurrency, status, total_rules)
                VALUES (%s, 'running', %s)
                RETURNING run_id
                """,
                (concurrency, total_rules),
            )
            run_id = cur.fetchone()[0]
        conn.commit()
    return int(run_id)


def execute_rule(
    pool: ConnectionPool,
    run_id: int,
    rule: Rule,
    pk_cols: list[str],
    timeout_seconds: int,
) -> RuleResult:
    started = time.perf_counter()
    timeout_ms = max(1, timeout_seconds) * 1000
    # Escape literal '%' (e.g. ILIKE '%HIBOR%') so psycopg only treats our %s params as placeholders.
    violation_sql = build_violation_sql(rule, pk_cols).replace("%", "%%")
    insert_sql = f"""
        INSERT INTO validation_violation (
            run_id, rule_instance_id, rule_template_id, target_table,
            row_num, record_pk, target_column, actual_value, error_message
        )
        SELECT %s, %s, %s, %s, v.row_num, v.record_pk, %s, v.actual_value, %s
        FROM ({violation_sql}) v
    """

    try:
        with pool.connection() as conn:
            with conn.cursor() as cur:
                cur.execute(f"SET LOCAL statement_timeout = {timeout_ms}")
                cur.execute(
                    insert_sql,
                    (
                        run_id,
                        rule.rule_instance_id,
                        rule.rule_template_id,
                        rule.target_table,
                        rule.target_column,
                        rule.error_message,
                    ),
                )
                count = cur.rowcount if cur.rowcount is not None else 0
                duration_ms = int((time.perf_counter() - started) * 1000)
                status = "violated" if count > 0 else "passed"
                cur.execute(
                    """
                    INSERT INTO validation_rule_run (
                        run_id, rule_instance_id, rule_template_id, target_table,
                        status, violation_count, duration_ms, error_message
                    )
                    VALUES (%s, %s, %s, %s, %s, %s, %s, NULL)
                    """,
                    (
                        run_id,
                        rule.rule_instance_id,
                        rule.rule_template_id,
                        rule.target_table,
                        status,
                        count,
                        duration_ms,
                    ),
                )
            conn.commit()
        return RuleResult(
            rule_instance_id=rule.rule_instance_id,
            rule_template_id=rule.rule_template_id,
            target_table=rule.target_table,
            status=status,
            violation_count=count,
            duration_ms=duration_ms,
        )
    except Exception as exc:
        duration_ms = int((time.perf_counter() - started) * 1000)
        err_msg = str(exc).strip()[:1000]
        try:
            with pool.connection() as conn:
                with conn.cursor() as cur:
                    cur.execute(
                        """
                        INSERT INTO validation_rule_run (
                            run_id, rule_instance_id, rule_template_id, target_table,
                            status, violation_count, duration_ms, error_message
                        )
                        VALUES (%s, %s, %s, %s, 'error', 0, %s, %s)
                        """,
                        (
                            run_id,
                            rule.rule_instance_id,
                            rule.rule_template_id,
                            rule.target_table,
                            duration_ms,
                            err_msg,
                        ),
                    )
                conn.commit()
        except Exception:
            pass
        return RuleResult(
            rule_instance_id=rule.rule_instance_id,
            rule_template_id=rule.rule_template_id,
            target_table=rule.target_table,
            status="error",
            violation_count=0,
            duration_ms=duration_ms,
            error_message=err_msg,
        )


def finalize_run(pool: ConnectionPool, run_id: int, results: list[RuleResult]) -> None:
    passed = sum(1 for r in results if r.status == "passed")
    violated = sum(1 for r in results if r.status == "violated")
    errors = sum(1 for r in results if r.status == "error")
    total_violations = sum(r.violation_count for r in results)
    status = "completed_with_errors" if errors > 0 else "completed"

    with pool.connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                UPDATE validation_run
                SET finished_at      = NOW(),
                    status           = %s,
                    passed_rules     = %s,
                    violated_rules   = %s,
                    error_rules      = %s,
                    total_violations = %s
                WHERE run_id = %s
                """,
                (status, passed, violated, errors, total_violations, run_id),
            )
        conn.commit()


def export_excel_report(pool: ConnectionPool, run_id: int, out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)

    with pool.connection() as conn:
        with conn.cursor(row_factory=dict_row) as cur:
            cur.execute("SELECT * FROM validation_run WHERE run_id = %s", (run_id,))
            run_info = cur.fetchone()

            cur.execute(
                """
                SELECT rule_template_id,
                       COUNT(*) AS rules_run,
                       COUNT(*) FILTER (WHERE status = 'violated') AS violated_rules,
                       COUNT(*) FILTER (WHERE status = 'error') AS error_rules,
                       COALESCE(SUM(violation_count), 0) AS total_violations,
                       COALESCE(SUM(duration_ms), 0) AS total_duration_ms
                FROM validation_rule_run
                WHERE run_id = %s
                GROUP BY rule_template_id
                ORDER BY rule_template_id
                """,
                (run_id,),
            )
            by_template = cur.fetchall()

            cur.execute(
                """
                SELECT v.violation_id,
                       v.target_table,
                       v.row_num,
                       v.record_pk,
                       r.field_no,
                       r.field_name,
                       v.target_column,
                       v.rule_instance_id,
                       v.rule_template_id,
                       v.actual_value::text AS actual_value,
                       v.error_message,
                       v.detected_at::text AS detected_at
                FROM validation_violation v
                JOIN validation_rule r ON r.rule_instance_id = v.rule_instance_id
                WHERE v.run_id = %s
                ORDER BY v.target_table, v.row_num, v.rule_instance_id
                """,
                (run_id,),
            )
            violations = cur.fetchall()

    wb = Workbook()
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    # Sheet 1: Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.append(["Metric", "Value"])
    for cell in ws_sum[1]:
        cell.fill = header_fill
        cell.font = header_font

    for k in (
        "run_id",
        "status",
        "concurrency",
        "total_rules",
        "passed_rules",
        "violated_rules",
        "error_rules",
        "total_violations",
        "started_at",
        "finished_at",
    ):
        ws_sum.append([k, str(run_info[k]) if run_info else ""])

    ws_sum.append([])
    tpl_header_row = ws_sum.max_row + 1
    ws_sum.append(
        ["Rule Template", "Rules Run", "Violated Rules", "Error Rules", "Total Violations", "Duration (ms)"]
    )
    for cell in ws_sum[tpl_header_row]:
        cell.fill = header_fill
        cell.font = header_font

    for row in by_template:
        ws_sum.append(
            [
                row["rule_template_id"],
                row["rules_run"],
                row["violated_rules"],
                row["error_rules"],
                row["total_violations"],
                row["total_duration_ms"],
            ]
        )

    # Sheet 2: Violations
    ws_vio = wb.create_sheet("Violations")
    vio_headers = [
        "violation_id",
        "target_table",
        "row_num",
        "record_pk",
        "field_no",
        "field_name",
        "target_column",
        "rule_instance_id",
        "rule_template_id",
        "actual_value",
        "error_message",
        "detected_at",
    ]
    ws_vio.append(vio_headers)
    for cell in ws_vio[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left")
    ws_vio.freeze_panes = "A2"

    for v in violations:
        ws_vio.append([v[h] for h in vio_headers])

    # Auto-size columns cleanly.
    for ws in (ws_sum, ws_vio):
        for col_cells in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
            ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 3, 55)

    wb.save(out_path)
    print(f"Exported Excel report ({len(violations)} violations) to {out_path}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Parallel PostgreSQL GDR 3.0 validation runner.")
    parser.add_argument("--dsn", default=os.getenv("DATABASE_URL", DEFAULT_DSN))
    parser.add_argument("--concurrency", type=int, default=5)
    parser.add_argument("--timeout", type=int, default=30, help="Per-rule statement_timeout in seconds.")
    parser.add_argument("--init-db", action="store_true", help="Initialize framework, raw tables, and rules.")
    parser.add_argument("--tables", help="Comma-separated target_table filter.")
    parser.add_argument("--templates", help="Comma-separated rule_template_id filter (e.g. R0001,R0008).")
    parser.add_argument("--export-xlsx", help="Optional path to export Excel validation report.")
    args = parser.parse_args()

    if args.concurrency < 1:
        print("--concurrency must be >= 1", file=sys.stderr)
        return 2

    tables = [t.strip() for t in args.tables.split(",") if t.strip()] if args.tables else None
    templates = [t.strip() for t in args.templates.split(",") if t.strip()] if args.templates else None
    pk_map = load_pk_map()

    with ConnectionPool(conninfo=args.dsn, min_size=1, max_size=max(2, args.concurrency + 1)) as pool:
        if args.init_db:
            init_database(pool)

        rules = fetch_rules(pool, tables, templates)
        if not rules:
            print("No enabled rules matched the filter.")
            return 0

        run_id = create_run(pool, args.concurrency, len(rules))
        started = time.perf_counter()
        results: list[RuleResult] = []

        with ThreadPoolExecutor(max_workers=args.concurrency) as executor:
            futures = {
                executor.submit(
                    execute_rule,
                    pool,
                    run_id,
                    rule,
                    pk_map[rule.target_table],
                    args.timeout,
                ): rule
                for rule in rules
            }
            for future in as_completed(futures):
                results.append(future.result())

        finalize_run(pool, run_id, results)
        elapsed_ms = int((time.perf_counter() - started) * 1000)

        passed = sum(1 for r in results if r.status == "passed")
        violated = sum(1 for r in results if r.status == "violated")
        errors = sum(1 for r in results if r.status == "error")
        total_violations = sum(r.violation_count for r in results)

        print(
            f"Run #{run_id} finished in {elapsed_ms} ms "
            f"(concurrency={args.concurrency}, rules={len(results)}, "
            f"passed={passed}, violated={violated}, errors={errors}, "
            f"total_violations={total_violations})"
        )
        for r in sorted(results, key=lambda x: x.rule_instance_id):
            if r.status != "passed":
                suffix = f" error={r.error_message}" if r.error_message else ""
                print(
                    f"  [{r.status.upper():8s}] {r.rule_instance_id} "
                    f"({r.target_table}, {r.rule_template_id}): "
                    f"{r.violation_count} violations in {r.duration_ms} ms{suffix}"
                )

        if args.export_xlsx:
            export_excel_report(pool, run_id, Path(args.export_xlsx))

        return 1 if errors > 0 else 0


if __name__ == "__main__":
    raise SystemExit(main())
