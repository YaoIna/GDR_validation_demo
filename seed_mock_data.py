#!/usr/bin/env python3
"""Seed all 11 raw_* tables with clean baseline rows plus known planted defects.

Also seeds submission_context and one sample CUSTOM rule to prove the custom_sql
extension path works alongside R0001-R0008 templates.
"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path

import psycopg

BASE_DIR = Path(__file__).resolve().parent
MANIFEST_PATH = BASE_DIR / "generated" / "schema_manifest.json"
DEFAULT_DSN = "postgresql://demo:demo@localhost:5432/validation_demo"


def default_valid_value(col: dict[str, object], row_idx: int) -> str:
    cname = str(col["column_name"])
    ttype = str(col["technical_data_type"])
    fmt = str(col["length_format"])

    if cname == "reporting_bank_ai_code":
        return "012345"
    if cname == "reporting_position_date":
        return "2026-11-30"
    if cname == "transaction_id":
        return f"TXN-{row_idx:04d}"
    if cname == "customer_id":
        return f"CUST-{row_idx:04d}"
    if cname == "collateral_id":
        return f"COL-{row_idx:04d}"
    if cname == "name_of_mega_corporate_customers":
        return f"MEGA_CORP_{row_idx:02d}"
    if cname == "economic_sector_consolidated":
        return f"SEC_{row_idx:02d}"
    if cname == "counterparty_legal_form":
        return "LF010"
    if cname == "type_of_facility":
        return "TF020"
    if cname == "loan_use_economic_sector":
        return "10"
    if cname in ("sme_financing_guarantee_indicator", "sme_loan_guarantee_indicator"):
        return "N"
    if cname in ("reference_rate", "interest_rate_cap_reference_rate"):
        return "FIXED"
    if cname == "ultimate_parent_name_mega_corporates":
        return "MEGA_CORP_01"

    if ttype == "Date" or fmt == "YYYY-MM-DD":
        return "2026-11-15"
    if ttype == "Year month" or fmt == "YYYY-MM":
        return "2026-11" if "starting" in cname else "2027-11"
    if ttype in ("Integers", "Integers (amount in HKD)"):
        return "10"
    if ttype == "Decimal":
        if fmt == "X,4":
            return "0.0525"
        return "1000.00"
    if ttype == "Enum":
        return "Y"
    if fmt == "6":
        return "012345"
    if fmt == "20":
        return "5493001KJTIIGC8Y1R12"
    return f"VAL_{row_idx}"


def insert_row(cur: psycopg.Cursor, table: str, row: dict[str, str | None]) -> None:
    cols = list(row.keys())
    col_sql = ", ".join(cols)
    placeholders = ", ".join(["%s"] * len(cols))
    cur.execute(f"INSERT INTO {table} ({col_sql}) VALUES ({placeholders})", [row[c] for c in cols])


def seed(dsn: str) -> None:
    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    tables: dict[str, dict[str, object]] = manifest["tables"]

    with psycopg.connect(dsn) as conn:
        with conn.cursor() as cur:
            # Reset submission context (local AI = TRUE so #28-#37 conditional R0001 rules apply).
            cur.execute(
                """
                INSERT INTO submission_context (context_id, reporting_bank_ai_code, reporting_position_date, is_local_ai)
                VALUES (1, '012345', '2026-11-30', TRUE)
                ON CONFLICT (context_id) DO UPDATE SET
                    reporting_bank_ai_code  = EXCLUDED.reporting_bank_ai_code,
                    reporting_position_date = EXCLUDED.reporting_position_date,
                    is_local_ai             = EXCLUDED.is_local_ai,
                    updated_at              = NOW();
                """
            )

            # Truncate all raw tables so row_num restarts cleanly at 1.
            table_list = ", ".join(tables.keys())
            cur.execute(f"TRUNCATE TABLE {table_list} RESTART IDENTITY;")

            # Insert 2 clean baseline rows per table (1 for reporting_block).
            for tname, tinfo in tables.items():
                cols = tinfo["columns"]
                count = 1 if tname == "raw_reporting_block" else 2
                for idx in range(1, count + 1):
                    row = {str(c["column_name"]): default_valid_value(c, idx) for c in cols}
                    insert_row(cur, tname, row)

            # Helper to clone a clean row for a table and apply targeted dirty mutations.
            def make_dirty(tname: str, idx: int, overrides: dict[str, str | None]) -> None:
                cols = tables[tname]["columns"]
                row = {str(c["column_name"]): default_valid_value(c, idx) for c in cols}
                unknown = set(overrides) - set(row)
                if unknown:
                    raise KeyError(f"Unknown columns for {tname}: {sorted(unknown)}")
                row.update(overrides)
                insert_row(cur, tname, row)

            # --- Planted defects covering every active template (R0001-R0008) ---

            # 1. R0001 (unconditional) + R0004 (6-char AI code) + R0005 (newline) on raw_static_loan row 3
            make_dirty(
                "raw_static_loan",
                3,
                {
                    "reporting_bank_ai_code": "12345",  # R0004: length 5 != 6
                    "transaction_id": "TXN-BAD-003\nLINE2",  # R0005: contains newline
                    "type_of_facility": "TF010",  # triggers R0001 condition on maturity_date (#59)
                    "maturity_date": None,  # R0001 conditional: mandatory when TF010
                },
            )

            # 2. R0003 (invalid date 2026-02-30) + R0004 (invalid decimal X,2 -> 3 decimals) + R0007 (negative) on raw_dynamic_loan row 3
            make_dirty(
                "raw_dynamic_loan",
                3,
                {
                    "transaction_id": "TXN-0003",
                    "closing_outstanding_amount_hkd_equivalent": "-500.00",  # R0007: negative
                    "closing_outstanding_amount_original_denominated__f93": "123.456",  # R0004: 3 decimal places on X,2
                    "date_of_loan_rescheduling": "2026-02-30",  # R0003 + R0004: impossible calendar date
                },
            )

            # 3. R0003 (invalid decimal 'NOT_A_NUM' — proves R0007 skips non-numeric without crashing!) on raw_dynamic_loan row 4
            make_dirty(
                "raw_dynamic_loan",
                4,
                {
                    "transaction_id": "TXN-0004",
                    "closing_outstanding_amount_hkd_equivalent": "NOT_A_NUM",  # R0003 + R0004; R0007 must not crash
                },
            )

            # 4. R0001 (bank-profile conditional: is_local_ai = TRUE) on raw_consolidated_mega_corporate row 3
            make_dirty(
                "raw_consolidated_mega_corporate",
                3,
                {
                    "name_of_mega_corporate_customers": "MEGA_CORP_03",
                    "facility_limit": "",  # R0001 conditional (#36): mandatory for local AI
                },
            )

            # 5. R0004 (invalid Year month YYYY-MM) on raw_interest_rate row 3
            make_dirty(
                "raw_interest_rate",
                3,
                {
                    "transaction_id": "TXN-0003",
                    "interest_rate_period_starting_month": "2026-13",  # R0004: month 13 invalid
                },
            )

            # 6. R0008 (single-column duplicate customer_id) + R0001 cross-table condition (#171) on raw_entity_corporate
            make_dirty(
                "raw_entity_corporate",
                3,
                {
                    "customer_id": "CUST-0001",  # R0008: duplicates row 1 customer_id
                    "facility_limit_original_denominated_currency": None,  # R0001 (#171): CUST-0001 has loan limit > 0
                },
            )

            # 7. R0008 (composite key duplicate (transaction_id, customer_id) #200) on raw_counterparty_loan_linking
            make_dirty(
                "raw_counterparty_loan_linking",
                3,
                {
                    "customer_id": "CUST-0001",
                    "transaction_id": "TXN-0001",  # duplicates row 1 on both Transaction ID (#192) and composite key (#200)
                },
            )

            # 8. Seed 1 sample CUSTOM rule using custom_sql to demonstrate extensibility.
            cur.execute(
                """
                INSERT INTO validation_rule (
                    rule_instance_id, rule_template_id, field_no, category, field_name,
                    target_table, target_column, technical_data_type, length_format,
                    condition_sql, custom_sql, error_message, enabled
                ) VALUES (
                    'CL_CUSTOM_001',
                    'CUSTOM',
                    NULL,
                    'Dynamic Loan Information',
                    'Closing outstanding vs Loan limit',
                    'raw_dynamic_loan',
                    'closing_outstanding_amount_hkd_equivalent',
                    'Decimal',
                    'X,2',
                    NULL,
                    $$
                    SELECT t.row_num,
                           COALESCE(NULLIF(t.transaction_id, ''), 'row:' || t.row_num::text) AS record_pk,
                           jsonb_build_object(
                               'closing_outstanding_hkd', t.closing_outstanding_amount_hkd_equivalent,
                               'loan_limit_hkd', t.loan_limit_hkd_equivalent
                           ) AS actual_value
                    FROM raw_dynamic_loan t
                    WHERE safe_numeric(t.closing_outstanding_amount_hkd_equivalent) > safe_numeric(t.loan_limit_hkd_equivalent)
                    $$,
                    'Closing outstanding amount (HKD) exceeds loan limit (HKD).',
                    TRUE
                )
                ON CONFLICT (rule_instance_id) DO UPDATE SET
                    custom_sql = EXCLUDED.custom_sql,
                    error_message = EXCLUDED.error_message,
                    enabled = EXCLUDED.enabled;
                """
            )

            # Plant 1 row that violates CL_CUSTOM_001 (outstanding 2500 > limit 1000).
            make_dirty(
                "raw_dynamic_loan",
                5,
                {
                    "transaction_id": "TXN-0005",
                    "loan_limit_hkd_equivalent": "1000.00",
                    "closing_outstanding_amount_hkd_equivalent": "2500.00",
                },
            )

        conn.commit()
    print("Seeded 11 raw_* tables with clean baseline rows, planted defects, and 1 sample CUSTOM rule.")


def main() -> None:
    parser = argparse.ArgumentParser(description="Seed mock GDR 3.0 CL data into PostgreSQL.")
    parser.add_argument("--dsn", default=os.getenv("DATABASE_URL", DEFAULT_DSN))
    args = parser.parse_args()
    seed(args.dsn)


if __name__ == "__main__":
    main()
