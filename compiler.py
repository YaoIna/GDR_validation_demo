#!/usr/bin/env python3
"""Compile GDR 3.0 Corporate Loans Excel specifications into PostgreSQL DDL and rule configs.

Reads:
  - GDR 3.0 Reporting instructions _ Data Dictionary - Corporate Loans v1.1.xlsx
  - GDR 3.0 Data Validation Rules - Corporate Loans v1.1_Y.xlsx

Outputs (into generated/):
  - generated/02_raw_tables.sql  (11 all-TEXT raw landing tables with row_num PK)
  - generated/03_rules_seed.sql  (532 metadata-driven rule rows for R0001-R0008)
  - generated/schema_manifest.json (table/column metadata for seeder and validator)
"""

from __future__ import annotations

import json
import re
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
DD_XLSX = BASE_DIR / "GDR 3.0 Reporting instructions _ Data Dictionary - Corporate Loans v1.1.xlsx"
RULES_XLSX = BASE_DIR / "GDR 3.0 Data Validation Rules - Corporate Loans v1.1_Y.xlsx"
OUT_DIR = BASE_DIR / "generated"

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

CAT_TO_TABLE = {
    "Reporting block": "raw_reporting_block",
    "Consolidated Reporting - Mega corporate": "raw_consolidated_mega_corporate",
    "Consolidated Reporting - Economic Sector": "raw_consolidated_economic_sector",
    "Static Loan Information": "raw_static_loan",
    "Static Loan Information (CL)": "raw_static_loan",
    "Dynamic Loan Information": "raw_dynamic_loan",
    "Interest Rate Information": "raw_interest_rate",
    "Protection Static": "raw_protection_static",
    "Protection Dynamic": "raw_protection_dynamic",
    "Entity Information (General)": "raw_entity_corporate",
    "Entity Information (Corporate)": "raw_entity_corporate",
    "Counterparty-Loan Linking": "raw_counterparty_loan_linking",
    "Loan-Protection Linking": "raw_loan_protection_linking",
}

# Business primary key columns per table used to populate validation_violation.record_pk.
TABLE_PK_COLS: dict[str, list[str]] = {
    "raw_reporting_block": ["reporting_bank_ai_code", "reporting_position_date"],
    "raw_consolidated_mega_corporate": ["name_of_mega_corporate_customers"],
    "raw_consolidated_economic_sector": ["economic_sector_consolidated"],
    "raw_static_loan": ["transaction_id"],
    "raw_dynamic_loan": ["transaction_id"],
    "raw_interest_rate": [
        "transaction_id",
        "interest_rate_period_starting_month",
        "interest_rate_period_ending_month",
    ],
    "raw_protection_static": ["collateral_id"],
    "raw_protection_dynamic": ["collateral_id"],
    "raw_entity_corporate": ["customer_id"],
    "raw_counterparty_loan_linking": ["customer_id", "transaction_id"],
    "raw_loan_protection_linking": ["transaction_id", "collateral_id"],
}

# Known field name drift between CL Rules sheet and Data Dictionary sheet.
CL_TO_DD_FIELD_ALIAS = {
    ("Entity Information (Corporate)", "Bank internal credit score"): (
        "Entity Information (Corporate)",
        "Bank internal credit score (Counterparty)",
    ),
}

# Synthetic composite-key rows in CL Rules sheet (#200, #201) used for R0008.
COMPOSITE_KEY_ROWS = {
    ("Counterparty-Loan Linking", "Concatenation of [Transaction ID] and [Customer ID]*"): (
        "raw_counterparty_loan_linking",
        "transaction_id,customer_id",
    ),
    ("Loan-Protection Linking", "Concatenation of [Transaction ID] and [Collateral ID]*"): (
        "raw_loan_protection_linking",
        "transaction_id,collateral_id",
    ),
}

BASIC_TEMPLATES = ("R0001", "R0002", "R0003", "R0004", "R0005", "R0006", "R0007", "R0008")


def col_to_idx(col_str: str) -> int:
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def read_xlsx_sheet(path: Path, sheet_name: str) -> list[list[str]]:
    with zipfile.ZipFile(path) as z:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            sst = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sst.findall("m:si", NS):
                shared_strings.append("".join(t.text or "" for t in si.findall(".//m:t", NS)))

        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}

        wb = ET.fromstring(z.read("xl/workbook.xml"))
        target = None
        for sheet in wb.findall(".//m:sheet", NS):
            if sheet.attrib["name"] == sheet_name:
                rid = sheet.attrib[
                    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
                ]
                target = rid_to_target[rid]
                break
        if target is None:
            raise KeyError(f"Sheet {sheet_name!r} not found in {path}")
        if not target.startswith("xl/"):
            target = "xl/" + target.lstrip("/")

        root = ET.fromstring(z.read(target))
        rows: list[list[str]] = []
        for row_el in root.findall(".//m:sheetData/m:row", NS):
            row_vals: dict[int, str] = {}
            max_c = -1
            for c in row_el.findall("m:c", NS):
                ref = c.attrib.get("r", "")
                m = re.match(r"([A-Z]+)", ref)
                cidx = col_to_idx(m.group(1)) if m else max_c + 1
                max_c = max(max_c, cidx)
                ctype = c.attrib.get("t")
                v_el = c.find("m:v", NS)
                is_el = c.find("m:is", NS)
                val = ""
                if ctype == "s" and v_el is not None and v_el.text is not None:
                    val = shared_strings[int(v_el.text)]
                elif ctype == "inlineStr" and is_el is not None:
                    val = "".join(t.text or "" for t in is_el.findall(".//m:t", NS))
                elif v_el is not None and v_el.text is not None:
                    val = v_el.text
                row_vals[cidx] = val.strip()
            if max_c >= 0:
                row_list = [row_vals.get(i, "") for i in range(max_c + 1)]
                if any(row_list):
                    rows.append(row_list)
        return rows


def normalize_ws(text: str) -> str:
    return re.sub(r"\s+", " ", text.replace("\xa0", " ")).strip()


def make_col_name(field_name: str, field_no: int) -> str:
    slug = re.sub(r"[^a-z0-9]+", "_", normalize_ws(field_name).lower()).strip("_")
    if slug and slug[0].isdigit():
        slug = f"f_{slug}"
    if len(slug) > 54:
        slug = f"{slug[:48]}_f{field_no}"
    return slug


def sql_literal(val: str | None) -> str:
    if val is None:
        return "NULL"
    return "'" + val.replace("'", "''") + "'"


def translate_r0001_condition(
    field_no: int, target_table: str, raw_cond: str, col_lookup: dict[tuple[str, str], str]
) -> str:
    """Translate the 29 audited R0001 conditions in CL into explicit SQL predicates."""
    c = normalize_ws(raw_cond)
    if not c:
        return ""

    # 10 bank-profile conditions (#28-#37)
    if c == "The reporting AI is a local AI":
        return "EXISTS (SELECT 1 FROM submission_context WHERE context_id = 1 AND is_local_ai = TRUE)"

    # Single cross-table condition (#171)
    if field_no == 171:
        c_lim = col_lookup[("Dynamic Loan Information", "Loan limit (Original denominated currency)")]
        c_out = col_lookup[
            ("Dynamic Loan Information", "Closing outstanding amount (Original denominated currency)")
        ]
        return (
            "EXISTS ("
            "SELECT 1 FROM raw_counterparty_loan_linking l "
            "JOIN raw_dynamic_loan d ON d.transaction_id = l.transaction_id "
            "WHERE l.customer_id = t.customer_id "
            f"AND (safe_numeric(d.{c_lim}) > 0 OR safe_numeric(d.{c_out}) > 0))"
        )

    # Explicit verified mappings for the remaining 18 same-table conditions.
    col = lambda cat, fname: col_lookup[(cat, normalize_ws(fname))]

    if field_no == 58:
        c_amt = col("Static Loan Information", "Loan amount approved (HKD equivalent)")
        return f"safe_numeric(t.{c_amt}) > 0"
    if field_no == 59:
        c_tf = col("Static Loan Information", "Type of facility")
        return f"t.{c_tf} = 'TF010'"
    if field_no == 69:
        c_sec = col("Static Loan Information", "Loan use economic sector")
        return f"t.{c_sec} IN ('35', '351', '3510', '351000')"
    if field_no == 79:
        c_ind = col("Static Loan Information (CL)", "SME Financing Guarantee indicator")
        return f"t.{c_ind} = 'Y'"
    if field_no == 81:
        c_ind = col("Static Loan Information (CL)", "SME Loan Guarantee indicator")
        return f"t.{c_ind} = 'Y'"
    if field_no == 90:
        c_out = col("Dynamic Loan Information", "Closing outstanding amount (Original denominated currency)")
        return f"safe_numeric(t.{c_out}) > 0"
    if field_no == 131:
        c_ref = col("Interest Rate Information", "Reference rate")
        return f"(t.{c_ref} ILIKE '%HIBOR%' OR t.{c_ref} ILIKE '%LIBOR%')"
    if field_no == 134:
        c_cap = col("Interest Rate Information", "Interest rate cap: reference rate")
        return f"(t.{c_cap} ILIKE '%HIBOR%' OR t.{c_cap} ILIKE '%LIBOR%')"
    if field_no == 135:
        c_cap = col("Interest Rate Information", "Interest rate cap: reference rate")
        return f"(t.{c_cap} IS NOT NULL AND btrim(t.{c_cap}) <> '')"
    if field_no in (153, 154, 156, 158, 161, 167, 169, 173):
        c_lf = col("Entity Information (General)", "Counterparty legal form")
        return f"(t.{c_lf} IS NOT NULL AND t.{c_lf} NOT IN ('LF080', 'LF100'))"
    if field_no == 168:
        c_up = col("Entity Information (Corporate)", "Ultimate parent - Name (Mega corporates)")
        return f"t.{c_up} = 'Other'"

    raise ValueError(f"Unhandled R0001 condition on field #{field_no} ({target_table}): {raw_cond!r}")


def compile_all() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    dd_rows = read_xlsx_sheet(DD_XLSX, "Data Dictionary")
    cl_rows = read_xlsx_sheet(RULES_XLSX, "CL")

    # 1. Parse Data Dictionary into 11 logical tables.
    tables: dict[str, list[dict[str, str | int]]] = defaultdict(list)
    dd_meta: dict[tuple[str, str], dict[str, str | int]] = {}
    col_lookup: dict[tuple[str, str], str] = {}

    for row in dd_rows[1:]:
        if not any(row):
            continue
        field_no = int(row[0])
        cat = normalize_ws(row[1])
        fname = normalize_ws(row[2])
        ttype = normalize_ws(row[4]) if len(row) > 4 else ""
        fmt = normalize_ws(row[5]) if len(row) > 5 else ""
        btype = normalize_ws(row[6]) if len(row) > 6 else ""

        table_name = CAT_TO_TABLE[cat]
        col_name = make_col_name(fname, field_no)

        entry = {
            "field_no": field_no,
            "category": cat,
            "field_name": fname,
            "table_name": table_name,
            "column_name": col_name,
            "technical_data_type": ttype,
            "length_format": fmt,
            "business_data_type": btype,
        }
        tables[table_name].append(entry)
        dd_meta[(cat, fname)] = entry
        col_lookup[(cat, fname)] = col_name

    # Verify no column collisions inside any table.
    for tname, cols in tables.items():
        names = [c["column_name"] for c in cols]
        if len(names) != len(set(names)):
            raise RuntimeError(f"Duplicate column name detected in {tname}")

    # 2. Generate 02_raw_tables.sql (all TEXT columns + row_num PK).
    ddl_lines = ["-- Auto-generated by compiler.py from GDR 3.0 Data Dictionary (11 raw TEXT tables).\n"]
    for tname, cols in tables.items():
        ddl_lines.append(f"CREATE TABLE IF NOT EXISTS {tname} (")
        ddl_lines.append("    row_num BIGSERIAL PRIMARY KEY,")
        for i, col in enumerate(cols):
            comma = "," if i < len(cols) - 1 else ""
            ddl_lines.append(f"    {col['column_name']} TEXT{comma}")
        ddl_lines.append(");\n")
    (OUT_DIR / "02_raw_tables.sql").write_text("\n".join(ddl_lines), encoding="utf-8")

    # 3. Parse CL Rules header for R0001-R0008 column indices and error messages.
    row0, row2 = cl_rows[0], cl_rows[2]
    template_cols: list[tuple[str, int, str]] = []
    for idx, val in enumerate(row0):
        if val in BASIC_TEMPLATES:
            err_msg = normalize_ws(row2[idx]) if idx < len(row2) else f"Violated {val}"
            template_cols.append((val, idx, err_msg))

    if len(template_cols) != 8:
        raise RuntimeError(f"Expected 8 basic rule columns, found {len(template_cols)}")

    # 4. Extract all R0001-R0008 rule instances.
    rule_records: list[dict[str, object]] = []
    for row in cl_rows[7:]:
        if len(row) < 6 or not row[3]:
            continue
        field_no = int(row[1])
        cat = normalize_ws(row[2])
        fname = normalize_ws(row[3])
        key = (cat, fname)

        is_composite = key in COMPOSITE_KEY_ROWS
        if is_composite:
            target_table, target_column = COMPOSITE_KEY_ROWS[key]
            ttype, fmt = "String", ""
        else:
            lookup_key = CL_TO_DD_FIELD_ALIAS.get(key, key)
            meta = dd_meta.get(lookup_key)
            if meta is None:
                raise KeyError(f"CL field not found in Data Dictionary: {key}")
            target_table = str(meta["table_name"])
            target_column = str(meta["column_name"])
            ttype = str(meta["technical_data_type"])
            fmt = str(meta["length_format"])

        for tid, col_idx, err_msg in template_cols:
            flag = row[col_idx].strip() if col_idx < len(row) else ""
            cond_raw = row[col_idx + 1].strip() if col_idx + 1 < len(row) else ""
            if not flag:
                continue

            condition_sql: str | None = None
            if cond_raw:
                if tid == "R0001":
                    condition_sql = translate_r0001_condition(field_no, target_table, cond_raw, col_lookup)
                else:
                    raise ValueError(f"Unexpected condition on {tid} field #{field_no}: {cond_raw!r}")

            rule_records.append(
                {
                    "rule_instance_id": f"CL_F{field_no:03d}_{tid}",
                    "rule_template_id": tid,
                    "field_no": field_no,
                    "category": cat,
                    "field_name": fname,
                    "target_table": target_table,
                    "target_column": target_column,
                    "technical_data_type": ttype,
                    "length_format": fmt,
                    "condition_sql": condition_sql,
                    "error_message": err_msg,
                }
            )

    # 5. Write 03_rules_seed.sql (idempotent UPSERT).
    seed_lines = [
        f"-- Auto-generated by compiler.py: {len(rule_records)} rule instances for R0001-R0008.\n",
        "INSERT INTO validation_rule (",
        "    rule_instance_id, rule_template_id, field_no, category, field_name,",
        "    target_table, target_column, technical_data_type, length_format,",
        "    condition_sql, custom_sql, error_message, enabled",
        ") VALUES",
    ]
    for i, rec in enumerate(rule_records):
        comma = "," if i < len(rule_records) - 1 else ""
        seed_lines.append(
            "    ("
            f"{sql_literal(str(rec['rule_instance_id']))}, "
            f"{sql_literal(str(rec['rule_template_id']))}, "
            f"{rec['field_no']}, "
            f"{sql_literal(str(rec['category']))}, "
            f"{sql_literal(str(rec['field_name']))}, "
            f"{sql_literal(str(rec['target_table']))}, "
            f"{sql_literal(str(rec['target_column']))}, "
            f"{sql_literal(str(rec['technical_data_type']))}, "
            f"{sql_literal(str(rec['length_format']))}, "
            f"{sql_literal(rec['condition_sql'] if rec['condition_sql'] else None)}, "
            "NULL, "
            f"{sql_literal(str(rec['error_message']))}, "
            f"TRUE){comma}"
        )
    seed_lines.extend(
        [
            "ON CONFLICT (rule_instance_id) DO UPDATE SET",
            "    rule_template_id    = EXCLUDED.rule_template_id,",
            "    field_no            = EXCLUDED.field_no,",
            "    category            = EXCLUDED.category,",
            "    field_name          = EXCLUDED.field_name,",
            "    target_table        = EXCLUDED.target_table,",
            "    target_column       = EXCLUDED.target_column,",
            "    technical_data_type = EXCLUDED.technical_data_type,",
            "    length_format       = EXCLUDED.length_format,",
            "    condition_sql       = EXCLUDED.condition_sql,",
            "    error_message       = EXCLUDED.error_message;",
            "",
        ]
    )
    (OUT_DIR / "03_rules_seed.sql").write_text("\n".join(seed_lines), encoding="utf-8")

    # 6. Write schema_manifest.json for seeder and validator.
    manifest = {
        "tables": {
            tname: {
                "pk_cols": TABLE_PK_COLS[tname],
                "columns": cols,
            }
            for tname, cols in tables.items()
        },
        "rule_count": len(rule_records),
    }
    (OUT_DIR / "schema_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    by_tpl: dict[str, int] = defaultdict(int)
    for rec in rule_records:
        by_tpl[str(rec["rule_template_id"])] += 1
    print(f"Compiled {len(tables)} raw tables and {len(rule_records)} rules into {OUT_DIR}:")
    for tid in BASIC_TEMPLATES:
        print(f"  {tid}: {by_tpl[tid]}")


if __name__ == "__main__":
    compile_all()
